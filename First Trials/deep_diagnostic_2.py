import os
import urllib.parse
import pandas as pd
from sqlalchemy import create_engine, text

SERVER = os.getenv("GENIUS_DB_SERVER", "localhost,1433")
DATABASE = os.getenv("GENIUS_DB_NAME", "Genius")
USERNAME = os.getenv("GENIUS_DB_USER", "sa")
PASSWORD = os.getenv("GENIUS_DB_PASSWORD", "Emma@2015")

# Use ODBC Driver 18 (or 17 if 18 isn't installed)
params = urllib.parse.quote_plus(
    f"DRIVER={{ODBC Driver 18 for SQL Server}};"
    f"SERVER={SERVER};DATABASE={DATABASE};UID={USERNAME};PWD={PASSWORD};"
    f"TrustServerCertificate=yes;"
)
engine = create_engine(f"mssql+pyodbc:///?odbc_connect={params}", pool_pre_ping=True)

def decode_legacy_bidi_bytes(raw_bytes) -> str:
    if raw_bytes is None or (isinstance(raw_bytes, float) and pd.isna(raw_bytes)) or not raw_bytes:
        return ""
    try:
        raw_b = bytes(raw_bytes)
        half = len(raw_b) // 2
        return (raw_b[:half][::-1] + raw_b[half:][::-1]).decode("windows-1256", errors="replace").strip()
    except Exception:
        return "Decoding Error"

queries = {
    "1_live_counts_and_dates": """
        SELECT 'sales_trans_h' AS tbl, COUNT(*) AS cnt, MIN(sec_insert_date) AS min_dt, MAX(sec_insert_date) AS max_dt FROM sales_trans_h WITH (NOLOCK)
        UNION ALL SELECT 'sales_return', COUNT(*), MIN(sec_insert_date), MAX(sec_insert_date) FROM sales_return WITH (NOLOCK)
        UNION ALL SELECT 'pur_trans_h', COUNT(*), MIN(sec_insert_date), MAX(sec_insert_date) FROM pur_trans_h WITH (NOLOCK)
        UNION ALL SELECT 'F_Transaction_Header', COUNT(*), MIN(sec_insert_date), MAX(sec_insert_date) FROM F_Transaction_Header WITH (NOLOCK)
        UNION ALL SELECT 'F_Auto_Doc_h', COUNT(*), MIN(sec_insert_date), MAX(sec_insert_date) FROM F_Auto_Doc_h WITH (NOLOCK)
        UNION ALL SELECT 'Shift_Changes', COUNT(*), MIN(sec_insert_date), MAX(sec_insert_date) FROM Shift_Changes WITH (NOLOCK)
        UNION ALL SELECT 'Item_Class_Store', COUNT(*), MIN(sec_insert_date), MAX(sec_update_date) FROM Item_Class_Store WITH (NOLOCK)
        UNION ALL SELECT 'ICS_Month_Close', COUNT(*), MIN(sec_insert_date), MAX(sec_insert_date) FROM ICS_Month_Close WITH (NOLOCK)
    """,
    "2_F_Transaction_Header_taxonomy": """
        SELECT fh_trans_type, fh_trans_type2, fh_from_type, fh_to_type, fh_form_type,
               COUNT(*) AS cnt, SUM(fh_value) AS total_val,
               MIN(fh_notes) AS sample_note_1, MAX(fh_notes) AS sample_note_2
        FROM F_Transaction_Header WITH (NOLOCK)
        GROUP BY fh_trans_type, fh_trans_type2, fh_from_type, fh_to_type, fh_form_type
        ORDER BY cnt DESC
    """,
    "3_F_Transaction_Header_Ext_summary": """
        SELECT h.fh_trans_type, h.fh_from_type, h.fh_to_type, e.fhe_paper_type, e.fhe_paper_status, e.fhe_start,
               COUNT(*) AS cnt, SUM(h.fh_value) AS total_val
        FROM F_Transaction_Header_Ext e WITH (NOLOCK)
        JOIN F_Transaction_Header h WITH (NOLOCK) ON h.fh_id = e.fh_id
        GROUP BY h.fh_trans_type, h.fh_from_type, h.fh_to_type, e.fhe_paper_type, e.fhe_paper_status, e.fhe_start
        ORDER BY cnt DESC
    """,
    "4_F_Auto_Doc_types": """
        SELECT fah_type, fah_form_name, fah_form_text, COUNT(*) AS cnt, SUM(fah_total_value) AS total_val
        FROM F_Auto_Doc_h WITH (NOLOCK)
        GROUP BY fah_type, fah_form_name, fah_form_text
        ORDER BY cnt DESC
    """,
    "5_GL_Accounts_used_in_Auto_Doc": """
        SELECT ac.ac_id, ac.ac_code, ac.ac_name_ar, ac.ac_parent, ac.ac_type,
               ISNULL(d.debit_cnt, 0) AS debit_cnt, ISNULL(d.debit_val, 0) AS debit_val,
               ISNULL(c.credit_cnt, 0) AS credit_cnt, ISNULL(c.credit_val, 0) AS credit_val
        FROM F_Account_Chart ac WITH (NOLOCK)
        LEFT JOIN (
            SELECT fad_D_Account_id, COUNT(*) AS debit_cnt, SUM(fad_value) AS debit_val
            FROM F_Auto_Doc_d WITH (NOLOCK) GROUP BY fad_D_Account_id
        ) d ON d.fad_D_Account_id = ac.ac_id
        LEFT JOIN (
            SELECT fad_C_Account_id, COUNT(*) AS credit_cnt, SUM(fad_value) AS credit_val
            FROM F_Auto_Doc_d WITH (NOLOCK) GROUP BY fad_C_Account_id
        ) c ON c.fad_C_Account_id = ac.ac_id
        WHERE ISNULL(d.debit_cnt, 0) > 0 OR ISNULL(c.credit_cnt, 0) > 0
        ORDER BY (ISNULL(d.debit_val, 0) + ISNULL(c.credit_val, 0)) DESC
    """,
    "6_F_Account_Settings_all": """
        SELECT s.acs_id, s.acs_code, s.acs_name_ar, s.acs_ac_id, ac.ac_name_ar AS mapped_account
        FROM F_Account_Settings s WITH (NOLOCK)
        LEFT JOIN F_Account_Chart ac WITH (NOLOCK) ON ac.ac_id = s.acs_ac_id
        ORDER BY s.acs_id
    """,
    "7_Other_Expenses_actually_used": """
        SELECT oe.oe_id, oe.oe_code, oe.oe_name_ar, oe.oe_active, oe.oe_ac_id,
               COUNT(h.fh_id) AS tx_count, SUM(h.fh_value) AS total_spent,
               MIN(h.sec_insert_date) AS first_dt, MAX(h.sec_insert_date) AS last_dt
        FROM F_Transaction_Header h WITH (NOLOCK)
        LEFT JOIN Other_Expenses oe WITH (NOLOCK) ON oe.oe_id = h.fh_to_id
        WHERE h.fh_to_type = '5'
        GROUP BY oe.oe_id, oe.oe_code, oe.oe_name_ar, oe.oe_active, oe.oe_ac_id
        ORDER BY total_spent DESC
    """,
    "8_Sales_Pur_Return_flags": """
        SELECT 'sales_trans_h' AS src, CAST(sth_flag AS VARCHAR(20)) AS k1, CAST(bill_typ AS VARCHAR(20)) AS k2,
               CAST(sth_return_payment AS VARCHAR(20)) AS k3, COUNT(*) AS cnt, SUM(total_bill_after_disc) AS val
        FROM sales_trans_h WITH (NOLOCK) GROUP BY sth_flag, bill_typ, sth_return_payment
        UNION ALL
        SELECT 'pur_trans_h', CAST(bill_status AS VARCHAR(20)), CAST(pur_typ AS VARCHAR(20)),
               CAST(pth_sell_back AS VARCHAR(20)), COUNT(*), SUM(total_after_back)
        FROM pur_trans_h WITH (NOLOCK) GROUP BY bill_status, pur_typ, pth_sell_back
        UNION ALL
        SELECT 'sales_return_payment', CAST(srp_sr_type AS VARCHAR(20)), CAST(srp_pt_id AS VARCHAR(20)),
               CAST(srp_fcs_id AS VARCHAR(20)), COUNT(*), SUM(srp_value)
        FROM sales_return_payment WITH (NOLOCK) GROUP BY srp_sr_type, srp_pt_id, srp_fcs_id
    """,
    "9_F_Notices_and_QtyChanges": """
        SELECT 'F_Notices' AS src, fn_type AS k1, fn_who_type AS k2, CAST(fn_cause_id AS VARCHAR(20)) AS k3,
               COUNT(*) AS cnt, SUM(fn_value) AS val
        FROM F_Notices WITH (NOLOCK) GROUP BY fn_type, fn_who_type, fn_cause_id
        UNION ALL
        SELECT 'Qty_Changes', CAST(iqc_store_id AS VARCHAR(20)), CAST(iqc_dc_id AS VARCHAR(20)), NULL,
               COUNT(*), SUM(iqc_new_quantity - iqc_old_quantity)
        FROM Item_Quantity_Changes WITH (NOLOCK) GROUP BY iqc_store_id, iqc_dc_id
    """,
    "10_Catalog_footprint_and_costing_check": """
        SELECT
            (SELECT COUNT(*) FROM Item_Catalog WITH (NOLOCK)) AS total_catalog,
            (SELECT COUNT(DISTINCT itm_id) FROM Item_Class_Store WITH (NOLOCK) WHERE itm_qty > 0) AS items_in_stock_now,
            (SELECT COUNT(DISTINCT itm_id) FROM sales_trans_d WITH (NOLOCK)) AS items_ever_sold,
            (SELECT COUNT(DISTINCT itm_id) FROM pur_trans_d WITH (NOLOCK)) AS items_ever_purchased,
            (SELECT COUNT(DISTINCT itm_id) FROM Item_Class WITH (NOLOCK)) AS items_with_batches,
            (SELECT COUNT(*) FROM Item_Class WITH (NOLOCK) WHERE LTRIM(RTRIM(ISNULL(itm_batch_no,''))) <> '' OR LTRIM(RTRIM(ISNULL(itm_serial_number,''))) <> '') AS batches_with_lot_or_serial
    """,
    "11_recent_schema_scripts_top30": """
        SELECT TOP 30 sc_id, sc_user, sc_note, sec_insert_date, LEFT(sc_text, 220) AS sc_text_preview
        FROM scripts WITH (NOLOCK)
        ORDER BY sc_id DESC
    """,
    "12_User_Controls_permissions": """
        SELECT c_usr_id, u.usr_name, c_id, c_parent, c_name, c_text_ar, c_form, c_text_en, c_visible, c_checked, c_controls, c_allowed_controls
        FROM User_Controls uc WITH (NOLOCK)
        LEFT JOIN Users u WITH (NOLOCK) ON u.usr_e_id = uc.c_usr_id
        WHERE c_checked = 1 OR c_usr_id IN (1, 10)
        ORDER BY c_usr_id, c_parent, c_order_id
    """
}

with engine.connect() as conn:
    for name, sql in queries.items():
        print(f"\n=== {name} ===")
        df = pd.read_sql(text(sql), conn)
        if name == "12_User_Controls_permissions":
            df["decoded_ar"] = df["c_text_ar"].apply(decode_legacy_bidi_bytes)
            df["decoded_form"] = df["c_form"].apply(decode_legacy_bidi_bytes)
            df = df[["c_usr_id", "usr_name", "c_id", "c_parent", "c_name", "decoded_ar", "c_text_en", "decoded_form", "c_visible", "c_checked", "c_allowed_controls"]]
            # Print compact summary per user
            print(df.groupby(["c_usr_id", "usr_name", "c_checked"]).size())
            print(df[df["c_usr_id"] == 10].head(40).to_string(index=False))
        else:
            print(df.to_string(index=False))