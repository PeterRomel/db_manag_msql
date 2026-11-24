import urllib.parse
from datetime import datetime
import pandas as pd
from sqlalchemy import create_engine, text

# --- DATABASE CONNECTION SETTINGS ---
SERVER = "localhost,1433"
DATABASE = "Genius"
USERNAME = "sa"
PASSWORD = "Emma@2015"

params = urllib.parse.quote_plus(
    f"DRIVER={{ODBC Driver 18 for SQL Server}};"
    f"SERVER={SERVER};"
    f"DATABASE={DATABASE};"
    f"UID={USERNAME};"
    f"PWD={PASSWORD};"
    f"TrustServerCertificate=yes;"
)
engine = create_engine(f"mssql+pyodbc:///?odbc_connect={params}")


def decode_legacy_bidi_bytes(raw_bytes):
    """Decodes obfuscated varbinary medicine names in Item_Catalog."""
    if (
        raw_bytes is None
        or (isinstance(raw_bytes, float) and pd.isna(raw_bytes))
        or not raw_bytes
    ):
        return ""
    try:
        raw_b = bytes(raw_bytes)
        n = len(raw_b)
        half = n // 2
        corrected = raw_b[:half][::-1] + raw_b[half:][::-1]
        return corrected.decode("windows-1256", errors="replace").strip()
    except Exception:
        return "[DecodeError]"


def df_to_md(df: pd.DataFrame) -> str:
    """Pure-Python Markdown table formatter (no tabulate dependency)."""
    if df.empty:
        return "_(0 rows returned)_\n"
    cols = [str(c) for c in df.columns]
    lines = [
        "| " + " | ".join(cols) + " |",
        "| " + " | ".join(["---"] * len(cols)) + " |",
    ]
    for _, row in df.iterrows():
        vals = []
        for v in row:
            s = "" if pd.isna(v) else str(v)
            s = s.replace("\r", " ").replace("\n", " ").replace("|", "\\|")
            if len(s) > 120:
                s = s[:117] + "..."
            vals.append(s)
        lines.append("| " + " | ".join(vals) + " |")
    return "\n".join(lines) + "\n"


def run_query(conn, title: str, sql: str, decode_catalog_cols: bool = False) -> str:
    out = [f"### {title}\n"]
    try:
        df = pd.read_sql(text(sql), conn)
        if decode_catalog_cols:
            if "itm_name_ar_encrypt" in df.columns:
                df.insert(
                    df.columns.get_loc("itm_name_ar_encrypt"),
                    "decoded_name_ar",
                    df["itm_name_ar_encrypt"].apply(decode_legacy_bidi_bytes),
                )
                df.drop(columns=["itm_name_ar_encrypt"], inplace=True)
            if "itm_name_en_encrypt" in df.columns:
                df.insert(
                    df.columns.get_loc("itm_name_en_encrypt"),
                    "decoded_name_en",
                    df["itm_name_en_encrypt"].apply(decode_legacy_bidi_bytes),
                )
                df.drop(columns=["itm_name_en_encrypt"], inplace=True)
        out.append(df_to_md(df))
    except Exception as ex:
        out.append(f"**ERROR:** `{ex}`\n")
    out.append("\n")
    return "".join(out)


QUERIES = [
    # =========================================================================
    # SECTION A: REFRIGERATED, SCHEDULED & RESTRICTION FLAGS AUDIT
    # =========================================================================
    (
        "A1. Item_Catalog Restriction & Special Flags Distribution",
        """
        SELECT
            ISNULL(itm_freez, 0) AS itm_freez,
            ISNULL(itm_isprev, 0) AS itm_isprev,
            ISNULL(itm_stop_sell, 0) AS itm_stop_sell,
            ISNULL(itm_stop_pur, 0) AS itm_stop_pur,
            ISNULL(itm_nopurreturn, 0) AS itm_nopurreturn,
            ISNULL(itm_active, '') AS itm_active,
            ISNULL(itm_sell_nostock, 0) AS itm_sell_nostock,
            COUNT(*) AS item_count
        FROM dbo.Item_Catalog
        GROUP BY
            ISNULL(itm_freez, 0), ISNULL(itm_isprev, 0),
            ISNULL(itm_stop_sell, 0), ISNULL(itm_stop_pur, 0),
            ISNULL(itm_nopurreturn, 0), ISNULL(itm_active, ''),
            ISNULL(itm_sell_nostock, 0)
        ORDER BY item_count DESC;
        """,
        False,
    ),
    (
        "A2. Sample Decoded Items where itm_freez <> 0 (Refrigerated Check)",
        """
        SELECT TOP 15
            ic.itm_id, ic.itm_code, ic.itm_name_ar_encrypt, ic.itm_name_en_encrypt,
            ic.itm_scientific_n1, ic.itm_freez, ic.itm_isprev,
            ic.itm_stop_sell, ic.itm_stop_pur, ic.itm_nopurreturn, ic.itm_active,
            ic.sec_update_date
        FROM dbo.Item_Catalog ic
        WHERE ISNULL(ic.itm_freez, 0) <> 0
        ORDER BY ic.sec_update_date DESC;
        """,
        True,
    ),
    (
        "A3. Sample Decoded Items where itm_isprev <> 0 (Scheduled/Controlled Check)",
        """
        SELECT TOP 15
            ic.itm_id, ic.itm_code, ic.itm_name_ar_encrypt, ic.itm_name_en_encrypt,
            ic.itm_scientific_n1, ic.itm_freez, ic.itm_isprev,
            ic.itm_stop_sell, ic.itm_stop_pur, ic.itm_nopurreturn, ic.itm_active,
            ic.sec_update_date
        FROM dbo.Item_Catalog ic
        WHERE ISNULL(ic.itm_isprev, 0) <> 0
        ORDER BY ic.sec_update_date DESC;
        """,
        True,
    ),
    (
        "A4. Sample Decoded Items where itm_stop_sell <> 0 OR itm_stop_pur <> 0 OR itm_active <> '1'",
        """
        SELECT TOP 20
            ic.itm_id, ic.itm_code, ic.itm_name_ar_encrypt, ic.itm_name_en_encrypt,
            ic.itm_scientific_n1, ic.itm_freez, ic.itm_isprev,
            ic.itm_stop_sell, ic.itm_stop_pur, ic.itm_nopurreturn, ic.itm_active,
            ic.sec_update_date
        FROM dbo.Item_Catalog ic
        WHERE ISNULL(ic.itm_stop_sell, 0) <> 0
           OR ISNULL(ic.itm_stop_pur, 0) <> 0
           OR ISNULL(ic.itm_active, '1') <> '1'
        ORDER BY ic.sec_update_date DESC;
        """,
        True,
    ),
    (
        "A5. Real Sales & Returns History for Flagged Items (Did e-Plus Allow Selling/Returning Them?)",
        """
        SELECT
            ISNULL(ic.itm_freez, 0) AS itm_freez,
            ISNULL(ic.itm_isprev, 0) AS itm_isprev,
            ISNULL(ic.itm_stop_sell, 0) AS itm_stop_sell,
            ISNULL(ic.itm_stop_pur, 0) AS itm_stop_pur,
            ISNULL(ic.itm_active, '') AS itm_active,
            COUNT(DISTINCT ic.itm_id) AS distinct_items_sold,
            COUNT(*) AS sale_lines,
            SUM(CASE WHEN ISNULL(sd.itm_back, 0) > 0 THEN 1 ELSE 0 END) AS return_lines,
            MAX(sd.sec_insert_date) AS last_sale_dt
        FROM dbo.sales_trans_d sd
        JOIN dbo.Item_Catalog ic ON ic.itm_id = sd.itm_id
        WHERE ISNULL(ic.itm_freez, 0) <> 0
           OR ISNULL(ic.itm_isprev, 0) <> 0
           OR ISNULL(ic.itm_stop_sell, 0) <> 0
           OR ISNULL(ic.itm_stop_pur, 0) <> 0
           OR ISNULL(ic.itm_active, '1') <> '1'
        GROUP BY
            ISNULL(ic.itm_freez, 0), ISNULL(ic.itm_isprev, 0),
            ISNULL(ic.itm_stop_sell, 0), ISNULL(ic.itm_stop_pur, 0),
            ISNULL(ic.itm_active, '')
        ORDER BY sale_lines DESC;
        """,
        False,
    ),
    (
        "A6. Real Purchase History for Flagged Items (Did e-Plus Allow Buying Them?)",
        """
        SELECT
            ISNULL(ic.itm_freez, 0) AS itm_freez,
            ISNULL(ic.itm_isprev, 0) AS itm_isprev,
            ISNULL(ic.itm_stop_sell, 0) AS itm_stop_sell,
            ISNULL(ic.itm_stop_pur, 0) AS itm_stop_pur,
            ISNULL(ic.itm_nopurreturn, 0) AS itm_nopurreturn,
            ISNULL(ic.itm_active, '') AS itm_active,
            COUNT(DISTINCT ic.itm_id) AS distinct_items_purchased,
            COUNT(*) AS purchase_lines,
            SUM(CASE WHEN ISNULL(pd.itm_back_qty, 0) > 0 THEN 1 ELSE 0 END) AS pur_return_lines,
            MAX(pd.sec_insert_date) AS last_pur_dt
        FROM dbo.pur_trans_d pd
        JOIN dbo.Item_Catalog ic ON ic.itm_id = pd.itm_id
        WHERE ISNULL(ic.itm_freez, 0) <> 0
           OR ISNULL(ic.itm_isprev, 0) <> 0
           OR ISNULL(ic.itm_stop_sell, 0) <> 0
           OR ISNULL(ic.itm_stop_pur, 0) <> 0
           OR ISNULL(ic.itm_nopurreturn, 0) <> 0
           OR ISNULL(ic.itm_active, '1') <> '1'
        GROUP BY
            ISNULL(ic.itm_freez, 0), ISNULL(ic.itm_isprev, 0),
            ISNULL(ic.itm_stop_sell, 0), ISNULL(ic.itm_stop_pur, 0),
            ISNULL(ic.itm_nopurreturn, 0), ISNULL(ic.itm_active, '')
        ORDER BY purchase_lines DESC;
        """,
        False,
    ),
    (
        "A7. Global Settings (Sys_setting & sys_params)",
        """
        SELECT return_freeze, prevent_expired_sales, stock_avg_cost,
               stock_avg_cost_all_internal, pur_extra_disc_update_stock,
               edit_ven_credit, edit_cust_credit, ret_days_No, cont_ret_days,
               extra_chk, fin_cost_center
        FROM dbo.Sys_setting;
        """,
        False,
    ),
    (
        "A8. sys_params All Rows",
        "SELECT * FROM dbo.sys_params ORDER BY sp_section, sp_name;",
        False,
    ),
    (
        "A9. Groups & Scientific_Groups Check for Scheduled / Cold Categories",
        """
        SELECT g_id, g_code, g_name_ar, g_name_en, g_parent
        FROM dbo.Groups
        WHERE g_parent = 0 OR g_parent IS NULL
           OR g_name_ar LIKE N'%\u062c\u062f\u0648\u0644%' OR g_name_ar LIKE N'%\u062b\u0644\u0627\u062c%' OR g_name_ar LIKE N'%\u0645\u062e\u062f\u0631%'
           OR g_name_en LIKE '%sched%' OR g_name_en LIKE '%narc%' OR g_name_en LIKE '%fr%' OR g_name_en LIKE '%cold%'
        ORDER BY g_parent, g_id;
        """,
        False,
    ),
    (
        "A10. Search Controls & scripts for Hidden Flag Logic",
        """
        SELECT TOP 30 'Controls' AS src, CAST(c_id AS VARCHAR(20)) AS obj_id,
               ISNULL(c_name, '') + ' | ' + ISNULL(c_text_en, '') + ' | ' + ISNULL(c_desc_ar, '') AS details
        FROM dbo.Controls
        WHERE c_name LIKE '%freez%' OR c_name LIKE '%prev%' OR c_name LIKE '%stop%'
           OR c_desc_ar LIKE N'%\u062c\u062f\u0648\u0644%' OR c_desc_ar LIKE N'%\u062b\u0644\u0627\u062c%' OR c_desc_ar LIKE N'%\u0645\u062e\u062f\u0631%' OR c_desc_ar LIKE N'%\u0645\u0648\u0642\u0648\u0641%'
           OR c_text_en LIKE '%freez%' OR c_text_en LIKE '%sched%' OR c_text_en LIKE '%narc%'
        UNION ALL
        SELECT TOP 30 'scripts', CAST(sc_id AS VARCHAR(20)), sc_text
        FROM dbo.scripts
        WHERE sc_text LIKE '%itm_freez%' OR sc_text LIKE '%itm_isprev%' OR sc_text LIKE '%return_freeze%'
           OR sc_text LIKE '%itm_stop_sell%' OR sc_text LIKE '%itm_stop_pur%'
           OR sc_text LIKE N'%\u062c\u062f\u0648\u0644%' OR sc_text LIKE N'%\u062b\u0644\u0627\u062c%';
        """,
        False,
    ),
    # =========================================================================
    # SECTION B: MODULE 0 ARCHITECTURAL DIAGNOSTICS
    # =========================================================================
    (
        "B1. Active Operational Footprint (Dates & Counts per Core Table)",
        """
        SELECT 'sales_trans_h' AS tbl, COUNT(*) AS total_rows, MIN(sec_insert_date) AS first_dt, MAX(sec_insert_date) AS last_dt FROM dbo.sales_trans_h
        UNION ALL SELECT 'sales_return', COUNT(*), MIN(sec_insert_date), MAX(sec_insert_date) FROM dbo.sales_return
        UNION ALL SELECT 'sales_visa_info', COUNT(*), MIN(sec_insert_date), MAX(sec_insert_date) FROM dbo.sales_visa_info
        UNION ALL SELECT 'pur_trans_h', COUNT(*), MIN(sec_insert_date), MAX(sec_insert_date) FROM dbo.pur_trans_h
        UNION ALL SELECT 'Item_back_h', COUNT(*), MIN(sec_insert_date), MAX(sec_insert_date) FROM dbo.Item_back_h
        UNION ALL SELECT 'Store_Trans_h', COUNT(*), MIN(sec_insert_date), MAX(sec_insert_date) FROM dbo.Store_Trans_h
        UNION ALL SELECT 'Inventory_h', COUNT(*), MIN(sec_insert_date), MAX(sec_insert_date) FROM dbo.Inventory_h
        UNION ALL SELECT 'Item_Quantity_Changes', COUNT(*), MIN(sec_insert_date), MAX(sec_insert_date) FROM dbo.Item_Quantity_Changes
        UNION ALL SELECT 'Item_Expire_Change', COUNT(*), MIN(sec_insert_date), MAX(sec_insert_date) FROM dbo.Item_Expire_Change
        UNION ALL SELECT 'Shortage', COUNT(*), MIN(sec_insert_date), MAX(sec_insert_date) FROM dbo.Shortage
        UNION ALL SELECT 'Shift_Changes', COUNT(*), MIN(sec_insert_date), MAX(sec_insert_date) FROM dbo.Shift_Changes
        UNION ALL SELECT 'F_Transaction_Header', COUNT(*), MIN(sec_insert_date), MAX(sec_insert_date) FROM dbo.F_Transaction_Header
        UNION ALL SELECT 'F_Notices', COUNT(*), MIN(sec_insert_date), MAX(sec_insert_date) FROM dbo.F_Notices
        UNION ALL SELECT 'F_Auto_Doc_h', COUNT(*), MIN(sec_insert_date), MAX(sec_insert_date) FROM dbo.F_Auto_Doc_h
        UNION ALL SELECT 'watch_qty_chng', COUNT(*), MIN(insert_dt), MAX(insert_dt) FROM dbo.watch_qty_chng
        UNION ALL SELECT 'ICS_Month_Close', COUNT(*), MIN(sec_insert_date), MAX(sec_insert_date) FROM dbo.ICS_Month_Close
        UNION ALL SELECT 'mon_sal', COUNT(*), MIN(sec_insert_date), MAX(sec_insert_date) FROM dbo.mon_sal;
        """,
        False,
    ),
    (
        "B2a. Sales Header Enumerations (Store 47 vs 48, bill_typ, sth_flag, sth_back)",
        """
        SELECT sto_id, bill_typ, sth_flag, sth_back,
               CASE WHEN ISNULL(fh_contract_id,0) > 0 THEN 1 ELSE 0 END AS has_contract,
               COUNT(*) AS cnt, SUM(total_bill_net) AS sum_net
        FROM dbo.sales_trans_h
        GROUP BY sto_id, bill_typ, sth_flag, sth_back, CASE WHEN ISNULL(fh_contract_id,0) > 0 THEN 1 ELSE 0 END
        ORDER BY cnt DESC;
        """,
        False,
    ),
    (
        "B2b. Payment Type Enumerations (Sales & Returns)",
        """
        SELECT 'SalePay' AS src, stp_sto_id AS sto_id, stp_pt_id AS pt_id, stp_fcs_id AS fcs_id,
               COUNT(*) AS cnt, SUM(stp_value) AS total_val
        FROM dbo.sales_trans_payment
        GROUP BY stp_sto_id, stp_pt_id, stp_fcs_id
        UNION ALL
        SELECT 'ReturnPay', srp_sto_id, srp_pt_id, srp_fcs_id, COUNT(*), SUM(srp_value)
        FROM dbo.sales_return_payment
        GROUP BY srp_sto_id, srp_pt_id, srp_fcs_id
        ORDER BY src, cnt DESC;
        """,
        False,
    ),
    (
        "B2c. Purchase & General Sales Return Enumerations (pur_trans_h)",
        """
        SELECT sto_id, pur_typ, bill_status, pth_sell_back, pth_return_payment,
               COUNT(*) AS cnt, SUM(total_bill) AS total_val
        FROM dbo.pur_trans_h
        GROUP BY sto_id, pur_typ, bill_status, pth_sell_back, pth_return_payment
        ORDER BY cnt DESC;
        """,
        False,
    ),
    (
        "B2d. Financial Vouchers Enumerations (F_Transaction_Header)",
        """
        SELECT fh_trans_type, fh_trans_type2, fh_from_type, fh_to_type, fh_form_type,
               COUNT(*) AS cnt, MIN(fh_notes) AS sample_note_1, MAX(fh_notes) AS sample_note_2
        FROM dbo.F_Transaction_Header
        GROUP BY fh_trans_type, fh_trans_type2, fh_from_type, fh_to_type, fh_form_type
        ORDER BY cnt DESC;
        """,
        False,
    ),
    (
        "B2e. Notices Breakdown (F_Notices)",
        """
        SELECT fn_type, fn_who_type, fn_cause_id, COUNT(*) AS cnt, MIN(fn_notes) AS sample_note
        FROM dbo.F_Notices
        GROUP BY fn_type, fn_who_type, fn_cause_id
        ORDER BY cnt DESC;
        """,
        False,
    ),
    (
        "B3. Double-Entry Accounting Rulebook (F_Auto_Doc_h + F_Auto_Doc_d)",
        """
        SELECT h.fah_type, h.fah_form_name, h.fah_form_text,
               d.fad_D_Account_id, d.fad_D_Account_name, d.fad_D_object,
               d.fad_C_Account_id, d.fad_C_Account_name, d.fad_C_object,
               COUNT(*) AS line_cnt,
               MIN(h.fah_description) AS sample_desc
        FROM dbo.F_Auto_Doc_h h
        JOIN dbo.F_Auto_Doc_d d ON d.fad_fah_id = h.fah_id
        GROUP BY h.fah_type, h.fah_form_name, h.fah_form_text,
                 d.fad_D_Account_id, d.fad_D_Account_name, d.fad_D_object,
                 d.fad_C_Account_id, d.fad_C_Account_name, d.fad_C_object
        ORDER BY line_cnt DESC;
        """,
        False,
    ),
    (
        "B4. Multi-Unit Stock Math Verification (Item_Class_Store vs Item_Class vs Views)",
        """
        SELECT TOP 8
            ic.itm_id, ic.itm_code, ic.itm_name_ar_encrypt,
            ic.itm_purchase_unit, ic.itm_sell_unit,
            ic.itm_unit1, ic.itm_unit2, ic.itm_unit3,
            ic.itm_unit1_unit2, ic.itm_unit1_unit3,
            (SELECT SUM(itm_qty) FROM dbo.Item_Class_Store ics WHERE ics.itm_id = ic.itm_id AND ics.sto_id = 47) AS ics_qty_sto47,
            (SELECT SUM(itm_qty) FROM dbo.Item_Class cl WHERE cl.itm_id = ic.itm_id AND cl.stock_id = 47) AS ic_qty_sto47,
            (SELECT SUM(t_Qty) FROM dbo.v_ItemsTransClass vc WHERE vc.t_itm_id = ic.itm_id AND vc.t_sto_Id = 47) AS view_class_qty_sto47,
            (SELECT SUM(t_qty) FROM dbo.v_ItemsTrans vt WHERE vt.t_itm_id = ic.itm_id AND vt.t_sto_Id = 47) AS view_item_qty_sto47
        FROM dbo.Item_Catalog ic
        WHERE ic.itm_unit1_unit3 > 1
          AND EXISTS (SELECT 1 FROM dbo.sales_trans_d sd WHERE sd.itm_id = ic.itm_id)
          AND EXISTS (SELECT 1 FROM dbo.pur_trans_d pd WHERE pd.itm_id = ic.itm_id)
        ORDER BY ic.sec_update_date DESC;
        """,
        True,
    ),
    (
        "B5a. Customer Balance Drift Audit (Cached vs v_CustTransClass)",
        """
        SELECT TOP 20
            c.cust_id, c.cust_name_ar,
            c.cust_current_credit AS cached_credit,
            ISNULL(v.t_current_credit, 0) AS computed_credit,
            c.cust_current_credit - ISNULL(v.t_current_credit, 0) AS diff
        FROM dbo.Customer c
        LEFT JOIN dbo.v_CustTransClass v ON v.t_cust_id = c.cust_id
        WHERE ABS(ISNULL(c.cust_current_credit, 0) - ISNULL(v.t_current_credit, 0)) > 0.05
        ORDER BY ABS(ISNULL(c.cust_current_credit, 0) - ISNULL(v.t_current_credit, 0)) DESC;
        """,
        False,
    ),
    (
        "B5b. Vendor Balance Drift Audit (Cached vs v_VenTrans)",
        """
        SELECT TOP 20
            ven.ven_id, ven.ven_name_ar,
            ven.ven_current_credit AS cached_credit,
            ISNULL(v.calc_credit, 0) AS computed_credit,
            ven.ven_current_credit - ISNULL(v.calc_credit, 0) AS diff
        FROM dbo.Vendor ven
        LEFT JOIN (
            SELECT VenID, SUM(TransValue) AS calc_credit
            FROM dbo.v_VenTrans
            GROUP BY VenID
        ) v ON v.VenID = ven.ven_id
        WHERE ABS(ISNULL(ven.ven_current_credit, 0) - ISNULL(v.calc_credit, 0)) > 0.05
        ORDER BY ABS(ISNULL(ven.ven_current_credit, 0) - ISNULL(v.calc_credit, 0)) DESC;
        """,
        False,
    ),
    (
        "B5c. Batch Stock Drift Audit (Item_Class_Store vs v_ItemsTransClass)",
        """
        SELECT TOP 20
            ics.sto_id, ics.itm_id, ics.c_id,
            ics.itm_qty AS ics_qty,
            ISNULL(v.calc_qty, 0) AS view_class_qty,
            ics.itm_qty - ISNULL(v.calc_qty, 0) AS diff
        FROM dbo.Item_Class_Store ics
        LEFT JOIN (
            SELECT t_sto_Id, t_itm_id, t_c_id, SUM(t_Qty) AS calc_qty
            FROM dbo.v_ItemsTransClass
            GROUP BY t_sto_Id, t_itm_id, t_c_id
        ) v ON v.t_sto_Id = ics.sto_id AND v.t_itm_id = ics.itm_id AND v.t_c_id = ics.c_id
        WHERE ABS(ISNULL(ics.itm_qty, 0) - ISNULL(v.calc_qty, 0)) > 0.05
        ORDER BY ABS(ISNULL(ics.itm_qty, 0) - ISNULL(v.calc_qty, 0)) DESC;
        """,
        False,
    ),
    (
        "B6. Cash Stores & Active Balances (F_Cash_Store)",
        """
        SELECT fcs_id, fcs_code, fcs_name_ar, fcs_type, fcs_active, fcs_used,
               fcs_current_balance, fcs_computer_name, fcs_ac_id
        FROM dbo.F_Cash_Store
        ORDER BY fcs_active DESC, fcs_id;
        """,
        False,
    ),
]


def main():
    report_parts = [
        "# Genius Database Diagnostic Report\n",
        f"Generated: {datetime.now().isoformat(timespec='seconds')}\n\n",
    ]
    with engine.connect() as conn:
        conn.execute(text("SET TRANSACTION ISOLATION LEVEL READ UNCOMMITTED"))
        for idx, (title, sql, decode_flag) in enumerate(QUERIES, 1):
            print(f"[{idx}/{len(QUERIES)}] Running: {title}...")
            report_parts.append(run_query(conn, title, sql, decode_flag))

    output_file = "genius_diagnostics_report.md"
    with open(output_file, "w", encoding="utf-8") as f:
        f.write("".join(report_parts))
    print(f"\nDone! Report saved to: {output_file}")


if __name__ == "__main__":
    main()
