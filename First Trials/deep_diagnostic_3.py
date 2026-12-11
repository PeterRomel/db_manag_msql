import os
import urllib.parse
import pandas as pd
from sqlalchemy import create_engine, text

SERVER = os.getenv("GENIUS_DB_SERVER", "localhost,1433")
DATABASE = os.getenv("GENIUS_DB_NAME", "Genius")
USERNAME = os.getenv("GENIUS_DB_USER", "sa")
PASSWORD = os.getenv("GENIUS_DB_PASSWORD", "Emma@2015")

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
    "1_costing_behavior_itm_47_batches": """
        SELECT ic.c_id, ic.stock_id, ic.ven_id, ic.itm_qty AS init_qty,
               ic.pharm_price AS ic_pharm, ic.sell_price AS ic_sell, ic.active_flg,
               ic.sec_insert_date, ic.sec_update_date,
               ics.itm_qty AS live_qty, ics.pharm_price AS ics_pharm, ics.sell_price AS ics_sell
        FROM Item_Class ic WITH (NOLOCK)
        LEFT JOIN Item_Class_Store ics WITH (NOLOCK)
               ON ics.c_id = ic.c_id AND ics.itm_id = ic.itm_id AND ics.sto_id = ic.stock_id
        WHERE ic.itm_id = 47
        ORDER BY ic.c_id
    """,
    "2_costing_behavior_itm_47_pur_and_sales": """
        SELECT 'PUR' AS src, pth.pth_id AS doc_id, ptd.c_id, pth.sec_insert_date, ptd.qnty, ptd.bonus,
               ptd.itm_pur_price, ptd.itm_tax_price, ptd.itm_cost, ptd.itm_sell
        FROM pur_trans_d ptd WITH (NOLOCK)
        JOIN pur_trans_h pth WITH (NOLOCK) ON pth.pth_id = ptd.pth_id
        WHERE ptd.itm_id = 47
        UNION ALL
        SELECT 'SALE', sth.sth_id, std.c_id, sth.sec_insert_date, std.qnty, 0,
               NULL, NULL, std.itm_cost, std.itm_sell
        FROM sales_trans_d std WITH (NOLOCK)
        JOIN sales_trans_h sth WITH (NOLOCK) ON sth.sth_id = std.sth_id
        WHERE std.itm_id = 47
        ORDER BY sec_insert_date
    """,
    "3_user_permission_diffs_58_vs_60_vs_74": """
        SELECT uc.c_id, MAX(uc.c_name) AS c_name, MAX(uc.c_text_en) AS c_text_en,
               MAX(uc.c_desc_ar) AS c_desc_ar,
               MAX(CASE WHEN uc.c_usr_id = 10 THEN uc.c_checked ELSE 0 END) AS peter_58,
               MAX(CASE WHEN uc.c_usr_id = 5  THEN uc.c_checked ELSE 0 END) AS sedek_60,
               MAX(CASE WHEN uc.c_usr_id = 8  THEN uc.c_checked ELSE 0 END) AS nada_74,
               MAX(CASE WHEN uc.c_usr_id = 1  THEN uc.c_checked ELSE 0 END) AS admin_74
        FROM User_Controls uc WITH (NOLOCK)
        WHERE uc.c_usr_id IN (1, 5, 8, 10)
        GROUP BY uc.c_id
        HAVING NOT (
            MAX(CASE WHEN uc.c_usr_id = 10 THEN uc.c_checked ELSE 0 END) = MAX(CASE WHEN uc.c_usr_id = 5 THEN uc.c_checked ELSE 0 END)
            AND MAX(CASE WHEN uc.c_usr_id = 5 THEN uc.c_checked ELSE 0 END) = MAX(CASE WHEN uc.c_usr_id = 8 THEN uc.c_checked ELSE 0 END)
            AND MAX(CASE WHEN uc.c_usr_id = 8 THEN uc.c_checked ELSE 0 END) = MAX(CASE WHEN uc.c_usr_id = 1 THEN uc.c_checked ELSE 0 END)
        )
        ORDER BY uc.c_id
    """,
    "4_payment_and_visa_reconciliation": """
        SELECT stp_pt_id, stp_fcs_id, COUNT(*) AS cnt, SUM(stp_value) AS total_val
        FROM sales_trans_payment WITH (NOLOCK)
        GROUP BY stp_pt_id, stp_fcs_id
        ORDER BY stp_pt_id
    """,
    "5_sales_visa_info_summary": """
        SELECT COUNT(*) AS rows_cnt, SUM(visa_value) AS sum_visa, SUM(visa_return_value) AS sum_ret,
               SUM(CASE WHEN fh_id <> 0 THEN visa_value ELSE 0 END) AS posted_fh_val,
               MIN(sec_insert_date) AS min_dt, MAX(sec_insert_date) AS max_dt
        FROM sales_visa_info WITH (NOLOCK)
    """,
    "6_cash_stores_and_special_customers": """
        SELECT 'F_Cash_Store' AS src, CAST(fcs_id AS VARCHAR(20)) AS code, fcs_name_ar AS name,
               fcs_type AS typ, fcs_active AS active, fcs_current_balance AS bal
        FROM F_Cash_Store WITH (NOLOCK)
        UNION ALL
        SELECT 'Customer_Special', cust_code, cust_name_ar, CAST(cust_type AS VARCHAR(20)),
               cust_active, cust_current_credit
        FROM Customer WITH (NOLOCK)
        WHERE cust_code IN ('1', '18', '25', '29', '31', '32', '35', '55', '7')
           OR ABS(cust_current_credit) > 1500
        ORDER BY src, bal DESC
    """,
    "7_unit_anomaly_watchdog_in_stock": """
        SELECT TOP 25 ics.sto_id, ics.itm_id, ic.itm_name_ar_encrypt,
               ic.itm_unit1_unit2, ic.itm_unit1_unit3,
               SUM(ics.itm_qty) AS qty_u3,
               AVG(ics.pharm_price) AS avg_pharm_p,
               ic.itm_def_sell_price,
               SUM((ics.itm_qty / NULLIF(ic.itm_unit1_unit3, 0)) * ics.pharm_price) AS scaled_cost_val
        FROM Item_Class_Store ics WITH (NOLOCK)
        JOIN Item_Catalog ic WITH (NOLOCK) ON ic.itm_id = ics.itm_id
        WHERE ics.itm_qty > 0 AND ic.itm_unit1_unit3 >= 20 AND ics.pharm_price < 5
        GROUP BY ics.sto_id, ics.itm_id, ic.itm_name_ar_encrypt, ic.itm_unit1_unit2, ic.itm_unit1_unit3, ic.itm_def_sell_price
        ORDER BY SUM(ics.itm_qty) DESC
    """,
    "8_check_modified_qnty_and_stock_not_exist": """
        SELECT 'sales_trans_d_modified_qnty' AS tbl, MIN(m.sth_id) AS min_sth, MAX(m.sth_id) AS max_sth,
               COUNT(*) AS cnt, SUM(CASE WHEN h.sth_id IS NOT NULL THEN 1 ELSE 0 END) AS matched_in_live_sales
        FROM sales_trans_d_modified_qnty m WITH (NOLOCK)
        LEFT JOIN sales_trans_h h WITH (NOLOCK) ON h.sth_id = m.sth_id
        UNION ALL
        SELECT 'sales_not_exist_modified', MIN(m.sth_id), MAX(m.sth_id),
               COUNT(*), SUM(CASE WHEN h.sth_id IS NOT NULL THEN 1 ELSE 0 END)
        FROM sales_not_exist_modified m WITH (NOLOCK)
        LEFT JOIN sales_trans_h h WITH (NOLOCK) ON h.sth_id = m.sth_id
        UNION ALL
        SELECT 'sales_trans_d_itm_nexist_gt0', MIN(d.sth_id), MAX(d.sth_id), COUNT(*), COUNT(*)
        FROM sales_trans_d d WITH (NOLOCK) WHERE ISNULL(d.itm_nexist, 0) <> 0
    """,
    "9_bill_typ_3_mystery_check": """
        SELECT h.bill_typ,
               ISNULL(CAST(p.stp_pt_id AS VARCHAR(10)), 'NO_PAY_ROW') AS stp_pt_id,
               CASE WHEN h.cust_id = 0 THEN 'WALK_IN(0)' ELSE 'NAMED_CUST' END AS cust_kind,
               COUNT(*) AS pay_rows,
               COUNT(DISTINCT h.sth_id) AS bills_cnt,
               SUM(ISNULL(p.stp_value, h.total_bill_after_disc)) AS total_val
        FROM sales_trans_h h WITH (NOLOCK)
        LEFT JOIN sales_trans_payment p WITH (NOLOCK) ON p.stp_sth_id = h.sth_id AND p.stp_sto_id = h.sto_id
        GROUP BY h.bill_typ, ISNULL(CAST(p.stp_pt_id AS VARCHAR(10)), 'NO_PAY_ROW'),
                 CASE WHEN h.cust_id = 0 THEN 'WALK_IN(0)' ELSE 'NAMED_CUST' END
        ORDER BY h.bill_typ, bills_cnt DESC
    """,
    "10_store_47_vs_48_activity": """
        SELECT 'sales_trans_h' AS tbl, sto_id, COUNT(*) AS cnt, SUM(total_bill_after_disc) AS val
        FROM sales_trans_h WITH (NOLOCK) GROUP BY sto_id
        UNION ALL
        SELECT 'pur_trans_h', sto_id, COUNT(*), SUM(total_after_back)
        FROM pur_trans_h WITH (NOLOCK) WHERE bill_status <> 1 AND ISNULL(pth_sell_back, 0) = 0 GROUP BY sto_id
        UNION ALL
        SELECT 'Item_back_h', ibh_sto_id, COUNT(*), SUM(ibh_total_value)
        FROM Item_back_h WITH (NOLOCK) GROUP BY ibh_sto_id
        UNION ALL
        SELECT 'Item_Class_Store (qty>0)', sto_id, COUNT(*), SUM(itm_qty)
        FROM Item_Class_Store WITH (NOLOCK) WHERE itm_qty > 0 GROUP BY sto_id
    """
}

out_path = "genius_dna_phase2_report.txt"
with engine.connect() as conn, open(out_path, "w", encoding="utf-8") as f:
    for name, sql in queries.items():
        f.write(f"\n=== {name} ===\n")
        try:
            df = pd.read_sql(text(sql), conn)
            if name == "7_unit_anomaly_watchdog_in_stock" and not df.empty:
                df["itm_name_ar"] = df["itm_name_ar_encrypt"].apply(decode_legacy_bidi_bytes)
                df = df.drop(columns=["itm_name_ar_encrypt"])
            f.write(df.to_string(index=False))
        except Exception as e:
            f.write(f"ERROR: {e}")
        f.write("\n")

print(f"Done. Output written cleanly to: {out_path}")