import os
import urllib.parse
import pandas as pd
from sqlalchemy import create_engine, text

SERVER = os.getenv("GENIUS_DB_SERVER", "localhost,1433")
DATABASE = os.getenv("GENIUS_DB_NAME", "Genius")
USERNAME = os.getenv("GENIUS_DB_USER", "sa")
PASSWORD = os.getenv("GENIUS_DB_PASSWORD", "Emma@2015")

os.makedirs("outputs", exist_ok=True)
params = urllib.parse.quote_plus(
    f"DRIVER={{ODBC Driver 18 for SQL Server}};"
    f"SERVER={SERVER};DATABASE={DATABASE};UID={USERNAME};PWD={PASSWORD};"
    f"TrustServerCertificate=yes;"
)
engine = create_engine(f"mssql+pyodbc:///?odbc_connect={params}", pool_pre_ping=True)

queries = {
    "1_cust_25_delivery_2026_cash_outs_top30": """
        SELECT TOP 30 f.fh_id, f.sec_insert_date,
               CASE WHEN f.fh_from_type='1' THEN 'CASH_IN' ELSE 'CASH_OUT' END AS direction,
               f.fh_value, f.fh_notes, e.e_Name AS staff_name
        FROM F_Transaction_Header f WITH (NOLOCK)
        JOIN Customer c WITH (NOLOCK) ON c.cust_id = CASE WHEN f.fh_from_type='1' THEN f.fh_from_id ELSE f.fh_to_id END
        LEFT JOIN Employee e WITH (NOLOCK) ON e.e_id = TRY_CAST(f.sec_insert_uid AS DECIMAL(18,0))
        WHERE c.cust_code = '25' AND f.fh_form_type = 0 AND YEAR(f.sec_insert_date) = 2026
          AND f.fh_to_type = '1'
        ORDER BY f.fh_value DESC
    """,
    "2_cust_25_delivery_notes_summary": """
        SELECT YEAR(f.sec_insert_date) AS yr,
               CASE WHEN f.fh_from_type='1' THEN 'CASH_IN' ELSE 'CASH_OUT' END AS direction,
               COUNT(*) AS tx_cnt, SUM(f.fh_value) AS total_val,
               MIN(f.fh_notes) AS sample_note_1, MAX(f.fh_notes) AS sample_note_2
        FROM F_Transaction_Header f WITH (NOLOCK)
        JOIN Customer c WITH (NOLOCK) ON c.cust_id = CASE WHEN f.fh_from_type='1' THEN f.fh_from_id ELSE f.fh_to_id END
        WHERE c.cust_code = '25' AND f.fh_form_type = 0
        GROUP BY YEAR(f.sec_insert_date), CASE WHEN f.fh_from_type='1' THEN 'CASH_IN' ELSE 'CASH_OUT' END
        ORDER BY yr, direction
    """,
    "3_discounts_by_staff_2026": """
        SELECT ISNULL(e.e_Name, 'Unknown') AS staff_name,
               COUNT(*) AS total_bills,
               SUM(CASE WHEN ISNULL(h.total_dis_per, 0) > 0 OR ISNULL(h.total_des_mon, 0) > 0 THEN 1 ELSE 0 END) AS discounted_bills,
               ROUND(SUM(h.total_bill * (ISNULL(h.total_dis_per, 0) / 100.0)), 2) AS approx_pct_disc_val,
               ROUND(SUM(ISNULL(h.total_des_mon, 0)), 2) AS mon_disc_val
        FROM sales_trans_h h WITH (NOLOCK)
        LEFT JOIN Employee e WITH (NOLOCK) ON e.e_id = TRY_CAST(h.sec_insert_uid AS DECIMAL(18,0))
        WHERE h.sth_flag = 'C' AND YEAR(h.sec_insert_date) = 2026
        GROUP BY ISNULL(e.e_Name, 'Unknown')
        ORDER BY approx_pct_disc_val DESC
    """,
    "4_item_encrypt_hex_and_latest_scripts": """
        SELECT itm_id, DATALENGTH(itm_name_ar_encrypt) AS ar_len,
               CONVERT(VARCHAR(MAX), itm_name_ar_encrypt, 1) AS ar_hex,
               DATALENGTH(itm_name_en_encrypt) AS en_len,
               CONVERT(VARCHAR(MAX), itm_name_en_encrypt, 1) AS en_hex,
               sec_update_date
        FROM Item_Catalog WITH (NOLOCK)
        WHERE itm_id IN (84039, 84179, 38768, 47, 75216)
    """,
    "5_recent_scripts_after_1875": """
        SELECT TOP 20 sc_id, sc_user, sc_note, sec_insert_date, LEFT(sc_text, 200) AS txt
        FROM scripts WITH (NOLOCK)
        WHERE sc_id >= 1875
        ORDER BY sc_id DESC
    """
}

out_path = os.path.join("outputs", "followup_audit.txt")
with engine.connect() as conn, open(out_path, "w", encoding="utf-8") as f:
    for name, sql in queries.items():
        df = pd.read_sql(text(sql), conn)
        f.write(f"\n=== {name} ===\n")
        f.write(df.to_string(index=False))
        f.write("\n")

print(f"Saved {out_path}")