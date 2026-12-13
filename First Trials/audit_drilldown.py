import os, urllib.parse
import pandas as pd
from sqlalchemy import create_engine, text

SERVER = os.getenv("GENIUS_DB_SERVER", "localhost,1433")
DATABASE = os.getenv("GENIUS_DB_NAME", "Genius")
USERNAME = os.getenv("GENIUS_DB_USER", "sa")
PASSWORD = os.getenv("GENIUS_DB_PASSWORD", "Emma@2015")

params = urllib.parse.quote_plus(
    f"DRIVER={{ODBC Driver 18 for SQL Server}};SERVER={SERVER};DATABASE={DATABASE};UID={USERNAME};PWD={PASSWORD};TrustServerCertificate=yes;"
)
engine = create_engine(f"mssql+pyodbc:///?odbc_connect={params}", pool_pre_ping=True)

queries = {
    "1_cust25_delivery_2026_cash_movements_sample": """
        SELECT TOP 40 f.fh_id, f.sec_insert_date,
               CASE WHEN f.fh_from_type='1' THEN 'CASH_IN' ELSE 'CASH_OUT' END AS dir,
               f.fh_value, e.e_Name AS cashier, f.fh_notes
        FROM F_Transaction_Header f WITH (NOLOCK)
        LEFT JOIN Employee e WITH (NOLOCK) ON e.e_id = TRY_CAST(f.sec_insert_uid AS DECIMAL(18,0))
        WHERE ((f.fh_from_type='1' AND f.fh_from_id=27) OR (f.fh_to_type='1' AND f.fh_to_id=27))
          AND f.fh_form_type = 0 AND YEAR(f.sec_insert_date) = 2026
        ORDER BY f.fh_value DESC, f.sec_insert_date DESC
    """,
    "2_cust55_emergency_2026_sample": """
        SELECT TOP 30 f.fh_id, f.sec_insert_date,
               CASE WHEN f.fh_from_type='1' THEN 'CASH_IN' ELSE 'CASH_OUT' END AS dir,
               f.fh_value, e.e_Name AS cashier, f.fh_notes
        FROM F_Transaction_Header f WITH (NOLOCK)
        LEFT JOIN Employee e WITH (NOLOCK) ON e.e_id = TRY_CAST(f.sec_insert_uid AS DECIMAL(18,0))
        WHERE ((f.fh_from_type='1' AND f.fh_from_id=61) OR (f.fh_to_type='1' AND f.fh_to_id=61))
          AND f.fh_form_type = 0 AND YEAR(f.sec_insert_date) = 2026
        ORDER BY f.sec_insert_date DESC
    """,
    "3_vadox_84439_purchase_history": """
        SELECT pth.pth_id, pth.sto_id, pth.sec_insert_date, ptd.c_id, ptd.qnty, ptd.bonus,
               ptd.itm_pur_price, ptd.itm_tax_price, ptd.itm_extra_dis, pth.total_des_mon,
               pth.no_of_items, ptd.itm_back_qty, ptd.itm_back_pharm, ptd.itm_cost, ptd.itm_sell
        FROM pur_trans_d ptd WITH (NOLOCK)
        JOIN pur_trans_h pth WITH (NOLOCK) ON pth.pth_id = ptd.pth_id
        WHERE ptd.itm_id = 84439
        ORDER BY pth.sec_insert_date
    """,
    "4_cust_code_25_monthly_2026": """
        SELECT FORMAT(f.sec_insert_date, 'yyyy-MM') AS ym,
               SUM(CASE WHEN f.fh_from_type='1' THEN f.fh_value ELSE 0 END) AS cash_in,
               SUM(CASE WHEN f.fh_to_type='1' THEN f.fh_value ELSE 0 END) AS cash_out,
               COUNT(*) AS tx_cnt
        FROM F_Transaction_Header f WITH (NOLOCK)
        WHERE ((f.fh_from_type='1' AND f.fh_from_id=27) OR (f.fh_to_type='1' AND f.fh_to_id=27))
          AND f.fh_form_type = 0 AND YEAR(f.sec_insert_date) = 2026
        GROUP BY FORMAT(f.sec_insert_date, 'yyyy-MM')
        ORDER BY ym
    """
}

os.makedirs("outputs", exist_ok=True)
out_path = "outputs/Audit_Drilldown.txt"
with engine.connect() as conn, open(out_path, "w", encoding="utf-8") as f:
    for name, sql in queries.items():
        df = pd.read_sql(text(sql), conn)
        f.write(f"\n=== {name} ===\n")
        f.write(df.to_string(index=False) + "\n")

print(f"Saved: {out_path}")