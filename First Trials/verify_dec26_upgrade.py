import os
import urllib.parse
import pandas as pd
from sqlalchemy import create_engine, text

SERVER = os.getenv("GENIUS_DB_SERVER", "localhost,1433")
DATABASE = os.getenv("GENIUS_DB_NAME", "genius")
USERNAME = os.getenv("GENIUS_DB_USER", "sa")
PASSWORD = os.getenv("GENIUS_DB_PASSWORD", "Emma@2015")
PASSPHRASE = os.getenv("GENIUS_DB_PASSPHRASE", "Eplu$_Ph@rm@cy#2000")

os.makedirs("outputs", exist_ok=True)
params = urllib.parse.quote_plus(
    f"DRIVER={{ODBC Driver 18 for SQL Server}};"
    f"SERVER={SERVER};DATABASE={DATABASE};UID={USERNAME};PWD={PASSWORD};"
    f"TrustServerCertificate=yes;"
)
engine = create_engine(f"mssql+pyodbc:///?odbc_connect={params}", pool_pre_ping=True)

queries = {
    "1_db_and_version_check": ("""
        SELECT DB_NAME() AS db_name, @@VERSION AS sql_ver,
               LastScriptId, UpdatedDatabase, Latestversion, last_month_close_dt
        FROM Sys_setting WITH (NOLOCK)
    """, {}),
    "2_catalog_encryption_coverage": ("""
        SELECT
            COUNT(*) AS total_items,
            SUM(CASE WHEN SUBSTRING(itm_name_ar_encrypt, 1, 4) = 0x01000000 THEN 1 ELSE 0 END) AS ar_3des_cnt,
            SUM(CASE WHEN SUBSTRING(itm_name_en_encrypt, 1, 4) = 0x01000000 THEN 1 ELSE 0 END) AS en_3des_cnt,
            SUM(CASE WHEN itm_name_ar_encrypt IS NOT NULL
                      AND DECRYPTBYPASSPHRASE(CAST(:passphrase AS VARCHAR(100)), itm_name_ar_encrypt) IS NULL THEN 1 ELSE 0 END) AS ar_decrypt_failed,
            SUM(CASE WHEN itm_name_en_encrypt IS NOT NULL
                      AND DECRYPTBYPASSPHRASE(CAST(:passphrase AS VARCHAR(100)), itm_name_en_encrypt) IS NULL THEN 1 ELSE 0 END) AS en_decrypt_failed,
            SUM(CASE WHEN itm_name_ar IS NOT NULL THEN 1 ELSE 0 END) AS plaintext_ar_nonnull
        FROM Item_Catalog WITH (NOLOCK)
    """, {"passphrase": PASSPHRASE}),
    "3_sample_decrypted_in_stock_items": ("""
        SELECT TOP 15 ic.itm_id,
               COALESCE(
                   CAST(DECRYPTBYPASSPHRASE(CAST(:passphrase AS VARCHAR(100)), ic.itm_name_ar_encrypt) AS VARCHAR(200)) COLLATE SQL_Latin1_General_CP1256_CI_AS,
                   CAST(DECRYPTBYPASSPHRASE(CAST(:passphrase AS VARCHAR(100)), ic.itm_name_en_encrypt) AS VARCHAR(200)) COLLATE SQL_Latin1_General_CP1256_CI_AS,
                   ''
               ) AS decoded_ar,
               COALESCE(
                   CAST(DECRYPTBYPASSPHRASE(CAST(:passphrase AS VARCHAR(100)), ic.itm_name_en_encrypt) AS VARCHAR(200)) COLLATE SQL_Latin1_General_CP1256_CI_AS,
                   ''
               ) AS decoded_en
        FROM Item_Catalog ic WITH (NOLOCK)
        WHERE EXISTS (SELECT 1 FROM Item_Class_Store ics WITH (NOLOCK) WHERE ics.itm_id = ic.itm_id AND ics.itm_qty > 0)
        ORDER BY ic.itm_id DESC
    """, {"passphrase": PASSPHRASE}),
    "4_sample_decrypted_controls": ("""
        SELECT TOP 15 c_id, c_name, c_text_en,
               CAST(DECRYPTBYPASSPHRASE(CAST(:passphrase AS VARCHAR(100)), c_text_ar) AS NVARCHAR(200)) AS decoded_ctrl_ar,
               CAST(DECRYPTBYPASSPHRASE(CAST(:passphrase AS VARCHAR(100)), c_form) AS NVARCHAR(200)) AS decoded_form
        FROM Controls WITH (NOLOCK)
        WHERE c_text_ar IS NOT NULL
        ORDER BY c_id
    """, {"passphrase": PASSPHRASE}),
    "5_schema_objects_modified_since_dec2026": ("""
        SELECT type_desc, name, create_date, modify_date
        FROM sys.objects WITH (NOLOCK)
        WHERE is_ms_shipped = 0 AND modify_date >= '2026-11-30'
        ORDER BY modify_date DESC, type_desc, name
    """, {}),
    "6_v_CustTrans_current_definition": ("""
        SELECT OBJECT_DEFINITION(OBJECT_ID('dbo.v_CustTrans')) AS v_CustTrans_sql
    """, {}),
    "7_latest_live_counts_post_upgrade": ("""
        SELECT 'sales_trans_h' AS tbl, COUNT(*) AS cnt, MAX(sec_insert_date) AS max_dt FROM sales_trans_h WITH (NOLOCK)
        UNION ALL SELECT 'pur_trans_h', COUNT(*), MAX(sec_insert_date) FROM pur_trans_h WITH (NOLOCK)
        UNION ALL SELECT 'F_Transaction_Header', COUNT(*), MAX(sec_insert_date) FROM F_Transaction_Header WITH (NOLOCK)
        UNION ALL SELECT 'Item_Class_Store', COUNT(*), MAX(sec_update_date) FROM Item_Class_Store WITH (NOLOCK)
        UNION ALL SELECT 'ICS_Month_Close', COUNT(*), MAX(sec_insert_date) FROM ICS_Month_Close WITH (NOLOCK)
    """, {}),
}

out_path = "outputs/dec26_upgrade_verify.txt"
with engine.connect() as conn, open(out_path, "w", encoding="utf-8") as f:
    for name, (sql, prm) in queries.items():
        df = pd.read_sql(text(sql), conn, params=prm)
        f.write(f"\n=== {name} ===\n")
        if name == "6_v_CustTrans_current_definition":
            f.write(str(df["v_CustTrans_sql"].iloc[0]) + "\n")
        else:
            f.write(df.to_string(index=False) + "\n")

print(f"Verification written to: {out_path}")