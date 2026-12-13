import os
import urllib.parse
import pandas as pd
from sqlalchemy import create_engine, text

SERVER = os.getenv("GENIUS_DB_SERVER", "localhost,1433")
DATABASE = os.getenv("GENIUS_DB_NAME", "genius")
USERNAME = os.getenv("GENIUS_DB_USER", "sa")
PASSWORD = os.getenv("GENIUS_DB_PASSWORD", "Emma@2015")

params = urllib.parse.quote_plus(
    f"DRIVER={{ODBC Driver 18 for SQL Server}};"
    f"SERVER={SERVER};DATABASE={DATABASE};UID={USERNAME};PWD={PASSWORD};"
    f"TrustServerCertificate=yes;"
)
engine = create_engine(f"mssql+pyodbc:///?odbc_connect={params}", pool_pre_ping=True)

PASSPHRASE = "Eplu$_Ph@rm@cy#2000"
os.makedirs("outputs", exist_ok=True)
out_path = "outputs/passphrase_verify.txt"

with engine.connect() as conn, open(out_path, "w", encoding="utf-8") as f:
    df_items = pd.read_sql(text("""
        SELECT itm_id,
               COALESCE(
                   CAST(DECRYPTBYPASSPHRASE(CAST(:k AS VARCHAR(100)), itm_name_ar_encrypt) AS VARCHAR(200)),
                   CAST(DECRYPTBYPASSPHRASE(CAST(:k AS VARCHAR(100)), itm_name_en_encrypt) AS VARCHAR(200))
               ) AS decoded_ar,
               COALESCE(
                   CAST(DECRYPTBYPASSPHRASE(CAST(:k AS VARCHAR(100)), itm_name_en_encrypt) AS VARCHAR(200)),
                   CAST(DECRYPTBYPASSPHRASE(CAST(:k AS VARCHAR(100)), itm_name_ar_encrypt) AS VARCHAR(200))
               ) AS decoded_en
        FROM Item_Catalog WITH (NOLOCK)
        WHERE itm_id IN (47, 81166, 84039, 84079, 84179)
           OR itm_id >= 85745
        ORDER BY itm_id DESC
    """), conn, params={"k": PASSPHRASE})
    f.write("=== 1. ITEM_CATALOG DECRYPTED ===\n")
    f.write(df_items.to_string(index=False) + "\n\n")

    df_ctrl = pd.read_sql(text("""
        SELECT TOP 10 c_id, c_name, c_text_en, c_desc_ar,
               CAST(DECRYPTBYPASSPHRASE(CAST(:k AS VARCHAR(100)), c_text_ar) AS VARCHAR(200)) AS decoded_c_text_ar,
               CAST(DECRYPTBYPASSPHRASE(CAST(:k AS VARCHAR(100)), c_form) AS VARCHAR(200)) AS decoded_c_form
        FROM Controls WITH (NOLOCK)
        WHERE c_text_ar IS NOT NULL
        ORDER BY c_id
    """), conn, params={"k": PASSPHRASE})
    f.write("=== 2. CONTROLS DECRYPTED ===\n")
    f.write(df_ctrl.to_string(index=False) + "\n")

print(f"Verified output written to {out_path}")