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

found_key = "tAz+fQK7YZLp*nqVI9jE(8bwBPN2sec^&RXmhyvM3$WraD6HF#"
os.makedirs("outputs", exist_ok=True)
out_path = "outputs/found_key_test.txt"

def decode_bin(b):
    if b is None:
        return None
    raw = bytes(b)
    return {
        "win1256": raw.decode("windows-1256", errors="replace"),
        "utf16le": raw.decode("utf-16-le", errors="replace") if len(raw) % 2 == 0 else "odd_len",
    }

with engine.connect() as conn, open(out_path, "w", encoding="utf-8") as f:
    f.write("=== 1. TEST ON CONTROLS (c_id IN 1..6, 6115, 7300) ===\n")
    df_c = pd.read_sql(text("""
        SELECT c_id, c_name, c_text_en,
               dbo.DecryptByPassPhrase(:k, c_text_ar) AS fn_dec_text_ar,
               dbo.TempDecryptByPassPhrase(:k, c_text_ar) AS temp_dec_text_ar,
               DECRYPTBYPASSPHRASE(CAST(:k AS VARCHAR(300)), c_text_ar) AS nat_var_text_ar,
               DECRYPTBYPASSPHRASE(CAST(:k AS NVARCHAR(300)), c_text_ar) AS nat_nvar_text_ar,
               dbo.DecryptByPassPhrase(:k, c_form) AS fn_dec_form
        FROM Controls WITH (NOLOCK)
        WHERE c_id IN (1, 2, 3, 4, 5, 6, 6115, 7300)
        ORDER BY c_id
    """), conn, params={"k": found_key})
    for _, r in df_c.iterrows():
        f.write(f"c_id={r['c_id']} ({r['c_name']} | {r['c_text_en']})\n")
        f.write(f"  fn_dec_text_ar   = {r['fn_dec_text_ar']}\n")
        f.write(f"  temp_dec_text_ar = {r['temp_dec_text_ar']}\n")
        f.write(f"  nat_var_text_ar  = {decode_bin(r['nat_var_text_ar'])}\n")
        f.write(f"  nat_nvar_text_ar = {decode_bin(r['nat_nvar_text_ar'])}\n")
        f.write(f"  fn_dec_form      = {r['fn_dec_form']}\n")

    f.write("\n=== 2. TEST ON ITEM_CATALOG (47, 81166, 84039, 84079, 85751) ===\n")
    df_i = pd.read_sql(text("""
        SELECT itm_id,
               dbo.DecryptByPassPhrase(:k, itm_name_ar_encrypt) AS fn_ar,
               dbo.DecryptByPassPhrase(:k, itm_name_en_encrypt) AS fn_en,
               dbo.TempDecryptByPassPhrase(:k, itm_name_ar_encrypt) AS temp_ar,
               dbo.TempDecryptByPassPhrase(:k, itm_name_en_encrypt) AS temp_en,
               DECRYPTBYPASSPHRASE(CAST(:k AS VARCHAR(300)), itm_name_ar_encrypt) AS nat_var_ar,
               DECRYPTBYPASSPHRASE(CAST(:k AS NVARCHAR(300)), itm_name_ar_encrypt) AS nat_nvar_ar,
               DECRYPTBYPASSPHRASE(CAST(:k AS VARCHAR(300)), itm_name_en_encrypt) AS nat_var_en,
               DECRYPTBYPASSPHRASE(CAST(:k AS NVARCHAR(300)), itm_name_en_encrypt) AS nat_nvar_en
        FROM Item_Catalog WITH (NOLOCK)
        WHERE itm_id IN (47, 81166, 84039, 84079, 85751)
        ORDER BY itm_id
    """), conn, params={"k": found_key})
    for _, r in df_i.iterrows():
        f.write(f"itm_id={r['itm_id']}\n")
        f.write(f"  fn_ar      = {r['fn_ar']} | fn_en = {r['fn_en']}\n")
        f.write(f"  temp_ar    = {r['temp_ar']} | temp_en = {r['temp_en']}\n")
        f.write(f"  nat_var    = AR:{decode_bin(r['nat_var_ar'])} | EN:{decode_bin(r['nat_var_en'])}\n")
        f.write(f"  nat_nvar   = AR:{decode_bin(r['nat_nvar_ar'])} | EN:{decode_bin(r['nat_nvar_en'])}\n")

print(f"Written to {out_path}")