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

os.makedirs("outputs", exist_ok=True)
out_path = "outputs/key_clues.txt"

with engine.connect() as conn, open(out_path, "w", encoding="utf-8") as f:
    f.write("=== 1. SCRIPTS MENTIONING ENCRYPT / DECRYPT / ITM_NAME ===\n")
    df_s = pd.read_sql(text("""
        SELECT sc_id, sc_user, sc_note, sec_insert_date, sc_text
        FROM scripts WITH (NOLOCK)
        WHERE sc_text LIKE '%Decrypt%' OR sc_text LIKE '%Encrypt%'
           OR sc_text LIKE '%PassPhrase%' OR sc_text LIKE '%itm_name%'
           OR sc_text LIKE '%f0%' OR sc_text LIKE '%f1%'
        ORDER BY sc_id DESC
    """), conn)
    f.write(df_s.to_string(index=False) + "\n\n")

    f.write("=== 2. LATEST 15 SCRIPTS IN DB ===\n")
    df_top = pd.read_sql(text("""
        SELECT TOP 15 sc_id, sc_user, sc_note, sec_insert_date, LEFT(sc_text, 400) AS sc_text_preview
        FROM scripts WITH (NOLOCK)
        ORDER BY sc_id DESC
    """), conn)
    f.write(df_top.to_string(index=False) + "\n\n")

    f.write("=== 3. TEST KNOWN KEY FROM SCRIPT #231 ===\n")
    test_key = "@#$A^R*(!nt@&10-9!)mAJDhE@345%21"
    for fn in ["dbo.DecryptByPassPhrase", "dbo.TempDecryptByPassPhrase"]:
        try:
            df_t = pd.read_sql(text(f"""
                SELECT itm_id,
                       {fn}(:k, itm_name_ar_encrypt) AS ar_txt,
                       {fn}(:k, itm_name_en_encrypt) AS en_txt
                FROM Item_Catalog WITH (NOLOCK)
                WHERE itm_id IN (47, 81166, 84039, 84079)
            """), conn, params={"k": test_key})
            f.write(f"Test {fn} ->\n{df_t.to_string(index=False)}\n\n")
        except Exception as ex:
            f.write(f"Error on {fn}: {ex}\n\n")

    try:
        df_sys = pd.read_sql(text("""
            SELECT itm_id,
                   CAST(DECRYPTBYPASSPHRASE(:k, itm_name_ar_encrypt) AS VARCHAR(300)) AS sys_ar,
                   CAST(DECRYPTBYPASSPHRASE(:k, itm_name_en_encrypt) AS VARCHAR(300)) AS sys_en
            FROM Item_Catalog WITH (NOLOCK)
            WHERE itm_id IN (47, 81166, 84039, 84079)
        """), conn, params={"k": test_key})
        f.write(f"Test native DECRYPTBYPASSPHRASE ->\n{df_sys.to_string(index=False)}\n")
    except Exception as ex:
        f.write(f"Error on native DECRYPTBYPASSPHRASE: {ex}\n")

print(f"Written to {out_path}")