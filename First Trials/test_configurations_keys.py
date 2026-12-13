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
out_path = "outputs/config_keys_test.txt"

with engine.connect() as conn, open(out_path, "w", encoding="utf-8") as f:
    df_cfg = pd.read_sql(text("SELECT Id, Key1, Key5, Key6, Key7 FROM Configurations WITH (NOLOCK) ORDER BY Id"), conn)
    f.write("=== 1. CONFIGURATIONS TABLE IN NEW DB ===\n")
    f.write(df_cfg.to_string(index=False) + "\n\n")

    candidates = []
    for _, row in df_cfg.iterrows():
        rid = row["Id"]
        for col in ["Key1", "Key5", "Key6"]:
            val = str(row[col] or "")
            if val:
                candidates.append((f"id{rid}_{col}_full", val))
                for sep in ["B@B^", "B@B$"]:
                    if sep in val:
                        left, right = val.split(sep, 1)
                        candidates.append((f"id{rid}_{col}_left", left))
                        candidates.append((f"id{rid}_{col}_right", right))

    f.write("=== 2. TESTING CANDIDATES ON itm_id=47 & Controls c_id=1 ===\n")
    hits = 0
    for label, cand in candidates:
        res = conn.execute(text("""
            SELECT
                (SELECT dbo.DecryptByPassPhrase(:k, itm_name_ar_encrypt) FROM Item_Catalog WITH (NOLOCK) WHERE itm_id=47) AS fn_item,
                (SELECT dbo.TempDecryptByPassPhrase(:k, itm_name_ar_encrypt) FROM Item_Catalog WITH (NOLOCK) WHERE itm_id=47) AS tmp_item,
                (SELECT CAST(DECRYPTBYPASSPHRASE(CAST(:k AS VARCHAR(300)), itm_name_ar_encrypt) AS VARCHAR(300)) FROM Item_Catalog WITH (NOLOCK) WHERE itm_id=47) AS nat_var_item,
                (SELECT CAST(DECRYPTBYPASSPHRASE(CAST(:k AS NVARCHAR(300)), itm_name_ar_encrypt) AS VARCHAR(300)) FROM Item_Catalog WITH (NOLOCK) WHERE itm_id=47) AS nat_nvar_item,
                (SELECT dbo.DecryptByPassPhrase(:k, c_text_ar) FROM Controls WITH (NOLOCK) WHERE c_id=1) AS fn_ctrl
        """), {"k": cand}).fetchone()
        if any(v is not None for v in res):
            hits += 1
            f.write(f"MATCH [{label}]: {dict(res._mapping)}\n")

    if hits == 0:
        f.write("No direct plaintext match from Configurations columns.\n")

print(f"Written to {out_path}")