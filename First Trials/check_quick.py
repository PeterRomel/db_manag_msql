import os
import urllib.parse
import pandas as pd
from sqlalchemy import create_engine, text

params = urllib.parse.quote_plus(
    "DRIVER={ODBC Driver 18 for SQL Server};"
    "SERVER=localhost,1433;DATABASE=genius;UID=sa;PWD=Emma@2015;"
    "TrustServerCertificate=yes;"
)
engine = create_engine(f"mssql+pyodbc:///?odbc_connect={params}", pool_pre_ping=True)

os.makedirs("outputs", exist_ok=True)
out_path = "outputs/old_db_backup_clues.txt"

queries = {
    "1_Backup_Jobs": "SELECT * FROM Backup_Jobs WITH (NOLOCK)",
    "2_sys_params": "SELECT * FROM sys_params WITH (NOLOCK)",
    "3_ThirdPartyIntegrationSetting": "SELECT * FROM ThirdPartyIntegrationSetting WITH (NOLOCK)",
    "4_scripts_backup_mentions": """
        SELECT sc_id, sc_user, sc_note, sec_insert_date, sc_text
        FROM scripts WITH (NOLOCK)
        WHERE sc_text LIKE '%BACKUP%'
           OR sc_text LIKE '%PASSWORD%'
           OR sc_text LIKE '%Bconnect%'
           OR sc_text LIKE '%Backup_Jobs%'
           OR sc_note LIKE '%BackUp%'
        ORDER BY sc_id DESC
    """
}

with engine.connect() as conn, open(out_path, "w", encoding="utf-8") as f:
    for name, sql in queries.items():
        df = pd.read_sql(text(sql), conn)
        f.write(f"\n=== {name} ===\n")
        f.write(df.to_string(index=False))
        f.write("\n")

print(f"Saved clues to {out_path}")