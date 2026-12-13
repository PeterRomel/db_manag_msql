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
out_path = "outputs/fn_signature_and_test.txt"

def format_val(v):
    if v is None:
        return "None"
    if isinstance(v, (bytes, bytearray, memoryview)):
        b = bytes(v)
        return {
            "type": "bytes",
            "len": len(b),
            "hex": b.hex()[:80],
            "win1256": b.decode("windows-1256", errors="replace"),
            "utf16le": b.decode("utf-16-le", errors="replace") if len(b) % 2 == 0 else "odd_len",
            "utf8": b.decode("utf-8", errors="replace"),
        }
    return f"({type(v).__name__}) {v}"

with engine.connect() as conn, open(out_path, "w", encoding="utf-8") as f:
    # 1. Inspect parameters of all user-defined functions
    f.write("=== 1. USER-DEFINED FUNCTION SIGNATURES & DATES ===\n")
    df_params = pd.read_sql(text("""
        SELECT o.name AS func_name, o.create_date, o.modify_date,
               p.parameter_id,
               CASE WHEN p.parameter_id = 0 THEN 'RETURN_TYPE' ELSE p.name END AS param_name,
               ty.name AS data_type, p.max_length
        FROM sys.objects o WITH (NOLOCK)
        JOIN sys.parameters p WITH (NOLOCK) ON o.object_id = p.object_id
        JOIN sys.types ty WITH (NOLOCK) ON p.user_type_id = ty.user_type_id
        WHERE o.type IN ('FN', 'IF', 'TF', 'FS', 'FT') AND o.is_ms_shipped = 0
        ORDER BY o.name, p.parameter_id
    """), conn)
    f.write(df_params.to_string(index=False) + "\n\n")

    # 2. Check all objects created or modified since Nov 29, 2026
    f.write("=== 2. ALL DB OBJECTS CREATED/MODIFIED SINCE 2026-11-29 ===\n")
    df_recent = pd.read_sql(text("""
        SELECT name, type_desc, create_date, modify_date
        FROM sys.objects WITH (NOLOCK)
        WHERE is_ms_shipped = 0 AND (create_date >= '2026-11-29' OR modify_date >= '2026-11-29')
        ORDER BY modify_date DESC
    """), conn)
    f.write(df_recent.to_string(index=False) + "\n\n")

    # 3. Test calling any 1-parameter decrypt function directly
    f.write("=== 3. DIRECT DECRYPT FUNCTION CALL TEST ===\n")
    decrypt_funcs = df_params[
        (df_params["func_name"].str.contains("Decrypt", case=False)) &
        (df_params["parameter_id"] > 0)
    ].groupby("func_name")["parameter_id"].count()

    for fn_name, param_cnt in decrypt_funcs.items():
        f.write(f"\nTesting dbo.{fn_name} (input_params={param_cnt}):\n")
        if param_cnt == 1:
            try:
                df_test = pd.read_sql(text(f"""
                    SELECT itm_id,
                           dbo.{fn_name}(itm_name_ar_encrypt) AS dec_ar,
                           dbo.{fn_name}(itm_name_en_encrypt) AS dec_en
                    FROM Item_Catalog WITH (NOLOCK)
                    WHERE itm_id IN (47, 81166, 84039, 84079, 85751)
                """), conn)
                for _, r in df_test.iterrows():
                    f.write(f"  itm_id={r['itm_id']}:\n")
                    f.write(f"    dec_ar -> {format_val(r['dec_ar'])}\n")
                    f.write(f"    dec_en -> {format_val(r['dec_en'])}\n")
            except Exception as ex:
                f.write(f"  Error calling dbo.{fn_name}: {ex}\n")
        else:
            f.write(f"  Requires {param_cnt} parameters (see Section 1).\n")

print(f"Written to {out_path}")