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

def decode_legacy_bidi_bytes(raw_bytes) -> str:
    if raw_bytes is None or (isinstance(raw_bytes, float) and pd.isna(raw_bytes)) or not raw_bytes:
        return ""
    try:
        raw_b = bytes(raw_bytes)
        half = len(raw_b) // 2
        return (raw_b[:half][::-1] + raw_b[half:][::-1]).decode("windows-1256", errors="replace").strip()
    except Exception as ex:
        return f"Decoding Error: {ex}"

def try_alt_decodes(raw_bytes) -> dict:
    if raw_bytes is None or not raw_bytes:
        return {"hex": "", "type": str(type(raw_bytes)), "bidi_1256": "", "plain_1256": "", "utf8": "", "utf16le": ""}
    b = bytes(raw_bytes)
    return {
        "type": type(raw_bytes).__name__,
        "len": len(b),
        "hex": b.hex()[:80],
        "bidi_1256": decode_legacy_bidi_bytes(b),
        "plain_1256": b.decode("windows-1256", errors="replace"),
        "utf8": b.decode("utf-8", errors="replace"),
        "utf16le": b.decode("utf-16-le", errors="replace") if len(b) % 2 == 0 else "odd_len",
    }

os.makedirs("outputs", exist_ok=True)
out_path = "outputs/decrypt_diagnostic.txt"

with engine.connect() as conn, open(out_path, "w", encoding="utf-8") as f:
    # 1. Check known + newest Item_Catalog rows
    f.write("=== 1. ITEM_CATALOG KNOWN + NEWEST ITEMS ===\n")
    df_items = pd.read_sql(text("""
        SELECT itm_id, itm_name_ar, itm_name_en,
               itm_name_ar_encrypt, itm_name_en_encrypt,
               sec_insert_date, sec_update_date
        FROM Item_Catalog WITH (NOLOCK)
        WHERE itm_id IN (47, 81166, 84039, 84079, 84179)
           OR itm_id IN (SELECT TOP 10 itm_id FROM Item_Catalog WITH (NOLOCK) ORDER BY itm_id DESC)
        ORDER BY itm_id DESC
    """), conn)

    for _, r in df_items.iterrows():
        ar_info = try_alt_decodes(r["itm_name_ar_encrypt"])
        en_info = try_alt_decodes(r["itm_name_en_encrypt"])
        f.write(f"\nitm_id={r['itm_id']} | plain_ar={r['itm_name_ar']} | plain_en={r['itm_name_en']} | upd={r['sec_update_date']}\n")
        f.write(f"  AR_ENCRYPT -> {ar_info}\n")
        f.write(f"  EN_ENCRYPT -> {en_info}\n")

    # 2. Check Controls sample (in case Controls/User_Controls was what failed)
    f.write("\n=== 2. CONTROLS SAMPLE ===\n")
    df_ctrl = pd.read_sql(text("""
        SELECT TOP 8 c_id, c_name, c_text_en, c_desc_ar, c_text_ar, c_form
        FROM Controls WITH (NOLOCK)
        WHERE c_text_ar IS NOT NULL
        ORDER BY c_id
    """), conn)
    for _, r in df_ctrl.iterrows():
        t_info = try_alt_decodes(r["c_text_ar"])
        f.write(f"c_id={r['c_id']} | c_name={r['c_name']} | c_text_en={r['c_text_en']} | c_desc_ar={r['c_desc_ar']}\n")
        f.write(f"  c_text_ar -> {t_info}\n")

    # 3. Check all SQL User-Defined Functions in the DB (e.g. dbo.f0)
    f.write("\n=== 3. DATABASE FUNCTIONS (FN / IF / TF) ===\n")
    df_fns = pd.read_sql(text("""
        SELECT o.name, o.type_desc, m.definition
        FROM sys.objects o WITH (NOLOCK)
        LEFT JOIN sys.sql_modules m WITH (NOLOCK) ON m.object_id = o.object_id
        WHERE o.type IN ('FN', 'IF', 'TF', 'FS', 'FT') AND o.is_ms_shipped = 0
        ORDER BY o.name
    """), conn)
    if len(df_fns) == 0:
        f.write("No user-defined functions found.\n")
    else:
        for _, r in df_fns.iterrows():
            f.write(f"--- {r['name']} ({r['type_desc']}) ---\n{r['definition']}\n")

print(f"Diagnostic written to {out_path}")