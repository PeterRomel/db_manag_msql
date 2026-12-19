import os
import re
import urllib.parse
from datetime import datetime
import pandas as pd
from sqlalchemy import create_engine, text

# =============================================================================
# 0. CONFIGURATION (Placeholders match System Instructions Section 0.1)
# =============================================================================
SERVER = os.getenv("GENIUS_DB_SERVER", "localhost,1433")
DATABASE = os.getenv("GENIUS_DB_NAME", "genius")
USERNAME = os.getenv("GENIUS_DB_USER", "sa")
PASSWORD = os.getenv("GENIUS_DB_PASSWORD", "Emma@2015")

# Verified Dec 2026 EncryptByPassPhrase passphrase (used ONLY for read decryption)
PASSPHRASE = os.getenv("GENIUS_PASSPHRASE", "Eplu$_Ph@rm@cy#2000")

# Output folder (kept separate from pre-Dec-2026 dump so nothing is overwritten)
BASE_DIR = os.getenv("GENIUS_OUTPUT_DIR", "Genius_DNA_Extraction_PostDec2026")

# Optional: point to your old Oct 2026 extraction folder for automatic diffing
# Supports either flat layout (201- tables_overview.csv...) or v2 layout
BASELINE_DIR = os.getenv("GENIUS_BASELINE_DIR", "Genius_DNA_Extraction")

# Safety & Extraction Controls
REDACT_SECRETS = True           # Masks passwords, API secrets, POS keys, bcrypt hashes
EXACT_ROW_COUNTS = True         # Uses SELECT COUNT(*) WITH (NOLOCK) on every table
FULL_REF_MAX_ROWS = 250         # Full CSV export for active tables <= this row count
SAMPLE_LIMIT = 10               # Rows for first10 and latest10 samples
RECENT_SCRIPTS_CUTOFF = "2026-10-01"
RECENT_SCRIPTS_MIN_ID = 1850    # Oct 2026 dump had 1,854 rows in scripts

# Explicit full exports even when > FULL_REF_MAX_ROWS
EXTRA_FULL_EXPORT_TABLES = {
    "Other_Expenses",
    "F_Account_Chart",
    "Controls",
    "User_Controls",
}

# Sensitive columns masked when REDACT_SECRETS=True (table_lower -> set of col_lower)
SENSITIVE_COLS = {
    "users": {"usr_password"},
    "store": {"sto_password"},
    "s_sto": {"ss_pwd"},
    "sys_setting": {"type_password"},
    "ph_info": {"ph_win_password"},
    "configurations": {"key1", "key5", "key6", "key7"},
    "taxessetting": {"taxno", "clientid", "clientsecret"},
    "f_cash_store": {
        "pos_serialnumber",
        "pos_versionnumber",
        "pos_modelframework",
        "pos_presharedkey",
        "pos_clientid",
        "pos_clientsecret",
    },
    "new_schema": {"password"},
}

# =============================================================================
# 1. OUTPUT DIRECTORIES
# =============================================================================
DIRS = {
    "arch": os.path.join(BASE_DIR, "01_Architecture_Summary"),
    "tables": os.path.join(BASE_DIR, "02_Tables_Structure"),
    "samples_root": os.path.join(BASE_DIR, "03_Table_Samples"),
    "samples_first": os.path.join(BASE_DIR, "03_Table_Samples", "first10"),
    "samples_latest": os.path.join(BASE_DIR, "03_Table_Samples", "latest10"),
    "views": os.path.join(BASE_DIR, "04_Views"),
    "procs": os.path.join(BASE_DIR, "05_Stored_Procedures"),
    "funcs": os.path.join(BASE_DIR, "06_Functions"),
    "triggers": os.path.join(BASE_DIR, "07_Triggers"),
    "env": os.path.join(BASE_DIR, "08_Security_And_Environment"),
    "refs": os.path.join(BASE_DIR, "09_Full_Reference_Tables"),
    "audit": os.path.join(BASE_DIR, "10_Upgrade_And_Integrity_Audit"),
}
for d in DIRS.values():
    os.makedirs(d, exist_ok=True)

# =============================================================================
# 2. CONNECTION (SQLAlchemy + ODBC Driver 18 + READ UNCOMMITTED)
# =============================================================================
params = urllib.parse.quote_plus(
    f"DRIVER={{ODBC Driver 18 for SQL Server}};"
    f"SERVER={SERVER};DATABASE={DATABASE};UID={USERNAME};PWD={PASSWORD};"
    f"TrustServerCertificate=yes;"
)
engine = create_engine(f"mssql+pyodbc:///?odbc_connect={params}", pool_pre_ping=True)

# =============================================================================
# 3. HELPER UTILITIES
# =============================================================================
CTRL_CHAR_RE = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f]")
DATE_PRIORITY = [
    "sec_insert_date",
    "sec_update_date",
    "insert_dt",
    "lg_begin_tm",
    "vc_insert_date",
    "cc_insert_date",
    "scd_insert_date",
    "srp_insert_date",
    "stp_insert_date",
    "bir_sec_insert_date",
    "dbc_time",
    "update_date",
    "vu_date",
    "std_deltime",
    "sth_deltime",
]
ENCRYPT_HEADER = b"\x01\x00\x00\x00"


def q(name: str) -> str:
    """Safely bracket-quote a SQL Server identifier."""
    return "[" + str(name).replace("]", "]]") + "]"


def clean_str(val):
    if isinstance(val, str):
        return CTRL_CHAR_RE.sub("", val)
    return val


def format_binary(val, redact=False):
    if isinstance(val, memoryview):
        val = val.tobytes()
    if isinstance(val, (bytes, bytearray)):
        n = len(val)
        if redact:
            return f"<REDACTED_BIN:{n}B>"
        if n == 0:
            return "<HEX_BLOB:0B>"
        prefix = bytes(val[:4]).hex().upper()
        tag = "ENC0100" if val[:4] == ENCRYPT_HEADER else f"0x{prefix}"
        return f"<HEX_BLOB:{n}B:{tag}>"
    return val


def is_sensitive_col(table_name: str, col_name: str) -> bool:
    if not REDACT_SECRETS or not table_name:
        return False
    return col_name.lower() in SENSITIVE_COLS.get(table_name.lower(), set())


def sanitize_dataframe(df: pd.DataFrame, table_name: str = "") -> pd.DataFrame:
    df = df.copy()
    for col in df.columns:
        sensitive = is_sensitive_col(table_name, str(col))
        if sensitive:
            df[col] = df[col].apply(
                lambda x: None
                if pd.isna(x)
                else (
                    format_binary(x, redact=True)
                    if isinstance(x, (bytes, bytearray, memoryview))
                    else f"<REDACTED:{len(str(x))}C>"
                )
            )
        elif df[col].dtype == object:
            df[col] = df[col].apply(
                lambda x: format_binary(x, redact=False)
                if isinstance(x, (bytes, bytearray, memoryview))
                else clean_str(x)
            )
    return df


def truncate_for_txt(df: pd.DataFrame, max_len: int = 120) -> pd.DataFrame:
    out = df.copy()
    for col in out.columns:
        if out[col].dtype == object:
            out[col] = out[col].apply(
                lambda x: (
                    (x.replace("\r", " ").replace("\n", " ")[:max_len] + "...")
                    if isinstance(x, str) and len(x) > max_len
                    else (x.replace("\r", " ").replace("\n", " ") if isinstance(x, str) else x)
                )
            )
    return out


def write_csv(df: pd.DataFrame, path: str):
    df.to_csv(path, index=False, encoding="utf-8-sig")


def safe_read_df(conn, sql: str, sql_params: dict = None) -> pd.DataFrame:
    """Execute read-only SQL safely; falls back to raw string coercion on OutOfBoundsDatetime."""
    stmt = text(sql)
    bind = sql_params or {}
    try:
        return pd.read_sql(stmt, conn, params=bind)
    except Exception:
        res = conn.execute(stmt, bind)
        cols = list(res.keys())
        rows = []
        for r in res.fetchall():
            rows.append([str(v) if isinstance(v, datetime) else v for v in r])
        return pd.DataFrame(rows, columns=cols)


def choose_order_expr(table_cols_df: pd.DataFrame, pk_cols: list):
    """Return (order_sql_asc, order_sql_desc, order_reason) for deterministic sampling."""
    if table_cols_df.empty:
        return "", "", "NO_ORDER_KEY"
    # 1. Identity column
    id_rows = table_cols_df[table_cols_df["is_identity"] == True]
    if not id_rows.empty:
        c = id_rows.iloc[0]["column_name"]
        return f"ORDER BY t.{q(c)} ASC", f"ORDER BY t.{q(c)} DESC", f"IDENTITY:{c}"
    # 2. Single-column PK
    if len(pk_cols) == 1:
        c = pk_cols[0]
        return f"ORDER BY t.{q(c)} ASC", f"ORDER BY t.{q(c)} DESC", f"PK:{c}"
    # 3. Known insert/update date columns
    col_lower_map = {str(c).lower(): str(c) for c in table_cols_df["column_name"].tolist()}
    for candidate in DATE_PRIORITY:
        if candidate in col_lower_map:
            c = col_lower_map[candidate]
            if pk_cols:
                tie_a = ", ".join(f"t.{q(p)} ASC" for p in pk_cols)
                tie_d = ", ".join(f"t.{q(p)} DESC" for p in pk_cols)
                return f"ORDER BY t.{q(c)} ASC, {tie_a}", f"ORDER BY t.{q(c)} DESC, {tie_d}", f"DATE:{c}+PK"
            return f"ORDER BY t.{q(c)} ASC", f"ORDER BY t.{q(c)} DESC", f"DATE:{c}"
    # 4. Composite PK
    if pk_cols:
        asc_e = ", ".join(f"t.{q(p)} ASC" for p in pk_cols)
        desc_e = ", ".join(f"t.{q(p)} DESC" for p in pk_cols)
        return f"ORDER BY {asc_e}", f"ORDER BY {desc_e}", "COMPOSITE_PK"
    return "", "", "NO_ORDER_KEY"


def build_sample_select(schema: str, table: str, cols_df: pd.DataFrame, order_sql: str) -> tuple:
    """Build SELECT TOP N avoiding giant raw LOB fetches and adding decrypted previews."""
    t_cols = {str(c).lower(): str(c) for c in cols_df["column_name"].tolist()}
    col_types = {str(r["column_name"]).lower(): str(r["data_type"]).lower() for _, r in cols_df.iterrows()}
    select_parts = []
    use_pp = False

    for _, r in cols_df.iterrows():
        cname = str(r["column_name"])
        clow = cname.lower()
        dtype = str(r["data_type"]).lower()
        if is_sensitive_col(table, cname):
            select_parts.append(
                f"CASE WHEN t.{q(cname)} IS NULL THEN NULL ELSE '<REDACTED:' + CAST(DATALENGTH(t.{q(cname)}) AS VARCHAR(20)) + 'B>' END AS {q(cname)}"
            )
        elif dtype in ("image", "varbinary", "binary") and int(r["max_length"]) in (-1, 16) and clow in ("rec_logo", "itm_image", "st_file", "so_file_path", "ven_b2b_adv2"):
            select_parts.append(
                f"CASE WHEN t.{q(cname)} IS NULL THEN NULL ELSE '<HEX_BLOB:' + CAST(DATALENGTH(t.{q(cname)}) AS VARCHAR(20)) + 'B>' END AS {q(cname)}"
            )
        else:
            select_parts.append(f"t.{q(cname)}")

    # Side-by-side decrypted preview columns for known encrypted tables
    tbl_low = table.lower()
    if tbl_low == "item_catalog":
        for enc_col, out_col in (
            ("itm_name_ar_encrypt", "itm_name_ar_dec_cp1256"),
            ("itm_name_en_encrypt", "itm_name_en_dec_cp1256"),
        ):
            if enc_col in t_cols and col_types.get(enc_col) in ("varbinary", "binary"):
                c = t_cols[enc_col]
                use_pp = True
                select_parts.append(
                    f"CASE WHEN SUBSTRING(t.{q(c)}, 1, 4) = 0x01000000 "
                    f"THEN CAST(DECRYPTBYPASSPHRASE(CAST(:pp AS VARCHAR(100)), t.{q(c)}) AS VARCHAR(200)) "
                    f"COLLATE SQL_Latin1_General_CP1256_CI_AS ELSE NULL END AS {q(out_col)}"
                )
    elif tbl_low in ("controls", "user_controls"):
        for enc_col, out_col in (
            ("c_text_ar", "c_text_ar_dec_utf16"),
            ("c_form", "c_form_dec_utf16"),
            ("c_text_page_en", "c_text_page_en_dec_utf16"),
        ):
            if enc_col in t_cols and col_types.get(enc_col) in ("varbinary", "binary"):
                c = t_cols[enc_col]
                use_pp = True
                select_parts.append(
                    f"CASE WHEN SUBSTRING(t.{q(c)}, 1, 4) = 0x01000000 "
                    f"THEN CAST(DECRYPTBYPASSPHRASE(CAST(:pp AS VARCHAR(100)), t.{q(c)}) AS NVARCHAR(200)) "
                    f"ELSE NULL END AS {q(out_col)}"
                )

    sql = f"SELECT TOP {SAMPLE_LIMIT} {', '.join(select_parts)} FROM {q(schema)}.{q(table)} t WITH (NOLOCK)"
    if order_sql:
        sql += f" {order_sql}"
    return sql, ({"pp": PASSPHRASE} if use_pp else {})


def find_baseline_file(baseline_dir: str, rel_candidates: list):
    if not baseline_dir or not os.path.isdir(baseline_dir):
        return None
    for rel in rel_candidates:
        p = os.path.join(baseline_dir, rel)
        if os.path.isfile(p):
            return p
    return None


def try_query_csv(conn, sql: str, out_path: str, sql_params: dict = None, error_bucket: list = None, label: str = ""):
    try:
        df = safe_read_df(conn, sql, sql_params)
        write_csv(df, out_path)
        return df
    except Exception as e:
        if error_bucket is not None:
            error_bucket.append({"section": label or os.path.basename(out_path), "error": str(e)})
        return pd.DataFrame()


def run_baseline_diff(df_tables, df_cols, df_views, df_procs, df_triggers, digest_lines: list):
    """Compare current DNA against optional Oct 2026 baseline folder."""
    old_tables_path = find_baseline_file(
        BASELINE_DIR,
        ["201- tables_overview.csv", os.path.join("02_Tables_Structure", "01_tables_overview.csv")],
    )
    old_cols_path = find_baseline_file(
        BASELINE_DIR,
        ["202- columns_schema.csv", os.path.join("02_Tables_Structure", "02_columns_schema.csv")],
    )
    if not old_tables_path or not old_cols_path:
        return

    old_t = pd.read_csv(old_tables_path)
    old_c = pd.read_csv(old_cols_path)

    # Normalize table row count column name
    old_cnt_col = "exact_row_count" if "exact_row_count" in old_t.columns else "row_count"
    new_cnt_col = "exact_row_count" if "exact_row_count" in df_tables.columns else "meta_row_count"

    old_t_map = {
        (str(r["schema_name"]), str(r["table_name"])): int(r[old_cnt_col]) if pd.notna(r[old_cnt_col]) else 0
        for _, r in old_t.iterrows()
    }
    new_t_map = {
        (str(r["schema_name"]), str(r["table_name"])): int(r[new_cnt_col]) if pd.notna(r[new_cnt_col]) else 0
        for _, r in df_tables.iterrows()
    }

    t_diff_rows = []
    for key in sorted(set(old_t_map) | set(new_t_map)):
        if key not in old_t_map:
            t_diff_rows.append({"schema_name": key[0], "table_name": key[1], "change": "ADDED", "old_rows": None, "new_rows": new_t_map[key], "delta_rows": new_t_map[key]})
        elif key not in new_t_map:
            t_diff_rows.append({"schema_name": key[0], "table_name": key[1], "change": "DROPPED", "old_rows": old_t_map[key], "new_rows": None, "delta_rows": -old_t_map[key]})
        elif old_t_map[key] != new_t_map[key]:
            t_diff_rows.append({"schema_name": key[0], "table_name": key[1], "change": "ROW_COUNT_CHANGED", "old_rows": old_t_map[key], "new_rows": new_t_map[key], "delta_rows": new_t_map[key] - old_t_map[key]})
    df_t_diff = pd.DataFrame(t_diff_rows)
    write_csv(df_t_diff, os.path.join(DIRS["audit"], "11c_baseline_table_diff.csv"))

    # Column diff
    def col_key_map(df):
        m = {}
        for _, r in df.iterrows():
            k = (str(r["schema_name"]), str(r["table_name"]), str(r["column_name"]))
            m[k] = {
                "data_type": str(r["data_type"]),
                "max_length": int(r["max_length"]) if pd.notna(r["max_length"]) else -999,
                "precision": int(r["precision"]) if pd.notna(r["precision"]) else -999,
                "scale": int(r["scale"]) if pd.notna(r["scale"]) else -999,
                "is_nullable": bool(r["is_nullable"]),
                "default_constraint": "" if pd.isna(r.get("default_constraint")) else str(r.get("default_constraint")).strip(),
            }
        return m

    ocm = col_key_map(old_c)
    ncm = col_key_map(df_cols)
    c_diff_rows = []
    for k in sorted(set(ocm) | set(ncm)):
        if k not in ocm:
            c_diff_rows.append({"schema_name": k[0], "table_name": k[1], "column_name": k[2], "change": "ADDED", "detail": f"{ncm[k]['data_type']}({ncm[k]['max_length']})"})
        elif k not in ncm:
            c_diff_rows.append({"schema_name": k[0], "table_name": k[1], "column_name": k[2], "change": "DROPPED", "detail": f"{ocm[k]['data_type']}({ocm[k]['max_length']})"})
        else:
            diffs = []
            for attr in ("data_type", "max_length", "precision", "scale", "is_nullable", "default_constraint"):
                if ocm[k][attr] != ncm[k][attr]:
                    diffs.append(f"{attr}: {ocm[k][attr]} -> {ncm[k][attr]}")
            if diffs:
                c_diff_rows.append({"schema_name": k[0], "table_name": k[1], "column_name": k[2], "change": "MODIFIED", "detail": "; ".join(diffs)})
    df_c_diff = pd.DataFrame(c_diff_rows)
    write_csv(df_c_diff, os.path.join(DIRS["audit"], "11b_baseline_column_diff.csv"))

    # Views / Procs / Triggers metadata diff
    def obj_diff(old_candidates, new_df, name_col, label):
        op = find_baseline_file(BASELINE_DIR, old_candidates)
        if not op:
            return []
        od = pd.read_csv(op)
        old_set = {str(x) for x in od[name_col].tolist()}
        new_set = {str(x) for x in new_df[name_col].tolist()} if not new_df.empty else set()
        out = []
        for n in sorted(new_set - old_set):
            out.append(f"- **{label} ADDED:** `{n}`")
        for n in sorted(old_set - new_set):
            out.append(f"- **{label} DROPPED:** `{n}`")
        if "modify_date" in od.columns and "modify_date" in new_df.columns:
            omap = {str(r[name_col]): str(r["modify_date"]) for _, r in od.iterrows()}
            for _, r in new_df.iterrows():
                nm = str(r[name_col])
                if nm in omap and str(r["modify_date"]) != omap[nm]:
                    out.append(f"- **{label} MODIFIED DATE:** `{nm}` (`{omap[nm]}` -> `{r['modify_date']}`)")
        return out

    obj_lines = []
    obj_lines += obj_diff(["301- views_metadata.csv", os.path.join("04_Views", "01_views_metadata.csv")], df_views, "view_name", "VIEW")
    obj_lines += obj_diff(["401- procedures_metadata.csv", os.path.join("05_Stored_Procedures", "01_procedures_metadata.csv")], df_procs, "procedure_name", "PROC")
    obj_lines += obj_diff(["501- triggers_metadata.csv", os.path.join("07_Triggers", "01_triggers_metadata.csv")], df_triggers, "trigger_name", "TRIGGER")

    report_path = os.path.join(DIRS["audit"], "11_baseline_diff_report.md")
    lines = [
        "# Baseline Diff Report (Pre-Dec-2026 vs Current Extraction)",
        f"- **Baseline Dir:** `{BASELINE_DIR}`",
        f"- **Generated:** `{datetime.now().strftime('%Y-%m-%d %H:%M:%S')}`",
        "",
        "## Tables Added / Dropped",
    ]
    tbl_structural = df_t_diff[df_t_diff["change"].isin(["ADDED", "DROPPED"])] if not df_t_diff.empty else pd.DataFrame()
    if tbl_structural.empty:
        lines.append("- None (0 tables added/dropped).")
    else:
        for _, r in tbl_structural.iterrows():
            lines.append(f"- **{r['change']}:** `{r['schema_name']}.{r['table_name']}` (rows: {r['old_rows']} -> {r['new_rows']})")

    lines.append("\n## Column Changes")
    if df_c_diff.empty:
        lines.append("- None.")
    else:
        for _, r in df_c_diff.iterrows():
            lines.append(f"- **{r['change']}:** `{r['schema_name']}.{r['table_name']}.{r['column_name']}` — {r['detail']}")

    lines.append("\n## Views / Procedures / Triggers Changes")
    lines += obj_lines if obj_lines else ["- None."]

    lines.append("\n## Top 20 Table Row-Count Deltas")
    if not df_t_diff.empty:
        top_delta = df_t_diff.reindex(df_t_diff["delta_rows"].abs().sort_values(ascending=False).index).head(20)
        for _, r in top_delta.iterrows():
            lines.append(f"- `{r['table_name']}`: {r['old_rows']} -> {r['new_rows']} (`{int(r['delta_rows']):+,}`)")

    text_out = "\n".join(lines) + "\n"
    with open(report_path, "w", encoding="utf-8") as f:
        f.write(text_out)
    digest_lines.append(text_out)


# =============================================================================
# 4. MAIN EXTRACTION PIPELINE
# =============================================================================
def main():
    audit_errors = []
    digest_lines = [
        "======================================================================",
        "GENIUS (e-Plus) POST-DEC-2026 DNA EXTRACTION — SHAREABLE DIGEST",
        f"Generated: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}",
        f"Target: {SERVER} / {DATABASE} | REDACT_SECRETS={REDACT_SECRETS}",
        "======================================================================\n",
    ]

    with engine.connect() as conn:
        # Enforce non-blocking read isolation on every session (safe on 2008 R2 & 2022)
        conn.execute(text("SET TRANSACTION ISOLATION LEVEL READ UNCOMMITTED"))

        # ---------------------------------------------------------------------
        # [1/9] ENVIRONMENT, FILES, BACKUPS & CONFIG SNAPSHOT
        # ---------------------------------------------------------------------
        print("[1/9] Environment, DB files, backups & settings...")
        df_env = try_query_csv(
            conn,
            """
            SELECT
                @@SERVERNAME AS server_name,
                CAST(SERVERPROPERTY('ProductVersion') AS VARCHAR(50)) AS product_version,
                CAST(SERVERPROPERTY('ProductLevel') AS VARCHAR(50)) AS product_level,
                CAST(SERVERPROPERTY('Edition') AS VARCHAR(100)) AS edition,
                CAST(SERVERPROPERTY('EngineEdition') AS INT) AS engine_edition,
                DB_NAME() AS db_name,
                d.database_id,
                d.compatibility_level,
                d.collation_name,
                d.recovery_model_desc,
                d.state_desc,
                d.user_access_desc,
                d.is_read_only,
                d.create_date,
                GETDATE() AS snapshot_time
            FROM sys.databases d WITH (NOLOCK)
            WHERE d.name = DB_NAME()
            """,
            os.path.join(DIRS["env"], "01_server_and_db_info.csv"),
            error_bucket=audit_errors,
        )

        df_files = try_query_csv(
            conn,
            """
            SELECT
                file_id,
                name AS logical_name,
                type_desc,
                physical_name,
                CAST(size * 8.0 / 1024.0 AS DECIMAL(18,2)) AS size_mb,
                max_size,
                growth,
                is_percent_growth
            FROM sys.database_files WITH (NOLOCK)
            ORDER BY file_id
            """,
            os.path.join(DIRS["env"], "02_database_files.csv"),
            error_bucket=audit_errors,
        )

        try_query_csv(
            conn,
            """
            SELECT TOP 10
                database_name,
                type AS backup_type,
                backup_start_date,
                backup_finish_date,
                server_name,
                machine_name,
                software_major_version,
                software_minor_version,
                database_version,
                compatibility_level,
                CAST(backup_size / 1048576.0 AS DECIMAL(18,2)) AS backup_mb,
                CAST(compressed_backup_size / 1048576.0 AS DECIMAL(18,2)) AS compressed_mb
            FROM msdb.dbo.backupset WITH (NOLOCK)
            WHERE database_name = DB_NAME()
            ORDER BY backup_finish_date DESC
            """,
            os.path.join(DIRS["env"], "03_latest_backups.csv"),
            error_bucket=audit_errors,
            label="msdb_backupset",
        )

        try_query_csv(
            conn,
            """
            SELECT principal_id, name, type_desc, default_schema_name, create_date, modify_date
            FROM sys.database_principals WITH (NOLOCK)
            WHERE principal_id > 0 AND name NOT LIKE '##%'
            ORDER BY principal_id
            """,
            os.path.join(DIRS["env"], "04_database_principals.csv"),
            error_bucket=audit_errors,
        )

        df_asm = try_query_csv(
            conn,
            """
            SELECT assembly_id, name, permission_set_desc, clr_name, is_user_defined, create_date, modify_date
            FROM sys.assemblies WITH (NOLOCK)
            WHERE is_ms_shipped = 0
            ORDER BY name
            """,
            os.path.join(DIRS["env"], "05_assemblies.csv"),
            error_bucket=audit_errors,
        )

        df_syn = try_query_csv(
            conn,
            """
            SELECT s.name AS schema_name, sy.name AS synonym_name, sy.base_object_name, sy.create_date, sy.modify_date
            FROM sys.synonyms sy WITH (NOLOCK)
            INNER JOIN sys.schemas s WITH (NOLOCK) ON sy.schema_id = s.schema_id
            ORDER BY s.name, sy.name
            """,
            os.path.join(DIRS["env"], "06_synonyms.csv"),
            error_bucket=audit_errors,
        )

        try_query_csv(
            conn,
            """
            SELECT s.name AS schema_name, sq.name AS sequence_name, sq.start_value, sq.increment, sq.current_value
            FROM sys.sequences sq WITH (NOLOCK)
            INNER JOIN sys.schemas s WITH (NOLOCK) ON sq.schema_id = s.schema_id
            ORDER BY s.name, sq.name
            """,
            os.path.join(DIRS["env"], "07_sequences.csv"),
            error_bucket=audit_errors,
            label="sys_sequences_2012plus",
        )

        df_ep = try_query_csv(
            conn,
            """
            SELECT
                ep.class_desc,
                OBJECT_SCHEMA_NAME(ep.major_id) AS schema_name,
                OBJECT_NAME(ep.major_id) AS object_name,
                c.name AS column_name,
                ep.name AS property_name,
                CAST(ep.value AS NVARCHAR(1000)) AS property_value
            FROM sys.extended_properties ep WITH (NOLOCK)
            LEFT JOIN sys.columns c WITH (NOLOCK)
                ON ep.class = 1 AND ep.major_id = c.object_id AND ep.minor_id = c.column_id
            ORDER BY ep.class_desc, schema_name, object_name, column_name
            """,
            os.path.join(DIRS["env"], "08_extended_properties.csv"),
            error_bucket=audit_errors,
        )

        # Config text snapshot
        cfg_lines = []
        for tbl in ("Sys_setting", "sys_params", "s_sto", "Ph_info", "Backup_Jobs", "b2b_settings", "TaxesSetting", "Store"):
            try:
                cdf = safe_read_df(conn, f"SELECT * FROM dbo.{q(tbl)} WITH (NOLOCK)")
                cdf = sanitize_dataframe(cdf, tbl)
                cfg_lines.append(f"\n### dbo.{tbl} ({len(cdf)} rows)\n{truncate_for_txt(cdf, 140).to_string(index=False)}\n")
            except Exception as e:
                cfg_lines.append(f"\n### dbo.{tbl} — ERROR: {e}\n")
        with open(os.path.join(DIRS["env"], "09_database_config_snapshot.txt"), "w", encoding="utf-8") as f:
            f.write("\n".join(cfg_lines))

        # ---------------------------------------------------------------------
        # [2/9] TABLES, COLUMNS, CONSTRAINTS, INDEXES, TYPES & DEPENDENCIES
        # ---------------------------------------------------------------------
        print("[2/9] Tables, columns, keys, indexes, constraints & dependencies...")
        df_tables = safe_read_df(
            conn,
            """
            WITH meta_rows AS (
                SELECT p.object_id, SUM(p.rows) AS meta_row_count, COUNT(*) AS partition_count
                FROM sys.partitions p WITH (NOLOCK)
                WHERE p.index_id <= 1
                GROUP BY p.object_id
            ),
            idx_space AS (
                SELECT
                    p.object_id,
                    SUM(CASE WHEN i.index_id <= 1 THEN a.total_pages ELSE 0 END) * 8 AS data_total_space_kb,
                    SUM(CASE WHEN i.index_id <= 1 THEN a.used_pages  ELSE 0 END) * 8 AS data_used_space_kb,
                    SUM(a.total_pages) * 8 AS all_idx_total_space_kb,
                    SUM(a.used_pages)  * 8 AS all_idx_used_space_kb
                FROM sys.indexes i WITH (NOLOCK)
                INNER JOIN sys.partitions p WITH (NOLOCK)
                    ON i.object_id = p.object_id AND i.index_id = p.index_id
                INNER JOIN sys.allocation_units a WITH (NOLOCK)
                    ON (a.type IN (1, 3) AND a.container_id = p.hobt_id)
                    OR (a.type = 2 AND a.container_id = p.partition_id)
                GROUP BY p.object_id
            )
            SELECT
                s.name AS schema_name,
                t.name AS table_name,
                ISNULL(mr.meta_row_count, 0) AS meta_row_count,
                ISNULL(mr.partition_count, 0) AS partition_count,
                ISNULL(isp.data_total_space_kb, 0) AS data_total_space_kb,
                ISNULL(isp.data_used_space_kb, 0) AS data_used_space_kb,
                ISNULL(isp.all_idx_total_space_kb, 0) AS all_idx_total_space_kb,
                ISNULL(isp.all_idx_used_space_kb, 0) AS all_idx_used_space_kb,
                CASE WHEN EXISTS (
                    SELECT 1 FROM sys.indexes ci WITH (NOLOCK)
                    WHERE ci.object_id = t.object_id AND ci.index_id = 1
                ) THEN 1 ELSE 0 END AS has_clustered_index,
                t.create_date,
                t.modify_date
            FROM sys.tables t WITH (NOLOCK)
            INNER JOIN sys.schemas s WITH (NOLOCK) ON t.schema_id = s.schema_id
            LEFT JOIN meta_rows mr ON mr.object_id = t.object_id
            LEFT JOIN idx_space isp ON isp.object_id = t.object_id
            WHERE t.is_ms_shipped = 0
            ORDER BY ISNULL(mr.meta_row_count, 0) DESC, s.name, t.name
            """,
        )

        # Exact COUNT(*) WITH (NOLOCK) to eliminate any sys.partitions drift
        count_errors = []
        exact_counts = []
        if EXACT_ROW_COUNTS:
            for _, r in df_tables.iterrows():
                sc, tb = str(r["schema_name"]), str(r["table_name"])
                try:
                    val = conn.execute(text(f"SELECT COUNT(*) FROM {q(sc)}.{q(tb)} WITH (NOLOCK)")).scalar()
                    exact_counts.append(int(val))
                except Exception as e:
                    count_errors.append({"schema_name": sc, "table_name": tb, "error": str(e)})
                    exact_counts.append(None)
            df_tables["exact_row_count"] = exact_counts
            df_tables["row_count_drift"] = df_tables.apply(
                lambda r: None if pd.isna(r["exact_row_count"]) else int(r["exact_row_count"]) - int(r["meta_row_count"]),
                axis=1,
            )
            df_tables["row_count"] = df_tables["exact_row_count"].fillna(df_tables["meta_row_count"]).astype("int64")
        else:
            df_tables["exact_row_count"] = df_tables["meta_row_count"]
            df_tables["row_count_drift"] = 0
            df_tables["row_count"] = df_tables["meta_row_count"].astype("int64")

        df_tables["status"] = df_tables["row_count"].apply(lambda x: "ACTIVE" if x > 0 else "EMPTY")
        df_tables = df_tables.sort_values(by=["row_count", "schema_name", "table_name"], ascending=[False, True, True]).reset_index(drop=True)
        write_csv(df_tables, os.path.join(DIRS["tables"], "01_tables_overview.csv"))
        if count_errors:
            write_csv(pd.DataFrame(count_errors), os.path.join(DIRS["tables"], "11_table_row_counts_errors.csv"))

        df_cols = safe_read_df(
            conn,
            """
            SELECT
                s.name AS schema_name,
                t.name AS table_name,
                c.column_id,
                c.name AS column_name,
                tp.name AS data_type,
                c.max_length,
                CASE
                    WHEN tp.name IN ('nvarchar', 'nchar') AND c.max_length > 0 THEN c.max_length / 2
                    ELSE c.max_length
                END AS char_length,
                c.precision,
                c.scale,
                c.is_nullable,
                c.is_identity,
                CAST(ic.seed_value AS VARCHAR(50)) AS identity_seed,
                CAST(ic.increment_value AS VARCHAR(50)) AS identity_increment,
                CAST(ic.last_value AS VARCHAR(50)) AS identity_last_value,
                c.is_computed,
                cc.definition AS computed_definition,
                cc.is_persisted,
                c.collation_name,
                dc.name AS default_name,
                dc.definition AS default_constraint
            FROM sys.columns c WITH (NOLOCK)
            INNER JOIN sys.tables t WITH (NOLOCK) ON c.object_id = t.object_id
            INNER JOIN sys.schemas s WITH (NOLOCK) ON t.schema_id = s.schema_id
            INNER JOIN sys.types tp WITH (NOLOCK) ON c.user_type_id = tp.user_type_id
            LEFT JOIN sys.identity_columns ic WITH (NOLOCK) ON ic.object_id = c.object_id AND ic.column_id = c.column_id
            LEFT JOIN sys.computed_columns cc WITH (NOLOCK) ON cc.object_id = c.object_id AND cc.column_id = c.column_id
            LEFT JOIN sys.default_constraints dc WITH (NOLOCK) ON dc.object_id = c.default_object_id
            WHERE t.is_ms_shipped = 0
            ORDER BY s.name, t.name, c.column_id
            """,
        )
        write_csv(df_cols, os.path.join(DIRS["tables"], "02_columns_schema.csv"))

        df_pk = safe_read_df(
            conn,
            """
            SELECT
                s.name AS schema_name,
                t.name AS table_name,
                kc.name AS pk_name,
                c.name AS column_name,
                ic.key_ordinal AS position,
                ic.is_descending_key,
                CASE WHEN i.type = 1 THEN 1 ELSE 0 END AS is_clustered
            FROM sys.key_constraints kc WITH (NOLOCK)
            INNER JOIN sys.tables t WITH (NOLOCK) ON kc.parent_object_id = t.object_id
            INNER JOIN sys.schemas s WITH (NOLOCK) ON t.schema_id = s.schema_id
            INNER JOIN sys.indexes i WITH (NOLOCK) ON i.object_id = kc.parent_object_id AND i.index_id = kc.unique_index_id
            INNER JOIN sys.index_columns ic WITH (NOLOCK) ON ic.object_id = i.object_id AND ic.index_id = i.index_id AND ic.is_included_column = 0
            INNER JOIN sys.columns c WITH (NOLOCK) ON c.object_id = ic.object_id AND c.column_id = ic.column_id
            WHERE kc.type = 'PK' AND t.is_ms_shipped = 0
            ORDER BY s.name, t.name, ic.key_ordinal
            """,
        )
        write_csv(df_pk, os.path.join(DIRS["tables"], "03_primary_keys.csv"))

        df_fk = safe_read_df(
            conn,
            """
            SELECT
                fk.name AS foreign_key_name,
                s_parent.name AS parent_schema,
                t_parent.name AS parent_table,
                c_parent.name AS parent_column,
                s_ref.name AS referenced_schema,
                t_ref.name AS referenced_table,
                c_ref.name AS referenced_column,
                fk.delete_referential_action_desc AS on_delete,
                fk.update_referential_action_desc AS on_update
            FROM sys.foreign_keys fk WITH (NOLOCK)
            INNER JOIN sys.foreign_key_columns fkc WITH (NOLOCK) ON fk.object_id = fkc.constraint_object_id
            INNER JOIN sys.tables t_parent WITH (NOLOCK) ON fkc.parent_object_id = t_parent.object_id
            INNER JOIN sys.schemas s_parent WITH (NOLOCK) ON t_parent.schema_id = s_parent.schema_id
            INNER JOIN sys.columns c_parent WITH (NOLOCK) ON fkc.parent_object_id = c_parent.object_id AND fkc.parent_column_id = c_parent.column_id
            INNER JOIN sys.tables t_ref WITH (NOLOCK) ON fkc.referenced_object_id = t_ref.object_id
            INNER JOIN sys.schemas s_ref WITH (NOLOCK) ON t_ref.schema_id = s_ref.schema_id
            INNER JOIN sys.columns c_ref WITH (NOLOCK) ON fkc.referenced_object_id = c_ref.object_id AND fkc.referenced_column_id = c_ref.column_id
            ORDER BY t_parent.name, fk.name
            """,
        )
        write_csv(df_fk, os.path.join(DIRS["tables"], "04_foreign_keys.csv"))

        # Indexes using FOR XML PATH (compatible with SQL Server 2008 R2 & 2022)
        df_indexes = try_query_csv(
            conn,
            """
            SELECT
                s.name AS schema_name,
                t.name AS table_name,
                ISNULL(i.name, '(HEAP)') AS index_name,
                i.type_desc AS index_type,
                i.is_unique,
                i.is_primary_key,
                i.is_unique_constraint,
                i.is_disabled,
                i.fill_factor,
                i.has_filter,
                i.filter_definition,
                STUFF((
                    SELECT ', ' + c.name + CASE WHEN ic.is_descending_key = 1 THEN ' DESC' ELSE '' END
                    FROM sys.index_columns ic WITH (NOLOCK)
                    INNER JOIN sys.columns c WITH (NOLOCK) ON ic.object_id = c.object_id AND ic.column_id = c.column_id
                    WHERE ic.object_id = i.object_id AND ic.index_id = i.index_id AND ic.is_included_column = 0
                    ORDER BY ic.key_ordinal
                    FOR XML PATH(''), TYPE
                ).value('.', 'NVARCHAR(MAX)'), 1, 2, '') AS key_columns,
                STUFF((
                    SELECT ', ' + c.name
                    FROM sys.index_columns ic WITH (NOLOCK)
                    INNER JOIN sys.columns c WITH (NOLOCK) ON ic.object_id = c.object_id AND ic.column_id = c.column_id
                    WHERE ic.object_id = i.object_id AND ic.index_id = i.index_id AND ic.is_included_column = 1
                    ORDER BY ic.index_column_id
                    FOR XML PATH(''), TYPE
                ).value('.', 'NVARCHAR(MAX)'), 1, 2, '') AS included_columns
            FROM sys.indexes i WITH (NOLOCK)
            INNER JOIN sys.tables t WITH (NOLOCK) ON i.object_id = t.object_id
            INNER JOIN sys.schemas s WITH (NOLOCK) ON t.schema_id = s.schema_id
            WHERE t.is_ms_shipped = 0
            ORDER BY s.name, t.name, i.index_id
            """,
            os.path.join(DIRS["tables"], "05_indexes.csv"),
            error_bucket=audit_errors,
        )

        df_uq = try_query_csv(
            conn,
            """
            SELECT s.name AS schema_name, t.name AS table_name, kc.name AS constraint_name, c.name AS column_name, ic.key_ordinal AS position
            FROM sys.key_constraints kc WITH (NOLOCK)
            INNER JOIN sys.tables t WITH (NOLOCK) ON kc.parent_object_id = t.object_id
            INNER JOIN sys.schemas s WITH (NOLOCK) ON t.schema_id = s.schema_id
            INNER JOIN sys.index_columns ic WITH (NOLOCK) ON ic.object_id = kc.parent_object_id AND ic.index_id = kc.unique_index_id AND ic.is_included_column = 0
            INNER JOIN sys.columns c WITH (NOLOCK) ON c.object_id = ic.object_id AND c.column_id = ic.column_id
            WHERE kc.type = 'UQ' AND t.is_ms_shipped = 0
            ORDER BY s.name, t.name, kc.name, ic.key_ordinal
            """,
            os.path.join(DIRS["tables"], "06_unique_constraints.csv"),
            error_bucket=audit_errors,
        )

        df_ck = try_query_csv(
            conn,
            """
            SELECT s.name AS schema_name, t.name AS table_name, ck.name AS constraint_name, ck.is_disabled, ck.definition
            FROM sys.check_constraints ck WITH (NOLOCK)
            INNER JOIN sys.tables t WITH (NOLOCK) ON ck.parent_object_id = t.object_id
            INNER JOIN sys.schemas s WITH (NOLOCK) ON t.schema_id = s.schema_id
            WHERE t.is_ms_shipped = 0
            ORDER BY s.name, t.name, ck.name
            """,
            os.path.join(DIRS["tables"], "07_check_constraints.csv"),
            error_bucket=audit_errors,
        )

        try_query_csv(
            conn,
            """
            SELECT s.name AS schema_name, t.name AS table_name, c.name AS column_name, dc.name AS constraint_name, dc.definition
            FROM sys.default_constraints dc WITH (NOLOCK)
            INNER JOIN sys.tables t WITH (NOLOCK) ON dc.parent_object_id = t.object_id
            INNER JOIN sys.schemas s WITH (NOLOCK) ON t.schema_id = s.schema_id
            INNER JOIN sys.columns c WITH (NOLOCK) ON c.object_id = dc.parent_object_id AND c.column_id = dc.parent_column_id
            WHERE t.is_ms_shipped = 0
            ORDER BY s.name, t.name, c.column_id
            """,
            os.path.join(DIRS["tables"], "08_default_constraints.csv"),
            error_bucket=audit_errors,
        )

        try_query_csv(
            conn,
            """
            SELECT s.name AS schema_name, t.name AS type_name, st.name AS base_system_type, t.max_length, t.precision, t.scale, t.is_nullable, t.is_user_defined
            FROM sys.types t WITH (NOLOCK)
            LEFT JOIN sys.schemas s WITH (NOLOCK) ON t.schema_id = s.schema_id
            LEFT JOIN sys.types st WITH (NOLOCK) ON t.system_type_id = st.user_type_id
            ORDER BY t.is_user_defined DESC, t.name
            """,
            os.path.join(DIRS["tables"], "09_all_data_types.csv"),
            error_bucket=audit_errors,
        )

        df_deps = try_query_csv(
            conn,
            """
            SELECT
                OBJECT_SCHEMA_NAME(d.referencing_id) AS referencing_schema,
                OBJECT_NAME(d.referencing_id) AS referencing_object,
                o.type_desc AS referencing_type,
                d.referenced_server_name,
                d.referenced_database_name,
                d.referenced_schema_name,
                d.referenced_entity_name,
                ro.type_desc AS referenced_type_if_local,
                CASE WHEN d.referenced_id IS NULL AND d.referenced_database_name IS NULL THEN 1 ELSE 0 END AS is_unresolved_local
            FROM sys.sql_expression_dependencies d WITH (NOLOCK)
            LEFT JOIN sys.objects o WITH (NOLOCK) ON o.object_id = d.referencing_id
            LEFT JOIN sys.objects ro WITH (NOLOCK) ON ro.object_id = d.referenced_id
            ORDER BY referencing_object, referenced_entity_name
            """,
            os.path.join(DIRS["tables"], "10_sql_dependencies.csv"),
            error_bucket=audit_errors,
        )

        # ---------------------------------------------------------------------
        # [3/9] ENCRYPTION INVENTORY (Scans ALL binary/varbinary/image columns)
        # ---------------------------------------------------------------------
        print("[3/9] Auditing encrypted binary columns across active tables...")
        active_set = {(str(r["schema_name"]), str(r["table_name"])) for _, r in df_tables[df_tables["row_count"] > 0].iterrows()}
        bin_cols = df_cols[df_cols["data_type"].str.lower().isin(["binary", "varbinary", "image"])]
        enc_rows = []
        for _, r in bin_cols.iterrows():
            sc, tb, cn, dt = str(r["schema_name"]), str(r["table_name"]), str(r["column_name"]), str(r["data_type"]).lower()
            if (sc, tb) not in active_set:
                continue
            try:
                is_img = (dt == "image")
                dec_test_sql = (
                    "NULL AS dec_cp1256_ok, NULL AS dec_utf16_ok"
                    if is_img or is_sensitive_col(tb, cn)
                    else (
                        f"SUM(CASE WHEN CONVERT(VARBINARY(4), SUBSTRING({q(cn)}, 1, 4)) = 0x01000000 "
                        f"AND DECRYPTBYPASSPHRASE(CAST(:pp AS VARCHAR(100)), {q(cn)}) IS NOT NULL THEN 1 ELSE 0 END) AS dec_cp1256_ok, "
                        f"SUM(CASE WHEN CONVERT(VARBINARY(4), SUBSTRING({q(cn)}, 1, 4)) = 0x01000000 "
                        f"AND CAST(DECRYPTBYPASSPHRASE(CAST(:pp AS VARCHAR(100)), {q(cn)}) AS NVARCHAR(200)) IS NOT NULL THEN 1 ELSE 0 END) AS dec_utf16_ok"
                    )
                )
                stat_sql = f"""
                    SELECT
                        COUNT(*) AS total_rows,
                        SUM(CASE WHEN {q(cn)} IS NOT NULL THEN 1 ELSE 0 END) AS non_null_rows,
                        SUM(CASE WHEN {q(cn)} IS NOT NULL AND DATALENGTH({q(cn)}) >= 4 AND CONVERT(VARBINARY(4), SUBSTRING({q(cn)}, 1, 4)) = 0x01000000 THEN 1 ELSE 0 END) AS enc0100_rows,
                        MIN(CASE WHEN {q(cn)} IS NOT NULL THEN DATALENGTH({q(cn)}) END) AS min_bytes,
                        MAX(CASE WHEN {q(cn)} IS NOT NULL THEN DATALENGTH({q(cn)}) END) AS max_bytes,
                        {dec_test_sql}
                    FROM {q(sc)}.{q(tb)} WITH (NOLOCK)
                """
                sdf = safe_read_df(conn, stat_sql, {"pp": PASSPHRASE} if ":pp" in stat_sql else None)
                sr = sdf.iloc[0]
                enc_rows.append({
                    "schema_name": sc,
                    "table_name": tb,
                    "column_name": cn,
                    "data_type": dt,
                    "total_rows": sr["total_rows"],
                    "non_null_rows": sr["non_null_rows"],
                    "enc0100_rows": sr["enc0100_rows"],
                    "min_bytes": sr["min_bytes"],
                    "max_bytes": sr["max_bytes"],
                    "dec_cp1256_ok": "SKIPPED_SECRET_OR_IMAGE" if (is_img or is_sensitive_col(tb, cn)) else sr["dec_cp1256_ok"],
                    "dec_utf16_ok": "SKIPPED_SECRET_OR_IMAGE" if (is_img or is_sensitive_col(tb, cn)) else sr["dec_utf16_ok"],
                })
            except Exception as e:
                enc_rows.append({"schema_name": sc, "table_name": tb, "column_name": cn, "data_type": dt, "total_rows": f"ERR:{e}"})
        df_enc = pd.DataFrame(enc_rows)
        write_csv(df_enc, os.path.join(DIRS["audit"], "03_encryption_inventory.csv"))

        # ---------------------------------------------------------------------
        # [4/9] VIEWS (+ OUTPUT COLUMNS + ENCRYPTION FLAG)
        # ---------------------------------------------------------------------
        print("[4/9] Views and view output columns...")
        df_views = safe_read_df(
            conn,
            """
            SELECT
                s.name AS schema_name,
                v.name AS view_name,
                v.create_date,
                v.modify_date,
                ISNULL(OBJECTPROPERTY(v.object_id, 'IsEncrypted'), 0) AS is_encrypted,
                sm.uses_ansi_nulls,
                sm.uses_quoted_identifier,
                (SELECT COUNT(*) FROM sys.columns vc WITH (NOLOCK) WHERE vc.object_id = v.object_id) AS column_count,
                sm.definition AS view_definition
            FROM sys.views v WITH (NOLOCK)
            INNER JOIN sys.schemas s WITH (NOLOCK) ON v.schema_id = s.schema_id
            LEFT JOIN sys.sql_modules sm WITH (NOLOCK) ON v.object_id = sm.object_id
            WHERE v.is_ms_shipped = 0
            ORDER BY s.name, v.name
            """,
        )
        write_csv(df_views.drop(columns=["view_definition"]), os.path.join(DIRS["views"], "01_views_metadata.csv"))
        try_query_csv(
            conn,
            """
            SELECT s.name AS schema_name, v.name AS view_name, c.column_id, c.name AS column_name, tp.name AS data_type, c.max_length, c.precision, c.scale, c.is_nullable
            FROM sys.views v WITH (NOLOCK)
            INNER JOIN sys.schemas s WITH (NOLOCK) ON v.schema_id = s.schema_id
            INNER JOIN sys.columns c WITH (NOLOCK) ON v.object_id = c.object_id
            INNER JOIN sys.types tp WITH (NOLOCK) ON c.user_type_id = tp.user_type_id
            WHERE v.is_ms_shipped = 0
            ORDER BY s.name, v.name, c.column_id
            """,
            os.path.join(DIRS["views"], "02_views_columns.csv"),
            error_bucket=audit_errors,
        )
        with open(os.path.join(DIRS["views"], "all_views_definitions.sql"), "w", encoding="utf-8") as f:
            f.write("-- GENIUS DATABASE: ALL VIEWS DEFINITIONS (POST-DEC-2026)\n\n")
            for _, r in df_views.iterrows():
                f.write(f"-- VIEW: [{r['schema_name']}].[{r['view_name']}]\n")
                f.write(f"-- Modified: {r['modify_date']} | IsEncrypted: {r['is_encrypted']}\n")
                defn = r["view_definition"]
                f.write(clean_str(defn).strip() if pd.notna(defn) else ("-- WITH ENCRYPTION (definition hidden)" if r["is_encrypted"] else "-- No definition available"))
                f.write("\nGO\n\n" + "-" * 70 + "\n\n")

        # ---------------------------------------------------------------------
        # [5/9] STORED PROCEDURES
        # ---------------------------------------------------------------------
        print("[5/9] Stored procedures and parameters...")
        df_procs = safe_read_df(
            conn,
            """
            SELECT
                s.name AS schema_name,
                p.name AS procedure_name,
                p.create_date,
                p.modify_date,
                ISNULL(OBJECTPROPERTY(p.object_id, 'IsEncrypted'), 0) AS is_encrypted,
                sm.definition AS procedure_definition
            FROM sys.procedures p WITH (NOLOCK)
            INNER JOIN sys.schemas s WITH (NOLOCK) ON p.schema_id = s.schema_id
            LEFT JOIN sys.sql_modules sm WITH (NOLOCK) ON p.object_id = sm.object_id
            WHERE p.is_ms_shipped = 0
            ORDER BY s.name, p.name
            """,
        )
        write_csv(df_procs.drop(columns=["procedure_definition"]), os.path.join(DIRS["procs"], "01_procedures_metadata.csv"))
        try_query_csv(
            conn,
            """
            SELECT s.name AS schema_name, p.name AS procedure_name, pr.parameter_id, pr.name AS parameter_name, t.name AS data_type, pr.max_length, pr.precision, pr.scale, pr.is_output, pr.has_default_value
            FROM sys.parameters pr WITH (NOLOCK)
            INNER JOIN sys.procedures p WITH (NOLOCK) ON pr.object_id = p.object_id
            INNER JOIN sys.schemas s WITH (NOLOCK) ON p.schema_id = s.schema_id
            INNER JOIN sys.types t WITH (NOLOCK) ON pr.user_type_id = t.user_type_id
            WHERE p.is_ms_shipped = 0
            ORDER BY s.name, p.name, pr.parameter_id
            """,
            os.path.join(DIRS["procs"], "02_procedures_parameters.csv"),
            error_bucket=audit_errors,
        )
        with open(os.path.join(DIRS["procs"], "all_procedures_definitions.sql"), "w", encoding="utf-8") as f:
            f.write("-- GENIUS DATABASE: ALL STORED PROCEDURES DEFINITIONS (POST-DEC-2026)\n\n")
            for _, r in df_procs.iterrows():
                f.write(f"-- PROCEDURE: [{r['schema_name']}].[{r['procedure_name']}]\n")
                f.write(f"-- Modified: {r['modify_date']} | IsEncrypted: {r['is_encrypted']}\n")
                defn = r["procedure_definition"]
                f.write(clean_str(defn).strip() if pd.notna(defn) else ("-- WITH ENCRYPTION (definition hidden)" if r["is_encrypted"] else "-- No definition available"))
                f.write("\nGO\n\n" + "-" * 70 + "\n\n")

        # ---------------------------------------------------------------------
        # [6/9] FUNCTIONS (NEW — SCALAR, INLINE TVF, MULTI-STATEMENT TVF, CLR)
        # ---------------------------------------------------------------------
        print("[6/9] Scalar & table-valued functions...")
        df_funcs = safe_read_df(
            conn,
            """
            SELECT
                s.name AS schema_name,
                o.name AS function_name,
                o.type AS type_code,
                o.type_desc,
                o.create_date,
                o.modify_date,
                ISNULL(OBJECTPROPERTY(o.object_id, 'IsEncrypted'), 0) AS is_encrypted,
                rt.name AS return_data_type,
                rp.max_length AS return_max_length,
                sm.definition AS function_definition
            FROM sys.objects o WITH (NOLOCK)
            INNER JOIN sys.schemas s WITH (NOLOCK) ON o.schema_id = s.schema_id
            LEFT JOIN sys.sql_modules sm WITH (NOLOCK) ON o.object_id = sm.object_id
            LEFT JOIN sys.parameters rp WITH (NOLOCK) ON rp.object_id = o.object_id AND rp.parameter_id = 0
            LEFT JOIN sys.types rt WITH (NOLOCK) ON rt.user_type_id = rp.user_type_id
            WHERE o.is_ms_shipped = 0 AND o.type IN ('FN', 'IF', 'TF', 'FS', 'FT')
            ORDER BY s.name, o.name
            """,
        )
        write_csv(df_funcs.drop(columns=["function_definition"]), os.path.join(DIRS["funcs"], "01_functions_metadata.csv"))
        try_query_csv(
            conn,
            """
            SELECT s.name AS schema_name, o.name AS function_name, o.type AS type_code, pr.parameter_id, pr.name AS parameter_name, t.name AS data_type, pr.max_length, pr.precision, pr.scale, pr.is_output
            FROM sys.parameters pr WITH (NOLOCK)
            INNER JOIN sys.objects o WITH (NOLOCK) ON pr.object_id = o.object_id
            INNER JOIN sys.schemas s WITH (NOLOCK) ON o.schema_id = s.schema_id
            INNER JOIN sys.types t WITH (NOLOCK) ON pr.user_type_id = t.user_type_id
            WHERE o.is_ms_shipped = 0 AND o.type IN ('FN', 'IF', 'TF', 'FS', 'FT')
            ORDER BY s.name, o.name, pr.parameter_id
            """,
            os.path.join(DIRS["funcs"], "02_functions_parameters.csv"),
            error_bucket=audit_errors,
        )
        with open(os.path.join(DIRS["funcs"], "all_functions_definitions.sql"), "w", encoding="utf-8") as f:
            f.write("-- GENIUS DATABASE: ALL FUNCTIONS DEFINITIONS (POST-DEC-2026)\n\n")
            for _, r in df_funcs.iterrows():
                f.write(f"-- FUNCTION: [{r['schema_name']}].[{r['function_name']}] ({r['type_desc']})\n")
                f.write(f"-- Modified: {r['modify_date']} | IsEncrypted: {r['is_encrypted']} | Returns: {r['return_data_type']}\n")
                defn = r["function_definition"]
                f.write(clean_str(defn).strip() if pd.notna(defn) else ("-- WITH ENCRYPTION (definition hidden)" if r["is_encrypted"] else "-- No definition available"))
                f.write("\nGO\n\n" + "-" * 70 + "\n\n")

        # ---------------------------------------------------------------------
        # [7/9] TRIGGERS (TABLE + DATABASE DDL + EVENTS + ENCRYPTION FLAG)
        # ---------------------------------------------------------------------
        print("[7/9] Triggers and DML/DDL events...")
        df_triggers = safe_read_df(
            conn,
            """
            SELECT
                tr.parent_class_desc,
                CASE WHEN tr.parent_class = 0 THEN '(DATABASE)' ELSE s.name END AS parent_schema,
                CASE WHEN tr.parent_class = 0 THEN DB_NAME() ELSE OBJECT_NAME(tr.parent_id) END AS parent_table_or_view,
                tr.name AS trigger_name,
                tr.is_disabled,
                tr.is_instead_of_trigger,
                ISNULL(OBJECTPROPERTY(tr.object_id, 'IsEncrypted'), 0) AS is_encrypted,
                STUFF((
                    SELECT ', ' + te.type_desc
                    FROM sys.trigger_events te WITH (NOLOCK)
                    WHERE te.object_id = tr.object_id
                    ORDER BY te.type_desc
                    FOR XML PATH(''), TYPE
                ).value('.', 'NVARCHAR(MAX)'), 1, 2, '') AS trigger_events,
                tr.create_date,
                tr.modify_date,
                sm.definition AS trigger_definition
            FROM sys.triggers tr WITH (NOLOCK)
            LEFT JOIN sys.objects o WITH (NOLOCK) ON tr.parent_id = o.object_id AND tr.parent_class = 1
            LEFT JOIN sys.schemas s WITH (NOLOCK) ON o.schema_id = s.schema_id
            LEFT JOIN sys.sql_modules sm WITH (NOLOCK) ON tr.object_id = sm.object_id
            WHERE tr.is_ms_shipped = 0
            ORDER BY parent_table_or_view, tr.name
            """,
        )
        write_csv(df_triggers.drop(columns=["trigger_definition"]), os.path.join(DIRS["triggers"], "01_triggers_metadata.csv"))
        with open(os.path.join(DIRS["triggers"], "all_triggers_definitions.sql"), "w", encoding="utf-8") as f:
            f.write("-- GENIUS DATABASE: ALL TRIGGERS DEFINITIONS (POST-DEC-2026)\n\n")
            for _, r in df_triggers.iterrows():
                f.write(f"-- TRIGGER: [{r['trigger_name']}] ON [{r['parent_schema']}].[{r['parent_table_or_view']}] ({r['parent_class_desc']})\n")
                f.write(f"-- Events: {r['trigger_events']} | Disabled: {r['is_disabled']} | InsteadOf: {r['is_instead_of_trigger']} | IsEncrypted: {r['is_encrypted']}\n")
                defn = r["trigger_definition"]
                f.write(clean_str(defn).strip() if pd.notna(defn) else ("-- WITH ENCRYPTION (definition hidden)" if r["is_encrypted"] else "-- No definition available"))
                f.write("\nGO\n\n" + "-" * 70 + "\n\n")

        # ---------------------------------------------------------------------
        # [8/9] SMART SAMPLING (FIRST 10 + LATEST 10) & FULL REFERENCE TABLES
        # ---------------------------------------------------------------------
        print("[8/9] Sampling active tables (first10 + latest10) & full reference tables...")
        cols_by_table = {k: g for k, g in df_cols.groupby(["schema_name", "table_name"])}
        pks_by_table = {k: g.sort_values("position")["column_name"].tolist() for k, g in df_pk.groupby(["schema_name", "table_name"])} if not df_pk.empty else {}

        active_summary = []
        empty_summary = []
        first_txt_path = os.path.join(DIRS["samples_root"], "all_used_samples_first10.txt")
        latest_txt_path = os.path.join(DIRS["samples_root"], "all_used_samples_latest10.txt")

        with open(first_txt_path, "w", encoding="utf-8") as ff, open(latest_txt_path, "w", encoding="utf-8") as fl:
            ff.write("GENIUS DATABASE ACTIVE TABLE SAMPLES — FIRST 10 (CHRONOLOGICAL/PK ASC)\n" + "=" * 75 + "\n\n")
            fl.write("GENIUS DATABASE ACTIVE TABLE SAMPLES — LATEST 10 (MOST RECENT DESC)\n" + "=" * 75 + "\n\n")

            for _, r in df_tables.iterrows():
                sc, tb, rc = str(r["schema_name"]), str(r["table_name"]), int(r["row_count"])
                if rc == 0:
                    empty_summary.append({"schema_name": sc, "table_name": tb, "row_count": 0})
                    continue

                tcols = cols_by_table.get((sc, tb), pd.DataFrame())
                pks = pks_by_table.get((sc, tb), [])
                ord_asc, ord_desc, ord_reason = choose_order_expr(tcols, pks)
                active_summary.append({"schema_name": sc, "table_name": tb, "row_count": rc, "order_key": ord_reason})

                try:
                    sql_f, params_f = build_sample_select(sc, tb, tcols, ord_asc)
                    df_f = sanitize_dataframe(safe_read_df(conn, sql_f, params_f), tb)
                    write_csv(df_f, os.path.join(DIRS["samples_first"], f"{tb}_first10.csv"))
                    ff.write(f"TABLE: [{sc}].[{tb}] | ROWS: {rc:,} | ORDER: {ord_reason}\n" + "-" * 75 + "\n")
                    ff.write(truncate_for_txt(df_f, 100).to_string(index=False) + "\n\n")
                except Exception as e:
                    audit_errors.append({"section": f"first10:{tb}", "error": str(e)})

                if rc > SAMPLE_LIMIT and ord_desc:
                    try:
                        sql_l, params_l = build_sample_select(sc, tb, tcols, ord_desc)
                        df_l = sanitize_dataframe(safe_read_df(conn, sql_l, params_l), tb)
                        write_csv(df_l, os.path.join(DIRS["samples_latest"], f"{tb}_latest10.csv"))
                        fl.write(f"TABLE: [{sc}].[{tb}] | ROWS: {rc:,} | ORDER: {ord_reason} DESC\n" + "-" * 75 + "\n")
                        fl.write(truncate_for_txt(df_l, 100).to_string(index=False) + "\n\n")
                    except Exception as e:
                        audit_errors.append({"section": f"latest10:{tb}", "error": str(e)})

                # Full export for small reference tables + explicit core dimension tables
                if (rc <= FULL_REF_MAX_ROWS) or (tb in EXTRA_FULL_EXPORT_TABLES):
                    try:
                        if tb.lower() in ("controls", "user_controls"):
                            # Export ALL rows WITH decrypted labels
                            t_cols_low = {str(c).lower(): str(c) for c in tcols["column_name"].tolist()}
                            parts = []
                            for _, cr in tcols.iterrows():
                                cn = str(cr["column_name"])
                                if cn.lower() in ("c_text_ar", "c_form", "c_text_page_en"):
                                    parts.append(
                                        f"CASE WHEN SUBSTRING(t.{q(cn)}, 1, 4) = 0x01000000 "
                                        f"THEN CAST(DECRYPTBYPASSPHRASE(CAST(:pp AS VARCHAR(100)), t.{q(cn)}) AS NVARCHAR(200)) "
                                        f"ELSE NULL END AS {q(cn + '_dec')}"
                                    )
                                else:
                                    parts.append(f"t.{q(cn)}")
                            full_df = safe_read_df(conn, f"SELECT {', '.join(parts)} FROM {q(sc)}.{q(tb)} t WITH (NOLOCK)", {"pp": PASSPHRASE})
                            full_df = sanitize_dataframe(full_df, tb)
                            if tb.lower() == "user_controls":
                                # Join Users & Employee safely in pandas (no raw SQL type coercion risk)
                                u_df = safe_read_df(conn, "SELECT usr_e_id, usr_name, usr_active FROM dbo.Users WITH (NOLOCK)")
                                e_df = safe_read_df(conn, "SELECT e_id, e_Name, e_active FROM dbo.Employee WITH (NOLOCK)")
                                full_df["_uid"] = pd.to_numeric(full_df["c_usr_id"], errors="coerce")
                                u_df["_uid"] = pd.to_numeric(u_df["usr_e_id"], errors="coerce")
                                e_df["_uid"] = pd.to_numeric(e_df["e_id"], errors="coerce")
                                full_df = full_df.merge(u_df[["_uid", "usr_name", "usr_active"]], on="_uid", how="left")
                                full_df = full_df.merge(e_df[["_uid", "e_Name", "e_active"]], on="_uid", how="left")
                                full_df = full_df.drop(columns=["_uid"])
                        else:
                            full_df = sanitize_dataframe(safe_read_df(conn, f"SELECT * FROM {q(sc)}.{q(tb)} WITH (NOLOCK)"), tb)
                        write_csv(full_df, os.path.join(DIRS["refs"], f"{tb}.csv"))
                    except Exception as e:
                        audit_errors.append({"section": f"full_ref:{tb}", "error": str(e)})

        write_csv(pd.DataFrame(active_summary), os.path.join(DIRS["samples_root"], "active_tables_list.csv"))
        write_csv(pd.DataFrame(empty_summary), os.path.join(DIRS["samples_root"], "unused_empty_tables_list.csv"))

        # ---------------------------------------------------------------------
        # [9/9] POST-DEC-2026 UPGRADE AUDIT, DOMAIN PROBES & BASELINE DIFF
        # ---------------------------------------------------------------------
        print("[9/9] Running post-Dec-2026 audit probes & building summaries...")

        # 9.1 Version & Upgrade Timeline
        df_ver = try_query_csv(
            conn,
            f"""
            SELECT 'F_Auto_Doc_h' AS src, CAST(fah_ePlus_version AS VARCHAR(100)) AS ver, COUNT(*) AS cnt, MIN(sec_insert_date) AS min_dt, MAX(sec_insert_date) AS max_dt
            FROM dbo.F_Auto_Doc_h WITH (NOLOCK) GROUP BY fah_ePlus_version
            UNION ALL
            SELECT 'sales_trans_payment', CAST(stp_version AS VARCHAR(100)), COUNT(*), MIN(stp_insert_date), MAX(stp_insert_date)
            FROM dbo.sales_trans_payment WITH (NOLOCK) GROUP BY stp_version
            UNION ALL
            SELECT 'sales_return_payment', CAST(srp_version AS VARCHAR(100)), COUNT(*), MIN(srp_insert_date), MAX(srp_insert_date)
            FROM dbo.sales_return_payment WITH (NOLOCK) GROUP BY srp_version
            UNION ALL
            SELECT 'log_users', CAST(prog_ver AS VARCHAR(100)), COUNT(*), MIN(lg_begin_tm), MAX(lg_begin_tm)
            FROM dbo.log_users WITH (NOLOCK) GROUP BY prog_ver
            UNION ALL
            SELECT 'watch_qty_chng', CAST(prog_nm AS VARCHAR(100)), COUNT(*), MIN(insert_dt), MAX(insert_dt)
            FROM dbo.watch_qty_chng WITH (NOLOCK) GROUP BY prog_nm
            ORDER BY src, min_dt
            """,
            os.path.join(DIRS["audit"], "01_version_and_upgrade_timeline.csv"),
            error_bucket=audit_errors,
        )

        # 9.2 Upgrade Scripts Audit (Dec 2026 delta + errors + yearly counts)
        try_query_csv(
            conn,
            """
            SELECT sc_id, sc_user, sc_type, sc_note, sec_insert_date, sc_error, sc_text
            FROM dbo.scripts WITH (NOLOCK)
            WHERE sec_insert_date >= :cutoff OR sc_id >= :min_id
            ORDER BY sc_id
            """,
            os.path.join(DIRS["audit"], "02_dec2026_scripts_audit.csv"),
            sql_params={"cutoff": RECENT_SCRIPTS_CUTOFF, "min_id": RECENT_SCRIPTS_MIN_ID},
            error_bucket=audit_errors,
        )
        df_failed_scripts = try_query_csv(
            conn,
            """
            SELECT sc_id, sc_user, sc_type, sc_note, sec_insert_date, sc_error, LEFT(sc_text, 500) AS sc_text_preview
            FROM dbo.scripts WITH (NOLOCK)
            WHERE sc_error IS NOT NULL AND LTRIM(RTRIM(sc_error)) <> ''
            ORDER BY sc_id
            """,
            os.path.join(DIRS["audit"], "02b_failed_scripts.csv"),
            error_bucket=audit_errors,
        )
        try_query_csv(
            conn,
            """
            SELECT YEAR(sec_insert_date) AS yr, sc_type, COUNT(*) AS cnt, MIN(sc_id) AS min_id, MAX(sc_id) AS max_id
            FROM dbo.scripts WITH (NOLOCK)
            GROUP BY YEAR(sec_insert_date), sc_type
            ORDER BY yr, sc_type
            """,
            os.path.join(DIRS["audit"], "02c_scripts_yearly_summary.csv"),
            error_bucket=audit_errors,
        )

        # 9.3 Controls & User_Controls Bitmask Width Audit (char(5) -> char(6)!)
        df_ctrl_mask = try_query_csv(
            conn,
            """
            SELECT 'Controls.c_controls' AS src, DATALENGTH(c_controls) AS byte_len, LEN(ISNULL(c_controls,'')) AS trim_len, c_controls AS pattern, COUNT(*) AS cnt
            FROM dbo.Controls WITH (NOLOCK) GROUP BY DATALENGTH(c_controls), LEN(ISNULL(c_controls,'')), c_controls
            UNION ALL
            SELECT 'User_Controls.c_controls', DATALENGTH(c_controls), LEN(ISNULL(c_controls,'')), c_controls, COUNT(*)
            FROM dbo.User_Controls WITH (NOLOCK) GROUP BY DATALENGTH(c_controls), LEN(ISNULL(c_controls,'')), c_controls
            UNION ALL
            SELECT 'User_Controls.c_allowed_controls', DATALENGTH(c_allowed_controls), LEN(ISNULL(c_allowed_controls,'')), c_allowed_controls, COUNT(*)
            FROM dbo.User_Controls WITH (NOLOCK) GROUP BY DATALENGTH(c_allowed_controls), LEN(ISNULL(c_allowed_controls,'')), c_allowed_controls
            ORDER BY src, cnt DESC
            """,
            os.path.join(DIRS["audit"], "04_controls_bitmask_audit.csv"),
            error_bucket=audit_errors,
        )
        try:
            uc_df = safe_read_df(
                conn,
                """
                SELECT c_usr_id, COUNT(*) AS total_controls,
                       SUM(CASE WHEN c_checked = 1 THEN 1 ELSE 0 END) AS checked_controls,
                       SUM(CASE WHEN c_visible = 1 THEN 1 ELSE 0 END) AS visible_controls
                FROM dbo.User_Controls WITH (NOLOCK)
                GROUP BY c_usr_id
                ORDER BY checked_controls DESC, c_usr_id
                """,
            )
            u_df = safe_read_df(conn, "SELECT usr_e_id, usr_name, usr_active FROM dbo.Users WITH (NOLOCK)")
            e_df = safe_read_df(conn, "SELECT e_id, e_Name, e_active FROM dbo.Employee WITH (NOLOCK)")
            uc_df["_uid"] = pd.to_numeric(uc_df["c_usr_id"], errors="coerce")
            u_df["_uid"] = pd.to_numeric(u_df["usr_e_id"], errors="coerce")
            e_df["_uid"] = pd.to_numeric(e_df["e_id"], errors="coerce")
            uc_sum = uc_df.merge(u_df[["_uid", "usr_name", "usr_active"]], on="_uid", how="left").merge(e_df[["_uid", "e_Name", "e_active"]], on="_uid", how="left").drop(columns=["_uid"])
            write_csv(uc_sum, os.path.join(DIRS["audit"], "04b_user_controls_summary.csv"))
        except Exception as e:
            audit_errors.append({"section": "04b_user_controls_summary", "error": str(e)})

        # 9.4 F_Transaction_Header Full Taxonomy
        df_ftax = try_query_csv(
            conn,
            """
            SELECT
                fh_trans_type, fh_trans_type2, fh_from_type, fh_to_type, fh_form_type,
                COUNT(*) AS tx_count,
                CAST(SUM(ISNULL(fh_value, 0)) AS DECIMAL(18,2)) AS total_value,
                CAST(MAX(ISNULL(fh_value, 0)) AS DECIMAL(18,2)) AS max_single_value,
                MIN(sec_insert_date) AS min_dt,
                MAX(sec_insert_date) AS max_dt,
                MAX(LEFT(ISNULL(fh_notes, ''), 80)) AS sample_note
            FROM dbo.F_Transaction_Header WITH (NOLOCK)
            GROUP BY fh_trans_type, fh_trans_type2, fh_from_type, fh_to_type, fh_form_type
            ORDER BY tx_count DESC
            """,
            os.path.join(DIRS["audit"], "06_f_transaction_taxonomy.csv"),
            error_bucket=audit_errors,
        )

        # 9.5 Active GL Account Usage
        try_query_csv(
            conn,
            """
            WITH gl_side AS (
                SELECT fad_D_Account_id AS ac_id, 'DEBIT' AS side, fad_value AS val, sec_insert_date AS dt FROM dbo.F_Auto_Doc_d WITH (NOLOCK)
                UNION ALL
                SELECT fad_C_Account_id, 'CREDIT', fad_value, sec_insert_date FROM dbo.F_Auto_Doc_d WITH (NOLOCK)
            )
            SELECT
                g.ac_id, ac.ac_code, ac.ac_name_ar, ac.ac_name_en, ac.ac_type,
                SUM(CASE WHEN g.side = 'DEBIT' THEN 1 ELSE 0 END) AS debit_cnt,
                CAST(SUM(CASE WHEN g.side = 'DEBIT' THEN g.val ELSE 0 END) AS DECIMAL(18,2)) AS debit_total,
                SUM(CASE WHEN g.side = 'CREDIT' THEN 1 ELSE 0 END) AS credit_cnt,
                CAST(SUM(CASE WHEN g.side = 'CREDIT' THEN g.val ELSE 0 END) AS DECIMAL(18,2)) AS credit_total,
                MIN(g.dt) AS min_dt,
                MAX(g.dt) AS max_dt
            FROM gl_side g
            LEFT JOIN dbo.F_Account_Chart ac WITH (NOLOCK) ON ac.ac_id = g.ac_id
            GROUP BY g.ac_id, ac.ac_code, ac.ac_name_ar, ac.ac_name_en, ac.ac_type
            ORDER BY (SUM(CASE WHEN g.side='DEBIT' THEN g.val ELSE 0 END) + SUM(CASE WHEN g.side='CREDIT' THEN g.val ELSE 0 END)) DESC
            """,
            os.path.join(DIRS["audit"], "07_gl_account_usage.csv"),
            error_bucket=audit_errors,
        )

        # 9.6 Active Other_Expenses Usage
        try_query_csv(
            conn,
            """
            SELECT
                f.fh_trans_type, f.fh_trans_type2, f.fh_to_id AS oe_id,
                oe.oe_name_ar, oe.oe_active, oe.oe_ac_id,
                COUNT(*) AS tx_count,
                CAST(SUM(ISNULL(f.fh_value, 0)) AS DECIMAL(18,2)) AS total_value,
                MIN(f.sec_insert_date) AS min_dt,
                MAX(f.sec_insert_date) AS max_dt
            FROM dbo.F_Transaction_Header f WITH (NOLOCK)
            LEFT JOIN dbo.Other_Expenses oe WITH (NOLOCK) ON oe.oe_id = f.fh_to_id
            WHERE f.fh_to_type = '5'
            GROUP BY f.fh_trans_type, f.fh_trans_type2, f.fh_to_id, oe.oe_name_ar, oe.oe_active, oe.oe_ac_id
            ORDER BY total_value DESC
            """,
            os.path.join(DIRS["audit"], "08_other_expenses_usage.csv"),
            error_bucket=audit_errors,
        )

        # 9.7 Shift_Changes Cash Variance & Visa Audit by Year
        df_shift = try_query_csv(
            conn,
            """
            SELECT
                YEAR(sec_insert_date) AS yr,
                COUNT(*) AS total_shifts,
                SUM(CASE WHEN ISNULL(sc_act_cash,0) = 0 AND ISNULL(sc_trans_value,0) > 0 THEN 1 ELSE 0 END) AS uncounted_quick_close,
                SUM(CASE WHEN ABS(ISNULL(sc_act_cash,0) - ISNULL(sc_curr_cash,0)) < 0.05 THEN 1 ELSE 0 END) AS match_act_eq_curr,
                SUM(CASE WHEN ABS((ISNULL(sc_act_cash,0) + ISNULL(sc_start_cash,0)) - ISNULL(sc_curr_cash,0)) < 0.05 THEN 1 ELSE 0 END) AS match_act_plus_start_eq_curr,
                SUM(CASE WHEN ABS(ISNULL(sc_act_credit,0) - ISNULL(sc_curr_credit,0)) >= 0.05 THEN 1 ELSE 0 END) AS visa_amt_mismatch,
                SUM(CASE WHEN ISNULL(sc_visa_act_count,0) <> ISNULL(sc_visa_curr_count,0) THEN 1 ELSE 0 END) AS visa_cnt_mismatch,
                MIN(sec_insert_date) AS min_dt,
                MAX(sec_insert_date) AS max_dt
            FROM dbo.Shift_Changes WITH (NOLOCK)
            GROUP BY YEAR(sec_insert_date)
            ORDER BY yr
            """,
            os.path.join(DIRS["audit"], "09_shift_variance_mode_audit.csv"),
            error_bucket=audit_errors,
        )

        # 9.8 Core Domain Health Checks
        hc_rows = []
        def add_hc(section, sql):
            try:
                df = safe_read_df(conn, sql)
                for _, rr in df.iterrows():
                    hc_rows.append({
                        "section": section,
                        "metric": str(rr.iloc[0]) if len(rr) > 0 else "",
                        "value_1": rr.iloc[1] if len(rr) > 1 else None,
                        "value_2": rr.iloc[2] if len(rr) > 2 else None,
                        "value_3": rr.iloc[3] if len(rr) > 3 else None,
                        "details": str(rr.iloc[4]) if len(rr) > 4 else "",
                    })
            except Exception as e:
                hc_rows.append({"section": section, "metric": "ERROR", "value_1": None, "value_2": None, "value_3": None, "details": str(e)})

        add_hc("TIMELINE", """
            SELECT 'Stock_Open' AS m, COUNT(*), MIN(sec_insert_date), MAX(sec_insert_date), '' FROM dbo.Stock_Open WITH (NOLOCK)
            UNION ALL SELECT 'pur_trans_h', COUNT(*), MIN(sec_insert_date), MAX(sec_insert_date), '' FROM dbo.pur_trans_h WITH (NOLOCK)
            UNION ALL SELECT 'sales_trans_h', COUNT(*), MIN(sec_insert_date), MAX(sec_insert_date), '' FROM dbo.sales_trans_h WITH (NOLOCK)
            UNION ALL SELECT 'sales_return', COUNT(*), MIN(sec_insert_date), MAX(sec_insert_date), '' FROM dbo.sales_return WITH (NOLOCK)
            UNION ALL SELECT 'Shift_Changes', COUNT(*), MIN(sec_insert_date), MAX(sec_insert_date), '' FROM dbo.Shift_Changes WITH (NOLOCK)
            UNION ALL SELECT 'F_Transaction_Header', COUNT(*), MIN(sec_insert_date), MAX(sec_insert_date), '' FROM dbo.F_Transaction_Header WITH (NOLOCK)
            UNION ALL SELECT 'ICS_Month_Close', COUNT(*), MIN(sec_insert_date), MAX(sec_insert_date), '' FROM dbo.ICS_Month_Close WITH (NOLOCK)
            UNION ALL SELECT 'F_Auto_Doc_h', COUNT(*), MIN(sec_insert_date), MAX(sec_insert_date), '' FROM dbo.F_Auto_Doc_h WITH (NOLOCK)
            UNION ALL SELECT 'Item_back_h', COUNT(*), MIN(sec_insert_date), MAX(sec_insert_date), '' FROM dbo.Item_back_h WITH (NOLOCK)
            UNION ALL SELECT 'Inventory_h', COUNT(*), MIN(sec_insert_date), MAX(sec_insert_date), '' FROM dbo.Inventory_h WITH (NOLOCK)
            UNION ALL SELECT 'Store_Trans_h', COUNT(*), MIN(sec_insert_date), MAX(sec_insert_date), '' FROM dbo.Store_Trans_h WITH (NOLOCK)
            UNION ALL SELECT 'F_Notices', COUNT(*), MIN(sec_insert_date), MAX(sec_insert_date), '' FROM dbo.F_Notices WITH (NOLOCK)
            UNION ALL SELECT 'Item_Catalog_del', COUNT(*), MIN(del_time), MAX(del_time), '' FROM dbo.Item_Catalog_del WITH (NOLOCK)
        """)
        add_hc("STORE_SPLIT_STOCK", """
            SELECT 'sto=' + ISNULL(CAST(ics.sto_id AS VARCHAR(20)),'NULL'),
                   COUNT(*),
                   SUM(CASE WHEN ics.itm_qty > 0 THEN 1 ELSE 0 END),
                   CAST(SUM(CASE WHEN ics.itm_qty > 0 THEN (ics.itm_qty / NULLIF(ISNULL(ic.itm_unit1_unit3,1),0)) * ics.pharm_price ELSE 0 END) AS DECIMAL(18,2)),
                   'rows | in_stock_batches | box_qty*moving_avg_pharm_price'
            FROM dbo.Item_Class_Store ics WITH (NOLOCK)
            LEFT JOIN dbo.Item_Catalog ic WITH (NOLOCK) ON ic.itm_id = ics.itm_id
            GROUP BY ics.sto_id
        """)
        add_hc("ICS_VS_IC_DIFF", """
            SELECT 'ICS_without_IC', COUNT(*), NULL, NULL, 'rows in Item_Class_Store missing from Item_Class'
            FROM dbo.Item_Class_Store ics WITH (NOLOCK)
            LEFT JOIN dbo.Item_Class ic WITH (NOLOCK) ON ic.stock_id = ics.sto_id AND ic.itm_id = ics.itm_id AND ic.c_id = ics.c_id
            WHERE ic.c_id IS NULL
            UNION ALL
            SELECT 'IC_without_ICS', COUNT(*), NULL, NULL, 'rows in Item_Class missing from Item_Class_Store'
            FROM dbo.Item_Class ic WITH (NOLOCK)
            LEFT JOIN dbo.Item_Class_Store ics WITH (NOLOCK) ON ics.sto_id = ic.stock_id AND ics.itm_id = ic.itm_id AND ics.c_id = ic.c_id
            WHERE ics.c_id IS NULL
        """)
        add_hc("SALES_BILL_TYP_AND_STATUS", """
            SELECT 'sto=' + CAST(sto_id AS VARCHAR(10)) + '|typ=' + ISNULL(CAST(bill_typ AS VARCHAR(10)),'NULL') + '|flg=' + ISNULL(sth_flag,'NULL'),
                   COUNT(*),
                   CAST(SUM(CASE WHEN sth_id <> 140062 THEN ISNULL(total_bill_after_disc,0) ELSE 0 END) AS DECIMAL(18,2)),
                   SUM(CASE WHEN ISNULL(total_bill,0) = 0 THEN 1 ELSE 0 END),
                   'bills | sum_excl_140062 | zero_total_bill_cnt'
            FROM dbo.sales_trans_h WITH (NOLOCK)
            GROUP BY sto_id, bill_typ, sth_flag
        """)
        add_hc("SALES_PAYMENTS", """
            SELECT 'stp_pt_id=' + CAST(stp_pt_id AS VARCHAR(10)) + '|fcs=' + CAST(stp_fcs_id AS VARCHAR(10)),
                   COUNT(*),
                   CAST(SUM(ISNULL(stp_value,0)) AS DECIMAL(18,2)),
                   MAX(stp_value),
                   'cnt | total | max_val'
            FROM dbo.sales_trans_payment WITH (NOLOCK)
            GROUP BY stp_pt_id, stp_fcs_id
            UNION ALL
            SELECT 'srp_pt_id=' + CAST(srp_pt_id AS VARCHAR(10)) + '|fcs=' + CAST(srp_fcs_id AS VARCHAR(10)),
                   COUNT(*),
                   CAST(SUM(ISNULL(srp_value,0)) AS DECIMAL(18,2)),
                   MIN(srp_value),
                   'return_cnt | total | min_val'
            FROM dbo.sales_return_payment WITH (NOLOCK)
            GROUP BY srp_pt_id, srp_fcs_id
        """)
        add_hc("PURCHASES_SPLIT", """
            SELECT 'sto=' + CAST(sto_id AS VARCHAR(10)) + '|status=' + ISNULL(CAST(bill_status AS VARCHAR(10)),'NULL') + '|sell_back=' + ISNULL(CAST(pth_sell_back AS VARCHAR(10)),'0'),
                   COUNT(*),
                   CAST(SUM(ISNULL(total_bill,0)) AS DECIMAL(18,2)),
                   SUM(CASE WHEN ISNULL(p_other_expenses_cost,0) = 1 THEN 1 ELSE 0 END),
                   'bills | total_bill | exp_to_cost_cnt'
            FROM dbo.pur_trans_h WITH (NOLOCK)
            GROUP BY sto_id, bill_status, pth_sell_back
        """)
        add_hc("PURCHASES_UNITS", """
            SELECT 'ptd_itm_purchase_unit=' + ISNULL(CAST(ptd_itm_purchase_unit AS VARCHAR(10)),'NULL'),
                   COUNT(*), NULL, NULL, 'pur_trans_d line count'
            FROM dbo.pur_trans_d WITH (NOLOCK)
            GROUP BY ptd_itm_purchase_unit
        """)
        add_hc("VISA_INFO", """
            SELECT 'sales_visa_info', COUNT(*),
                   SUM(CASE WHEN ISNULL(fh_id,0) <> 0 THEN 1 ELSE 0 END),
                   CAST(SUM(ISNULL(visa_value,0)) AS DECIMAL(18,2)),
                   'rows | nonzero_fh_id | sum_visa_value'
            FROM dbo.sales_visa_info WITH (NOLOCK)
        """)
        add_hc("COMMERCIAL_PAPERS", """
            SELECT 'type=' + ISNULL(CAST(fhe_paper_type AS VARCHAR(10)),'NULL') + '|status=' + ISNULL(fhe_paper_status,'NULL') + '|start=' + ISNULL(CAST(fhe_start AS VARCHAR(10)),'NULL'),
                   COUNT(*), MIN(sec_insert_date), MAX(sec_insert_date), ''
            FROM dbo.F_Transaction_Header_Ext WITH (NOLOCK)
            GROUP BY fhe_paper_type, fhe_paper_status, fhe_start
        """)
        add_hc("F_NOTICES_SUMMARY", """
            SELECT 'type=' + ISNULL(fn_type,'NULL') + '|who=' + ISNULL(fn_who_type,'NULL') + '|cause=' + ISNULL(CAST(fn_cause_id AS VARCHAR(10)),'NULL'),
                   COUNT(*),
                   CAST(SUM(ISNULL(fn_value,0)) AS DECIMAL(18,2)),
                   SUM(CASE WHEN fn_notes IS NULL THEN 1 ELSE 0 END),
                   'cnt | total_val | null_notes_cnt (v_VenTrans Tr=11 drop risk!)'
            FROM dbo.F_Notices WITH (NOLOCK)
            GROUP BY fn_type, fn_who_type, fn_cause_id
        """)
        add_hc("CATALOG_FOOTPRINT", """
            SELECT 'total_catalog', COUNT(*), NULL, NULL, '' FROM dbo.Item_Catalog WITH (NOLOCK)
            UNION ALL SELECT 'ever_sold_distinct', COUNT(DISTINCT itm_id), NULL, NULL, '' FROM dbo.sales_trans_d WITH (NOLOCK)
            UNION ALL SELECT 'ever_purchased_distinct', COUNT(DISTINCT itm_id), NULL, NULL, '' FROM dbo.pur_trans_d WITH (NOLOCK)
            UNION ALL SELECT 'in_stock_47_distinct', COUNT(DISTINCT itm_id), NULL, NULL, '' FROM dbo.Item_Class_Store WITH (NOLOCK) WHERE sto_id = 47 AND itm_qty > 0
            UNION ALL SELECT 'in_stock_48_distinct', COUNT(DISTINCT itm_id), NULL, NULL, '' FROM dbo.Item_Class_Store WITH (NOLOCK) WHERE sto_id = 48 AND itm_qty > 0
            UNION ALL SELECT 'multi_barcode_items', COUNT(*), NULL, NULL, 'items with >1 Item_Objects row'
            FROM (SELECT io_itm_id FROM dbo.Item_Objects WITH (NOLOCK) GROUP BY io_itm_id HAVING COUNT(*) > 1) mb
            UNION ALL SELECT 'usage_causes_uc3_vs_all',
                SUM(CASE WHEN iuc_uc_id = 3 THEN 1 ELSE 0 END), COUNT(*), NULL, 'uc3_cnt | total_rows'
            FROM dbo.Item_Usage_Causes WITH (NOLOCK)
        """)
        add_hc("GL_FAH_TYPES", """
            SELECT ISNULL(fah_type,'NULL'), COUNT(*),
                   CAST(SUM(ISNULL(fah_total_value,0)) AS DECIMAL(18,2)),
                   SUM(CASE WHEN ISNULL(fah_manual_doc,0) = 1 THEN 1 ELSE 0 END),
                   'cnt | total_val | manual_doc_cnt'
            FROM dbo.F_Auto_Doc_h WITH (NOLOCK)
            GROUP BY fah_type
        """)
        add_hc("VENDOR_LINKS", """
            SELECT 'vendors_with_parent', COUNT(*), NULL, NULL, '' FROM dbo.Vendor WITH (NOLOCK) WHERE ISNULL(ven_parent_ven_id,0) > 0
            UNION ALL SELECT 'vendors_with_cust_id', COUNT(*), NULL, NULL, '' FROM dbo.Vendor WITH (NOLOCK) WHERE ISNULL(ven_cust_id,0) > 0
        """)
        add_hc("STH_140062_CHECK", """
            SELECT 'sth_id=140062', sth_id, sth_extra_expenses, total_bill_after_disc, 'fh_id=' + ISNULL(CAST(fh_id AS VARCHAR(30)),'NULL')
            FROM dbo.sales_trans_h WITH (NOLOCK) WHERE sth_id = 140062
        """)
        add_hc("DELETED_SALES_HEADERS", """
            SELECT 'sales_trans_h_del', COUNT(*), MIN(sec_insert_date), MAX(sec_insert_date), '' FROM dbo.sales_trans_h_del WITH (NOLOCK)
            UNION ALL SELECT 'F_Trans_SaveDelete', COUNT(*), MIN(sec_insert_date), MAX(sec_insert_date), '' FROM dbo.F_Transaction_Header_SaveDeleteRecords WITH (NOLOCK)
        """)
        df_hc = pd.DataFrame(hc_rows)
        write_csv(df_hc, os.path.join(DIRS["audit"], "05_core_domain_health_checks.csv"))

        # 9.9 Outliers & Watchdogs
        an_rows = []
        def add_an(name, sql, sql_params=None):
            try:
                df = safe_read_df(conn, sql, sql_params)
                for _, rr in df.iterrows():
                    an_rows.append({
                        "check_name": name,
                        "record_id": rr.iloc[0] if len(rr) > 0 else None,
                        "trans_date": rr.iloc[1] if len(rr) > 1 else None,
                        "metric_1": rr.iloc[2] if len(rr) > 2 else None,
                        "metric_2": rr.iloc[3] if len(rr) > 3 else None,
                        "metric_3": rr.iloc[4] if len(rr) > 4 else None,
                        "notes": clean_str(str(rr.iloc[5])) if len(rr) > 5 and pd.notna(rr.iloc[5]) else "",
                    })
            except Exception as e:
                an_rows.append({"check_name": name, "notes": f"ERR:{e}"})

        add_an("TOP_SALES_EXTRA_EXPENSES", """
            SELECT TOP 15 sth_id, sec_insert_date, sth_extra_expenses, total_bill, total_bill_after_disc, 'fh_id=' + ISNULL(CAST(fh_id AS VARCHAR(20)),'NULL')
            FROM dbo.sales_trans_h WITH (NOLOCK)
            WHERE ISNULL(sth_extra_expenses,0) > 100
            ORDER BY sth_extra_expenses DESC
        """)
        add_an("TOP_CASH_TRANS_VALUE", """
            SELECT TOP 15 fh_id, sec_insert_date, fh_value, fh_trans_type + '-' + fh_trans_type2 + '-' + fh_from_type + '-' + fh_to_type + '-' + CAST(fh_form_type AS VARCHAR(5)), fh_to_id, fh_notes
            FROM dbo.F_Transaction_Header WITH (NOLOCK)
            ORDER BY fh_value DESC
        """)
        add_an("PUR_DIV_ZERO_RISK", """
            SELECT pth_id, sec_insert_date, no_of_items, total_bill, bill_status, 'pth_sell_back=' + ISNULL(CAST(pth_sell_back AS VARCHAR(5)),'0')
            FROM dbo.pur_trans_h WITH (NOLOCK)
            WHERE ISNULL(no_of_items,0) = 0 OR ISNULL(total_bill,0) <= 0
        """)
        add_an("SALES_ZERO_BILL", """
            SELECT TOP 20 sth_id, sec_insert_date, bill_typ, total_bill, total_bill_after_disc, 'sto=' + CAST(sto_id AS VARCHAR(10))
            FROM dbo.sales_trans_h WITH (NOLOCK)
            WHERE ISNULL(total_bill,0) = 0
            ORDER BY sth_id DESC
        """)
        add_an("CATALOG_UNIT_PRICE_WATCHDOG", """
            SELECT ic.itm_id, ic.sec_update_date, ic.itm_unit1_unit3, ic.itm_def_pharm_price, ic.itm_def_sell_price,
                   COALESCE(
                       CAST(DECRYPTBYPASSPHRASE(CAST(:pp AS VARCHAR(100)), ic.itm_name_ar_encrypt) AS VARCHAR(200)) COLLATE SQL_Latin1_General_CP1256_CI_AS,
                       CAST(DECRYPTBYPASSPHRASE(CAST(:pp AS VARCHAR(100)), ic.itm_name_en_encrypt) AS VARCHAR(200)) COLLATE SQL_Latin1_General_CP1256_CI_AS,
                       ''
                   )
            FROM dbo.Item_Catalog ic WITH (NOLOCK)
            WHERE EXISTS (SELECT 1 FROM dbo.Item_Class_Store ics WITH (NOLOCK) WHERE ics.itm_id = ic.itm_id AND ics.itm_qty > 0)
              AND (
                  (ISNULL(ic.itm_unit1_unit3,1) >= 20 AND ISNULL(ic.itm_def_pharm_price,0) < 5)
                  OR (ISNULL(ic.itm_def_sell_price,0) > 0 AND ISNULL(ic.itm_def_pharm_price,0) > ic.itm_def_sell_price * 1.1)
              )
        """, {"pp": PASSPHRASE})
        df_an = pd.DataFrame(an_rows)
        write_csv(df_an, os.path.join(DIRS["audit"], "10_top_anomalies_and_outliers.csv"))

        # 9.10 Optional Baseline Diff against Oct 2026 extraction
        run_baseline_diff(df_tables, df_cols, df_views, df_procs, df_triggers, digest_lines)

        # ---------------------------------------------------------------------
        # BUILD MASTER SUMMARY & SHAREABLE DIGEST
        # ---------------------------------------------------------------------
        env_r = df_env.iloc[0].to_dict() if not df_env.empty else {}
        drift_cnt = int((df_tables["row_count_drift"].fillna(0) != 0).sum()) if "row_count_drift" in df_tables.columns else 0
        enc_func_cnt = int((df_funcs["is_encrypted"] == 1).sum()) if not df_funcs.empty else 0
        unresolved_deps = int((df_deps["is_unresolved_local"] == 1).sum()) if not df_deps.empty else 0

        summary_md = [
            "# GENIUS (e-Plus) Post-Dec-2026 Database Architectural Blueprint\n",
            "## 1. Environment Snapshot",
            f"- **Server / Version:** `{env_r.get('server_name')}` — `{env_r.get('product_version')}` ({env_r.get('product_level')}, {env_r.get('edition')})",
            f"- **Database / Compat / Collation:** `{env_r.get('db_name')}` | Compat `{env_r.get('compatibility_level')}` | `{env_r.get('collation_name')}` | Recovery `{env_r.get('recovery_model_desc')}`",
            f"- **Snapshot Timestamp:** `{env_r.get('snapshot_time')}`",
            "",
            "## 2. High-Level Object Inventory",
            f"- **Total Tables:** {len(df_tables):,} (`{len(active_summary):,}` active / `{len(empty_summary):,}` empty)",
            f"- **Row-Count Drift (metadata vs exact COUNT(*)):** `{drift_cnt}` tables",
            f"- **Columns:** {len(df_cols):,}",
            f"- **Primary Keys (rows):** {len(df_pk):,} | **Foreign Keys:** {len(df_fk):,} | **Unique Constraints:** {len(df_uq):,} | **Check Constraints:** {len(df_ck):,}",
            f"- **Indexes (incl. HEAPs):** {len(df_indexes):,}",
            f"- **Views:** {len(df_views):,} | **Stored Procedures:** {len(df_procs):,}",
            f"- **Functions:** {len(df_funcs):,} (`{enc_func_cnt}` encrypted)",
            f"- **Triggers:** {len(df_triggers):,}",
            f"- **CLR Assemblies:** {len(df_asm):,} | **Synonyms:** {len(df_syn):,} | **Extended Properties:** {len(df_ep):,}",
            f"- **Unresolved Local SQL Dependencies:** {unresolved_deps}",
            f"- **Failed Upgrade Scripts (`sc_error` non-empty):** {len(df_failed_scripts)}",
            f"- **Extraction Warnings/Errors:** {len(audit_errors)}",
            "",
            "## 3. Top 20 Heaviest Active Tables (Exact Row Counts)",
            "",
            "| Schema | Table Name | Exact Rows | Meta Drift | Data (KB) | All Indexes (KB) | Clustered |",
            "| :--- | :--- | ---: | ---: | ---: | ---: | :---: |",
        ]
        for _, r in df_tables.head(20).iterrows():
            summary_md.append(
                f"| `{r['schema_name']}` | `{r['table_name']}` | {int(r['row_count']):,} | {r['row_count_drift']} | {int(r['data_total_space_kb']):,} | {int(r['all_idx_total_space_kb']):,} | {int(r['has_clustered_index'])} |"
            )

        summary_md += [
            "",
            "## 4. Directory Layout",
            "```text",
            f"{BASE_DIR}/",
            "├── 00_SHARE_WITH_AI_DIGEST.txt      -> Compact executive bundle to share first",
            "├── 01_Architecture_Summary/         -> MASTER_GENIUS_DNA_SUMMARY.md",
            "├── 02_Tables_Structure/             -> Overview, cols, PK/FK/UQ/CK/DF, indexes, types, deps",
            "├── 03_Table_Samples/",
            "│   ├── first10/ & latest10/         -> Chronological & newest rows (with decrypted names)",
            "│   ├── active_tables_list.csv & unused_empty_tables_list.csv",
            "│   └── all_used_samples_first10.txt & all_used_samples_latest10.txt",
            "├── 04_Views/                        -> Metadata, output columns, full SQL DDL",
            "├── 05_Stored_Procedures/            -> Metadata, params, full SQL DDL",
            "├── 06_Functions/                    -> Metadata, params, full SQL DDL (incl. IsEncrypted)",
            "├── 07_Triggers/                     -> Metadata, DML/DDL events, full SQL DDL",
            "├── 08_Security_And_Environment/     -> Server, files, backups, principals, config snapshot",
            "├── 09_Full_Reference_Tables/        -> Full CSVs for small tables + decrypted Controls/GL",
            "└── 10_Upgrade_And_Integrity_Audit/  -> Versions, Dec scripts, encryption, bitmasks, probes, diff",
            "```",
        ]

        summary_text = "\n".join(summary_md) + "\n"
        with open(os.path.join(DIRS["arch"], "MASTER_GENIUS_DNA_SUMMARY.md"), "w", encoding="utf-8") as f:
            f.write(summary_text)

        # Write compact digest for sharing
        digest_lines.append(summary_text)
        for title, df_part in [
            ("VERSION & UPGRADE TIMELINE", df_ver),
            ("ENCRYPTION INVENTORY", df_enc),
            ("CONTROLS BITMASK AUDIT", df_ctrl_mask),
            ("SHIFT VARIANCE MODE AUDIT", df_shift),
            ("F_TRANSACTION_HEADER TAXONOMY", df_ftax),
            ("CORE DOMAIN HEALTH CHECKS", df_hc),
            ("TOP ANOMALIES & OUTLIERS", df_an),
            ("EXTRACTION ERRORS", pd.DataFrame(audit_errors)),
        ]:
            digest_lines.append(f"\n\n### {title}\n" + "-" * 70 + "\n")
            digest_lines.append(truncate_for_txt(df_part, 90).to_string(index=False) if not df_part.empty else "(empty)")

        with open(os.path.join(BASE_DIR, "00_SHARE_WITH_AI_DIGEST.txt"), "w", encoding="utf-8") as f:
            f.write("\n".join(digest_lines))

        if audit_errors:
            write_csv(pd.DataFrame(audit_errors), os.path.join(DIRS["audit"], "99_extraction_warnings.csv"))

    print(f"Extraction complete -> ./{BASE_DIR}/ (warnings: {len(audit_errors)})")


if __name__ == "__main__":
    main()