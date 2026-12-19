import os
import re
import urllib.parse
import warnings
from datetime import datetime

import pandas as pd
import pyodbc
from sqlalchemy import create_engine, text

warnings.filterwarnings("ignore", category=UserWarning)

# ==============================================================================
# 1. CONNECTION CONFIGURATION (Override via env vars or edit here directly)
# ==============================================================================
SERVER = os.getenv("GENIUS_DB_SERVER", "localhost,1433")
DATABASE = os.getenv("GENIUS_DB_NAME", "genius")
USERNAME = os.getenv("GENIUS_DB_USER", "sa")
PASSWORD = os.getenv("GENIUS_DB_PASSWORD", "Emma@2015")
USE_WINDOWS_AUTH = os.getenv("GENIUS_WINDOWS_AUTH", "0") == "1"

PASSPHRASE = os.getenv("GENIUS_PASSPHRASE", "Eplu$_Ph@rm@cy#2000")
OUT_DIR = "genius_diag_output"


def pick_odbc_driver() -> str:
    installed = pyodbc.drivers()
    preferred = [
        "ODBC Driver 18 for SQL Server",
        "ODBC Driver 17 for SQL Server",
        "ODBC Driver 13 for SQL Server",
        "SQL Server Native Client 11.0",
        "SQL Server Native Client 10.0",
        "SQL Server",
    ]
    for drv in preferred:
        if drv in installed:
            return drv
    if installed:
        return installed[0]
    raise RuntimeError("No SQL Server ODBC driver found via pyodbc.drivers().")


def build_engine():
    driver = pick_odbc_driver()
    parts = [f"DRIVER={{{driver}}}", f"SERVER={SERVER}", f"DATABASE={DATABASE}"]
    if USE_WINDOWS_AUTH:
        parts.append("Trusted_Connection=yes")
    else:
        parts.append(f"UID={USERNAME}")
        parts.append(f"PWD={PASSWORD}")
    if "ODBC Driver" in driver or "Native Client" in driver:
        parts.append("TrustServerCertificate=yes")
    conn_str = ";".join(parts) + ";"
    params = urllib.parse.quote_plus(conn_str)
    return create_engine(f"mssql+pyodbc:///?odbc_connect={params}", pool_pre_ping=True), driver


def decode_marten_legacy(blob, encoding="cp1256") -> str:
    if blob is None:
        return ""
    b = bytes(blob)
    if not b:
        return ""
    mid = len(b) // 2
    raw = b[:mid][::-1] + b[mid:][::-1]
    if encoding == "auto":
        # Detect UTF-16LE heuristic (frequent 0x00 at odd byte indices)
        if len(raw) >= 2 and len(raw) % 2 == 0 and sum(1 for i in range(1, len(raw), 2) if raw[i] == 0) >= len(raw) // 6:
            return raw.decode("utf-16-le", errors="replace").rstrip("\x00").strip()
        return raw.decode("cp1256", errors="replace").rstrip("\x00").strip()
    return raw.decode(encoding, errors="replace").rstrip("\x00").strip()


def df_to_pretty(df: pd.DataFrame, max_rows=500) -> str:
    if df is None or df.empty:
        return "(0 rows)\n"
    if len(df) > max_rows:
        head = df.head(max_rows).to_string(index=False)
        return f"{head}\n... [truncated {len(df) - max_rows} additional rows]\n"
    return df.to_string(index=False) + "\n"


def safe_query(conn, sql: str, params=None) -> tuple[pd.DataFrame | None, str | None]:
    try:
        df = pd.read_sql(text(sql), conn, params=params or {})
        return df, None
    except Exception as exc:
        return None, str(exc)


def run_section(sections: dict, file_key: str, title: str, conn, sql: str, params=None, max_rows=500):
    df, err = safe_query(conn, sql, params)
    out = [f"\n{'=' * 78}\n{title}\n{'=' * 78}"]
    if err:
        out.append(f"[ERROR] {err}\n")
    else:
        out.append(f"Rows: {len(df)}\n" + df_to_pretty(df, max_rows=max_rows))
    sections.setdefault(file_key, []).append("\n".join(out))
    return df


def main():
    os.makedirs(OUT_DIR, exist_ok=True)
    engine, driver = build_engine()
    sections: dict[str, list[str]] = {}
    indexes_df_saved = None
    functions_sql_text = []

    with engine.connect() as conn:
        # ------------------------------------------------------------------
        # 1. ENVIRONMENT, VERSION & SCHEMA DIFF CHECK
        # ------------------------------------------------------------------
        env_df = run_section(
            sections,
            "01_env_and_schema.txt",
            "1.1 SQL SERVER ENVIRONMENT & DATABASE PROPERTIES",
            conn,
            """
            SELECT
                @@VERSION AS sql_version,
                DB_NAME() AS db_name,
                SERVERPROPERTY('ServerName') AS server_name,
                SERVERPROPERTY('ProductVersion') AS product_version,
                SERVERPROPERTY('ProductLevel') AS product_level,
                SERVERPROPERTY('Edition') AS edition,
                DATABASEPROPERTYEX(DB_NAME(), 'Collation') AS db_collation,
                DATABASEPROPERTYEX(DB_NAME(), 'Recovery') AS recovery_model
            """,
        )

        prod_ver = str(env_df.iloc[0]["product_version"]) if env_df is not None and not env_df.empty else "8.0"
        major_ver = int(re.match(r"^(\d+)", prod_ver).group(1)) if re.match(r"^(\d+)", prod_ver) else 8
        sections["01_env_and_schema.txt"].append(
            f"\nDetected ODBC Driver: {driver} | Major SQL Version: {major_ver} | Timestamp: {datetime.now().isoformat()}\n"
        )

        run_section(
            sections,
            "01_env_and_schema.txt",
            "1.2 SCHEMA DRIFT CHECK (Controls / Item_Catalog_del / Encrypted Column Types)",
            conn,
            """
            SELECT TABLE_NAME, COLUMN_NAME, DATA_TYPE, CHARACTER_MAXIMUM_LENGTH, NUMERIC_PRECISION, NUMERIC_SCALE, IS_NULLABLE
            FROM INFORMATION_SCHEMA.COLUMNS
            WHERE (TABLE_NAME IN ('Controls', 'User_Controls') AND COLUMN_NAME IN ('c_controls', 'c_allowed_controls', 'c_text_ar', 'c_form'))
               OR (TABLE_NAME = 'Item_Catalog_del' AND COLUMN_NAME IN ('itm_data', 'del_time'))
               OR (TABLE_NAME = 'Item_Catalog' AND COLUMN_NAME IN ('itm_name_ar', 'itm_name_en', 'itm_name_ar_encrypt', 'itm_name_en_encrypt'))
            ORDER BY TABLE_NAME, COLUMN_NAME
            """,
        )

        # Sys_setting excluding binary blobs
        cols_df, _ = safe_query(
            conn,
            """
            SELECT COLUMN_NAME, DATA_TYPE
            FROM INFORMATION_SCHEMA.COLUMNS
            WHERE TABLE_NAME = 'Sys_setting'
            ORDER BY ORDINAL_POSITION
            """,
        )
        if cols_df is not None and not cols_df.empty:
            sel_cols = []
            for _, r in cols_df.iterrows():
                c, dt = r["COLUMN_NAME"], r["DATA_TYPE"].lower()
                if dt in ("image", "varbinary", "binary"):
                    sel_cols.append(f"DATALENGTH([{c}]) AS [{c}_bytes]")
                else:
                    sel_cols.append(f"[{c}]")
            run_section(
                sections,
                "01_env_and_schema.txt",
                "1.3 SYS_SETTING (ALL NON-BLOB COLUMNS + BLOB SIZES)",
                conn,
                f"SELECT {', '.join(sel_cols)} FROM Sys_setting WITH (NOLOCK)",
            )

        run_section(
            sections,
            "01_env_and_schema.txt",
            "1.4 PH_INFO, STORE, B2B_SETTINGS, S_STO, BACKUP_JOBS, SYS_PARAMS",
            conn,
            "SELECT ph_id, ph_name_ar, ph_name_en, ph_tel, ph_code, ph_comm_no, ph_taxcard_no, ph_license_num FROM Ph_info WITH (NOLOCK)",
        )
        run_section(
            sections,
            "01_env_and_schema.txt",
            "1.4b STORE (ALL ROWS, NO PASSWORD)",
            conn,
            "SELECT sto_id, sto_code, sto_name_ar, sto_name_en, activated, sto_main_branch, sto_last_replicate, sto_rsales_date, sto_rpur_date, sto_ShortageDaysNo FROM Store WITH (NOLOCK)",
        )
        run_section(
            sections,
            "01_env_and_schema.txt",
            "1.4c BACKUP_JOBS & B2B_SETTINGS & SYS_PARAMS & TAXESSETTING",
            conn,
            "SELECT bj_id, bj_name, bj_backup_path, bj_active, bj_enabled, at_time, every_int, no_of_dayes, sec_insert_date, sec_update_date FROM Backup_Jobs WITH (NOLOCK)",
        )
        run_section(
            sections,
            "01_env_and_schema.txt",
            "1.4d SYS_PARAMS",
            conn,
            "SELECT * FROM sys_params WITH (NOLOCK)",
        )
        run_section(
            sections,
            "01_env_and_schema.txt",
            "1.4e TAXESSETTING (PRESENCE CHECK ONLY)",
            conn,
            "SELECT Id, CASE WHEN taxno IS NULL THEN 0 ELSE DATALENGTH(taxno) END AS taxno_len, CASE WHEN ClientId IS NULL THEN 0 ELSE DATALENGTH(ClientId) END AS clientid_len, activity_code, eta_url FROM TaxesSetting WITH (NOLOCK)",
        )
        run_section(
            sections,
            "01_env_and_schema.txt",
            "1.5 LATEST 20 VERSIONUPDATES & LATEST 25 SCRIPTS & DBCHECKERLOG",
            conn,
            "SELECT TOP 20 * FROM VersionUpdates WITH (NOLOCK) ORDER BY vu_id DESC",
        )
        run_section(
            sections,
            "01_env_and_schema.txt",
            "1.5b LATEST 25 SCRIPTS",
            conn,
            "SELECT TOP 25 sc_id, sc_user, sc_type, sc_note, sec_insert_date, LEFT(ISNULL(sc_text, ''), 180) AS sc_text_preview, LEFT(ISNULL(sc_error, ''), 120) AS sc_error_preview FROM scripts WITH (NOLOCK) ORDER BY sc_id DESC",
        )
        run_section(
            sections,
            "01_env_and_schema.txt",
            "1.5c DBCHECKERLOG",
            conn,
            "SELECT * FROM DBCheckerLog WITH (NOLOCK) ORDER BY dbc_id DESC",
        )

        # Row counts across all user tables
        if major_ver >= 9:
            run_section(
                sections,
                "01_env_and_schema.txt",
                "1.6 ALL POPULATED TABLES (APPROX ROWS FROM sys.partitions index_id IN (0,1))",
                conn,
                """
                SELECT SCHEMA_NAME(t.schema_id) AS schema_name, t.name AS table_name, SUM(p.rows) AS row_count
                FROM sys.tables t WITH (NOLOCK)
                JOIN sys.partitions p WITH (NOLOCK) ON t.object_id = p.object_id AND p.index_id IN (0, 1)
                GROUP BY SCHEMA_NAME(t.schema_id), t.name
                HAVING SUM(p.rows) > 0
                ORDER BY row_count DESC, table_name
                """,
                max_rows=300,
            )
        else:
            run_section(
                sections,
                "01_env_and_schema.txt",
                "1.6 ALL POPULATED TABLES (FROM sysindexes indid IN (0,1))",
                conn,
                """
                SELECT o.name AS table_name, i.rows AS row_count
                FROM dbo.sysobjects o WITH (NOLOCK)
                JOIN dbo.sysindexes i WITH (NOLOCK) ON o.id = i.id AND i.indid IN (0, 1)
                WHERE o.xtype = 'U' AND i.rows > 0
                ORDER BY i.rows DESC, o.name
                """,
                max_rows=300,
            )

        # ------------------------------------------------------------------
        # 2. MISSING OBJECTS: ALL USER-DEFINED FUNCTIONS & INDEXES
        # ------------------------------------------------------------------
        functions_sql_text.append("-- ============================================================")
        functions_sql_text.append("-- GENIUS DATABASE: ALL FUNCTIONS METADATA & DEFINITIONS")
        functions_sql_text.append("-- ============================================================\n")

        if major_ver >= 9:
            fn_df = run_section(
                sections,
                "02_functions_meta.txt",
                "2.1 USER-DEFINED FUNCTIONS METADATA (SQL 2005+)",
                conn,
                """
                SELECT
                    SCHEMA_NAME(o.schema_id) AS schema_name,
                    o.name AS function_name,
                    o.type,
                    o.type_desc,
                    o.create_date,
                    o.modify_date,
                    OBJECTPROPERTY(o.object_id, 'IsEncrypted') AS is_encrypted,
                    m.definition
                FROM sys.objects o WITH (NOLOCK)
                LEFT JOIN sys.sql_modules m WITH (NOLOCK) ON m.object_id = o.object_id
                WHERE o.type IN ('FN', 'IF', 'TF', 'FS', 'FT', 'AF')
                ORDER BY o.name
                """,
            )
            run_section(
                sections,
                "02_functions_meta.txt",
                "2.2 FUNCTION PARAMETERS (SQL 2005+)",
                conn,
                """
                SELECT
                    OBJECT_NAME(p.object_id) AS function_name,
                    p.parameter_id,
                    p.name AS parameter_name,
                    TYPE_NAME(p.user_type_id) AS data_type,
                    p.max_length,
                    p.is_output
                FROM sys.parameters p WITH (NOLOCK)
                JOIN sys.objects o WITH (NOLOCK) ON o.object_id = p.object_id
                WHERE o.type IN ('FN', 'IF', 'TF', 'FS', 'FT', 'AF')
                ORDER BY function_name, p.parameter_id
                """,
            )
            if fn_df is not None:
                for _, r in fn_df.iterrows():
                    functions_sql_text.append(
                        f"-- FUNCTION: [{r['schema_name']}].[{r['function_name']}] | Type: {r['type']} ({r['type_desc']}) | Encrypted: {r['is_encrypted']} | Modified: {r['modify_date']}"
                    )
                    if pd.notna(r["definition"]):
                        functions_sql_text.append(str(r["definition"]).strip())
                    else:
                        functions_sql_text.append("-- [DEFINITION IS NULL — LIKELY WITH ENCRYPTION OR CLR ASSEMBLY FUNCTION]")
                    functions_sql_text.append("GO\n" + "-" * 70 + "\n")

            indexes_df_saved = run_section(
                sections,
                "03_indexes.txt",
                "3.1 ALL INDEXES & KEYS (SQL 2005+)",
                conn,
                """
                SELECT
                    OBJECT_SCHEMA_NAME(i.object_id) AS schema_name,
                    OBJECT_NAME(i.object_id) AS table_name,
                    i.name AS index_name,
                    i.index_id,
                    i.type_desc,
                    i.is_unique,
                    i.is_primary_key,
                    i.is_unique_constraint,
                    ic.key_ordinal,
                    ic.is_included_column,
                    ic.is_descending_key,
                    col.name AS column_name
                FROM sys.indexes i WITH (NOLOCK)
                JOIN sys.objects o WITH (NOLOCK) ON o.object_id = i.object_id
                LEFT JOIN sys.index_columns ic WITH (NOLOCK) ON ic.object_id = i.object_id AND ic.index_id = i.index_id
                LEFT JOIN sys.columns col WITH (NOLOCK) ON col.object_id = ic.object_id AND col.column_id = ic.column_id
                WHERE o.type = 'U' AND i.index_id > 0
                ORDER BY table_name, i.index_id, ic.is_included_column, ic.key_ordinal
                """,
                max_rows=2000,
            )
        else:
            fn_df = run_section(
                sections,
                "02_functions_meta.txt",
                "2.1 USER-DEFINED FUNCTIONS (SQL 2000 syscomments)",
                conn,
                """
                SELECT
                    USER_NAME(o.uid) AS schema_name,
                    o.name AS function_name,
                    o.xtype,
                    o.crdate,
                    OBJECTPROPERTY(o.id, 'IsEncrypted') AS is_encrypted,
                    c.colid,
                    c.text AS chunk
                FROM dbo.sysobjects o WITH (NOLOCK)
                LEFT JOIN dbo.syscomments c WITH (NOLOCK) ON c.id = o.id
                WHERE o.xtype IN ('FN', 'IF', 'TF')
                ORDER BY o.name, c.colid
                """,
                max_rows=1000,
            )
            if fn_df is not None and not fn_df.empty:
                for fname, grp in fn_df.groupby("function_name", sort=False):
                    first = grp.iloc[0]
                    functions_sql_text.append(
                        f"-- FUNCTION: [{first['schema_name']}].[{fname}] | Type: {first['xtype']} | Encrypted: {first['is_encrypted']} | Created: {first['crdate']}"
                    )
                    chunks = [str(x) for x in grp["chunk"].tolist() if pd.notna(x)]
                    functions_sql_text.append("".join(chunks) if chunks else "-- [ENCRYPTED OR EMPTY]")
                    functions_sql_text.append("GO\n" + "-" * 70 + "\n")

            indexes_df_saved = run_section(
                sections,
                "03_indexes.txt",
                "3.1 ALL INDEXES & KEYS (SQL 2000 sysindexes)",
                conn,
                """
                SELECT
                    o.name AS table_name,
                    i.name AS index_name,
                    i.indid,
                    INDEXPROPERTY(o.id, i.name, 'IsClustered') AS is_clustered,
                    INDEXPROPERTY(o.id, i.name, 'IsUnique') AS is_unique,
                    OBJECTPROPERTY(OBJECT_ID(i.name), 'IsPrimaryKey') AS is_primary_key,
                    ik.keyno,
                    c.name AS column_name
                FROM dbo.sysobjects o WITH (NOLOCK)
                JOIN dbo.sysindexes i WITH (NOLOCK) ON o.id = i.id
                JOIN dbo.sysindexkeys ik WITH (NOLOCK) ON ik.id = i.id AND ik.indid = i.indid
                JOIN dbo.syscolumns c WITH (NOLOCK) ON c.id = ik.id AND c.colid = ik.colid
                WHERE o.xtype = 'U' AND i.indid BETWEEN 1 AND 254
                  AND INDEXPROPERTY(o.id, i.name, 'IsStatistics') = 0
                ORDER BY o.name, i.indid, ik.keyno
                """,
                max_rows=2000,
            )

        # ------------------------------------------------------------------
        # 3. ENCRYPTION VERIFICATION (Item_Catalog & Controls / User_Controls)
        # ------------------------------------------------------------------
        enc_df = run_section(
            sections,
            "04_master_dictionaries.txt",
            "4.0 ENCRYPTION FORMAT DIAGNOSTIC (Item_Catalog & Controls)",
            conn,
            """
            SELECT
                COUNT(*) AS total_items,
                SUM(CASE WHEN itm_name_ar IS NOT NULL AND LTRIM(RTRIM(itm_name_ar)) <> '' THEN 1 ELSE 0 END) AS plain_ar_nonempty,
                SUM(CASE WHEN itm_name_en IS NOT NULL AND LTRIM(RTRIM(itm_name_en)) <> '' THEN 1 ELSE 0 END) AS plain_en_nonempty,
                SUM(CASE WHEN itm_name_ar_encrypt IS NOT NULL AND DATALENGTH(itm_name_ar_encrypt) > 0 THEN 1 ELSE 0 END) AS enc_ar_nonempty,
                SUM(CASE WHEN SUBSTRING(itm_name_ar_encrypt, 1, 4) = 0x01000000 THEN 1 ELSE 0 END) AS enc_ar_passphrase_hdr,
                SUM(CASE WHEN SUBSTRING(itm_name_en_encrypt, 1, 4) = 0x01000000 THEN 1 ELSE 0 END) AS enc_en_passphrase_hdr
            FROM Item_Catalog WITH (NOLOCK)
            """,
        )

        is_passphrase_enc = (
            major_ver >= 9
            and enc_df is not None
            and not enc_df.empty
            and int(enc_df.iloc[0]["enc_ar_passphrase_hdr"] or 0) > 0
        )

        if is_passphrase_enc:
            run_section(
                sections,
                "04_master_dictionaries.txt",
                "4.0b DECRYPTBYPASSPHRASE LIVE TEST (Item_Catalog)",
                conn,
                """
                SELECT
                    COUNT(*) AS total_with_blob,
                    SUM(CASE WHEN DECRYPTBYPASSPHRASE(CAST(:passphrase AS VARCHAR(100)), itm_name_ar_encrypt) IS NOT NULL THEN 1 ELSE 0 END) AS ar_decrypted_ok,
                    SUM(CASE WHEN DECRYPTBYPASSPHRASE(CAST(:passphrase AS VARCHAR(100)), itm_name_en_encrypt) IS NOT NULL THEN 1 ELSE 0 END) AS en_decrypted_ok
                FROM Item_Catalog WITH (NOLOCK)
                WHERE itm_name_ar_encrypt IS NOT NULL OR itm_name_en_encrypt IS NOT NULL
                """,
                params={"passphrase": PASSPHRASE},
            )
            run_section(
                sections,
                "04_master_dictionaries.txt",
                "4.0c SAMPLE 10 DECRYPTED SOLD ITEMS (EncryptByPassPhrase)",
                conn,
                """
                SELECT TOP 10
                    ic.itm_id,
                    ic.itm_code,
                    CAST(DECRYPTBYPASSPHRASE(CAST(:passphrase AS VARCHAR(100)), ic.itm_name_ar_encrypt) AS VARCHAR(200)) COLLATE SQL_Latin1_General_CP1256_CI_AS AS itm_name_ar,
                    CAST(DECRYPTBYPASSPHRASE(CAST(:passphrase AS VARCHAR(100)), ic.itm_name_en_encrypt) AS VARCHAR(200)) COLLATE SQL_Latin1_General_CP1256_CI_AS AS itm_name_en,
                    ic.itm_def_pharm_price,
                    ic.itm_def_sell_price,
                    ic.itm_unit1_unit2,
                    ic.itm_unit1_unit3
                FROM Item_Catalog ic WITH (NOLOCK)
                WHERE EXISTS (SELECT 1 FROM sales_trans_d d WITH (NOLOCK) WHERE d.itm_id = ic.itm_id)
                ORDER BY ic.itm_id
                """,
                params={"passphrase": PASSPHRASE},
            )
        else:
            raw_sample, raw_err = safe_query(
                conn,
                """
                SELECT TOP 15
                    ic.itm_id, ic.itm_code, ic.itm_name_ar, ic.itm_name_en,
                    ic.itm_name_ar_encrypt, ic.itm_name_en_encrypt
                FROM Item_Catalog ic WITH (NOLOCK)
                WHERE EXISTS (SELECT 1 FROM sales_trans_d d WITH (NOLOCK) WHERE d.itm_id = ic.itm_id)
                ORDER BY ic.itm_id
                """,
            )
            if raw_sample is not None and not raw_sample.empty:
                raw_sample["decoded_ar_legacy"] = raw_sample["itm_name_ar_encrypt"].apply(lambda b: decode_marten_legacy(b, "cp1256"))
                raw_sample["decoded_en_legacy"] = raw_sample["itm_name_en_encrypt"].apply(lambda b: decode_marten_legacy(b, "cp1256"))
                raw_sample = raw_sample.drop(columns=["itm_name_ar_encrypt", "itm_name_en_encrypt"])
                sections["04_master_dictionaries.txt"].append(
                    "\n4.0b LEGACY MARTEN_SEC DECODER TEST (15 SOLD ITEMS)\n" + df_to_pretty(raw_sample)
                )
            elif raw_err:
                sections["04_master_dictionaries.txt"].append(f"\n4.0b LEGACY DECODER ERROR: {raw_err}\n")

        # ------------------------------------------------------------------
        # 4. MASTER DICTIONARIES (Customers, Vendors, Cash Stores, GL, Users)
        # ------------------------------------------------------------------
        run_section(
            sections,
            "04_master_dictionaries.txt",
            "4.1 ALL F_CASH_STORE ROWS (NO BINARY BLOBS)",
            conn,
            """
            SELECT fcs_id, fcs_code, fcs_name_ar, fcs_name_en, fcs_type, fcs_current_balance,
                   fcs_bank_id, fcs_computer_name, fcs_used, fcs_start_credit, fcs_start_debit,
                   fcs_ac_id, fcs_active, sec_update_date
            FROM F_Cash_Store WITH (NOLOCK)
            ORDER BY fcs_id
            """,
        )

        run_section(
            sections,
            "04_master_dictionaries.txt",
            "4.2 ALL CUSTOMERS",
            conn,
            """
            SELECT cust_id, cust_code, cust_name_ar, cust_name_en, cust_type, cust_parent,
                   cust_active, cust_max_credit, cust_current_credit, cust_start_debit, cust_start_credit,
                   cust_discount_perc, cust_extra_disc, cust_def_sell_store, cust_notes,
                   sec_insert_date, sec_update_date
            FROM Customer WITH (NOLOCK)
            ORDER BY cust_id
            """,
            max_rows=500,
        )

        run_section(
            sections,
            "04_master_dictionaries.txt",
            "4.3 ALL VENDORS (WITH NON-ZERO CREDIT OR PURCHASES)",
            conn,
            """
            SELECT
                v.ven_id, v.ven_code, v.ven_name_ar, v.ven_name_en,
                v.ven_active, v.ven_current_credit, v.ven_start_credit, v.ven_start_debit,
                v.ven_max_credit, v.ven_source_tax, v.sec_update_date,
                ISNULL(p.bill_cnt, 0) AS pur_bill_cnt,
                ISNULL(p.tot_bill_sum, 0) AS pur_total_bill_sum
            FROM Vendor v WITH (NOLOCK)
            LEFT JOIN (
                SELECT ven_id, COUNT(*) AS bill_cnt, SUM(total_bill) AS tot_bill_sum
                FROM pur_trans_h WITH (NOLOCK)
                WHERE bill_status <> 1 AND ISNULL(pth_sell_back, 0) = 0
                GROUP BY ven_id
            ) p ON p.ven_id = v.ven_id
            WHERE v.ven_current_credit <> 0 OR v.ven_start_credit <> 0 OR v.ven_start_debit <> 0 OR p.bill_cnt > 0
            ORDER BY ABS(v.ven_current_credit) DESC, p.tot_bill_sum DESC
            """,
            max_rows=500,
        )

        run_section(
            sections,
            "04_master_dictionaries.txt",
            "4.4 ACTIVE GL ACCOUNTS (REFERENCED IN F_AUTO_DOC_D OR NON-ZERO OPENING)",
            conn,
            """
            SELECT
                c.ac_id, c.ac_code, c.ac_name_ar, c.ac_name_en, c.ac_parent, c.ac_type,
                c.open_amount, c.ac_start_credit, c.ac_start_debit,
                ISNULL(d.debit_cnt, 0) AS debit_lines,
                ISNULL(d.debit_sum, 0) AS debit_sum,
                ISNULL(cr.credit_cnt, 0) AS credit_lines,
                ISNULL(cr.credit_sum, 0) AS credit_sum
            FROM F_Account_Chart c WITH (NOLOCK)
            LEFT JOIN (
                SELECT fad_D_Account_id AS ac_id, COUNT(*) AS debit_cnt, SUM(fad_value) AS debit_sum
                FROM F_Auto_Doc_d WITH (NOLOCK)
                GROUP BY fad_D_Account_id
            ) d ON d.ac_id = c.ac_id
            LEFT JOIN (
                SELECT fad_C_Account_id AS ac_id, COUNT(*) AS credit_cnt, SUM(fad_value) AS credit_sum
                FROM F_Auto_Doc_d WITH (NOLOCK)
                GROUP BY fad_C_Account_id
            ) cr ON cr.ac_id = c.ac_id
            WHERE d.debit_cnt > 0 OR cr.credit_cnt > 0 OR c.open_amount <> 0 OR c.ac_start_credit <> 0 OR c.ac_start_debit <> 0
            ORDER BY c.ac_id
            """,
            max_rows=500,
        )

        run_section(
            sections,
            "04_master_dictionaries.txt",
            "4.5 ALL F_ACCOUNT_SETTINGS ROWS",
            conn,
            """
            SELECT s.acs_id, s.acs_code, s.acs_name_ar, s.acs_ac_id, c.ac_code, c.ac_name_ar, c.ac_type
            FROM F_Account_Settings s WITH (NOLOCK)
            LEFT JOIN F_Account_Chart c WITH (NOLOCK) ON c.ac_id = s.acs_ac_id
            ORDER BY s.acs_id
            """,
        )

        run_section(
            sections,
            "04_master_dictionaries.txt",
            "4.6 ACTIVE / REFERENCED OTHER_EXPENSES",
            conn,
            """
            SELECT oe.oe_id, oe.oe_code, oe.oe_name_ar, oe.oe_active, oe.oe_ac_id,
                   ISNULL(tx.tx_cnt, 0) AS fh_tx_cnt, ISNULL(tx.tx_sum, 0) AS fh_tx_sum
            FROM Other_Expenses oe WITH (NOLOCK)
            LEFT JOIN (
                SELECT fh_to_id AS oe_id, COUNT(*) AS tx_cnt, SUM(fh_value) AS tx_sum
                FROM F_Transaction_Header WITH (NOLOCK)
                WHERE fh_to_type = '5'
                GROUP BY fh_to_id
            ) tx ON tx.oe_id = oe.oe_id
            WHERE oe.oe_active = '1' OR tx.tx_cnt > 0
            ORDER BY tx.tx_sum DESC, oe.oe_id
            """,
        )

        run_section(
            sections,
            "04_master_dictionaries.txt",
            "4.7 EMPLOYEES & USERS (PASSWORDS MASKED)",
            conn,
            """
            SELECT e.e_id, e.e_code, e.e_Name, e.e_active, e.e_job_id,
                   e.e_bill_disc_perc, e.e_show_item_cost, e.e_show_shift_details,
                   e.e_change_sales_prices, e.e_sell_nexist, e.e_show_total_sales,
                   e.e_HideFinanialTotals, e.e_allow_return_duration,
                   u.usr_name, u.usr_active,
                   CASE WHEN u.usr_password IS NULL THEN 0 ELSE LEN(u.usr_password) END AS pwd_len
            FROM Employee e WITH (NOLOCK)
            LEFT JOIN Users u WITH (NOLOCK) ON u.usr_e_id = e.e_id
            ORDER BY e.e_id
            """,
        )

        # User_Controls Matrix
        ctrl_hdr_df, _ = safe_query(
            conn,
            "SELECT TOP 1 c_text_ar, SUBSTRING(c_text_ar, 1, 4) AS hdr FROM Controls WITH (NOLOCK) WHERE c_text_ar IS NOT NULL",
        )
        ctrl_is_pass = (
            major_ver >= 9
            and ctrl_hdr_df is not None
            and not ctrl_hdr_df.empty
            and bytes(ctrl_hdr_df.iloc[0]["hdr"]) == b"\x01\x00\x00\x00"
        )
        if ctrl_is_pass:
            run_section(
                sections,
                "04_master_dictionaries.txt",
                "4.8 USER_CONTROLS CHECKED PERMISSIONS PER USER",
                conn,
                """
                SELECT u.usr_name, uc.c_usr_id, COUNT(*) AS total_rows,
                       SUM(CASE WHEN uc.c_checked = 1 THEN 1 ELSE 0 END) AS checked_cnt
                FROM User_Controls uc WITH (NOLOCK)
                LEFT JOIN Users u WITH (NOLOCK) ON u.usr_e_id = uc.c_usr_id
                GROUP BY u.usr_name, uc.c_usr_id
                ORDER BY uc.c_usr_id
                """,
            )
            run_section(
                sections,
                "04_master_dictionaries.txt",
                "4.8b CONTROLS DIFFS ACROSS ACTIVE USERS (WHERE SOME CHECKED AND SOME UNCHECKED)",
                conn,
                """
                SELECT
                    uc.c_id,
                    MAX(uc.c_name) AS c_name,
                    MAX(uc.c_text_en) AS c_text_en,
                    MAX(CAST(DECRYPTBYPASSPHRASE(CAST(:passphrase AS VARCHAR(100)), uc.c_text_ar) AS NVARCHAR(200))) AS c_text_ar,
                    SUM(CASE WHEN uc.c_checked = 1 THEN 1 ELSE 0 END) AS users_checked,
                    SUM(CASE WHEN uc.c_checked = 0 THEN 1 ELSE 0 END) AS users_unchecked
                FROM User_Controls uc WITH (NOLOCK)
                JOIN Users u WITH (NOLOCK) ON u.usr_e_id = uc.c_usr_id AND u.usr_active = '1'
                GROUP BY uc.c_id
                HAVING SUM(CASE WHEN uc.c_checked = 1 THEN 1 ELSE 0 END) > 0
                   AND SUM(CASE WHEN uc.c_checked = 0 THEN 1 ELSE 0 END) > 0
                ORDER BY uc.c_id
                """,
                params={"passphrase": PASSPHRASE},
                max_rows=500,
            )
        else:
            uc_df, uc_err = safe_query(
                conn,
                """
                SELECT uc.c_usr_id, u.usr_name, uc.c_id, uc.c_name, uc.c_text_en, uc.c_text_ar, uc.c_checked
                FROM User_Controls uc WITH (NOLOCK)
                JOIN Users u WITH (NOLOCK) ON u.usr_e_id = uc.c_usr_id AND u.usr_active = '1'
                ORDER BY uc.c_usr_id, uc.c_id
                """,
            )
            if uc_df is not None and not uc_df.empty:
                summary = uc_df.groupby(["usr_name", "c_usr_id"]).agg(
                    total_rows=("c_id", "count"),
                    checked_cnt=("c_checked", lambda s: int((s == 1).sum())),
                ).reset_index()
                sections["04_master_dictionaries.txt"].append(
                    "\n4.8 USER_CONTROLS CHECKED COUNTS\n" + df_to_pretty(summary)
                )
                uc_df["c_text_ar_dec"] = uc_df["c_text_ar"].apply(lambda b: decode_marten_legacy(b, "auto"))
                diffs = uc_df.groupby("c_id").agg(
                    c_name=("c_name", "first"),
                    c_text_en=("c_text_en", "first"),
                    c_text_ar=("c_text_ar_dec", "first"),
                    users_checked=("c_checked", lambda s: int((s == 1).sum())),
                    users_unchecked=("c_checked", lambda s: int((s == 0).sum())),
                ).reset_index()
                diffs = diffs[(diffs["users_checked"] > 0) & (diffs["users_unchecked"] > 0)]
                sections["04_master_dictionaries.txt"].append(
                    "\n4.8b CONTROLS DIFFS ACROSS ACTIVE USERS\n" + df_to_pretty(diffs, max_rows=300)
                )
            elif uc_err:
                sections["04_master_dictionaries.txt"].append(f"\n4.8 USER_CONTROLS ERROR: {uc_err}\n")

        # ------------------------------------------------------------------
        # 5. TRANSACTIONAL TAXONOMIES & VOLUME AUDIT
        # ------------------------------------------------------------------
        run_section(
            sections,
            "05_transactional_audit.txt",
            "5.1 SALES_TRANS_H BY YEAR, STORE, BILL_TYP, STH_FLAG",
            conn,
            """
            SELECT YEAR(sec_insert_date) AS yr, sto_id, bill_typ, sth_flag,
                   COUNT(*) AS bills,
                   MIN(sec_insert_date) AS min_dt, MAX(sec_insert_date) AS max_dt,
                   SUM(total_bill) AS sum_total_bill,
                   SUM(total_bill_after_disc) AS sum_after_disc,
                   SUM(ISNULL(sth_extra_expenses, 0)) AS sum_extra_exp,
                   SUM(ISNULL(total_des_mon, 0)) AS sum_disc_mon
            FROM sales_trans_h WITH (NOLOCK)
            GROUP BY YEAR(sec_insert_date), sto_id, bill_typ, sth_flag
            ORDER BY yr, sto_id, bill_typ
            """,
        )

        run_section(
            sections,
            "05_transactional_audit.txt",
            "5.2 SALES_TRANS_PAYMENT & SALES_RETURN_PAYMENT BREAKDOWNS",
            conn,
            """
            SELECT stp_sto_id, stp_pt_id, stp_fcs_id, COUNT(*) AS rows_cnt, SUM(stp_value) AS sum_val
            FROM sales_trans_payment WITH (NOLOCK)
            GROUP BY stp_sto_id, stp_pt_id, stp_fcs_id
            ORDER BY stp_sto_id, stp_pt_id, stp_fcs_id
            """,
        )
        run_section(
            sections,
            "05_transactional_audit.txt",
            "5.2b SALES_RETURN_PAYMENT BREAKDOWN",
            conn,
            """
            SELECT srp_sto_id, srp_sr_type, srp_pt_id, srp_fcs_id, COUNT(*) AS rows_cnt, SUM(srp_value) AS sum_val
            FROM sales_return_payment WITH (NOLOCK)
            GROUP BY srp_sto_id, srp_sr_type, srp_pt_id, srp_fcs_id
            ORDER BY srp_sto_id, srp_pt_id
            """,
        )

        run_section(
            sections,
            "05_transactional_audit.txt",
            "5.3 PUR_TRANS_H BY YEAR, STORE, PUR_TYP, BILL_STATUS, PTH_SELL_BACK",
            conn,
            """
            SELECT YEAR(sec_insert_date) AS yr, sto_id, pur_typ, bill_status, ISNULL(pth_sell_back, 0) AS pth_sell_back,
                   COUNT(*) AS bills,
                   MIN(sec_insert_date) AS min_dt, MAX(sec_insert_date) AS max_dt,
                   SUM(total_bill) AS sum_total_bill,
                   SUM(total_after_back) AS sum_after_back,
                   SUM(ISNULL(total_des_mon, 0)) AS sum_disc_mon,
                   SUM(ISNULL(p_other_expenses, 0)) AS sum_other_exp,
                   SUM(ISNULL(pth_source_tax, 0)) AS sum_source_tax
            FROM pur_trans_h WITH (NOLOCK)
            GROUP BY YEAR(sec_insert_date), sto_id, pur_typ, bill_status, ISNULL(pth_sell_back, 0)
            ORDER BY yr, sto_id, pur_typ, bill_status, pth_sell_back
            """,
        )

        run_section(
            sections,
            "05_transactional_audit.txt",
            "5.4 ITEM_BACK_H & STORE_TRANS_H SUMMARY",
            conn,
            """
            SELECT ibh_sto_id, ibh_type, ibh_back_reason, COUNT(*) AS cnt, SUM(ibh_total_value) AS sum_val,
                   MIN(sec_insert_date) AS min_dt, MAX(sec_insert_date) AS max_dt
            FROM Item_back_h WITH (NOLOCK)
            GROUP BY ibh_sto_id, ibh_type, ibh_back_reason
            ORDER BY ibh_sto_id, ibh_type
            """,
        )
        run_section(
            sections,
            "05_transactional_audit.txt",
            "5.4b ALL STORE_TRANS_H ROWS",
            conn,
            "SELECT * FROM Store_Trans_h WITH (NOLOCK) ORDER BY stnh_id",
        )

        run_section(
            sections,
            "05_transactional_audit.txt",
            "5.5 F_TRANSACTION_HEADER COMPLETE TAXONOMY",
            conn,
            """
            SELECT fh_trans_type, fh_trans_type2, fh_from_type, fh_to_type, fh_form_type,
                   COUNT(*) AS tx_cnt,
                   SUM(fh_value) AS sum_val,
                   MAX(fh_value) AS max_val,
                   MIN(sec_insert_date) AS min_dt,
                   MAX(sec_insert_date) AS max_dt,
                   MIN(fh_notes) AS sample_note_1,
                   MAX(fh_notes) AS sample_note_2
            FROM F_Transaction_Header WITH (NOLOCK)
            GROUP BY fh_trans_type, fh_trans_type2, fh_from_type, fh_to_type, fh_form_type
            ORDER BY tx_cnt DESC
            """,
        )

        run_section(
            sections,
            "05_transactional_audit.txt",
            "5.6 F_TRANSACTION_HEADER_EXT & F_NOTICES SUMMARY",
            conn,
            """
            SELECT e.fhe_paper_type, e.fhe_paper_status, e.fhe_start,
                   h.fh_trans_type, h.fh_from_type, h.fh_to_type,
                   COUNT(*) AS cnt, SUM(h.fh_value) AS sum_val
            FROM F_Transaction_Header_Ext e WITH (NOLOCK)
            JOIN F_Transaction_Header h WITH (NOLOCK) ON h.fh_id = e.fh_id
            GROUP BY e.fhe_paper_type, e.fhe_paper_status, e.fhe_start, h.fh_trans_type, h.fh_from_type, h.fh_to_type
            """,
        )
        run_section(
            sections,
            "05_transactional_audit.txt",
            "5.6b F_NOTICES ALL ROWS",
            conn,
            """
            SELECT n.fn_id, n.fn_type, n.fn_who_type, n.fn_who_id, n.fn_value, n.fn_cause_id,
                   c.fnc_name_ar, n.fn_notes, n.sec_insert_uid, n.sec_insert_date
            FROM F_Notices n WITH (NOLOCK)
            LEFT JOIN F_Notices_Causes c WITH (NOLOCK) ON c.fnc_id = n.fn_cause_id
            ORDER BY n.fn_id
            """,
            max_rows=300,
        )

        run_section(
            sections,
            "05_transactional_audit.txt",
            "5.7 F_AUTO_DOC_H BY FAH_TYPE & FORM_NAME",
            conn,
            """
            SELECT fah_type, fah_form_name, fah_sto_id, fah_manual_doc,
                   COUNT(*) AS doc_cnt, SUM(fah_total_value) AS sum_val,
                   MIN(sec_insert_date) AS min_dt, MAX(sec_insert_date) AS max_dt
            FROM F_Auto_Doc_h WITH (NOLOCK)
            GROUP BY fah_type, fah_form_name, fah_sto_id, fah_manual_doc
            ORDER BY doc_cnt DESC
            """,
        )

        run_section(
            sections,
            "05_transactional_audit.txt",
            "5.7b F_AUTO_DOC_D TOP 60 DEBIT/CREDIT ACCOUNT PAIRS",
            conn,
            """
            SELECT TOP 60
                fad_D_Account_id, fad_D_Account_name, fad_D_object,
                fad_C_Account_id, fad_C_Account_name, fad_C_object,
                COUNT(*) AS line_cnt, SUM(fad_value) AS sum_val
            FROM F_Auto_Doc_d WITH (NOLOCK)
            GROUP BY fad_D_Account_id, fad_D_Account_name, fad_D_object,
                     fad_C_Account_id, fad_C_Account_name, fad_C_object
            ORDER BY line_cnt DESC
            """,
        )

        run_section(
            sections,
            "05_transactional_audit.txt",
            "5.8 SHIFT_CHANGES SUMMARY & ICS_MONTH_CLOSE SNAPSHOTS",
            conn,
            """
            SELECT sc_fcs_id, sc_cashier_id,
                   COUNT(*) AS shift_cnt,
                   MIN(sc_shift_start_time) AS min_start,
                   MAX(sec_insert_date) AS max_close,
                   SUM(sc_trans_value) AS sum_vault_drops,
                   SUM(sc_curr_credit) AS sum_curr_visa,
                   SUM(sc_act_credit) AS sum_act_visa,
                   SUM(CASE WHEN sc_act_cash = 0 AND sc_trans_value > 0 THEN 1 ELSE 0 END) AS quick_close_cnt
            FROM Shift_Changes WITH (NOLOCK)
            GROUP BY sc_fcs_id, sc_cashier_id
            """,
        )
        run_section(
            sections,
            "05_transactional_audit.txt",
            "5.8b ICS_MONTH_CLOSE SNAPSHOT TIMESTAMPS",
            conn,
            """
            SELECT sec_insert_date, sto_id, COUNT(*) AS batch_rows, SUM(itm_qty) AS sum_unit3_qty
            FROM ICS_Month_Close WITH (NOLOCK)
            GROUP BY sec_insert_date, sto_id
            ORDER BY sec_insert_date DESC, sto_id
            """,
            max_rows=200,
        )

        # ------------------------------------------------------------------
        # 6. DATA QUALITY, ANOMALIES & RECONCILIATION PROBES
        # ------------------------------------------------------------------
        run_section(
            sections,
            "06_anomalies_and_reconciliation.txt",
            "6.1 EXTREME SALES_TRANS_H BILLS (extra_exp > 500 OR total_after_disc > 25000 OR total_bill <= 0)",
            conn,
            """
            SELECT TOP 50 sth_id, sto_id, cust_id, bill_typ, total_bill, total_bill_after_disc,
                   sth_extra_expenses, total_dis_per, total_des_mon, fh_id, sec_insert_uid, sec_insert_date, sth_notice
            FROM sales_trans_h WITH (NOLOCK)
            WHERE ISNULL(sth_extra_expenses, 0) > 500 OR total_bill_after_disc > 25000 OR total_bill <= 0
            ORDER BY total_bill_after_disc DESC
            """,
        )

        run_section(
            sections,
            "06_anomalies_and_reconciliation.txt",
            "6.2 UNIT / PRICE WATCHDOG IN LIVE STOCK (ICS itm_qty > 0)",
            conn,
            """
            SELECT ics.sto_id, ics.itm_id, ic.itm_code, ic.itm_unit1_unit2, ic.itm_unit1_unit3,
                   ics.itm_qty, ics.pharm_price, ics.sell_price, ic.itm_def_sell_price
            FROM Item_Class_Store ics WITH (NOLOCK)
            JOIN Item_Catalog ic WITH (NOLOCK) ON ic.itm_id = ics.itm_id
            WHERE ics.itm_qty > 0
              AND (
                  (ISNULL(ic.itm_unit1_unit3, 1) >= 20 AND ics.pharm_price < 5)
                  OR ics.pharm_price > ISNULL(NULLIF(ic.itm_def_sell_price, 0), 999999) * 1.1
                  OR ISNULL(ic.itm_unit1_unit3, 0) <= 0
              )
            ORDER BY ics.itm_id
            """,
        )

        run_section(
            sections,
            "06_anomalies_and_reconciliation.txt",
            "6.3 ITEM_OBJECTS MULTI-BARCODE STATS",
            conn,
            """
            SELECT COUNT(*) AS items_with_multiple_barcodes, SUM(cnt) AS total_barcode_rows_for_multi
            FROM (
                SELECT io_itm_id, COUNT(*) AS cnt
                FROM Item_Objects WITH (NOLOCK)
                GROUP BY io_itm_id
                HAVING COUNT(*) > 1
            ) t
            """,
        )

        run_section(
            sections,
            "06_anomalies_and_reconciliation.txt",
            "6.4 LIVE BATCH COST TRACEABILITY (ICS itm_qty > 0 vs pur_trans_d & Stock_Open_d)",
            conn,
            """
            SELECT
                ics.sto_id,
                COUNT(*) AS live_batches,
                SUM(CASE WHEN EXISTS (
                    SELECT 1 FROM pur_trans_d ptd WITH (NOLOCK)
                    JOIN pur_trans_h pth WITH (NOLOCK) ON pth.pth_id = ptd.pth_id
                    WHERE pth.sto_id = ics.sto_id AND ptd.itm_id = ics.itm_id AND ptd.c_id = ics.c_id
                      AND pth.bill_status <> 1 AND ISNULL(pth.pth_sell_back, 0) = 0
                ) THEN 1 ELSE 0 END) AS matched_in_pur,
                SUM(CASE WHEN EXISTS (
                    SELECT 1 FROM Stock_Open_d sod WITH (NOLOCK)
                    JOIN Stock_Open so WITH (NOLOCK) ON so.so_id = sod.so_id
                    WHERE so.so_sto_id = ics.sto_id AND sod.itm_id = ics.itm_id AND sod.c_id = ics.c_id
                ) THEN 1 ELSE 0 END) AS matched_in_open,
                SUM(CASE WHEN NOT EXISTS (
                    SELECT 1 FROM pur_trans_d ptd WITH (NOLOCK)
                    JOIN pur_trans_h pth WITH (NOLOCK) ON pth.pth_id = ptd.pth_id
                    WHERE pth.sto_id = ics.sto_id AND ptd.itm_id = ics.itm_id AND ptd.c_id = ics.c_id
                      AND pth.bill_status <> 1 AND ISNULL(pth.pth_sell_back, 0) = 0
                ) AND NOT EXISTS (
                    SELECT 1 FROM Stock_Open_d sod WITH (NOLOCK)
                    JOIN Stock_Open so WITH (NOLOCK) ON so.so_id = sod.so_id
                    WHERE so.so_sto_id = ics.sto_id AND sod.itm_id = ics.itm_id AND sod.c_id = ics.c_id
                ) THEN 1 ELSE 0 END) AS unmatched_batches
            FROM Item_Class_Store ics WITH (NOLOCK)
            WHERE ics.itm_qty > 0
            GROUP BY ics.sto_id
            """,
        )

        run_section(
            sections,
            "06_anomalies_and_reconciliation.txt",
            "6.5 CUSTOMER CREDIT DRIFT CHECK (Customer.cust_current_credit vs v_CustTrans)",
            conn,
            """
            SELECT c.cust_id, c.cust_code, c.cust_name_ar,
                   c.cust_current_credit AS stored_credit,
                   ISNULL(v.calc_credit, 0) AS view_credit,
                   c.cust_current_credit - ISNULL(v.calc_credit, 0) AS diff
            FROM Customer c WITH (NOLOCK)
            LEFT JOIN (
                SELECT CustId, SUM(TransValue) AS calc_credit
                FROM v_CustTrans WITH (NOLOCK)
                GROUP BY CustId
            ) v ON v.CustId = c.cust_id
            WHERE ABS(c.cust_current_credit - ISNULL(v.calc_credit, 0)) > 0.05
            ORDER BY ABS(c.cust_current_credit - ISNULL(v.calc_credit, 0)) DESC
            """,
        )

        run_section(
            sections,
            "06_anomalies_and_reconciliation.txt",
            "6.6 VENDOR CREDIT DRIFT CHECK (Vendor.ven_current_credit vs v_VenTrans)",
            conn,
            """
            SELECT vnd.ven_id, vnd.ven_code, vnd.ven_name_ar,
                   vnd.ven_current_credit AS stored_credit,
                   ISNULL(v.calc_credit, 0) AS view_credit,
                   vnd.ven_current_credit - ISNULL(v.calc_credit, 0) AS diff
            FROM Vendor vnd WITH (NOLOCK)
            LEFT JOIN (
                SELECT VenID, SUM(TransValue) AS calc_credit
                FROM v_VenTrans WITH (NOLOCK)
                GROUP BY VenID
            ) v ON v.VenID = vnd.ven_id
            WHERE ABS(vnd.ven_current_credit - ISNULL(v.calc_credit, 0)) > 0.05
            ORDER BY ABS(vnd.ven_current_credit - ISNULL(v.calc_credit, 0)) DESC
            """,
        )

        run_section(
            sections,
            "06_anomalies_and_reconciliation.txt",
            "6.7 ITEM_QUANTITY_CHANGES BY CAUSE & INVENTORY_H SUMMARY & SHORTAGE CHECK",
            conn,
            """
            SELECT iqc.iqc_store_id, iqc.iqc_dc_id, dc.dc_name_ar,
                   COUNT(*) AS cnt,
                   SUM(iqc.iqc_new_quantity - iqc.iqc_old_quantity) AS net_unit3_delta
            FROM Item_Quantity_Changes iqc WITH (NOLOCK)
            LEFT JOIN destroy_causes dc WITH (NOLOCK) ON dc.dc_id = iqc.iqc_dc_id
            GROUP BY iqc.iqc_store_id, iqc.iqc_dc_id, dc.dc_name_ar
            ORDER BY cnt DESC
            """,
        )
        run_section(
            sections,
            "06_anomalies_and_reconciliation.txt",
            "6.7b V_CUSTTRANSCLASS NUMERIC SAFETY CHECK & GENERAL SALES RETURN BILL_STATUS CHECK",
            conn,
            """
            SELECT COUNT(*) AS bad_pth_sell_back_cancelled
            FROM pur_trans_h WITH (NOLOCK)
            WHERE pth_sell_back = 1 AND bill_status = 1
            """,
        )
        run_section(
            sections,
            "06_anomalies_and_reconciliation.txt",
            "6.7c V_CUSTTRANSCLASS ROW COUNT TEST (TESTS NON-NUMERIC USERID ERROR)",
            conn,
            "SELECT COUNT(*) AS cust_cnt FROM v_CustTransClass WITH (NOLOCK)",
        )

    # ----------------------------------------------------------------------
    # WRITE INDIVIDUAL FILES + COMBINED SINGLE UPLOAD FILE
    # ----------------------------------------------------------------------
    combined_parts = []

    if functions_sql_text:
        sql_content = "\n".join(functions_sql_text)
        sql_path = os.path.join(OUT_DIR, "02_functions_definitions.sql")
        with open(sql_path, "w", encoding="utf-8") as f:
            f.write(sql_content)
        combined_parts.append(sql_content)

    if indexes_df_saved is not None:
        idx_csv_path = os.path.join(OUT_DIR, "03_indexes.csv")
        indexes_df_saved.to_csv(idx_csv_path, index=False, encoding="utf-8-sig")

    for fname, blocks in sorted(sections.items()):
        text_body = "\n".join(blocks)
        fpath = os.path.join(OUT_DIR, fname)
        with open(fpath, "w", encoding="utf-8") as f:
            f.write(text_body)
        combined_parts.append(f"\n\n#################### FILE: {fname} ####################\n{text_body}")

    combined_path = os.path.join(OUT_DIR, "ALL_DIAGNOSTICS_COMBINED.txt")
    with open(combined_path, "w", encoding="utf-8") as f:
        f.write("\n".join(combined_parts))

    print(f"Done. Share this single file: {combined_path}")


if __name__ == "__main__":
    main()