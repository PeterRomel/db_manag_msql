"""
dna_extract_and_diff.py
-----------------------
Connects READ-ONLY to BOTH:
  - OLD DB: localhost,1433 (container 'pharmacy_db', database 'genius')
  - NEW DB: localhost,1434 (container 'genius_new_audit', database 'Genius_New')

Outputs (no terminal spam):
  1. outputs/Genius_DNA_New/   -> Full CSV + SQL DNA dump of the new database
  2. outputs/DNA_DIFF_REPORT.txt -> Complete side-by-side comparison of Old vs. New
"""

import os
import difflib
import urllib.parse
import pandas as pd
from sqlalchemy import create_engine, text

# ------------------------------------------------------------------------------
# 1. CONNECTION SETTINGS (Matches your exact Docker containers)
# ------------------------------------------------------------------------------
OLD_SERVER = os.getenv("GENIUS_DB_SERVER", "localhost,1433")
OLD_DB = os.getenv("GENIUS_DB_NAME", "genius")      # Exact DB name from auto_bridge_convert.sh
OLD_USER = os.getenv("GENIUS_DB_USER", "sa")
OLD_PASS = os.getenv("GENIUS_DB_PASSWORD", "Emma@2015")

NEW_SERVER = os.getenv("GENIUS_NEW_DB_SERVER", "localhost,1434")
NEW_DB = os.getenv("GENIUS_NEW_DB_NAME", "Genius_New")
NEW_USER = os.getenv("GENIUS_NEW_DB_USER", "sa")
NEW_PASS = os.getenv("GENIUS_NEW_DB_PASSWORD", "Emma@2015")

NEW_DNA_DIR = "outputs/Genius_DNA_New"
os.makedirs(NEW_DNA_DIR, exist_ok=True)
DIFF_REPORT_PATH = "outputs/DNA_DIFF_REPORT.txt"


def make_engine(server: str, db: str, user: str, pwd: str):
    """Build a SQLAlchemy engine using ODBC Driver 18 for MS SQL Server."""
    params = urllib.parse.quote_plus(
        f"DRIVER={{ODBC Driver 18 for SQL Server}};"
        f"SERVER={server};DATABASE={db};UID={user};PWD={pwd};"
        f"TrustServerCertificate=yes;"
    )
    return create_engine(f"mssql+pyodbc:///?odbc_connect={params}", pool_pre_ping=True)


# ------------------------------------------------------------------------------
# 2. METADATA EXTRACTION QUERIES (READ-ONLY SYSTEM VIEWS)
# ------------------------------------------------------------------------------

# Engine version, compatibility level, recovery model, and MDF/LDF sizes on disk
SQL_INFO = """
SELECT @@VERSION AS sql_version,
       DB_NAME() AS db_name,
       d.compatibility_level,
       d.recovery_model_desc,
       (SELECT SUM(size) * 8.0 / 1024 FROM sys.database_files WHERE type = 0) AS mdf_size_mb,
       (SELECT SUM(size) * 8.0 / 1024 FROM sys.database_files WHERE type = 1) AS ldf_size_mb
FROM sys.databases d WITH (NOLOCK)
WHERE d.name = DB_NAME()
"""

# Every user table, exact row count (index_id 0=heap, 1=clustered), and KB used/allocated
SQL_TABLES = """
SELECT s.name AS schema_name,
       t.name AS table_name,
       SUM(CASE WHEN p.index_id IN (0, 1) THEN p.rows ELSE 0 END) AS row_count,
       SUM(a.total_pages) * 8 AS total_space_kb,
       SUM(a.used_pages) * 8 AS used_space_kb,
       CASE WHEN SUM(CASE WHEN p.index_id IN (0, 1) THEN p.rows ELSE 0 END) > 0 THEN 'ACTIVE' ELSE 'EMPTY' END AS status
FROM sys.tables t WITH (NOLOCK)
JOIN sys.schemas s WITH (NOLOCK) ON t.schema_id = s.schema_id
JOIN sys.indexes i WITH (NOLOCK) ON t.object_id = i.object_id
JOIN sys.partitions p WITH (NOLOCK) ON i.object_id = p.object_id AND i.index_id = p.index_id
JOIN sys.allocation_units a WITH (NOLOCK) ON p.partition_id = a.container_id
WHERE t.is_ms_shipped = 0
GROUP BY s.name, t.name
ORDER BY row_count DESC, t.name
"""

# Every column of every user table (type, length, precision, scale, identity, default)
SQL_COLUMNS = """
SELECT s.name AS schema_name,
       t.name AS table_name,
       c.column_id,
       c.name AS column_name,
       ty.name AS data_type,
       c.max_length,
       c.precision,
       c.scale,
       c.is_nullable,
       c.is_identity,
       c.is_computed,
       ISNULL(dc.definition, '') AS default_constraint
FROM sys.columns c WITH (NOLOCK)
JOIN sys.tables t WITH (NOLOCK) ON c.object_id = t.object_id
JOIN sys.schemas s WITH (NOLOCK) ON t.schema_id = s.schema_id
JOIN sys.types ty WITH (NOLOCK) ON c.user_type_id = ty.user_type_id
LEFT JOIN sys.default_constraints dc WITH (NOLOCK) ON c.default_object_id = dc.object_id
WHERE t.is_ms_shipped = 0
ORDER BY s.name, t.name, c.column_id
"""

# All Primary Key constraints
SQL_PKS = """
SELECT s.name AS schema_name, t.name AS table_name, kc.name AS pk_name,
       c.name AS column_name, ic.key_ordinal AS position
FROM sys.key_constraints kc WITH (NOLOCK)
JOIN sys.tables t WITH (NOLOCK) ON kc.parent_object_id = t.object_id
JOIN sys.schemas s WITH (NOLOCK) ON t.schema_id = s.schema_id
JOIN sys.index_columns ic WITH (NOLOCK) ON kc.parent_object_id = ic.object_id AND kc.unique_index_id = ic.index_id
JOIN sys.columns c WITH (NOLOCK) ON ic.object_id = c.object_id AND ic.column_id = c.column_id
WHERE kc.type = 'PK'
ORDER BY s.name, t.name, ic.key_ordinal
"""

# All Foreign Key constraints (0 in old DB; check if the update added any!)
SQL_FKS = """
SELECT fk.name AS foreign_key_name,
       ps.name AS parent_schema, pt.name AS parent_table, pc.name AS parent_column,
       rs.name AS referenced_schema, rt.name AS referenced_table, rc.name AS referenced_column,
       fk.delete_referential_action_desc AS on_delete,
       fk.update_referential_action_desc AS on_update
FROM sys.foreign_keys fk WITH (NOLOCK)
JOIN sys.foreign_key_columns fkc WITH (NOLOCK) ON fk.object_id = fkc.constraint_object_id
JOIN sys.tables pt WITH (NOLOCK) ON fkc.parent_object_id = pt.object_id
JOIN sys.schemas ps WITH (NOLOCK) ON pt.schema_id = ps.schema_id
JOIN sys.columns pc WITH (NOLOCK) ON fkc.parent_object_id = pc.object_id AND fkc.parent_column_id = pc.column_id
JOIN sys.tables rt WITH (NOLOCK) ON fkc.referenced_object_id = rt.object_id
JOIN sys.schemas rs WITH (NOLOCK) ON rt.schema_id = rs.schema_id
JOIN sys.columns rc WITH (NOLOCK) ON fkc.referenced_object_id = rc.object_id AND fkc.referenced_column_id = rc.column_id
ORDER BY fk.name, fkc.constraint_column_id
"""

# All Views + full SQL source code
SQL_VIEWS = """
SELECT s.name AS schema_name, v.name AS view_name, v.create_date, v.modify_date,
       ISNULL(m.definition, '') AS definition
FROM sys.views v WITH (NOLOCK)
JOIN sys.schemas s WITH (NOLOCK) ON v.schema_id = s.schema_id
LEFT JOIN sys.sql_modules m WITH (NOLOCK) ON v.object_id = m.object_id
ORDER BY s.name, v.name
"""

# All Stored Procedures + full SQL source code
SQL_PROCS = """
SELECT s.name AS schema_name, p.name AS procedure_name, p.create_date, p.modify_date,
       ISNULL(m.definition, '') AS definition
FROM sys.procedures p WITH (NOLOCK)
JOIN sys.schemas s WITH (NOLOCK) ON p.schema_id = s.schema_id
LEFT JOIN sys.sql_modules m WITH (NOLOCK) ON p.object_id = m.object_id
WHERE p.is_ms_shipped = 0
ORDER BY s.name, p.name
"""

# All Table Triggers + full SQL source code
SQL_TRIGGERS = """
SELECT s.name AS parent_schema, o.name AS parent_table_or_view, tr.name AS trigger_name,
       tr.is_disabled, tr.is_instead_of_trigger, tr.create_date, tr.modify_date,
       ISNULL(m.definition, '') AS definition
FROM sys.triggers tr WITH (NOLOCK)
JOIN sys.objects o WITH (NOLOCK) ON tr.parent_id = o.object_id
JOIN sys.schemas s WITH (NOLOCK) ON o.schema_id = s.schema_id
LEFT JOIN sys.sql_modules m WITH (NOLOCK) ON tr.object_id = m.object_id
WHERE tr.parent_class = 1
ORDER BY s.name, o.name, tr.name
"""


def extract_all(eng):
    """Run all metadata queries against one SQL Server connection."""
    with eng.connect() as conn:
        return {
            "info": pd.read_sql(text(SQL_INFO), conn),
            "tables": pd.read_sql(text(SQL_TABLES), conn),
            "columns": pd.read_sql(text(SQL_COLUMNS), conn),
            "pks": pd.read_sql(text(SQL_PKS), conn),
            "fks": pd.read_sql(text(SQL_FKS), conn),
            "views": pd.read_sql(text(SQL_VIEWS), conn),
            "procs": pd.read_sql(text(SQL_PROCS), conn),
            "triggers": pd.read_sql(text(SQL_TRIGGERS), conn),
        }


def safe_query(eng, sql: str) -> pd.DataFrame:
    """Run an exploratory query safely; returns error text instead of crashing if schema changed."""
    try:
        with eng.connect() as conn:
            return pd.read_sql(text(sql), conn)
    except Exception as ex:
        return pd.DataFrame([{"error": str(ex)}])


# ------------------------------------------------------------------------------
# 3. EXTRACT BOTH DATABASES & SAVE FULL NEW DNA BUNDLE
# ------------------------------------------------------------------------------
old_eng = make_engine(OLD_SERVER, OLD_DB, OLD_USER, OLD_PASS)
new_eng = make_engine(NEW_SERVER, NEW_DB, NEW_USER, NEW_PASS)

old_dna = extract_all(old_eng)
new_dna = extract_all(new_eng)

# Save new database DNA files in the exact same structure as Genius_DNA_Extraction/
new_dna["tables"].to_csv(os.path.join(NEW_DNA_DIR, "201- tables_overview.csv"), index=False)
new_dna["columns"].to_csv(os.path.join(NEW_DNA_DIR, "202- columns_schema.csv"), index=False)
new_dna["pks"].to_csv(os.path.join(NEW_DNA_DIR, "203- primary_keys.csv"), index=False)
new_dna["fks"].to_csv(os.path.join(NEW_DNA_DIR, "204- foreign_keys.csv"), index=False)
new_dna["views"].drop(columns=["definition"]).to_csv(os.path.join(NEW_DNA_DIR, "301- views_metadata.csv"), index=False)
new_dna["procs"].drop(columns=["definition"]).to_csv(os.path.join(NEW_DNA_DIR, "401- procedures_metadata.csv"), index=False)
new_dna["triggers"].drop(columns=["definition"]).to_csv(os.path.join(NEW_DNA_DIR, "501- triggers_metadata.csv"), index=False)

for fname, df_obj, name_col in [
    ("302- all_views_definitions.sql", new_dna["views"], "view_name"),
    ("403- all_procedures_definitions.sql", new_dna["procs"], "procedure_name"),
    ("502- all_triggers_definitions.sql", new_dna["triggers"], "trigger_name"),
]:
    with open(os.path.join(NEW_DNA_DIR, fname), "w", encoding="utf-8") as sf:
        for _, r in df_obj.iterrows():
            sf.write(f"-- {r[name_col]}\n{r['definition']}\nGO\n\n")


# ------------------------------------------------------------------------------
# 4. GENERATE COMPLETE SIDE-BY-SIDE DIFF REPORT (WRITTEN STRICTLY TO FILE)
# ------------------------------------------------------------------------------
with open(DIFF_REPORT_PATH, "w", encoding="utf-8") as f:
    f.write("GENIUS OLD (1433) VS. NEW (1434) — COMPLETE SCHEMA & DATA DNA DIFF\n")
    f.write("=" * 88 + "\n\n")

    # Section 1: Storage & DB Properties (shows MDF/LDF sizes & compatibility level)
    f.write("=== 1. ENGINE, FILES & STORAGE COMPARISON ===\n")
    f.write("[OLD - 1433]\n" + old_dna["info"].to_string(index=False) + "\n\n")
    f.write("[NEW - 1434]\n" + new_dna["info"].to_string(index=False) + "\n\n")

    # Section 2 & 3: Added/Dropped tables & Row/Space changes per table
    t_old = old_dna["tables"].copy()
    t_new = new_dna["tables"].copy()
    t_old["key"] = t_old["schema_name"] + "." + t_old["table_name"]
    t_new["key"] = t_new["schema_name"] + "." + t_new["table_name"]
    added_tbls = sorted(set(t_new["key"]) - set(t_old["key"]))
    dropped_tbls = sorted(set(t_old["key"]) - set(t_new["key"]))

    f.write("=== 2. TABLES ADDED OR DROPPED ===\n")
    f.write(f"Added Tables ({len(added_tbls)}): {added_tbls}\n")
    f.write(f"Dropped Tables ({len(dropped_tbls)}): {dropped_tbls}\n\n")

    t_cmp = t_old.merge(t_new, on="key", how="outer", suffixes=("_old", "_new")).fillna(0)
    t_cmp["row_diff"] = t_cmp["row_count_new"] - t_cmp["row_count_old"]
    t_cmp["kb_diff"] = t_cmp["total_space_kb_new"] - t_cmp["total_space_kb_old"]
    changed_tbls = t_cmp[(t_cmp["row_diff"] != 0) | (t_cmp["kb_diff"] != 0)].sort_values("kb_diff")

    f.write("=== 3. TABLE SIZE & ROW COUNT CHANGES (SORTED BY SPACE DELTA) ===\n")
    f.write(
        changed_tbls[[
            "key", "row_count_old", "row_count_new", "row_diff",
            "total_space_kb_old", "total_space_kb_new", "kb_diff"
        ]].to_string(index=False) + "\n\n"
    )

    # Section 4: Column Additions, Removals, or Type/Nullability/Default Changes
    c_old = old_dna["columns"].copy()
    c_new = new_dna["columns"].copy()
    c_old["col_key"] = c_old["schema_name"] + "." + c_old["table_name"] + "." + c_old["column_name"]
    c_new["col_key"] = c_new["schema_name"] + "." + c_new["table_name"] + "." + c_new["column_name"]
    c_cmp = c_old.merge(c_new, on="col_key", how="outer", suffixes=("_old", "_new"))

    added_cols = c_cmp[c_cmp["table_name_old"].isna()][["col_key", "data_type_new", "max_length_new", "is_nullable_new"]]
    dropped_cols = c_cmp[c_cmp["table_name_new"].isna()][["col_key", "data_type_old", "max_length_old"]]
    both_cols = c_cmp.dropna(subset=["table_name_old", "table_name_new"])
    mod_cols = both_cols[
        (both_cols["data_type_old"] != both_cols["data_type_new"]) |
        (both_cols["max_length_old"] != both_cols["max_length_new"]) |
        (both_cols["precision_old"] != both_cols["precision_new"]) |
        (both_cols["scale_old"] != both_cols["scale_new"]) |
        (both_cols["is_nullable_old"] != both_cols["is_nullable_new"]) |
        (both_cols["is_identity_old"] != both_cols["is_identity_new"]) |
        (both_cols["default_constraint_old"] != both_cols["default_constraint_new"])
    ]

    f.write("=== 4. COLUMN SCHEMA CHANGES ===\n")
    f.write(f"Added Columns: {len(added_cols)}\n")
    if len(added_cols):
        f.write(added_cols.to_string(index=False) + "\n")
    f.write(f"\nDropped Columns: {len(dropped_cols)}\n")
    if len(dropped_cols):
        f.write(dropped_cols.to_string(index=False) + "\n")
    f.write(f"\nModified Columns: {len(mod_cols)}\n")
    if len(mod_cols):
        f.write(mod_cols[[
            "col_key", "data_type_old", "data_type_new", "max_length_old", "max_length_new",
            "is_nullable_old", "is_nullable_new", "default_constraint_old", "default_constraint_new"
        ]].to_string(index=False) + "\n")
    f.write("\n")

    # Section 5: Primary Key & Foreign Key changes
    f.write("=== 5. PRIMARY KEY & FOREIGN KEY CHANGES ===\n")
    f.write(f"Old FKs: {len(old_dna['fks'])} | New FKs: {len(new_dna['fks'])}\n")
    if len(new_dna["fks"]):
        f.write(new_dna["fks"].to_string(index=False) + "\n")
    pk_old_set = set((old_dna["pks"]["table_name"] + "." + old_dna["pks"]["column_name"]).tolist())
    pk_new_set = set((new_dna["pks"]["table_name"] + "." + new_dna["pks"]["column_name"]).tolist())
    f.write(f"Added PK cols: {sorted(pk_new_set - pk_old_set)}\n")
    f.write(f"Removed PK cols: {sorted(pk_old_set - pk_new_set)}\n\n")

    # Section 6: Line-by-line code diffs for Views, Stored Procedures & Triggers
    def diff_sql_objects(label: str, df_o: pd.DataFrame, df_n: pd.DataFrame, name_col: str):
        f.write(f"=== 6. {label} CODE DIFF ===\n")
        map_o = {r[name_col]: r["definition"].strip() for _, r in df_o.iterrows()}
        map_n = {r[name_col]: r["definition"].strip() for _, r in df_n.iterrows()}
        f.write(f"Added: {sorted(set(map_n) - set(map_o))}\n")
        f.write(f"Removed: {sorted(set(map_o) - set(map_n))}\n")
        for nm in sorted(set(map_o) & set(map_n)):
            if map_o[nm] != map_n[nm]:
                f.write(f"\n--- MODIFIED {label}: {nm} ---\n")
                diff_lines = difflib.unified_diff(
                    map_o[nm].splitlines(), map_n[nm].splitlines(),
                    fromfile=f"OLD/{nm}", tofile=f"NEW/{nm}", lineterm=""
                )
                f.write("\n".join(diff_lines) + "\n")
        for nm in sorted(set(map_n) - set(map_o)):
            f.write(f"\n+++ NEW {label}: {nm} +++\n{map_n[nm]}\n")
        f.write("\n")

    diff_sql_objects("VIEWS", old_dna["views"], new_dna["views"], "view_name")
    diff_sql_objects("PROCEDURES", old_dna["procs"], new_dna["procs"], "procedure_name")
    diff_sql_objects("TRIGGERS", old_dna["triggers"], new_dna["triggers"], "trigger_name")

    # Section 7 & 8: Exact changelog executed by e-Plus support during the update
    f.write("=== 7. RECENT SCRIPTS / UPDATES LOGGED IN NEW DB (TOP 50) ===\n")
    f.write(safe_query(new_eng, """
        SELECT TOP 50 sc_id, sc_user, sc_note, sec_insert_date, LEFT(sc_text, 280) AS sc_text_preview
        FROM scripts WITH (NOLOCK) ORDER BY sc_id DESC
    """).to_string(index=False) + "\n\n")

    f.write("=== 8. SYS_SETTING & VERSIONUPDATES IN NEW DB ===\n")
    f.write(safe_query(new_eng, """
        SELECT LastScriptId, UpdatedDatabase, Latestversion, last_month_close_dt, has_replication, stock_avg_cost
        FROM Sys_setting WITH (NOLOCK)
    """).to_string(index=False) + "\n\n")
    f.write(safe_query(new_eng, "SELECT TOP 10 * FROM VersionUpdates WITH (NOLOCK) ORDER BY vu_id DESC").to_string(index=False) + "\n\n")

    # Section 9: Latest activity date ranges in key operational tables
    f.write("=== 9. LATEST DATE RANGES IN NEW DB ===\n")
    f.write(safe_query(new_eng, """
        SELECT 'sales_trans_h' AS tbl, COUNT(*) AS cnt, MIN(sec_insert_date) AS min_dt, MAX(sec_insert_date) AS max_dt FROM sales_trans_h WITH (NOLOCK)
        UNION ALL SELECT 'pur_trans_h', COUNT(*), MIN(sec_insert_date), MAX(sec_insert_date) FROM pur_trans_h WITH (NOLOCK)
        UNION ALL SELECT 'F_Transaction_Header', COUNT(*), MIN(sec_insert_date), MAX(sec_insert_date) FROM F_Transaction_Header WITH (NOLOCK)
        UNION ALL SELECT 'Item_Class_Store', COUNT(*), MIN(sec_insert_date), MAX(sec_update_date) FROM Item_Class_Store WITH (NOLOCK)
    """).to_string(index=False) + "\n")

print(f"New DNA saved to {NEW_DNA_DIR}/ and full diff written to {DIFF_REPORT_PATH}")