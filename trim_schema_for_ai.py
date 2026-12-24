import os
import re
import pandas as pd

# =============================================================================
# CONFIGURATION
# =============================================================================
INPUT_DIR = os.getenv("GENIUS_OUTPUT_DIR", "Genius_DNA_Extraction_PostDec2026")
OUT_DIR = "outputs"
os.makedirs(OUT_DIR, exist_ok=True)

# Tables explicitly kept even if 0 rows and not referenced by DDL
FORCE_KEEP = {
    "item_catalog_del",  # New Dec 2026 itm_data column
}

# Dead/legacy/static tables safe to trim even though row_count > 0
# (Auto-protected if referenced by any view, SP, function, or trigger!)
LEGACY_DROP_EXACT = {
    "_cat_disc",
    "regions",
    "vendors_catalogs",
    "mon_sal",
    "store_trans_repeated_del",
    "item_class_store_repair",
    "item_class_store_repair_tot",
    "item_catalog_temp",
    "mapping",
    "other_expenses_old_2",
    "sales_trans_d_modified_qnty",
    "sales_not_exist_modified",
    "branches",
    "cities",
    "governorates",
    "barcode_template_exten",
    "barcode_template_header",
    "configurations",
    "ip_settings",
    "new_schema",
    "dbcheckerlog",
    "versionupdates",
    "last_updates",
    "tables_list",
    "sys_flags",
    "qualifications",
    "doctors_specializations",
    "clinic_specializations",
    "emp_work_shifts",
    "emp_salary",
    "b2b_itemsretrieve",
    "item_usage_causes",
    "usage_causes",
    "item_alternates",
    "item_usage_manner",
    "jobs",
    "shortage",
    "sys_params",
    "s_sto",
    "ph_info",
    "backup_jobs",
    "b2b_settings",
    "taxessetting",
}
LEGACY_DROP_PREFIXES = ("item_changes_",)

# DDL files scanned to protect any table referenced by SQL logic
DDL_FILES = [
    os.path.join(INPUT_DIR, "04_Views", "all_views_definitions.sql"),
    os.path.join(INPUT_DIR, "05_Stored_Procedures", "all_procedures_definitions.sql"),
    os.path.join(INPUT_DIR, "06_Functions", "all_functions_definitions.sql"),
    os.path.join(INPUT_DIR, "07_Triggers", "all_triggers_definitions.sql"),
]

# Set True only if you want EVERY table with row_count > 0 kept (ignores LEGACY_DROP_*)
INCLUDE_ALL_ACTIVE_TABLES = False

CTRL_RE = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f]")


def clean(val) -> str:
    if pd.isna(val):
        return ""
    return CTRL_RE.sub("", str(val)).strip()


def format_sql_type(row) -> str:
    dtype = clean(row["data_type"]).lower()
    max_len = row["max_length"]
    char_len = row["char_length"] if "char_length" in row and pd.notna(row["char_length"]) else max_len
    prec = row["precision"]
    scale = row["scale"]

    if dtype in ("nvarchar", "nchar"):
        ln = "max" if int(char_len) == -1 else str(int(char_len))
        return f"{dtype}({ln})"
    if dtype in ("varchar", "char", "varbinary", "binary"):
        ln = "max" if int(max_len) == -1 else str(int(max_len))
        return f"{dtype}({ln})"
    if dtype in ("decimal", "numeric"):
        return f"{dtype}({int(prec)},{int(scale)})"
    if dtype in ("datetime2", "time", "datetimeoffset"):
        return f"{dtype}({int(scale)})"
    return dtype


def format_flags(row) -> str:
    flags = []
    is_null = str(row["is_nullable"]).lower() == "true"
    is_id = str(row["is_identity"]).lower() == "true"
    is_comp = str(row["is_computed"]).lower() == "true"
    comp_def = clean(row.get("computed_definition", ""))
    dflt = clean(row.get("default_constraint", ""))

    if is_null:
        flags.append("N")
    if is_id:
        flags.append("ID")
    if is_comp:
        flags.append(f"COMP:{comp_def}" if comp_def else "COMP")
    if dflt:
        flags.append(f"DEF:{dflt}")
    return ",".join(flags)


def find_ddl_referenced_tables(all_table_names: list) -> set:
    combined = []
    for p in DDL_FILES:
        if os.path.isfile(p):
            with open(p, "r", encoding="utf-8", errors="ignore") as f:
                combined.append(f.read())
    blob = "\n".join(combined)
    # Remove SQL line comments to reduce false positives
    blob = re.sub(r"--[^\n]*", " ", blob)
    referenced = set()
    for tbl in all_table_names:
        # Match standalone table identifier (optional brackets)
        if re.search(rf"(?<![A-Za-z0-9_]){re.escape(tbl)}(?![A-Za-z0-9_])", blob, flags=re.IGNORECASE):
            referenced.add(tbl.lower())
    return referenced


def main():
    overview_path = os.path.join(INPUT_DIR, "02_Tables_Structure", "01_tables_overview.csv")
    cols_path = os.path.join(INPUT_DIR, "02_Tables_Structure", "02_columns_schema.csv")

    df_ov = pd.read_csv(overview_path)
    df_cols = pd.read_csv(cols_path)

    cnt_col = "exact_row_count" if "exact_row_count" in df_ov.columns else "row_count"
    row_counts = {
        clean(r["table_name"]).lower(): int(r[cnt_col]) if pd.notna(r[cnt_col]) else 0
        for _, r in df_ov.iterrows()
    }
    all_tables = sorted(df_cols["table_name"].dropna().unique().tolist())
    ddl_refs = find_ddl_referenced_tables(all_tables)

    kept_tables = {}
    dropped_tables = {}
    for tbl in all_tables:
        tl = tbl.lower()
        rc = row_counts.get(tl, 0)
        is_legacy = (tl in LEGACY_DROP_EXACT) or any(tl.startswith(p) for p in LEGACY_DROP_PREFIXES)

        if tl in ddl_refs:
            kept_tables[tbl] = f"DDL_REF (rows={rc:,})"
        elif tl in FORCE_KEEP:
            kept_tables[tbl] = f"FORCE_KEEP (rows={rc:,})"
        elif rc > 0 and (INCLUDE_ALL_ACTIVE_TABLES or not is_legacy):
            kept_tables[tbl] = f"ACTIVE (rows={rc:,})"
        elif rc > 0 and is_legacy:
            dropped_tables[tbl] = f"LEGACY_DEAD (rows={rc:,})"
        else:
            dropped_tables[tbl] = "EMPTY_UNREFERENCED (rows=0)"

    # Build compact CSV
    df_kept = df_cols[df_cols["table_name"].isin(kept_tables)].copy()
    compact_rows = [
        {
            "table_name": clean(r["table_name"]),
            "column_name": clean(r["column_name"]),
            "sql_type": format_sql_type(r),
            "flags": format_flags(r),
        }
        for _, r in df_kept.iterrows()
    ]
    df_compact = pd.DataFrame(compact_rows)
    out_csv = os.path.join(OUT_DIR, "02_columns_schema_compact.csv")
    df_compact.to_csv(out_csv, index=False, encoding="utf-8-sig")

    # Build ultra-compact Markdown (one line per table — lowest token count!)
    md_lines = [
        "# Genius (`e-Plus 13.0.92`) Active & DDL-Referenced Schema (Compact)",
        "> Flags: `N`=NULLABLE | `ID`=IDENTITY | `COMP`=COMPUTED | `DEF:<expr>`=DEFAULT | No `N` = `NOT NULL`.",
        "> For full list of omitted empty/legacy tables, see `01_tables_overview.csv`.",
        "",
    ]
    for tbl in sorted(kept_tables.keys(), key=lambda x: x.lower()):
        sub = df_compact[df_compact["table_name"] == tbl]
        col_strs = []
        for _, r in sub.iterrows():
            fl = f" [{r['flags']}]" if r["flags"] else ""
            col_strs.append(f"{r['column_name']} {r['sql_type']}{fl}")
        rc = row_counts.get(tbl.lower(), 0)
        md_lines.append(f"## {tbl} ({rc:,} rows)")
        md_lines.append(", ".join(col_strs))
        md_lines.append("")

    out_md = os.path.join(OUT_DIR, "02_columns_schema_compact.md")
    with open(out_md, "w", encoding="utf-8") as f:
        f.write("\n".join(md_lines))

    # Manifest for verification
    orig_bytes = os.path.getsize(cols_path)
    csv_bytes = os.path.getsize(out_csv)
    md_bytes = os.path.getsize(out_md)
    man_lines = [
        "GENIUS SCHEMA TRIM MANIFEST",
        "=" * 60,
        f"Original file: {orig_bytes:,} bytes | {len(df_cols):,} cols | {len(all_tables)} tables",
        f"Compact CSV:   {csv_bytes:,} bytes ({100*(1-csv_bytes/orig_bytes):.1f}% smaller) | {len(df_compact):,} cols | {len(kept_tables)} tables",
        f"Compact MD:    {md_bytes:,} bytes ({100*(1-md_bytes/orig_bytes):.1f}% smaller) — RECOMMENDED FOR AI",
        f"Approx tokens: {orig_bytes//4:,} -> {md_bytes//4:,} (raw bytes / 4 estimate)",
        "",
        f"KEPT TABLES ({len(kept_tables)}):",
    ]
    for t in sorted(kept_tables, key=lambda x: x.lower()):
        man_lines.append(f"  + {t}: {kept_tables[t]}")
    man_lines.append(f"\nDROPPED TABLES ({len(dropped_tables)}):")
    for t in sorted(dropped_tables, key=lambda x: x.lower()):
        man_lines.append(f"  - {t}: {dropped_tables[t]}")

    out_man = os.path.join(OUT_DIR, "trimmed_tables_manifest.txt")
    with open(out_man, "w", encoding="utf-8") as f:
        f.write("\n".join(man_lines) + "\n")

    print(
        f"Done -> {out_md} ({100*(1-md_bytes/orig_bytes):.1f}% smaller), "
        f"{out_csv}, {out_man} | kept {len(kept_tables)}/{len(all_tables)} tables"
    )


if __name__ == "__main__":
    main()