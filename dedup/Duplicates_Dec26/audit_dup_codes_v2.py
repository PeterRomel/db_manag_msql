import os
import re
import urllib.parse
from datetime import datetime
import pandas as pd
from sqlalchemy import create_engine, text

try:
    import openpyxl
    from openpyxl.styles import Font, PatternFill, Alignment
    from openpyxl.utils import get_column_letter
    HAS_OPENPYXL = True
except ImportError:
    HAS_OPENPYXL = False

SERVER = os.getenv("GENIUS_DB_SERVER", "localhost,1433")
DATABASE = os.getenv("GENIUS_DB_NAME", "genius")
USERNAME = os.getenv("GENIUS_DB_USER", "sa")
PASSWORD = os.getenv("GENIUS_DB_PASSWORD", "Emma@2015")
PASSPHRASE = os.getenv("GENIUS_DB_PASSPHRASE", "Eplu$_Ph@rm@cy#2000")

INPUT_FILE = "list_dup_codes.txt"
OUT_DIR = "outputs"
os.makedirs(OUT_DIR, exist_ok=True)

params = urllib.parse.quote_plus(
    f"DRIVER={{ODBC Driver 18 for SQL Server}};"
    f"SERVER={SERVER};DATABASE={DATABASE};UID={USERNAME};PWD={PASSWORD};"
    f"TrustServerCertificate=yes;"
)
engine = create_engine(f"mssql+pyodbc:///?odbc_connect={params}", pool_pre_ping=True)

ILLEGAL_XML_RE = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f]")

def decode_legacy_bidi_bytes(raw_bytes) -> str:
    if raw_bytes is None or (isinstance(raw_bytes, float) and pd.isna(raw_bytes)) or not raw_bytes:
        return ""
    try:
        raw_b = bytes(raw_bytes)
        half = len(raw_b) // 2
        txt = (raw_b[:half][::-1] + raw_b[half:][::-1]).decode("windows-1256", errors="replace").strip()
        return ILLEGAL_XML_RE.sub("", txt)
    except Exception:
        return "Decoding Error"

def resolve_item_name(sql_val, raw_bytes) -> str:
    if isinstance(sql_val, str) and sql_val.strip():
        return ILLEGAL_XML_RE.sub("", sql_val.strip())
    if raw_bytes is not None and not (isinstance(raw_bytes, float) and pd.isna(raw_bytes)):
        b = bytes(raw_bytes)
        if len(b) > 0 and b[:4] != b"\x01\x00\x00\x00":
            return decode_legacy_bidi_bytes(b)
    return ""

def clean_df_strings(df: pd.DataFrame) -> pd.DataFrame:
    df = df.copy()
    for col in df.select_dtypes(include=["object", "string"]).columns:
        df[col] = df[col].map(lambda x: ILLEGAL_XML_RE.sub("", x) if isinstance(x, str) else x)
    return df

def write_excel_workbook(sheets: dict, xlsx_path: str, csv_dir: str):
    if not HAS_OPENPYXL:
        os.makedirs(csv_dir, exist_ok=True)
        for name, df in sheets.items():
            clean_df_strings(df).to_csv(os.path.join(csv_dir, f"{name}.csv"), index=False, encoding="utf-8-sig")
        return False

    with pd.ExcelWriter(xlsx_path, engine="openpyxl") as writer:
        for name, df in sheets.items():
            df_clean = clean_df_strings(df)
            sheet_name = name[:31]
            df_clean.to_excel(writer, sheet_name=sheet_name, index=False)
            ws = writer.sheets[sheet_name]
            ws.freeze_panes = "A2"
            ws.auto_filter.ref = ws.dimensions

            header_fill = PatternFill("solid", fgColor="1F3864")
            header_font = Font(bold=True, color="FFFFFF", size=10)
            for cell in ws[1]:
                cell.fill = header_fill
                cell.font = header_font
                cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

            for col_idx, col_name in enumerate(df_clean.columns, start=1):
                col_letter = get_column_letter(col_idx)
                is_float = pd.api.types.is_float_dtype(df_clean[col_name])
                is_int = pd.api.types.is_integer_dtype(df_clean[col_name])
                max_len = max([len(str(col_name))] + [len(str(v)) for v in df_clean[col_name].head(200).tolist()])
                ws.column_dimensions[col_letter].width = min(max(max_len + 3, 11), 42)
                if is_float:
                    for row in range(2, ws.max_row + 1):
                        ws.cell(row=row, column=col_idx).number_format = "#,##0.00"
                elif is_int:
                    for row in range(2, ws.max_row + 1):
                        ws.cell(row=row, column=col_idx).number_format = "#,##0"
    return True

def load_input_codes(path: str) -> list[str]:
    if not os.path.exists(path):
        raise FileNotFoundError(f"Could not find {path} in {os.getcwd()}")
    with open(path, "r", encoding="utf-8-sig") as f:
        raw = f.read()
    tokens = [t.strip() for t in re.split(r"[\s,;]+", raw) if t.strip()]
    seen = set()
    ordered = []
    for t in tokens:
        key = t.upper()
        if key not in seen:
            seen.add(key)
            ordered.append(t)
    return ordered

def fetch_by_id_chunks(conn, sql_template: str, ids: list[int], chunk_size: int = 450, extra_params: dict | None = None) -> pd.DataFrame:
    if not ids:
        return pd.DataFrame()
    dfs = []
    extra_params = extra_params or {}
    for i in range(0, len(ids), chunk_size):
        chunk = ids[i:i + chunk_size]
        id_str = ",".join(str(int(x)) for x in chunk)
        sql = sql_template.replace("__IDS__", id_str)
        dfs.append(pd.read_sql(text(sql), conn, params=extra_params))
    return pd.concat(dfs, ignore_index=True) if dfs else pd.DataFrame()

def norm_name(s: str) -> str:
    if not isinstance(s, str):
        return ""
    return re.sub(r"\s+", " ", s.strip().lower())

with open(INPUT_FILE, "r", encoding="utf-8-sig") as f:
    raw_tokens = [t.strip() for t in re.split(r"[\s,;]+", f.read()) if t.strip()]
input_codes = load_input_codes(INPUT_FILE)

SQL_CATALOG = """
SELECT ic.itm_id, ic.itm_code, ic.itm_code2, ic.itm_int_code, ic.itm_usr_code, ic.ucp_code,
       ic.itm_active, ic.itm_stop_sell, ic.itm_stop_pur,
       ic.itm_unit1_unit2, ic.itm_unit1_unit3,
       ic.itm_def_sell_price, ic.itm_def_pharm_price,
       com.com_name_ar AS company_name,
       sg.sg_name_ar AS scientific_group,
       CASE WHEN SUBSTRING(ic.itm_name_ar_encrypt, 1, 4) = 0x01000000
            THEN CAST(DECRYPTBYPASSPHRASE(CAST(:passphrase AS VARCHAR(100)), ic.itm_name_ar_encrypt) AS VARCHAR(200)) COLLATE SQL_Latin1_General_CP1256_CI_AS
            ELSE ic.itm_name_ar
       END AS itm_name_ar_sql,
       CASE WHEN SUBSTRING(ic.itm_name_en_encrypt, 1, 4) = 0x01000000
            THEN CAST(DECRYPTBYPASSPHRASE(CAST(:passphrase AS VARCHAR(100)), ic.itm_name_en_encrypt) AS VARCHAR(200)) COLLATE SQL_Latin1_General_CP1256_CI_AS
            ELSE ic.itm_name_en
       END AS itm_name_en_sql,
       ic.itm_name_ar_encrypt, ic.itm_name_en_encrypt
FROM Item_Catalog ic WITH (NOLOCK)
LEFT JOIN Company com WITH (NOLOCK) ON com.com_id = ic.com_id
LEFT JOIN Scientific_Groups sg WITH (NOLOCK) ON sg.sg_id = ic.itm_scientific_group_id
"""

with engine.connect() as conn:
    as_of_df = pd.read_sql(text("SELECT CAST(MAX(sec_insert_date) AS DATE) AS as_of_dt FROM sales_trans_h WITH (NOLOCK)"), conn)
    as_of_dt = as_of_df["as_of_dt"].iloc[0]

    cat_df = pd.read_sql(text(SQL_CATALOG), conn, params={"passphrase": PASSPHRASE})
    io_df = pd.read_sql(text("SELECT io_itm_id, io_itm_int FROM Item_Objects WITH (NOLOCK)"), conn)
    map_df = pd.read_sql(text("SELECT old_id, target_id FROM mapping WITH (NOLOCK)"), conn)
    del_df = pd.read_sql(text("SELECT itm_id, itm_code, itm_name_ar, itm_name_en, del_time FROM Item_Catalog_del WITH (NOLOCK)"), conn)
    emp_df = pd.read_sql(text("SELECT e_id, e_Name FROM Employee WITH (NOLOCK)"), conn)

cat_df["itm_id"] = pd.to_numeric(cat_df["itm_id"], errors="coerce").astype("int64")
ar_dec = cat_df.apply(lambda r: resolve_item_name(r["itm_name_ar_sql"], r["itm_name_ar_encrypt"]), axis=1)
en_dec = cat_df.apply(lambda r: resolve_item_name(r["itm_name_en_sql"], r["itm_name_en_encrypt"]), axis=1)
cat_df["itm_name_ar"] = ar_dec.where(ar_dec != "", en_dec)
cat_df["itm_name_en"] = en_dec.where(en_dec != "", ar_dec)
cat_df = cat_df.drop(columns=["itm_name_ar_sql", "itm_name_en_sql", "itm_name_ar_encrypt", "itm_name_en_encrypt"])
cat_df["norm_ar"] = cat_df["itm_name_ar"].map(norm_name)
cat_df["norm_en"] = cat_df["itm_name_en"].map(norm_name)

id_set = set(cat_df["itm_id"].tolist())
code_maps = {"itm_code": {}, "itm_code2": {}, "itm_int_code": {}, "itm_usr_code": {}, "ucp_code": {}, "barcode": {}, "mapping": {}}
for _, r in cat_df.iterrows():
    iid = int(r["itm_id"])
    for col in ("itm_code", "itm_code2", "itm_int_code", "itm_usr_code", "ucp_code"):
        val = r[col]
        if isinstance(val, str) and val.strip():
            code_maps[col].setdefault(val.strip().upper(), set()).add(iid)

barcodes_by_item = {}
for _, r in io_df.iterrows():
    if pd.isna(r["io_itm_id"]) or pd.isna(r["io_itm_int"]):
        continue
    iid = int(float(r["io_itm_id"]))
    bc = str(r["io_itm_int"]).strip()
    if bc:
        code_maps["barcode"].setdefault(bc.upper(), set()).add(iid)
        barcodes_by_item.setdefault(iid, set()).add(bc)

for _, r in map_df.iterrows():
    if pd.notna(r["old_id"]) and pd.notna(r["target_id"]):
        code_maps["mapping"].setdefault(str(int(float(r["old_id"]))).upper(), set()).add(int(float(r["target_id"])))

del_code_map = {}
for _, r in del_df.iterrows():
    if pd.notna(r["itm_id"]):
        del_code_map.setdefault(str(int(float(r["itm_id"]))).upper(), []).append(r.to_dict())
    if isinstance(r["itm_code"], str) and r["itm_code"].strip():
        del_code_map.setdefault(r["itm_code"].strip().upper(), []).append(r.to_dict())

# PRIORITY MATCHING: itm_code first! Only check secondary codes or itm_id if itm_code has NO match.
match_rows = []
matched_ids = set()
for idx, tok in enumerate(input_codes, start=1):
    tok_up = tok.strip().upper()
    hits_by_id: dict[int, set[str]] = {}

    if tok_up in code_maps["itm_code"]:
        for iid in code_maps["itm_code"][tok_up]:
            hits_by_id.setdefault(iid, set()).add("itm_code")
    else:
        for src_name in ("itm_code2", "itm_int_code", "itm_usr_code", "ucp_code", "barcode", "mapping"):
            if tok_up in code_maps[src_name]:
                for iid in code_maps[src_name][tok_up]:
                    hits_by_id.setdefault(iid, set()).add(src_name)
        if not hits_by_id and tok.isdigit() and int(tok) in id_set:
            hits_by_id.setdefault(int(tok), set()).add("itm_id_fallback")

    if hits_by_id:
        for iid, srcs in sorted(hits_by_id.items()):
            matched_ids.add(iid)
            match_rows.append({
                "input_order": idx,
                "input_code": tok,
                "match_status": "MATCHED",
                "match_sources": ", ".join(sorted(srcs)),
                "matched_count_for_code": len(hits_by_id),
                "itm_id": iid,
            })
    else:
        in_del = tok_up in del_code_map
        match_rows.append({
            "input_order": idx,
            "input_code": tok,
            "match_status": "DELETED_ONLY" if in_del else "NOT_FOUND",
            "match_sources": "Item_Catalog_del" if in_del else "NONE",
            "matched_count_for_code": 0,
            "itm_id": pd.NA,
        })

match_df = pd.DataFrame(match_rows)

name_ar_groups = cat_df[cat_df["norm_ar"] != ""].groupby("norm_ar")["itm_id"].apply(set).to_dict()
name_en_groups = cat_df[cat_df["norm_en"] != ""].groupby("norm_en")["itm_id"].apply(set).to_dict()
cat_by_id = cat_df.set_index("itm_id")

dup_cluster_ids = set(matched_ids)
dup_meta_rows = []
for iid in sorted(matched_ids):
    r = cat_by_id.loc[iid]
    sibs_name = (name_ar_groups.get(r["norm_ar"], set()) | name_en_groups.get(r["norm_en"], set())) - {iid}
    sibs_code = set()
    if isinstance(r["itm_code"], str) and r["itm_code"].strip():
        sibs_code = code_maps["itm_code"].get(r["itm_code"].strip().upper(), set()) - {iid}
    sibs_bc = set()
    for bc in barcodes_by_item.get(iid, set()):
        sibs_bc |= (code_maps["barcode"].get(bc.upper(), set()) - {iid})
    dup_cluster_ids |= sibs_name | sibs_code | sibs_bc
    dup_meta_rows.append({
        "itm_id": iid,
        "same_name_sibling_ids": ", ".join(str(x) for x in sorted(sibs_name)),
        "same_itm_code_sibling_ids": ", ".join(str(x) for x in sorted(sibs_code)),
        "shared_barcode_sibling_ids": ", ".join(str(x) for x in sorted(sibs_bc)),
        "has_catalog_duplicate_flag": 1 if (sibs_name or sibs_code or sibs_bc) else 0,
    })

dup_meta_df = pd.DataFrame(dup_meta_rows)
all_query_ids = sorted(dup_cluster_ids)

SQL_SALES_SUMMARY = """
WITH as_of_ref AS (
    SELECT CAST(MAX(sec_insert_date) AS DATE) AS as_of_dt FROM sales_trans_h WITH (NOLOCK)
),
ranked_sales AS (
    SELECT d.itm_id, h.sto_id, h.sth_id, h.sec_insert_date, d.qnty, d.itm_unit, d.itm_sell,
           ROW_NUMBER() OVER (PARTITION BY d.itm_id ORDER BY h.sec_insert_date DESC, h.sth_id DESC, d.std_id DESC) AS rn_all
    FROM sales_trans_d d WITH (NOLOCK)
    JOIN sales_trans_h h WITH (NOLOCK) ON h.sth_id = d.sth_id
    WHERE h.sth_flag = 'C' AND d.itm_id IN (__IDS__)
),
agg_sales AS (
    SELECT d.itm_id,
           COUNT(*) AS sale_line_count,
           MAX(h.sec_insert_date) AS last_sale_date,
           MAX(CASE WHEN h.sto_id = 47 THEN h.sec_insert_date END) AS s47_last_sale_date,
           MAX(CASE WHEN h.sto_id = 48 THEN h.sec_insert_date END) AS s48_last_sale_date,
           SUM((d.qnty - ISNULL(d.itm_back, 0)) *
               CASE ISNULL(d.itm_unit, 1)
                   WHEN 3 THEN 1.0 / NULLIF(ISNULL(cat.itm_unit1_unit3, 1), 0)
                   WHEN 2 THEN 1.0 / NULLIF(ISNULL(cat.itm_unit1_unit2, 1), 0)
                   ELSE 1.0
               END) AS total_boxes_sold,
           SUM(ISNULL(d.itm_back, 0) *
               CASE ISNULL(d.itm_unit, 1)
                   WHEN 3 THEN 1.0 / NULLIF(ISNULL(cat.itm_unit1_unit3, 1), 0)
                   WHEN 2 THEN 1.0 / NULLIF(ISNULL(cat.itm_unit1_unit2, 1), 0)
                   ELSE 1.0
               END) AS total_returned_boxes,
           SUM(CASE WHEN h.sec_insert_date >= DATEADD(day, -90, r.as_of_dt)
                    THEN (d.qnty - ISNULL(d.itm_back, 0)) *
                         CASE ISNULL(d.itm_unit, 1)
                             WHEN 3 THEN 1.0 / NULLIF(ISNULL(cat.itm_unit1_unit3, 1), 0)
                             WHEN 2 THEN 1.0 / NULLIF(ISNULL(cat.itm_unit1_unit2, 1), 0)
                             ELSE 1.0
                         END
                    ELSE 0 END) AS sold_boxes_90d,
           SUM(CASE WHEN h.sec_insert_date >= DATEADD(day, -180, r.as_of_dt)
                    THEN (d.qnty - ISNULL(d.itm_back, 0)) *
                         CASE ISNULL(d.itm_unit, 1)
                             WHEN 3 THEN 1.0 / NULLIF(ISNULL(cat.itm_unit1_unit3, 1), 0)
                             WHEN 2 THEN 1.0 / NULLIF(ISNULL(cat.itm_unit1_unit2, 1), 0)
                             ELSE 1.0
                         END
                    ELSE 0 END) AS sold_boxes_180d,
           SUM(CASE WHEN h.sec_insert_date >= DATEADD(day, -365, r.as_of_dt)
                    THEN (d.qnty - ISNULL(d.itm_back, 0)) *
                         CASE ISNULL(d.itm_unit, 1)
                             WHEN 3 THEN 1.0 / NULLIF(ISNULL(cat.itm_unit1_unit3, 1), 0)
                             WHEN 2 THEN 1.0 / NULLIF(ISNULL(cat.itm_unit1_unit2, 1), 0)
                             ELSE 1.0
                         END
                    ELSE 0 END) AS sold_boxes_365d
    FROM sales_trans_d d WITH (NOLOCK)
    JOIN sales_trans_h h WITH (NOLOCK) ON h.sth_id = d.sth_id
    JOIN Item_Catalog cat WITH (NOLOCK) ON cat.itm_id = d.itm_id
    CROSS JOIN as_of_ref r
    WHERE h.sth_flag = 'C' AND d.itm_id IN (__IDS__)
    GROUP BY d.itm_id
)
SELECT a.itm_id, a.sale_line_count, a.last_sale_date,
       DATEDIFF(day, CAST(a.last_sale_date AS DATE), r.as_of_dt) AS days_since_last_sale,
       a.s47_last_sale_date, a.s48_last_sale_date,
       rs.sto_id AS last_sale_sto_id, rs.sth_id AS last_sale_sth_id,
       rs.itm_unit AS last_sale_unit, rs.itm_sell AS last_sale_unit_price,
       ROUND(rs.itm_sell * CASE ISNULL(rs.itm_unit, 1)
           WHEN 3 THEN ISNULL(cat.itm_unit1_unit3, 1)
           WHEN 2 THEN ISNULL(cat.itm_unit1_unit2, 1)
           ELSE 1.0 END, 2) AS last_sale_box_equiv_price,
       ROUND(a.total_boxes_sold, 2) AS total_boxes_sold,
       ROUND(a.total_returned_boxes, 2) AS total_returned_boxes,
       ROUND(a.sold_boxes_90d, 2) AS sold_boxes_90d,
       ROUND(a.sold_boxes_180d, 2) AS sold_boxes_180d,
       ROUND(a.sold_boxes_365d, 2) AS sold_boxes_365d
FROM agg_sales a
CROSS JOIN as_of_ref r
JOIN Item_Catalog cat WITH (NOLOCK) ON cat.itm_id = a.itm_id
LEFT JOIN ranked_sales rs ON rs.itm_id = a.itm_id AND rs.rn_all = 1
"""

SQL_PURCHASE_SUMMARY = """
WITH ranked_pur AS (
    SELECT ptd.itm_id, pth.sto_id, pth.pth_id, pth.sec_insert_date, pth.ven_id, v.ven_name_ar,
           ptd.qnty, ptd.bonus, ptd.itm_pur_price, ptd.itm_tax_price, ptd.itm_extra_dis, ptd.itm_sell,
           pth.total_dis_per, pth.total_des_mon, pth.no_of_items, pth.p_other_expenses_cost, pth.p_other_expenses, pth.pth_source_tax,
           ptd.ptd_itm_purchase_unit, ptd.ptd_itm_unit1_unit2, ptd.ptd_itm_unit1_unit3,
           ROW_NUMBER() OVER (PARTITION BY ptd.itm_id ORDER BY pth.sec_insert_date DESC, pth.pth_id DESC, ptd.ptd_id DESC) AS rn_all
    FROM pur_trans_d ptd WITH (NOLOCK)
    JOIN pur_trans_h pth WITH (NOLOCK) ON pth.pth_id = ptd.pth_id
    LEFT JOIN Vendor v WITH (NOLOCK) ON v.ven_id = pth.ven_id
    WHERE pth.bill_status <> 1 AND ISNULL(pth.pth_sell_back, 0) = 0 AND ptd.itm_id IN (__IDS__)
),
agg_pur AS (
    SELECT ptd.itm_id,
           COUNT(*) AS pur_line_count,
           MAX(pth.sec_insert_date) AS last_pur_date,
           MAX(CASE WHEN pth.sto_id = 47 THEN pth.sec_insert_date END) AS s47_last_pur_date,
           MAX(CASE WHEN pth.sto_id = 48 THEN pth.sec_insert_date END) AS s48_last_pur_date,
           SUM((ptd.qnty + ISNULL(ptd.bonus, 0)) *
               CASE ISNULL(ptd.ptd_itm_purchase_unit, 1)
                   WHEN 3 THEN 1.0 / NULLIF(ISNULL(ptd.ptd_itm_unit1_unit3, 1), 0)
                   WHEN 2 THEN 1.0 / NULLIF(ISNULL(ptd.ptd_itm_unit1_unit2, 1), 0)
                   ELSE 1.0
               END) AS total_boxes_purchased,
           SUM(ISNULL(ptd.itm_back_qty, 0) *
               CASE ISNULL(ptd.ptd_itm_purchase_unit, 1)
                   WHEN 3 THEN 1.0 / NULLIF(ISNULL(ptd.ptd_itm_unit1_unit3, 1), 0)
                   WHEN 2 THEN 1.0 / NULLIF(ISNULL(ptd.ptd_itm_unit1_unit2, 1), 0)
                   ELSE 1.0
               END) AS total_pur_bill_returned_boxes
    FROM pur_trans_d ptd WITH (NOLOCK)
    JOIN pur_trans_h pth WITH (NOLOCK) ON pth.pth_id = ptd.pth_id
    WHERE pth.bill_status <> 1 AND ISNULL(pth.pth_sell_back, 0) = 0 AND ptd.itm_id IN (__IDS__)
    GROUP BY ptd.itm_id
),
agg_open AS (
    SELECT sod.itm_id,
           MIN(so.sec_insert_date) AS opening_stock_date,
           SUM(sod.itm_qty *
               CASE ISNULL(sod.sod_itm_unit, 1)
                   WHEN 3 THEN 1.0 / NULLIF(ISNULL(sod.sod_itm_unit1_unit3, 1), 0)
                   WHEN 2 THEN 1.0 / NULLIF(ISNULL(sod.sod_itm_unit1_unit2, 1), 0)
                   ELSE 1.0
               END) AS opening_boxes
    FROM Stock_Open_d sod WITH (NOLOCK)
    JOIN Stock_Open so WITH (NOLOCK) ON so.so_id = sod.so_id
    WHERE sod.itm_id IN (__IDS__)
    GROUP BY sod.itm_id
)
SELECT COALESCE(ap.itm_id, ao.itm_id) AS itm_id,
       ISNULL(ap.pur_line_count, 0) AS pur_line_count,
       ap.last_pur_date, ap.s47_last_pur_date, ap.s48_last_pur_date,
       rp.sto_id AS last_pur_sto_id, rp.pth_id AS last_pur_pth_id, rp.ven_name_ar AS last_pur_vendor,
       ROUND(rp.itm_sell * CASE ISNULL(rp.ptd_itm_purchase_unit, 1)
           WHEN 3 THEN ISNULL(rp.ptd_itm_unit1_unit3, 1)
           WHEN 2 THEN ISNULL(rp.ptd_itm_unit1_unit2, 1)
           ELSE 1.0 END, 2) AS last_pur_box_sell,
       ROUND(
           ((rp.qnty * ((rp.itm_pur_price * (1.0 - ISNULL(rp.itm_extra_dis, 0)/100.0) * (1.0 - ISNULL(rp.total_dis_per, 0)/100.0)) + ISNULL(rp.itm_tax_price, 0)))
            + (ISNULL(rp.itm_tax_price, 0) * ISNULL(rp.bonus, 0))
            - (ISNULL(rp.total_des_mon, 0) / NULLIF(rp.no_of_items, 0))
            + (CASE WHEN ISNULL(rp.p_other_expenses_cost, 0) = 1 THEN ISNULL(rp.p_other_expenses, 0) / NULLIF(rp.no_of_items, 0) ELSE 0 END)
            + (rp.qnty * rp.itm_pur_price * (ISNULL(rp.pth_source_tax, 0)/100.0)))
           / NULLIF((rp.qnty + ISNULL(rp.bonus, 0)) *
               CASE ISNULL(rp.ptd_itm_purchase_unit, 1)
                   WHEN 3 THEN 1.0 / NULLIF(ISNULL(rp.ptd_itm_unit1_unit3, 1), 0)
                   WHEN 2 THEN 1.0 / NULLIF(ISNULL(rp.ptd_itm_unit1_unit2, 1), 0)
                   ELSE 1.0
               END, 0)
       , 4) AS last_pur_net_box_cost,
       ROUND(ISNULL(ap.total_boxes_purchased, 0), 2) AS total_boxes_purchased,
       ROUND(ISNULL(ap.total_pur_bill_returned_boxes, 0), 2) AS total_pur_bill_returned_boxes,
       ao.opening_stock_date,
       ROUND(ISNULL(ao.opening_boxes, 0), 2) AS opening_boxes
FROM agg_pur ap
FULL OUTER JOIN agg_open ao ON ao.itm_id = ap.itm_id
LEFT JOIN ranked_pur rp ON rp.itm_id = COALESCE(ap.itm_id, ao.itm_id) AND rp.rn_all = 1
"""

SQL_BATCHES = """
WITH as_of_ref AS (
    SELECT CAST(MAX(sec_insert_date) AS DATE) AS as_of_dt FROM sales_trans_h WITH (NOLOCK)
),
pur_batch AS (
    SELECT pth.sto_id, ptd.itm_id, ptd.c_id,
           MAX(pth.sec_insert_date) AS batch_last_pur_date,
           SUM((ptd.qnty + ISNULL(ptd.bonus, 0) - ISNULL(ptd.itm_back_qty, 0)) *
               CASE ISNULL(ptd.ptd_itm_purchase_unit, 1)
                   WHEN 3 THEN 1.0 / NULLIF(ISNULL(ptd.ptd_itm_unit1_unit3, 1), 0)
                   WHEN 2 THEN 1.0 / NULLIF(ISNULL(ptd.ptd_itm_unit1_unit2, 1), 0)
                   ELSE 1.0
               END) AS net_pur_boxes,
           SUM((ptd.qnty + ISNULL(ptd.bonus, 0)) *
               CASE ISNULL(ptd.ptd_itm_purchase_unit, 1)
                   WHEN 3 THEN 1.0 / NULLIF(ISNULL(ptd.ptd_itm_unit1_unit3, 1), 0)
                   WHEN 2 THEN 1.0 / NULLIF(ISNULL(ptd.ptd_itm_unit1_unit2, 1), 0)
                   ELSE 1.0
               END) AS gross_pur_boxes,
           SUM(
               (ptd.qnty * (
                   (ptd.itm_pur_price * (1.0 - ISNULL(ptd.itm_extra_dis, 0)/100.0)
                                      * (1.0 - ISNULL(pth.total_dis_per, 0)/100.0))
                   + ISNULL(ptd.itm_tax_price, 0)
               ))
               + (ISNULL(ptd.itm_tax_price, 0) * ISNULL(ptd.bonus, 0))
               - (ISNULL(pth.total_des_mon, 0) / NULLIF(pth.no_of_items, 0))
               + (CASE WHEN ISNULL(pth.p_other_expenses_cost, 0) = 1 THEN ISNULL(pth.p_other_expenses, 0) / NULLIF(pth.no_of_items, 0) ELSE 0 END)
               + (ptd.qnty * ptd.itm_pur_price * (ISNULL(pth.pth_source_tax, 0)/100.0))
               - CASE WHEN ISNULL(ptd.itm_back_qty, 0) > 0 THEN
                      (CASE WHEN (ptd.itm_back_qty - ISNULL(ptd.itm_back_bonus, 0)) < ptd.qnty OR ISNULL(ptd.bonus, 0) = 0
                            THEN ((ptd.itm_back_qty - ISNULL(ptd.itm_back_bonus, 0)) * (ISNULL(ptd.itm_back_pharm, 0) + ISNULL(ptd.itm_back_tax, 0)))
                                 + (ISNULL(ptd.itm_back_bonus, 0) * ISNULL(ptd.itm_back_tax, 0))
                            ELSE (ptd.qnty * (ISNULL(ptd.itm_back_pharm, 0) + ISNULL(ptd.itm_back_tax, 0)))
                                 + ((ptd.itm_back_qty - ptd.qnty) * ISNULL(ptd.itm_back_tax, 0))
                       END)
                      + ((CASE WHEN ptd.itm_back_qty < ptd.qnty THEN ptd.itm_back_qty ELSE ptd.qnty END)
                         * ptd.itm_pur_price * (ISNULL(pth.pth_source_tax_return, 0)/100.0))
                 ELSE 0 END
           ) AS net_pur_payable,
           SUM(
               (ptd.qnty * (
                   (ptd.itm_pur_price * (1.0 - ISNULL(ptd.itm_extra_dis, 0)/100.0)
                                      * (1.0 - ISNULL(pth.total_dis_per, 0)/100.0))
                   + ISNULL(ptd.itm_tax_price, 0)
               ))
               + (ISNULL(ptd.itm_tax_price, 0) * ISNULL(ptd.bonus, 0))
               - (ISNULL(pth.total_des_mon, 0) / NULLIF(pth.no_of_items, 0))
               + (CASE WHEN ISNULL(pth.p_other_expenses_cost, 0) = 1 THEN ISNULL(pth.p_other_expenses, 0) / NULLIF(pth.no_of_items, 0) ELSE 0 END)
               + (ptd.qnty * ptd.itm_pur_price * (ISNULL(pth.pth_source_tax, 0)/100.0))
           ) AS gross_pur_payable
    FROM pur_trans_d ptd WITH (NOLOCK)
    JOIN pur_trans_h pth WITH (NOLOCK) ON pth.pth_id = ptd.pth_id
    WHERE pth.bill_status <> 1 AND ISNULL(pth.pth_sell_back, 0) = 0 AND ptd.itm_id IN (__IDS__)
    GROUP BY pth.sto_id, ptd.itm_id, ptd.c_id
),
open_batch AS (
    SELECT so.so_sto_id AS sto_id, sod.itm_id, sod.c_id,
           AVG(sod.pharm_price) AS open_pharm_price,
           MIN(so.sec_insert_date) AS open_date
    FROM Stock_Open_d sod WITH (NOLOCK)
    JOIN Stock_Open so WITH (NOLOCK) ON so.so_id = sod.so_id
    WHERE sod.itm_id IN (__IDS__)
    GROUP BY so.so_sto_id, sod.itm_id, sod.c_id
)
SELECT
    ics.sto_id, st.sto_name_ar AS store_name,
    ics.itm_id, ics.c_id,
    CASE WHEN ics.itm_qty > 0 THEN 'IN_STOCK' ELSE 'DEPLETED_ZERO' END AS stock_state,
    ISNULL(icl.active_flg, 'NO_IC') AS batch_origin_flag,
    icl.Pur_bill_id,
    COALESCE(v_icl.ven_name_ar, v_ics.ven_name_ar, N'رصيد إفتتاحي / غير محدد') AS vendor_name,
    ics.itm_qty AS qty_smallest_unit,
    ROUND(ics.itm_qty / NULLIF(ISNULL(cat.itm_unit1_unit3, 1), 0), 4) AS boxes_on_hand,
    CAST(ics.itm_expiry_date AS DATE) AS expiry_date,
    DATEDIFF(day, r.as_of_dt, CAST(ics.itm_expiry_date AS DATE)) AS days_to_expiry,
    CASE
        WHEN ics.itm_expiry_date IS NULL THEN '6_NO_EXPIRY_DATE'
        WHEN CAST(ics.itm_expiry_date AS DATE) < r.as_of_dt THEN '1_EXPIRED'
        WHEN DATEDIFF(day, r.as_of_dt, CAST(ics.itm_expiry_date AS DATE)) <= 90 THEN '2_EXPIRING_0_90D'
        WHEN DATEDIFF(day, r.as_of_dt, CAST(ics.itm_expiry_date AS DATE)) <= 180 THEN '3_EXPIRING_91_180D'
        WHEN DATEDIFF(day, r.as_of_dt, CAST(ics.itm_expiry_date AS DATE)) <= 365 THEN '4_EXPIRING_181_365D'
        ELSE '5_SAFE_OVER_1YR'
    END AS expiry_bucket,
    ROUND(
        CASE
            WHEN ISNULL(icl.active_flg, 'A') = 'B' AND ob.open_pharm_price IS NOT NULL THEN ob.open_pharm_price
            WHEN pb.net_pur_boxes > 0.0001 AND pb.net_pur_payable >= 0 THEN pb.net_pur_payable / pb.net_pur_boxes
            WHEN pb.gross_pur_boxes > 0.0001 AND pb.gross_pur_payable >= 0 THEN pb.gross_pur_payable / pb.gross_pur_boxes
            WHEN ob.open_pharm_price IS NOT NULL THEN ob.open_pharm_price
            ELSE ics.pharm_price
        END, 4
    ) AS real_box_cost,
    ROUND(ics.pharm_price, 4) AS avg_box_cost,
    ROUND(ics.sell_price, 2) AS batch_box_sell,
    ROUND(cat.itm_def_sell_price, 2) AS catalog_box_sell,
    ROUND((ics.itm_qty / NULLIF(ISNULL(cat.itm_unit1_unit3, 1), 0)) *
        CASE
            WHEN ISNULL(icl.active_flg, 'A') = 'B' AND ob.open_pharm_price IS NOT NULL THEN ob.open_pharm_price
            WHEN pb.net_pur_boxes > 0.0001 AND pb.net_pur_payable >= 0 THEN pb.net_pur_payable / pb.net_pur_boxes
            WHEN pb.gross_pur_boxes > 0.0001 AND pb.gross_pur_payable >= 0 THEN pb.gross_pur_payable / pb.gross_pur_boxes
            WHEN ob.open_pharm_price IS NOT NULL THEN ob.open_pharm_price
            ELSE ics.pharm_price
        END, 2) AS real_cost_value,
    ROUND((ics.itm_qty / NULLIF(ISNULL(cat.itm_unit1_unit3, 1), 0)) * cat.itm_def_sell_price, 2) AS retail_value,
    CAST(COALESCE(pb.batch_last_pur_date, ob.open_date, ics.sec_insert_date) AS DATE) AS batch_intake_date,
    CAST(ics.sec_update_date AS DATE) AS batch_last_touched_date
FROM Item_Class_Store ics WITH (NOLOCK)
JOIN Store st WITH (NOLOCK) ON st.sto_id = ics.sto_id
JOIN Item_Catalog cat WITH (NOLOCK) ON cat.itm_id = ics.itm_id
CROSS JOIN as_of_ref r
LEFT JOIN Item_Class icl WITH (NOLOCK) ON icl.c_id = ics.c_id AND icl.itm_id = ics.itm_id AND icl.stock_id = ics.sto_id
LEFT JOIN Vendor v_icl WITH (NOLOCK) ON v_icl.ven_id = icl.ven_id
LEFT JOIN Vendor v_ics WITH (NOLOCK) ON v_ics.ven_id = ics.ven_id
LEFT JOIN pur_batch pb ON pb.sto_id = ics.sto_id AND pb.itm_id = ics.itm_id AND pb.c_id = ics.c_id
LEFT JOIN open_batch ob ON ob.sto_id = ics.sto_id AND ob.itm_id = ics.itm_id AND ob.c_id = ics.c_id
WHERE ics.itm_id IN (__IDS__)
ORDER BY ics.itm_id, ics.sto_id, stock_state DESC, expiry_date ASC
"""

SQL_PRICE_CHANGES = """
SELECT ich_id, ich_itm_id AS itm_id, ich_type,
       ich_sell_price_old, ich_sell_price,
       ROUND(ich_sell_price - ich_sell_price_old, 2) AS sell_price_delta,
       ich_pharm_price_old, ich_pharm_price,
       ich_small_unit_old, ich_small_unit,
       ich_qty AS stock_qty_at_change,
       sec_insert_uid, sec_insert_date
FROM Item_Changes WITH (NOLOCK)
WHERE ich_itm_id IN (__IDS__)
ORDER BY ich_itm_id, sec_insert_date DESC, ich_id DESC
"""

SQL_VENDOR_QUOTES = """
SELECT iv.itm_id, iv.ven_id, v.ven_name_ar,
       iv.itm_sell_price AS vendor_sell_price,
       iv.itm_pharm_price AS vendor_pharm_price_after_disc1,
       iv.itm_disc1, iv.itm_disc2, iv.itm_disc3,
       ROUND(iv.itm_pharm_price * (1.0 - (ISNULL(iv.itm_disc2, 0) + ISNULL(iv.itm_disc3, 0))/100.0), 4) AS vendor_est_net_cost,
       iv.itm_pricing_date, iv.last_price_update
FROM Item_Vendor iv WITH (NOLOCK)
JOIN Vendor v WITH (NOLOCK) ON v.ven_id = iv.ven_id
WHERE iv.itm_id IN (__IDS__)
ORDER BY iv.itm_id, iv.itm_pricing_date DESC
"""

SQL_LIFECYCLE_EVENTS = """
SELECT '1_QTY_ADJUSTMENT' AS event_type, iqc.iqc_store_id AS sto_id, iqc.iqc_itm_id AS itm_id, iqc.iqc_c_id AS c_id,
       iqc.sec_insert_date AS event_date,
       ROUND((iqc.iqc_new_quantity - iqc.iqc_old_quantity) / NULLIF(ISNULL(cat.itm_unit1_unit3, 1), 0), 4) AS boxes_delta,
       ISNULL(dc.dc_name_ar, N'غير محدد') AS reason_or_note, iqc.iqc_notes AS extra_notes
FROM Item_Quantity_Changes iqc WITH (NOLOCK)
JOIN Item_Catalog cat WITH (NOLOCK) ON cat.itm_id = iqc.iqc_itm_id
LEFT JOIN destroy_causes dc WITH (NOLOCK) ON dc.dc_id = iqc.iqc_dc_id
WHERE iqc.iqc_itm_id IN (__IDS__)
UNION ALL
SELECT '2_PHYSICAL_INVENTORY', ih.inv_sto_id, id.invd_itm_id, id.invd_c_id,
       ih.sec_insert_date,
       ROUND((id.invd_new_qty - id.invd_old_qty) * CASE ISNULL(id.invd_itm_unit, 1)
           WHEN 3 THEN 1.0 / NULLIF(ISNULL(cat.itm_unit1_unit3, 1), 0)
           WHEN 2 THEN 1.0 / NULLIF(ISNULL(cat.itm_unit1_unit2, 1), 0)
           ELSE 1.0 END, 4),
       N'جرد دوري', ih.inv_notes
FROM Inventory_d id WITH (NOLOCK)
JOIN Inventory_h ih WITH (NOLOCK) ON ih.inv_id = id.invd_inv_id
JOIN Item_Catalog cat WITH (NOLOCK) ON cat.itm_id = id.invd_itm_id
WHERE ih.inv_flag = 'C' AND id.invd_itm_id IN (__IDS__) AND (id.invd_new_qty - id.invd_old_qty) <> 0
UNION ALL
SELECT '3_EXPIRY_EDIT', iec.iec_sto_id, iec.iec_itm_id, iec.iec_c_id,
       iec.sec_insert_date, NULL,
       CONCAT(CAST(CAST(iec.iec_old_expire AS DATE) AS VARCHAR(20)), ' -> ', CAST(CAST(iec.iec_new_expire AS DATE) AS VARCHAR(20))),
       NULL
FROM Item_Expire_Change iec WITH (NOLOCK)
WHERE iec.iec_itm_id IN (__IDS__)
UNION ALL
SELECT '4_VENDOR_GEN_RETURN', ibd.ibd_s_id, ibd.ibd_itm_id, ibd.ibd_c_id,
       ibd.sec_insert_date,
       ROUND(-ibd.ibd_qty, 4),
       v.ven_name_ar, ibh.ibh_notes
FROM Item_back_d ibd WITH (NOLOCK)
JOIN Item_back_h ibh WITH (NOLOCK) ON ibh.ibh_id = ibd.ibd_ibh_id
LEFT JOIN Vendor v WITH (NOLOCK) ON v.ven_id = ibh.ibh_ven_id
WHERE ibd.ibd_itm_id IN (__IDS__)
UNION ALL
SELECT '5_DELETED_SALES_LINE', NULL, d.itm_id, d.c_id,
       d.std_delTime, ROUND(-d.qnty, 4),
       CONCAT('Deleted bill ', CAST(d.sth_id AS VARCHAR(20))), d.std_del_pc_name
FROM sales_trans_d_del d WITH (NOLOCK)
WHERE d.itm_id IN (__IDS__)
ORDER BY itm_id, event_date DESC
"""

with engine.connect() as conn:
    sales_df = fetch_by_id_chunks(conn, SQL_SALES_SUMMARY, all_query_ids)
    pur_df = fetch_by_id_chunks(conn, SQL_PURCHASE_SUMMARY, all_query_ids)
    batches_df = fetch_by_id_chunks(conn, SQL_BATCHES, all_query_ids)
    price_df = fetch_by_id_chunks(conn, SQL_PRICE_CHANGES, all_query_ids)
    ven_quote_df = fetch_by_id_chunks(conn, SQL_VENDOR_QUOTES, all_query_ids)
    events_df = fetch_by_id_chunks(conn, SQL_LIFECYCLE_EVENTS, all_query_ids)

emp_map = {int(float(r["e_id"])): r["e_Name"] for _, r in emp_df.iterrows() if pd.notna(r["e_id"])}

if not price_df.empty:
    price_df["changed_by_emp"] = pd.to_numeric(price_df["sec_insert_uid"], errors="coerce").map(
        lambda x: emp_map.get(int(x), "") if pd.notna(x) else ""
    )
    price_df = price_df.merge(cat_df[["itm_id", "itm_code", "itm_name_ar", "itm_def_sell_price"]], on="itm_id", how="left")

if not batches_df.empty:
    batches_df = batches_df.merge(
        cat_df[["itm_id", "itm_code", "itm_name_ar", "itm_name_en", "company_name", "itm_unit1_unit3"]],
        on="itm_id", how="left"
    )
active_batches_df = batches_df[batches_df["stock_state"] == "IN_STOCK"].copy() if not batches_df.empty else pd.DataFrame()

def agg_store_stock(df_in: pd.DataFrame, sto: int, prefix: str) -> pd.DataFrame:
    if df_in.empty:
        return pd.DataFrame(columns=["itm_id"])
    sub = df_in[df_in["sto_id"] == sto]
    if sub.empty:
        return pd.DataFrame(columns=["itm_id"])
    return sub.groupby("itm_id", as_index=False).agg(
        **{
            f"{prefix}_active_batches": ("c_id", "count"),
            f"{prefix}_boxes_on_hand": ("boxes_on_hand", "sum"),
            f"{prefix}_expired_boxes": ("boxes_on_hand", lambda s: s[sub.loc[s.index, "expiry_bucket"] == "1_EXPIRED"].sum()),
            f"{prefix}_earliest_expiry": ("expiry_date", "min"),
            f"{prefix}_latest_expiry": ("expiry_date", "max"),
            f"{prefix}_real_cost_val": ("real_cost_value", "sum"),
            f"{prefix}_retail_val": ("retail_value", "sum"),
            f"{prefix}_distinct_batch_sells": ("batch_box_sell", "nunique"),
            f"{prefix}_min_batch_sell": ("batch_box_sell", "min"),
            f"{prefix}_max_batch_sell": ("batch_box_sell", "max"),
        }
    )

s47_agg = agg_store_stock(active_batches_df, 47, "s47")
s48_agg = agg_store_stock(active_batches_df, 48, "s48")

if not price_df.empty:
    price_real = price_df[(price_df["ich_sell_price"] != price_df["ich_sell_price_old"]) | (price_df["ich_pharm_price"] != price_df["ich_pharm_price_old"])].copy()
    if not price_real.empty:
        latest_pc = price_real.sort_values(["sec_insert_date", "ich_id"], ascending=[False, False]).drop_duplicates("itm_id")
        pc_counts = price_real.groupby("itm_id", as_index=False).agg(price_updates_count=("ich_id", "count"))
        pc_summary = pc_counts.merge(
            latest_pc[["itm_id", "sec_insert_date", "ich_sell_price_old", "ich_sell_price", "ich_pharm_price_old", "ich_pharm_price", "changed_by_emp"]]
            .rename(columns={
                "sec_insert_date": "last_price_update_date",
                "ich_sell_price_old": "prev_sell_price",
                "ich_sell_price": "latest_ich_sell_price",
                "ich_pharm_price_old": "prev_pharm_price",
                "ich_pharm_price": "latest_ich_pharm_price",
                "changed_by_emp": "last_price_changed_by",
            }),
            on="itm_id", how="left"
        )
    else:
        pc_summary = pd.DataFrame(columns=["itm_id", "price_updates_count", "last_price_update_date", "prev_sell_price", "latest_ich_sell_price", "prev_pharm_price", "latest_ich_pharm_price", "last_price_changed_by"])
else:
    pc_summary = pd.DataFrame(columns=["itm_id", "price_updates_count", "last_price_update_date", "prev_sell_price", "latest_ich_sell_price", "prev_pharm_price", "latest_ich_pharm_price", "last_price_changed_by"])

if not ven_quote_df.empty:
    vq_latest = ven_quote_df.sort_values(["itm_pricing_date", "last_price_update"], ascending=[False, False]).drop_duplicates("itm_id")
    vq_summary = vq_latest[["itm_id", "ven_name_ar", "vendor_sell_price", "vendor_est_net_cost", "itm_pricing_date"]].rename(
        columns={
            "ven_name_ar": "latest_quote_vendor",
            "vendor_sell_price": "latest_vendor_quote_sell",
            "vendor_est_net_cost": "latest_vendor_est_net_cost",
            "itm_pricing_date": "latest_vendor_quote_date",
        }
    )
else:
    vq_summary = pd.DataFrame(columns=["itm_id", "latest_quote_vendor", "latest_vendor_quote_sell", "latest_vendor_est_net_cost", "latest_vendor_quote_date"])

master_df = match_df.merge(
    cat_df[["itm_id", "itm_code", "itm_code2", "itm_usr_code", "itm_name_ar", "itm_name_en",
            "company_name", "scientific_group", "itm_active", "itm_stop_sell", "itm_stop_pur",
            "itm_unit1_unit2", "itm_unit1_unit3", "itm_def_sell_price", "itm_def_pharm_price"]],
    on="itm_id", how="left"
)
master_df["barcodes"] = master_df["itm_id"].map(lambda x: ", ".join(sorted(barcodes_by_item.get(int(x), set()))) if pd.notna(x) else "")
master_df = master_df.merge(s47_agg, on="itm_id", how="left")
master_df = master_df.merge(s48_agg, on="itm_id", how="left")
master_df = master_df.merge(sales_df, on="itm_id", how="left")
master_df = master_df.merge(pur_df, on="itm_id", how="left")
master_df = master_df.merge(pc_summary, on="itm_id", how="left")
master_df = master_df.merge(vq_summary, on="itm_id", how="left")
master_df = master_df.merge(dup_meta_df, on="itm_id", how="left")

def build_flags(r):
    flags = []
    if r["match_status"] != "MATCHED":
        return r["match_status"]
    if r.get("matched_count_for_code", 1) > 1:
        flags.append("CODE_HITS_MULTI_ITEMS")
    if r.get("has_catalog_duplicate_flag", 0) == 1:
        flags.append("HAS_DUPLICATE_SIBLING")
    if (r.get("s47_expired_boxes") or 0) > 0:
        flags.append("EXPIRED_IN_S47")
    if (r.get("s48_expired_boxes") or 0) > 0:
        flags.append("EXPIRED_IN_S48")
    total_boxes = (r.get("s47_boxes_on_hand") or 0) + (r.get("s48_boxes_on_hand") or 0)
    days_sale = r.get("days_since_last_sale")
    if total_boxes > 0 and (pd.isna(days_sale) or days_sale > 180):
        flags.append("DEAD_STOCK_IN_HAND")
    elif total_boxes == 0 and pd.isna(r.get("last_sale_date")) and pd.isna(r.get("last_pur_date")) and pd.isna(r.get("opening_stock_date")):
        flags.append("NEVER_USED_IN_DB")
    elif total_boxes == 0:
        flags.append("OUT_OF_STOCK")
    if (r.get("s47_distinct_batch_sells") or 0) > 1 or (
        pd.notna(r.get("s47_max_batch_sell")) and pd.notna(r.get("itm_def_sell_price")) and abs(r["s47_max_batch_sell"] - r["itm_def_sell_price"]) > 0.05
    ):
        flags.append("BATCH_SELL_MISMATCH")
    if pd.notna(r.get("latest_vendor_quote_sell")) and pd.notna(r.get("itm_def_sell_price")) and (r["latest_vendor_quote_sell"] - r["itm_def_sell_price"]) > 0.50:
        flags.append("VENDOR_QUOTE_HIGHER_THAN_CATALOG")
    return " | ".join(flags) if flags else "ACTIVE_OK"

def build_action(r):
    if r["match_status"] != "MATCHED":
        return "0_FIX_INPUT_TYPO_OR_DELETED"
    if (r.get("s47_expired_boxes") or 0) > 0 or (r.get("s48_expired_boxes") or 0) > 0:
        return "1_REMOVE_OR_RETURN_EXPIRED"
    total_boxes = (r.get("s47_boxes_on_hand") or 0) + (r.get("s48_boxes_on_hand") or 0)
    days_sale = r.get("days_since_last_sale")
    if total_boxes > 0 and (pd.isna(days_sale) or days_sale > 180):
        return "2_DEAD_STOCK_CLEAR_OR_RETURN"
    if "BATCH_SELL_MISMATCH" in r["audit_flags"] or "VENDOR_QUOTE_HIGHER_THAN_CATALOG" in r["audit_flags"]:
        return "3_FIX_PRICE_OR_BATCH_TAG"
    if total_boxes == 0:
        return "4_LOCK_PURCHASES_ON_RETIRED_SKU"
    return "5_ACTIVE_IN_STOCK_CHECK_MERGE"

master_df["audit_flags"] = master_df.apply(build_flags, axis=1)
master_df["action_bucket"] = master_df.apply(build_action, axis=1)
master_df = master_df.sort_values(["input_order", "itm_id"])

cluster_df = cat_df[cat_df["itm_id"].isin(all_query_ids)][[
    "itm_id", "itm_code", "itm_name_ar", "itm_name_en", "company_name", "itm_active", "itm_def_sell_price"
]].merge(s47_agg[["itm_id", "s47_boxes_on_hand", "s47_earliest_expiry"]] if "s47_boxes_on_hand" in s47_agg else pd.DataFrame(columns=["itm_id"]), on="itm_id", how="left")
cluster_df = cluster_df.merge(s48_agg[["itm_id", "s48_boxes_on_hand"]] if "s48_boxes_on_hand" in s48_agg else pd.DataFrame(columns=["itm_id"]), on="itm_id", how="left")
cluster_df = cluster_df.merge(sales_df[["itm_id", "last_sale_date", "total_boxes_sold"]] if not sales_df.empty else pd.DataFrame(columns=["itm_id"]), on="itm_id", how="left")
cluster_df = cluster_df.merge(pur_df[["itm_id", "last_pur_date", "total_boxes_purchased"]] if not pur_df.empty else pd.DataFrame(columns=["itm_id"]), on="itm_id", how="left")
cluster_df = cluster_df.merge(dup_meta_df, on="itm_id", how="inner")
cluster_df = cluster_df[cluster_df["has_catalog_duplicate_flag"] == 1].sort_values(["itm_name_ar", "itm_id"])

dup_input_count = len(raw_tokens) - len(input_codes)
exec_rows = [
    ("As-Of Date (Latest DB Sale)", str(as_of_dt)),
    ("Raw Tokens in list_dup_codes.txt", len(raw_tokens)),
    ("Unique Input Codes (Deduplicated)", len(input_codes)),
    ("Duplicate Tokens Within Text File", dup_input_count),
    ("Input Codes Matched to Item_Catalog", int((master_df[master_df["match_status"] == "MATCHED"]["input_code"]).nunique())),
    ("Input Codes Found Only in Deleted Catalog", int((master_df["match_status"] == "DELETED_ONLY").sum())),
    ("Input Codes Not Found Anywhere", int((master_df["match_status"] == "NOT_FOUND").sum())),
    ("Distinct Item_Catalog IDs Matched", len(matched_ids)),
    ("Matched Items Currently In Stock (Store 47)", int((master_df["s47_boxes_on_hand"].fillna(0) > 0).sum())),
    ("Matched Items Currently In Stock (Store 48)", int((master_df["s48_boxes_on_hand"].fillna(0) > 0).sum())),
    ("Total Store 47 Real Cost Value (L.E.)", round(float(active_batches_df[(active_batches_df["sto_id"] == 47) & (active_batches_df["itm_id"].isin(matched_ids))]["real_cost_value"].sum()), 2) if not active_batches_df.empty else 0.0),
    ("Total Store 48 Real Cost Value (L.E.)", round(float(active_batches_df[(active_batches_df["sto_id"] == 48) & (active_batches_df["itm_id"].isin(matched_ids))]["real_cost_value"].sum()), 2) if not active_batches_df.empty else 0.0),
    ("Items With Active Expired Stock (Store 47)", int((master_df["s47_expired_boxes"].fillna(0) > 0).sum())),
    ("Items With Active Expired Stock (Store 48)", int((master_df["s48_expired_boxes"].fillna(0) > 0).sum())),
    ("Dead Stock Items In Hand (>180d Unsold / Never Sold)", int(master_df["audit_flags"].str.contains("DEAD_STOCK_IN_HAND", na=False).sum())),
    ("Items With Catalog Duplicate Siblings (Same Name/Code/Barcode)", int((master_df["has_catalog_duplicate_flag"].fillna(0) == 1).sum())),
    ("Items With Batch Selling-Price Mismatch", int(master_df["audit_flags"].str.contains("BATCH_SELL_MISMATCH", na=False).sum())),
    ("Items Where Latest Vendor Quote Sell > Catalog Sell", int(master_df["audit_flags"].str.contains("VENDOR_QUOTE_HIGHER_THAN_CATALOG", na=False).sum())),
    ("Out-of-Stock / Never-Used Items (Retire/Lock Purchase)", int(master_df["action_bucket"].eq("4_LOCK_PURCHASES_ON_RETIRED_SKU").sum())),
]
exec_df = pd.DataFrame(exec_rows, columns=["Metric", "Value"])

action_summary = master_df.groupby("action_bucket", as_index=False).agg(
    item_count=("input_code", "count"),
    s47_boxes=("s47_boxes_on_hand", "sum"),
    s47_real_cost_val=("s47_real_cost_val", "sum"),
    s48_boxes=("s48_boxes_on_hand", "sum"),
    s48_real_cost_val=("s48_real_cost_val", "sum"),
)

if not events_df.empty:
    events_df = events_df.merge(cat_df[["itm_id", "itm_name_ar"]], on="itm_id", how="left")

sheets = {
    "1_Executive_Summary": pd.concat([exec_df.assign(section="METRICS"), action_summary.assign(section="ACTION_BUCKETS")], ignore_index=True),
    "2_Master_Items_Audit": master_df,
    "3_Active_Batches_In_Stock": active_batches_df[active_batches_df["itm_id"].isin(matched_ids)],
    "4_All_Batches_Incl_Zero": batches_df[batches_df["itm_id"].isin(matched_ids)],
    "5_Price_Updates_History": price_df[price_df["itm_id"].isin(matched_ids)] if not price_df.empty else price_df,
    "6_Duplicate_Siblings_Audit": cluster_df,
    "7_Vendor_Quotes_And_Events": pd.concat([
        ven_quote_df[ven_quote_df["itm_id"].isin(matched_ids)].assign(section="VENDOR_QUOTES") if not ven_quote_df.empty else ven_quote_df,
        events_df[events_df["itm_id"].isin(matched_ids)].assign(section="LIFECYCLE_EVENTS") if not events_df.empty else events_df,
    ], ignore_index=True),
}

xlsx_path = os.path.join(OUT_DIR, "Dup_Codes_Deep_Audit_CLEAN.xlsx")
csv_dir = os.path.join(OUT_DIR, "Dup_Codes_Deep_Audit_CLEAN_CSVs")
used_excel = write_excel_workbook(sheets, xlsx_path, csv_dir)

clean_csv_path = os.path.join(OUT_DIR, "2_Master_Items_Audit_CLEAN.csv")
clean_df_strings(master_df).to_csv(clean_csv_path, index=False, encoding="utf-8-sig")

txt_path = os.path.join(OUT_DIR, "Dup_Codes_Audit_Summary_CLEAN.txt")
with open(txt_path, "w", encoding="utf-8") as f:
    f.write("GENIUS PHARMACY ERP — LIST_DUP_CODES CLEAN FORENSIC AUDIT\n")
    f.write(f"As-Of Date: {as_of_dt} | Generated: {datetime.now():%Y-%m-%d %H:%M}\n")
    f.write("=" * 88 + "\n\n")
    f.write("1. OVERVIEW METRICS\n")
    f.write(exec_df.to_string(index=False) + "\n\n")
    f.write("2. ACTION BUCKETS SUMMARY\n")
    f.write(action_summary.to_string(index=False) + "\n\n")
    exp_s47 = master_df[master_df["s47_expired_boxes"].fillna(0) > 0][
        ["input_code", "itm_id", "itm_name_ar", "itm_name_en", "s47_expired_boxes", "s47_earliest_expiry", "s47_real_cost_val", "last_sale_date"]
    ].sort_values("s47_real_cost_val", ascending=False)
    f.write(f"3. EXPIRED STOCK IN STORE 47 ({len(exp_s47)})\n")
    f.write((exp_s47.to_string(index=False) if len(exp_s47) else "None.") + "\n\n")
    dead_s47 = master_df[master_df["action_bucket"] == "2_DEAD_STOCK_CLEAR_OR_RETURN"][
        ["input_code", "itm_id", "itm_name_ar", "itm_name_en", "s47_boxes_on_hand", "s47_real_cost_val", "days_since_last_sale", "last_pur_vendor"]
    ].sort_values("s47_real_cost_val", ascending=False)
    f.write(f"4. DEAD STOCK (>180D UNSOLD, NON-EXPIRED) ({len(dead_s47)})\n")
    f.write((dead_s47.head(50).to_string(index=False) if len(dead_s47) else "None.") + "\n")

print(f"Clean audit saved: {xlsx_path if used_excel else csv_dir}, {clean_csv_path}, and {txt_path}")