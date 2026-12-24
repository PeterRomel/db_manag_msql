import os
import re
from datetime import datetime
import pandas as pd

try:
    import openpyxl
    from openpyxl.styles import Font, PatternFill, Alignment
    from openpyxl.utils import get_column_letter
    HAS_OPENPYXL = True
except ImportError:
    HAS_OPENPYXL = False

INPUT_CSV = "2_Master_Items_Audit_CLEAN.csv"
OUT_DIR = "outputs"
os.makedirs(OUT_DIR, exist_ok=True)
ILLEGAL_XML_RE = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f]")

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

# Exact cluster spans (input_order ranges) from list_dup_codes.txt / 2_Master_Items_Audit_CLEAN.csv
CLUSTER_SPANS = []
for s in range(1, 140, 2):
    CLUSTER_SPANS.append((s, s + 1))
CLUSTER_SPANS.append((141, 143))
for s in range(144, 213, 2):
    CLUSTER_SPANS.append((s, s + 1))
CLUSTER_SPANS.extend([
    (214, 216), (217, 218), (219, 221), (222, 223), (224, 225), (226, 229), (230, 231), (232, 232),
    (233, 234), (235, 236), (237, 238), (239, 240), (241, 242), (243, 245), (246, 248), (249, 250),
    (251, 252), (253, 254), (255, 256), (257, 258), (259, 260), (261, 262), (263, 264), (265, 266),
    (267, 268), (269, 270), (271, 272), (273, 274), (275, 276), (277, 278), (279, 280), (281, 282),
    (283, 285), (286, 287), (288, 289), (290, 291), (292, 293), (294, 296), (297, 298), (299, 300),
    (301, 303), (304, 305), (306, 307), (308, 309), (310, 311), (312, 314), (315, 316), (317, 318),
    (319, 320), (321, 322), (323, 324), (325, 327), (328, 330), (331, 331), (332, 333), (334, 336),
    (337, 338), (339, 340), (341, 342), (343, 344), (345, 346), (347, 348), (349, 350), (351, 352),
    (353, 354), (355, 356), (357, 359), (360, 361), (362, 363),
])

order_to_cid = {}
for cid, (lo, hi) in enumerate(CLUSTER_SPANS, start=1):
    for o in range(lo, hi + 1):
        order_to_cid[o] = cid

df = pd.read_csv(INPUT_CSV, encoding="utf-8-sig")
df["cluster_id"] = df["input_order"].map(order_to_cid)
for dt_col in ("last_sale_date", "last_pur_date", "last_price_update_date", "s47_earliest_expiry", "s48_last_pur_date"):
    if dt_col in df.columns:
        df[dt_col] = pd.to_datetime(df[dt_col], errors="coerce")

AS_OF_DT = df["last_sale_date"].max().normalize()

cluster_rows = []
for cid, g in df.groupby("cluster_id", sort=True):
    matched = g[g["match_status"] == "MATCHED"].copy()
    codes = ", ".join(str(x) for x in g["input_code"].tolist())
    orders = f"{int(g['input_order'].min())}-{int(g['input_order'].max())}"
    names_preview = " | ".join(str(x)[:32] for x in matched["itm_name_ar"].fillna("").tolist())

    prices = matched["itm_def_sell_price"].dropna().tolist()
    units = matched["itm_unit1_unit3"].dropna().tolist()
    min_p, max_p = (min(prices), max(prices)) if prices else (0.0, 0.0)
    price_spread = round(max_p - min_p, 2)
    min_u, max_u = (min(units), max(units)) if units else (1.0, 1.0)
    unit_mismatch = len(set(units)) > 1

    # Check if unit difference is proportional to price (legit pack size step) vs broken unit config
    price_ratio = (max_p / min_p) if min_p > 0 else 1.0
    unit_ratio = (max_u / min_u) if min_u > 0 else 1.0
    broken_unit_flag = False
    proportional_pack_flag = False
    if unit_mismatch:
        # Compare price per smallest unit; if total box prices are similar while unit3 differs, unit3 is likely broken
        if price_ratio < 1.25 and unit_ratio >= 1.5:
            broken_unit_flag = True
        elif abs(price_ratio - unit_ratio) / max(unit_ratio, 1.0) <= 0.35:
            proportional_pack_flag = True
        else:
            broken_unit_flag = True

    s47_boxes = float(matched["s47_boxes_on_hand"].fillna(0).sum())
    s48_boxes = float(matched["s48_boxes_on_hand"].fillna(0).sum())
    s47_exp_boxes = float(matched["s47_expired_boxes"].fillna(0).sum())
    s47_cost = float(matched["s47_real_cost_val"].fillna(0).sum())
    s48_cost = float(matched["s48_real_cost_val"].fillna(0).sum())

    near_exp_90d = bool(
        ((matched["s47_earliest_expiry"].notna()) &
         (matched["s47_earliest_expiry"] >= AS_OF_DT) &
         (matched["s47_earliest_expiry"] <= AS_OF_DT + pd.Timedelta(days=90))).any()
    )

    has_not_found = bool((g["match_status"] != "MATCHED").any())
    has_promo = bool(prices and min_p <= 0.5)
    has_batch_mismatch = bool(matched["audit_flags"].astype(str).str.contains("BATCH_SELL_MISMATCH").any())
    has_vendor_hike = bool(matched["audit_flags"].astype(str).str.contains("VENDOR_QUOTE_HIGHER_THAN_CATALOG").any())
    has_s48_activity = bool((s48_boxes > 0) or matched["s48_last_pur_date"].notna().any() or matched["s48_last_sale_date"].notna().any())
    has_afrad = bool((matched["last_pur_vendor"].fillna("") == "افراد").any())

    # Same-day opposing price updates (one raised, one lowered on same day)
    opposing_same_day_edit = False
    pc_valid = matched.dropna(subset=["last_price_update_date", "prev_sell_price", "latest_ich_sell_price"])
    if len(pc_valid) >= 2:
        pc_days = pc_valid["last_price_update_date"].dt.date.nunique()
        deltas = (pc_valid["latest_ich_sell_price"] - pc_valid["prev_sell_price"]).tolist()
        if pc_days == 1 and any(d > 0 for d in deltas) and any(d < 0 for d in deltas):
            opposing_same_day_edit = True

    # Activity / Dead / New Intake analysis strictly from sales & purchase dates
    def row_state(r):
        boxes = (r["s47_boxes_on_hand"] if pd.notna(r["s47_boxes_on_hand"]) else 0) + (r["s48_boxes_on_hand"] if pd.notna(r["s48_boxes_on_hand"]) else 0)
        d_sale = r["days_since_last_sale"]
        pur_dt = r["last_pur_date"]
        if pd.isna(r["last_sale_date"]):
            if pd.notna(pur_dt) and (AS_OF_DT - pur_dt).days <= 180 and boxes > 0:
                return "NEW_INTAKE_0_SALES"
            return "DEAD_NEVER_SOLD"
        if d_sale <= 180:
            return "ACTIVE_LE180D"
        return "DEAD_GT180D"

    states = [row_state(r) for _, r in matched.iterrows()]
    n_active = sum(1 for s in states if s == "ACTIVE_LE180D")
    n_dead = sum(1 for s in states if s in ("DEAD_GT180D", "DEAD_NEVER_SOLD"))
    n_new0 = sum(1 for s in states if s == "NEW_INTAKE_0_SALES")

    # Check if a dead code (>180d unsold) was nonetheless purchased recently in 2026
    dead_restocked_2026 = bool(
        ((matched["days_since_last_sale"] > 180) & (matched["last_pur_date"] >= pd.Timestamp("2026-01-01"))).any()
    )
    both_pur_2026 = bool(
        len(matched) >= 2 and (matched["last_pur_date"].notna() & (matched["last_pur_date"] >= pd.Timestamp("2026-01-01"))).all()
    )

    bc_set = set()
    for bstr in matched["barcodes"].dropna():
        for b in str(bstr).split(","):
            if b.strip():
                bc_set.add(b.strip())
    distinct_barcodes = len(bc_set)

    # Secondary tags (multi-label)
    sec_tags = []
    if s47_exp_boxes > 0:
        sec_tags.append("EXPIRED_BATCH")
    if near_exp_90d:
        sec_tags.append("NEAR_EXPIRY_90D")
    if len(matched) >= 2 and price_spread <= 1.5 and not has_promo:
        sec_tags.append("SAME_OR_NEAR_SAME_PRICE")
    if has_batch_mismatch:
        sec_tags.append("BATCH_SELL_MISMATCH")
    if opposing_same_day_edit:
        sec_tags.append("SAME_DAY_OPPOSING_PRICE_EDIT")
    if has_vendor_hike:
        sec_tags.append("VENDOR_QUOTE_HIGHER")
    if broken_unit_flag:
        sec_tags.append("BROKEN_UNIT_FACTOR")
    if proportional_pack_flag:
        sec_tags.append("PROPORTIONAL_PACK_SIZE")
    if dead_restocked_2026:
        sec_tags.append("DEAD_CODE_RESTOCKED_2026")
    if has_s48_activity:
        sec_tags.append("STORE_48_CONSIGNMENT")
    if has_afrad:
        sec_tags.append("AFRAD_BARGAIN_TIER")

    # Mutually exclusive primary workflow pattern
    if has_not_found or has_promo:
        primary_pattern = "1_TYPO_OR_PROMO_COMPANION"
    elif s47_exp_boxes > 0:
        primary_pattern = "2_EXPIRED_STOCK_ON_ONE_CODE"
    elif len(matched) >= 2 and price_spread <= 1.5:
        if n_active == len(matched) and both_pur_2026:
            primary_pattern = "3A_SAME_PRICE_BOTH_ACTIVE_2026"
        elif n_dead == len(matched):
            primary_pattern = "3C_SAME_PRICE_ALL_DEAD"
        else:
            primary_pattern = "3B_SAME_PRICE_ONE_STALE_OR_0_SALES"
    elif has_batch_mismatch or opposing_same_day_edit:
        primary_pattern = "4_BATCH_SELL_OR_REPRICING_CONFLICT"
    elif broken_unit_flag:
        primary_pattern = "5_BROKEN_UNIT_FACTOR_MISMATCH"
    elif len(matched) == 1:
        primary_pattern = "9_SINGLETON_ENTRY"
    elif proportional_pack_flag or (distinct_barcodes >= len(matched) and n_active == len(matched) and price_spread > 10):
        primary_pattern = "6_DISTINCT_PACK_BARCODE_VARIANTS"
    elif n_active == 0 and n_new0 == 0:
        primary_pattern = "7_ALL_CODES_DEAD_OR_STAGNANT"
    elif n_dead > 0 or n_new0 > 0:
        primary_pattern = "8_PRICE_SPLIT_ONE_DEAD_OR_NEW_0_SALE"
    else:
        primary_pattern = "9_ACTIVE_MULTI_PRICE_SHELF_TIERS"

    cluster_rows.append({
        "cluster_id": cid,
        "input_orders": orders,
        "row_count": len(g),
        "input_codes": codes,
        "primary_pattern": primary_pattern,
        "secondary_tags": " | ".join(sec_tags) if sec_tags else "NONE",
        "names_preview": names_preview,
        "prices_list": ", ".join(str(p) for p in prices),
        "min_sell_price": min_p,
        "max_sell_price": max_p,
        "price_spread": price_spread,
        "units_list": ", ".join(str(int(u)) for u in units),
        "unit_mismatch": unit_mismatch,
        "distinct_barcodes": distinct_barcodes,
        "active_le180d_cnt": n_active,
        "dead_gt180d_cnt": n_dead,
        "new_intake_0sales_cnt": n_new0,
        "s47_boxes": round(s47_boxes, 2),
        "s48_boxes": round(s48_boxes, 2),
        "s47_expired_boxes": round(s47_exp_boxes, 2),
        "s47_real_cost_val": round(s47_cost, 2),
        "s48_real_cost_val": round(s48_cost, 2),
        "near_expiry_90d": near_exp_90d,
        "dead_restocked_2026": dead_restocked_2026,
        "has_s48_activity": has_s48_activity,
        "has_afrad_buyback": has_afrad,
    })

clusters_df = pd.DataFrame(cluster_rows)

# Attach pattern labels back onto every individual row
df_annotated = df.merge(
    clusters_df[["cluster_id", "input_orders", "primary_pattern", "secondary_tags", "price_spread", "unit_mismatch"]],
    on="cluster_id", how="left"
).sort_values(["primary_pattern", "cluster_id", "input_order"])

# Summary by Primary Pattern
summary_df = (
    clusters_df.groupby("primary_pattern", as_index=False)
    .agg(
        cluster_count=("cluster_id", "count"),
        item_rows=("row_count", "sum"),
        s47_boxes=("s47_boxes", "sum"),
        s48_boxes=("s48_boxes", "sum"),
        s47_expired_boxes=("s47_expired_boxes", "sum"),
        s47_real_cost_val=("s47_real_cost_val", "sum"),
        s48_real_cost_val=("s48_real_cost_val", "sum"),
        near_exp_clusters=("near_expiry_90d", "sum"),
        dead_restocked_2026_cnt=("dead_restocked_2026", "sum"),
    )
    .sort_values("primary_pattern")
)

# Secondary-flag cross-cut summary (non-exclusive)
cross_rows = [
    ("Any Expired Stock (s47_expired_boxes > 0)", int((clusters_df["s47_expired_boxes"] > 0).sum()), round(float(clusters_df[clusters_df["s47_expired_boxes"] > 0]["s47_real_cost_val"].sum()), 2)),
    ("Near Expiry <= 90d (2026-12 to 2027-03)", int(clusters_df["near_expiry_90d"].sum()), round(float(clusters_df[clusters_df["near_expiry_90d"]]["s47_real_cost_val"].sum()), 2)),
    ("Same or Near-Same Price (spread <= 1.5, excl promo)", int(clusters_df["secondary_tags"].str.contains("SAME_OR_NEAR_SAME_PRICE").sum()), round(float(clusters_df[clusters_df["secondary_tags"].str.contains("SAME_OR_NEAR_SAME_PRICE")]["s47_real_cost_val"].sum()), 2)),
    ("Batch Selling-Price Mismatch", int(clusters_df["secondary_tags"].str.contains("BATCH_SELL_MISMATCH").sum()), round(float(clusters_df[clusters_df["secondary_tags"].str.contains("BATCH_SELL_MISMATCH")]["s47_real_cost_val"].sum()), 2)),
    ("Broken Unit Factor Mismatch", int(clusters_df["secondary_tags"].str.contains("BROKEN_UNIT_FACTOR").sum()), round(float(clusters_df[clusters_df["secondary_tags"].str.contains("BROKEN_UNIT_FACTOR")]["s47_real_cost_val"].sum()), 2)),
    ("Dead Code (>180d) Yet Purchased in 2026", int(clusters_df["dead_restocked_2026"].sum()), round(float(clusters_df[clusters_df["dead_restocked_2026"]]["s47_real_cost_val"].sum()), 2)),
    ("Store 48 Consignment Overlap", int(clusters_df["has_s48_activity"].sum()), round(float(clusters_df[clusters_df["has_s48_activity"]]["s48_real_cost_val"].sum()), 2)),
    ("Includes Individuals (افراد) Buyback Code", int(clusters_df["has_afrad_buyback"].sum()), round(float(clusters_df[clusters_df["has_afrad_buyback"]]["s47_real_cost_val"].sum()), 2)),
]
cross_df = pd.DataFrame(cross_rows, columns=["Secondary_Flag", "Cluster_Count", "Related_Real_Cost_LE"])

sheets = {
    "1_Pattern_Summary": pd.concat([
        summary_df.assign(section="PRIMARY_PATTERN_BUCKETS"),
        cross_df.assign(section="SECONDARY_FLAG_CROSS_CUT"),
    ], ignore_index=True),
    "2_All_Clusters_Grouped": clusters_df.sort_values(["primary_pattern", "s47_real_cost_val"], ascending=[True, False]),
    "3_All_Rows_With_Patterns": df_annotated,
}

# Add one focused sheet per Primary Pattern
for pat, sub_rows in df_annotated.groupby("primary_pattern", sort=True):
    tab_name = f"P_{pat}"[:31]
    sheets[tab_name] = sub_rows

xlsx_path = os.path.join(OUT_DIR, "Grouped_Patterns_Audit.xlsx")
csv_dir = os.path.join(OUT_DIR, "Grouped_Patterns_CSVs")
used_excel = write_excel_workbook(sheets, xlsx_path, csv_dir)

txt_path = os.path.join(OUT_DIR, "Grouped_Patterns_Summary.txt")
with open(txt_path, "w", encoding="utf-8") as f:
    f.write("GENIUS PHARMACY ERP — COLUMN-BASED CLUSTER PATTERN GROUPING\n")
    f.write(f"As-Of Date: {AS_OF_DT.date()} | Generated: {datetime.now():%Y-%m-%d %H:%M}\n")
    f.write("=" * 92 + "\n\n")
    f.write("1. PRIMARY WORKFLOW PATTERNS SUMMARY\n")
    f.write(summary_df.to_string(index=False) + "\n\n")
    f.write("2. SECONDARY / OVERLAPPING RISK FLAGS ACROSS ALL 175 CLUSTERS\n")
    f.write(cross_df.to_string(index=False) + "\n\n")
    f.write("3. CLUSTER DIRECTORY BY PATTERN\n")
    for pat, sub_c in clusters_df.groupby("primary_pattern", sort=True):
        f.write(f"\n--- {pat} ({len(sub_c)} clusters | S47 Cost: {sub_c['s47_real_cost_val'].sum():,.2f} L.E.) ---\n")
        cols = ["cluster_id", "input_orders", "input_codes", "prices_list", "units_list", "s47_boxes", "s47_expired_boxes", "s47_real_cost_val", "secondary_tags"]
        f.write(sub_c[cols].to_string(index=False) + "\n")

print(f"Patterns grouped: {xlsx_path if used_excel else csv_dir} and {txt_path}")