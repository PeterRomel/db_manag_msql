import os
import re
import pandas as pd

IN_CSV = "outputs/2_Master_Items_Audit_CLEAN.csv"
OUT_DIR = "outputs"
os.makedirs(OUT_DIR, exist_ok=True)

df = pd.read_csv(IN_CSV, encoding="utf-8-sig")


def extract_tokens(row):
    txt = f"{row.get('itm_name_ar', '')} {row.get('itm_name_en', '')}".lower()
    strengths = sorted(
        set(re.findall(r"\b\d+(?:\.\d+)?\s*(?:mg|gm|g|ml|mcg|iu|%)\b|\b\d+/\d+\b", txt))
    )
    packs = sorted(
        set(
            re.findall(
                r"\b\d+\s*(?:tab|tabs|tablets|cap|caps|capsules|amp|vial|sach|sachets|sticks|gummies)\b",
                txt,
            )
        )
    )
    is_free = ("free" in txt) or (
        pd.notna(row.get("itm_def_sell_price"))
        and float(row["itm_def_sell_price"]) <= 0.5
    )
    is_offer = ("offer" in txt) or ("1+1" in txt) or ("عرض" in txt)
    form_tags = [
        k
        for k in (
            "drop",
            "نقط",
            "syp",
            "syrup",
            "شراب",
            "cream",
            "كريم",
            "oint",
            "مرهم",
            "spray",
            "بخاخ",
            "stick",
            "كيس",
            "sach",
            "vial",
            "amp",
            "gel",
            "جيل",
            "sugar free",
            "xr",
            "sr",
            "mr",
        )
        if k in txt
    ]
    return pd.Series(
        [
            ", ".join(strengths),
            ", ".join(packs),
            is_free,
            is_offer,
            ", ".join(form_tags),
        ]
    )


df[
    ["strength_tokens", "pack_tokens", "is_free_sku", "is_offer_bundle", "form_tags"]
] = df.apply(extract_tokens, axis=1)
df["total_boxes_47_48"] = df["s47_boxes_on_hand"].fillna(0) + df[
    "s48_boxes_on_hand"
].fillna(0)
df["total_real_cost_47_48"] = df["s47_real_cost_val"].fillna(0) + df[
    "s48_real_cost_val"
].fillna(0)


# Classify each row into precise cleanup action queues
def classify_action(r):
    if r["match_status"] != "MATCHED":
        return "0_FIX_TYPO_OR_MISSING"
    if r["is_free_sku"]:
        return "6_KEEP_FREE_PROMO_SKU"
    if r["is_offer_bundle"]:
        return "6_KEEP_OFFER_BUNDLE"
    if (r["s47_expired_boxes"] or 0) > 0:
        if (r["s47_boxes_on_hand"] or 0) <= (r["s47_expired_boxes"] or 0) + 0.001:
            return "1A_FULLY_EXPIRED_REMOVE_AND_LOCK"
        return "1B_MIXED_BATCH_PULL_EXPIRED_ONLY"
    if r["total_boxes_47_48"] <= 0:
        return "2_ZERO_STOCK_RETIRE_NOW"
    if int(r["input_order"]) >= 214 and int(r["input_order"]) not in (
        222,
        223,
        281,
        282,
        304,
        305,
    ):
        return "7_VERIFY_FALSE_DUPLICATE_DO_NOT_BLIND_MERGE"
    if "BATCH_SELL_MISMATCH" in str(r["audit_flags"]):
        return "3_FIX_BATCH_VS_CATALOG_PRICE"
    return "4_TRUE_DUP_CONSOLIDATE_AFTER_UNIT_CHECK"


df["smart_cleanup_queue"] = df.apply(classify_action, axis=1)

summary = (
    df.groupby("smart_cleanup_queue", as_index=False)
    .agg(
        row_count=("input_order", "count"),
        total_boxes_s47=("s47_boxes_on_hand", "sum"),
        total_expired_boxes_s47=("s47_expired_boxes", "sum"),
        total_boxes_s48=("s48_boxes_on_hand", "sum"),
        total_real_cost_s47=("s47_real_cost_val", "sum"),
        total_real_cost_s48=("s48_real_cost_val", "sum"),
    )
    .sort_values("smart_cleanup_queue")
)

xlsx_out = os.path.join(OUT_DIR, "Dup_Cleanup_Action_Plan.xlsx")
try:
    with pd.ExcelWriter(xlsx_out, engine="openpyxl") as w:
        summary.to_excel(w, sheet_name="1_Action_Summary", index=False)
        for q in sorted(df["smart_cleanup_queue"].unique()):
            sub = df[df["smart_cleanup_queue"] == q].copy()
            sub.to_excel(w, sheet_name=q[:31], index=False)
    saved_main = xlsx_out
except ImportError:
    csv_out = os.path.join(OUT_DIR, "Dup_Cleanup_Action_Plan.csv")
    df.to_csv(csv_out, index=False, encoding="utf-8-sig")
    saved_main = csv_out

txt_out = os.path.join(OUT_DIR, "Dup_Cleanup_Summary.txt")
with open(txt_out, "w", encoding="utf-8") as f:
    f.write("SMART CLEANUP SUMMARY FOR 2_Master_Items_Audit_CLEAN.csv\n")
    f.write("=" * 80 + "\n\n")
    f.write(summary.to_string(index=False) + "\n")

print(f"Saved: {saved_main} and {txt_out}")
