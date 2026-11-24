import os
import re
import html
import difflib
from datetime import datetime
import pyodbc
import pandas as pd
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# ==============================================================================
# 1. DATABASE CONNECTION SETTINGS (Supports SQL Server 2000 AND SQL 2012-2022)
# ==============================================================================
SERVER = (
    "localhost,1433"  # e.g. "localhost,1433" or "192.168.1.10" or "SERVER\\INSTANCE"
)
DATABASE = "Genius"
USERNAME = "sa"
PASSWORD = "Emma@2015"

# Set to "auto" to try ODBC Driver 18/17 first and fall back to legacy {SQL Server} for SQL 2000,
# or force "{SQL Server}" if connecting directly to a live SQL Server 2000 machine.
PREFERRED_DRIVER = "auto"

OUTPUT_DIR = "./eda_audit_output"


def connect_mssql():
    available = pyodbc.drivers()
    if PREFERRED_DRIVER != "auto":
        candidates = [PREFERRED_DRIVER]
    else:
        candidates = [
            "SQL Server",  # Works directly on SQL Server 2000+
            "SQL Server Native Client 11.0",
            "SQL Server Native Client 10.0",
            "ODBC Driver 17 for SQL Server",
            "ODBC Driver 18 for SQL Server",  # SQL Server 2012-2022 only
        ]
        # Prefer drivers actually installed on this PC
        installed_candidates = [d for d in candidates if d in available]
        if installed_candidates:
            candidates = installed_candidates

    last_err = None
    for drv in candidates:
        try:
            conn_str = (
                f"DRIVER={{{drv}}};"
                f"SERVER={SERVER};"
                f"DATABASE={DATABASE};"
                f"UID={USERNAME};"
                f"PWD={PASSWORD};"
            )
            if "17" in drv or "18" in drv:
                conn_str += "TrustServerCertificate=yes;Encrypt=optional;"
            conn = pyodbc.connect(conn_str, timeout=15)
            cur = conn.cursor()
            cur.execute("SET TRANSACTION ISOLATION LEVEL READ UNCOMMITTED")
            cur.execute("SELECT @@VERSION")
            ver = cur.fetchone()[0].splitlines()[0]
            cur.close()
            print(f"[OK] Connected via '{drv}' -> {ver}")
            return conn
        except Exception as exc:
            last_err = exc
    raise RuntimeError(
        f"Could not connect to SQL Server with drivers {candidates}. Last error: {last_err}"
    )


def fetch_df(conn, sql, params=None):
    cur = conn.cursor()
    cur.execute(sql, params or ())
    if cur.description is None:
        cur.close()
        return pd.DataFrame()
    cols = [d[0] for d in cur.description]
    rows = cur.fetchall()
    cur.close()
    return pd.DataFrame.from_records(rows, columns=cols)


def chunked_fetch_by_ids(conn, sql_template, itm_ids, chunk_size=400):
    """Safely executes SQL Server 2000 queries with IN (?, ?, ...) chunks."""
    if not itm_ids:
        return pd.DataFrame()
    frames = []
    clean_ids = [int(x) for x in itm_ids]
    for i in range(0, len(clean_ids), chunk_size):
        chunk = clean_ids[i : i + chunk_size]
        placeholders = ",".join(["?"] * len(chunk))
        sql = sql_template.format(placeholders=placeholders)
        df = fetch_df(conn, sql, chunk)
        if not df.empty:
            frames.append(df)
    return pd.concat(frames, ignore_index=True) if frames else pd.DataFrame()


# ==============================================================================
# 2. LEGACY e-Plus BINARY DECRYPTION & STRING SANITIZATION
# ==============================================================================
def decode_legacy_bidi_bytes(raw_bytes):
    if raw_bytes is None or (isinstance(raw_bytes, float) and pd.isna(raw_bytes)):
        return ""
    if not raw_bytes:
        return ""
    try:
        raw_b = bytes(raw_bytes)
        n = len(raw_b)
        half = n // 2
        corrected = raw_b[:half][::-1] + raw_b[half:][::-1]
        text = corrected.decode("windows-1256", errors="replace")
        # Strip null bytes & Excel-illegal control characters
        text = re.sub(r"[\x00-\x08\x0b\x0c\x0e-\x1f]", "", text)
        return re.sub(r"\s+", " ", text).strip()
    except Exception:
        return ""


def clean_str(val):
    if val is None or (isinstance(val, float) and pd.isna(val)):
        return ""
    s = str(val)
    s = re.sub(r"[\x00-\x08\x0b\x0c\x0e-\x1f]", "", s)
    return re.sub(r"\s+", " ", s).strip()


def normalize_arabic(text):
    text = clean_str(text)
    text = re.sub(r"[\u064B-\u065F\u0670]", "", text)  # diacritics
    text = re.sub(r"[أإآ]", "ا", text)
    text = text.replace("ة", "ه").replace("ى", "ي").replace("ؤ", "و").replace("ئ", "ي")
    return text


def normalize_english(text):
    text = clean_str(text).lower()
    text = text.replace("®", " ").replace("™", " ")
    text = re.sub(r"[^a-z0-9%\.\s/]", " ", text)
    return re.sub(r"\s+", " ", text).strip()


# ==============================================================================
# 3. COMPLETE EDA GL.CIP/PPMA.002 CONTROLLED DRUGS DICTIONARY (ALL 5 MOLECULES)
# ==============================================================================
# Each entry: (Active Ingredient, Canonical Brand Label, EN stems, AR stems)
CONTROLLED_DRUG_RULES = [
    # --- 1. ESZOPICLONE (18 PDF entries) ---
    (
        "ESZOPICLONE",
        "ESZOPICLONE (Generic)",
        ["eszopiclone"],
        ["ازوبيكلون", "ايزوبيكلون"],
    ),
    (
        "ESZOPICLONE",
        "NIGHT CALM",
        ["night calm", "nightcalm", "night clm"],
        ["نايت كالم", "نيت كالم"],
    ),
    ("ESZOPICLONE", "SLEEPEZ", ["sleepez"], ["سليبيز", "سليبز"]),
    ("ESZOPICLONE", "NESTACORAN", ["nestacoran"], ["نيستاكوران", "نستاكوران"]),
    ("ESZOPICLONE", "NOCTIPLON", ["noctiplon"], ["نوكتيبلون", "نوكتبلون"]),
    ("ESZOPICLONE", "ESZODOR", ["eszodor"], ["ازودور", "ايزودور"]),
    ("ESZOPICLONE", "WESTSLEEP", ["westsleep", "west sleep"], ["ويست سليب"]),
    ("ESZOPICLONE", "SNOOZIPAX", ["snoozipax"], ["سنوزيباكس", "سنوزباكس"]),
    ("ESZOPICLONE", "AVEROSOMNIA", ["averosomnia"], ["افيروسومنيا"]),
    # --- 2. GABAPENTIN & GABAPENTIN ENACARBIL (64 PDF entries) ---
    (
        "GABAPENTIN ENACARBIL",
        "GABACARBIL",
        ["gabacarbil", "gabapentin enacarbil"],
        ["جاباكاربيل"],
    ),
    (
        "GABAPENTIN",
        "GABAPENTIN (Generic)",
        ["gabapentin", "gabapentine", "gabapintin"],
        ["جابابنتين", "غابابنتين", "جابابينتين"],
    ),
    (
        "GABAPENTIN",
        "NEURONTIN",
        ["neurontin", "neuronten"],
        ["نيورونتين", "نيورنتين", "نيرونتين"],
    ),
    (
        "GABAPENTIN",
        "CONVENTIN",
        ["conventin", "convintin", "conventine"],
        ["كونفنتين", "كونفينتين"],
    ),
    ("GABAPENTIN", "GAPTIN", ["gaptin"], ["جابتين", "جابتن"]),
    ("GABAPENTIN", "SAJALIPSY", ["sajalipsy"], ["ساجاليبسي", "ساجالبسي"]),
    ("GABAPENTIN", "GABALEPSY", ["gabalepsy"], ["جاباليبسي", "جابالبسي"]),
    (
        "GABAPENTIN",
        "VEGAPANTIN",
        ["vegapantin", "vegapentin"],
        ["فيجابنتين", "فيجابانتين"],
    ),
    (
        "GABAPENTIN",
        "NEUROGLOPENTIN",
        ["neuroglopentin"],
        ["نيوروجلوبنتين", "نيروجلوبنتين"],
    ),
    (
        "GABAPENTIN",
        "STABLENTIN",
        ["stablentin"],
        ["ستابلنتين", "ستابلينتين", "ستابلين"],
    ),
    ("GABAPENTIN", "GABIMASH", ["gabimash"], ["جابيماش", "جابماش"]),
    ("GABAPENTIN", "LEPTICURE", ["lepticure"], ["ليبتيكيور", "ليبتكيور", "لبتكيور"]),
    ("GABAPENTIN", "AMINOGRAND", ["aminogrand"], ["امينوجراند"]),
    ("GABAPENTIN", "RAMSOOM", ["ramsoom"], ["رامسوم"]),
    ("GABAPENTIN", "SHALGATEN", ["shalgaten"], ["شالجاتين", "شالجاتن"]),
    ("GABAPENTIN", "GABANEU", ["gabaneu"], ["جابانيو"]),
    ("GABAPENTIN", "EPICOPENTIN", ["epicopentin"], ["ايبيكوبنتين", "ابيكوبنتين"]),
    ("GABAPENTIN", "NERPENTIN", ["nerpentin"], ["نيربنتين", "نربنتين"]),
    ("GABAPENTIN", "OCTOCONVAL", ["octoconval"], ["اوكتوكونفال"]),
    ("GABAPENTIN", "GRALIPENTIN", ["gralipentin"], ["جراليبنتين"]),
    ("GABAPENTIN", "ANDOPENTENE", ["andopentene", "andopentin"], ["اندوبنتين"]),
    ("GABAPENTIN", "GABSPIRE", ["gabspire"], ["جابسباير"]),
    ("GABAPENTIN", "GAPALISE", ["gapalise", "gabalise"], ["جاباليز", "جابالايز"]),
    ("GABAPENTIN", "GABROXIA", ["gabroxia"], ["جابروكسيا"]),
    ("GABAPENTIN", "ENHANTIN", ["enhantin"], ["انهانتين"]),
    ("GABAPENTIN", "GLOBALIZER", ["globalizer"], ["جلوباليزر"]),
    ("GABAPENTIN", "MANIPULEPSY", ["manipulepsy"], ["مانيبوليبسي"]),
    ("GABAPENTIN", "GABAVERONA", ["gabaverona"], ["جابافيرونا"]),
    # --- 3. CYCLOPENTOLATE (9 PDF entries) ---
    (
        "CYCLOPENTOLATE",
        "CYCLOPENTOLATE (Generic)",
        ["cyclopentolate", "cyclopent"],
        ["سيكلوبنتولات", "سيكلوبينتولات"],
    ),
    ("CYCLOPENTOLATE", "CYCLOPHRINE", ["cyclophrine"], ["سيكلوفرين"]),
    ("CYCLOPENTOLATE", "PLEGICA", ["plegica", "plegika"], ["بليجيكا", "بليچيكا"]),
    ("CYCLOPENTOLATE", "SWIXOLATE", ["swixolate"], ["سويكسولات"]),
    ("CYCLOPENTOLATE", "PENTOLEGIC", ["pentolegic"], ["بنتوليجيك", "بينتوليجيك"]),
    ("CYCLOPENTOLATE", "OFTAPANTINE", ["oftapantine"], ["اوفتابانتين"]),
    ("CYCLOPENTOLATE", "CYPENTOLA", ["cypentola"], ["سيبنتولا"]),
    ("CYCLOPENTOLATE", "OCCUOFRIN", ["occuofrin"], ["اوكيوفرين"]),
    ("CYCLOPENTOLATE", "OPHTHALEGIC", ["ophthalegic"], ["اوثاليجيك", "اوفثاليجيك"]),
    # --- 4. TROPICAMIDE (9 PDF entries) ---
    (
        "TROPICAMIDE",
        "TROPICAMIDE (Generic)",
        ["tropicamide", "tropicamid"],
        ["تروبيكاميد", "تروبيكامايد"],
    ),
    (
        "TROPICAMIDE",
        "MYDRIACYL",
        ["mydriacyl", "mydriacil"],
        ["مايدرياسيل", "ميدرياسيل"],
    ),
    ("TROPICAMIDE", "MYDRAPID", ["mydrapid", "midrapid"], ["مايدرابيد", "ميدرابيد"]),
    ("TROPICAMIDE", "OFTADILATE", ["oftadilate"], ["اوفتاديلات"]),
    ("TROPICAMIDE", "MYDRITHALM", ["mydrithalm"], ["مايدريثالم", "ميدريثالم"]),
    ("TROPICAMIDE", "UNICYCLOMIDE", ["unicyclomide"], ["يونيسيكلوميد"]),
    ("TROPICAMIDE", "OPTOTROP", ["optotrop"], ["اوبتوتروب"]),
    # --- 5. CLOZAPINE (11 PDF entries) ---
    ("CLOZAPINE", "CLOZAPINE (Generic)", ["clozapine", "clozapin"], ["كلوزابين"]),
    ("CLOZAPINE", "LEPONEX", ["leponex", "leponix"], ["ليبونكس", "ليبونيكس"]),
    ("CLOZAPINE", "CLOZAPEX", ["clozapex", "clozapix"], ["كلوزابكس", "كلوزابيكس"]),
    ("CLOZAPINE", "ZACLO", ["zaclo"], ["زاكلو"]),
    ("CLOZAPINE", "SCHIZONEX", ["schizonex"], ["شيزونكس", "سكيزونكس", "اسكيزونكس"]),
    ("CLOZAPINE", "CLOZAVITONE", ["clozavitone"], ["كلوزافيتون"]),
]

# Precompile stem lookups
EN_STEMS = []
for ing, brand, en_list, ar_list in CONTROLLED_DRUG_RULES:
    for st in en_list:
        EN_STEMS.append((ing, brand, st, re.compile(r"(?<![a-z])" + re.escape(st))))

AR_STEMS = []
for ing, brand, en_list, ar_list in CONTROLLED_DRUG_RULES:
    for st in ar_list:
        AR_STEMS.append((ing, brand, st))


def match_catalog_row(name_en, name_ar, sci1, sci2, eff):
    """
    Returns (match_tier, active_ingredient, canonical_brand, match_reason).
    """
    en_combined = normalize_english(f"{name_en} | {sci1} | {sci2} | {eff}")
    ar_combined = normalize_arabic(f"{name_ar} | {sci1} | {sci2} | {eff}")

    # Exclude pregabalin false-positive if pregabalin appears without gabapentin
    if "pregabalin" in en_combined and "gabapentin" not in en_combined:
        pass  # let brand rules decide; none of our stems are pregabalin brands

    # Tier 1A: Exact/stem match in English text (prefer non-generic brand over generic if both exist)
    hits_en = []
    for ing, brand, st, pat in EN_STEMS:
        if pat.search(en_combined):
            hits_en.append((0 if "(Generic)" in brand else 1, ing, brand, f"EN:{st}"))
    if hits_en:
        hits_en.sort(reverse=True)
        _, ing, brand, reason = hits_en[0]
        return ("CONFIRMED", ing, brand, reason)

    # Tier 1B: Exact/stem match in Arabic text
    hits_ar = []
    for ing, brand, st in AR_STEMS:
        if st in ar_combined:
            hits_ar.append((0 if "(Generic)" in brand else 1, ing, brand, f"AR:{st}"))
    if hits_ar:
        hits_ar.sort(reverse=True)
        _, ing, brand, reason = hits_ar[0]
        return ("CONFIRMED", ing, brand, reason)

    # Tier 2: Fuzzy match on leading brand words (catches legacy typos / shortened spellings)
    en_words = [
        w
        for w in normalize_english(name_en).split()
        if len(w) >= 5 and not w[0].isdigit()
    ]
    lead_tokens = en_words[:2]
    if len(en_words) >= 2:
        lead_tokens.append(f"{en_words[0]} {en_words[1]}")

    best_score = 0.0
    best_hit = None
    for tok in lead_tokens:
        for ing, brand, st, _ in EN_STEMS:
            if len(st) < 5:
                continue
            score = difflib.SequenceMatcher(None, tok, st).ratio()
            # Also check prefix truncation (e.g. 'neuroglop' vs 'neuroglopentin')
            if len(tok) >= 6 and st.startswith(tok):
                score = max(score, 0.89)
            if score >= 0.84 and score > best_score:
                best_score = score
                best_hit = (ing, brand, f"FUZZY:{tok}~={st}({score:.2f})")

    if best_hit:
        return ("REVIEW_FUZZY", best_hit[0], best_hit[1], best_hit[2])

    return (None, None, None, None)


def extract_canonical_drug_key(
    name_en, name_ar, active_ing, canonical_brand, itf_name, u1_u3
):
    """
    Collapses duplicate Item_Catalog entries created solely due to price changes
    into a single Canonical Drug identity:
      [Active Ingredient] | [Brand] | [XR/Form] | [Strength] | [Pack Units]
    """
    text = normalize_english(f"{name_en} {itf_name}")
    # Strength normalization: e.g. '300 mg' -> '300mg', '0.5 %' -> '0.5%'
    strengths = re.findall(r"\b\d+(?:\.\d+)?\s*(?:mg|gm|g|mcg|ml|%)\b", text)
    if not strengths:
        # Fallback: look for standalone common strengths near brand (e.g., 'conventin 300')
        nums = re.findall(r"\b(100|200|250|300|400|600|800|1000|25|1|2|3|5|10)\b", text)
        strength_str = f"{nums[0]}mg?" if nums else "STD"
    else:
        norm_s = []
        for s in strengths:
            s_clean = re.sub(r"\s+", "", s)
            s_clean = re.sub(r"^(\d+)\.0+([a-z%]+)$", r"\1\2", s_clean)
            norm_s.append(s_clean)
        strength_str = "+".join(dict.fromkeys(norm_s))

    # Form detection
    if "xr" in text or "extended" in text or " sr " in f" {text} ":
        form = "XR-TAB"
    elif any(k in text for k in ["drop", "ophth", "eye", "monodose", "sdu"]):
        form = "EYE-DROP"
    elif any(k in text for k in ["syr", "susp", "oral sol", "solution"]):
        form = "SYR/SOL"
    elif any(k in text for k in ["cap", "caps"]):
        form = "CAP"
    elif any(k in text for k in ["tab", "tabs", "f c", "fc"]):
        form = "TAB"
    else:
        form = clean_str(itf_name).upper() or "OTHER"

    pack_str = f"{int(u1_u3)}U" if pd.notna(u1_u3) and float(u1_u3) > 1 else "1U"
    return f"{canonical_brand} | {strength_str} | {form} | {pack_str}"


def unit_to_box_factor(unit_code, u1_u2, u1_u3):
    """Converts quantity in unit_code (1=Box, 2=Strip, 3=Smallest) into Box (Unit 1) decimal."""
    try:
        uc = int(unit_code) if pd.notna(unit_code) else 1
    except Exception:
        uc = 1
    m2 = float(u1_u2) if pd.notna(u1_u2) and float(u1_u2) > 0 else 1.0
    m3 = float(u1_u3) if pd.notna(u1_u3) and float(u1_u3) > 0 else 1.0
    if uc == 1:
        return 1.0
    if uc == 2:
        return 1.0 / m2
    if uc == 3:
        return 1.0 / m3
    return 1.0


# ==============================================================================
# 4. PURE SQL SERVER 2000-COMPATIBLE QUERIES
# ==============================================================================
SQL_PHARMACY_INFO = """
SELECT TOP 1 ph_name_ar, ph_name_en, ph_tel, ph_license_num
FROM dbo.Ph_info
"""

SQL_EMPLOYEES = """
SELECT e_id, e_Name
FROM dbo.Employee
"""

SQL_CATALOG = """
SELECT
    ic.itm_id,
    ic.itm_code,
    ic.itm_code2,
    ic.itm_int_code,
    ic.itm_name_ar_encrypt,
    ic.itm_name_en_encrypt,
    ic.itm_scientific_n1,
    ic.itm_scientific_n2,
    ic.itm_effictive,
    ic.itm_effictive_perc,
    ic.com_id,
    co.com_name_ar,
    co.com_name_en,
    ic.itm_itf_id,
    itf.itf_name_ar,
    itf.itf_name_en,
    ic.itm_purchase_unit,
    ic.itm_sell_unit,
    ic.itm_unit1,
    u1.u_name_ar AS unit1_ar,
    ic.itm_unit2,
    u2.u_name_ar AS unit2_ar,
    ic.itm_unit3,
    u3.u_name_ar AS unit3_ar,
    ic.itm_unit1_unit2,
    ic.itm_unit1_unit3,
    ic.itm_def_sell_price,
    ic.itm_def_pharm_price,
    ic.itm_def_tax,
    ic.itm_active,
    ic.itm_stop_sell,
    ic.itm_stop_pur,
    ic.sec_insert_date,
    ic.sec_update_date
FROM dbo.Item_Catalog ic
LEFT JOIN dbo.Company co ON co.com_id = ic.com_id
LEFT JOIN dbo.Item_Formats itf ON itf.itf_id = ic.itm_itf_id
LEFT JOIN dbo.Units u1 ON u1.u_id = ic.itm_unit1
LEFT JOIN dbo.Units u2 ON u2.u_id = ic.itm_unit2
LEFT JOIN dbo.Units u3 ON u3.u_id = ic.itm_unit3
"""

SQL_BATCH_INVENTORY = """
SELECT
    ics.sto_id,
    s.sto_name_ar,
    ics.itm_id,
    ics.c_id,
    ics.itm_qty AS current_qty_boxes,
    ics.itm_expiry_date,
    ics.pharm_price,
    ics.sell_price,
    ics.sell_tax,
    ISNULL(NULLIF(ics.ven_id, 0), icl.ven_id) AS batch_ven_id,
    v.ven_code AS batch_ven_code,
    v.ven_name_ar AS batch_vendor_name,
    icl.active_flg AS batch_origin_flag,
    icl.Pur_bill_id AS origin_bill_id,
    icl.itm_batch_no AS manufacturer_batch_no,
    icl.itm_qty AS batch_initial_qty,
    pth.ven_bill_no AS origin_ven_bill_no,
    pth.ven_bill_date AS origin_ven_bill_date,
    pth.sec_insert_date AS origin_pur_entry_date,
    so.so_code AS origin_stock_open_code,
    so.sec_insert_date AS origin_stock_open_date,
    ics.sec_insert_date AS batch_created_at,
    ics.sec_update_date AS batch_updated_at
FROM dbo.Item_Class_Store ics
INNER JOIN dbo.Store s ON s.sto_id = ics.sto_id
LEFT JOIN dbo.Item_Class icl
    ON icl.stock_id = ics.sto_id AND icl.itm_id = ics.itm_id AND icl.c_id = ics.c_id
LEFT JOIN dbo.pur_trans_h pth
    ON icl.active_flg = 'A' AND pth.pth_id = icl.Pur_bill_id
LEFT JOIN dbo.Stock_Open so
    ON icl.active_flg = 'B' AND so.so_id = icl.Pur_bill_id
LEFT JOIN dbo.Vendor v
    ON v.ven_id = ISNULL(NULLIF(ics.ven_id, 0), ISNULL(pth.ven_id, icl.ven_id))
WHERE ics.itm_id IN ({placeholders})
ORDER BY ics.itm_id, ics.sto_id, ics.c_id
"""

SQL_PURCHASE_INVOICES = """
SELECT
    pth.pth_id,
    pth.sto_id,
    s.sto_name_ar,
    pth.ven_id,
    v.ven_code,
    v.ven_name_ar,
    pth.ven_bill_no,
    pth.ven_bill_date,
    pth.sec_insert_date AS entry_date,
    pth.pur_typ,
    pth.bill_status,
    pth.total_dis_per AS bill_disc_pct,
    pth.total_des_mon AS bill_disc_val,
    pth.total_bill AS bill_total,
    pth.pth_notice,
    pth.sec_insert_uid AS entry_uid,
    ptd.ptd_id,
    ptd.itm_id,
    ptd.c_id,
    ptd.exp_date,
    ptd.ptd_batch,
    ptd.qnty AS pur_qty,
    ptd.bonus AS bonus_qty,
    ptd.itm_back AS is_returned_flag,
    ptd.itm_back_qty AS returned_qty,
    ptd.itm_back_bonus AS returned_bonus,
    (ISNULL(ptd.qnty, 0) + ISNULL(ptd.bonus, 0) - ISNULL(ptd.itm_back_qty, 0)) AS net_qty_raw,
    ptd.ptd_itm_purchase_unit,
    ptd.ptd_itm_unit1_unit2,
    ptd.ptd_itm_unit1_unit3,
    ptd.ptd_itm_factor,
    ptd.ptd_stk_qty,
    ptd.itm_pur_price,
    ptd.itm_tax_price,
    ptd.itm_extra_dis,
    ptd.itm_cost,
    ptd.itm_sell,
    CAST(
        (
            ISNULL(ptd.qnty, 0) * (
                (ISNULL(ptd.itm_pur_price, 0) * ((100.0 - ISNULL(ptd.itm_extra_dis, 0)) / 100.0))
                * ((100.0 - ISNULL(pth.total_dis_per, 0)) / 100.0)
                + ISNULL(ptd.itm_tax_price, 0)
            )
            + (ISNULL(ptd.itm_tax_price, 0) * ISNULL(ptd.bonus, 0))
        ) AS DECIMAL(18, 3)
    ) AS line_net_cost
FROM dbo.pur_trans_d ptd
INNER JOIN dbo.pur_trans_h pth ON pth.pth_id = ptd.pth_id
LEFT JOIN dbo.Vendor v ON v.ven_id = pth.ven_id
LEFT JOIN dbo.Store s ON s.sto_id = pth.sto_id
WHERE ptd.itm_id IN ({placeholders})
  AND ISNULL(pth.pth_sell_back, 0) = 0
  AND ISNULL(pth.bill_status, 0) <> 1
ORDER BY pth.ven_bill_date DESC, pth.pth_id DESC, ptd.ptd_id ASC
"""

SQL_SALES = """
SELECT
    sh.sth_id,
    sh.sto_id,
    s.sto_name_ar,
    sh.sec_insert_date AS trans_date,
    sh.cust_id,
    c.cust_name_ar,
    sh.bill_typ,
    sh.sth_flag,
    sh.sec_insert_uid AS entry_uid,
    sd.std_id,
    sd.itm_id,
    sd.c_id,
    sd.exp_date,
    sd.qnty AS sold_qty,
    sd.itm_unit,
    sd.itm_sell,
    sd.itm_dis_per,
    sd.itm_dis_mon,
    sd.itm_back AS returned_qty,
    sd.itm_back_price,
    sd.sec_update_date AS return_date
FROM dbo.sales_trans_d sd
INNER JOIN dbo.sales_trans_h sh ON sh.sth_id = sd.sth_id
LEFT JOIN dbo.Store s ON s.sto_id = sh.sto_id
LEFT JOIN dbo.Customer c ON c.cust_id = sh.cust_id
WHERE sd.itm_id IN ({placeholders})
  AND ISNULL(sh.sth_flag, 'C') = 'C'
"""

SQL_GEN_SALES_RETURNS = """
SELECT
    pth.pth_id AS doc_id,
    pth.sto_id,
    s.sto_name_ar,
    pth.sec_insert_date AS trans_date,
    pth.cust_id,
    c.cust_name_ar,
    pth.sec_insert_uid AS entry_uid,
    ptd.itm_id,
    ptd.c_id,
    ptd.qnty AS qty_raw,
    ptd.ptd_itm_purchase_unit AS unit_code,
    ptd.itm_sell,
    pth.pth_notice AS notes
FROM dbo.pur_trans_d ptd
INNER JOIN dbo.pur_trans_h pth ON pth.pth_id = ptd.pth_id
LEFT JOIN dbo.Store s ON s.sto_id = pth.sto_id
LEFT JOIN dbo.Customer c ON c.cust_id = pth.cust_id
WHERE ptd.itm_id IN ({placeholders})
  AND ISNULL(pth.pth_sell_back, 0) = 1
"""

SQL_VENDOR_GEN_RETURNS = """
SELECT
    ibh.ibh_id AS doc_id,
    ibd.ibd_s_id AS sto_id,
    s.sto_name_ar,
    ibh.sec_insert_date AS trans_date,
    ibh.ibh_ven_id AS ven_id,
    v.ven_name_ar,
    ibh.sec_insert_uid AS entry_uid,
    ibd.ibd_itm_id AS itm_id,
    ibd.ibd_c_id AS c_id,
    ibd.ibd_qty AS qty_raw,
    ibd.ibd_itm_purchase_unit AS unit_code,
    ibd.ibd_pharm_price,
    ibd.ibd_tax_price,
    ibh.ibh_notes AS notes
FROM dbo.Item_back_d ibd
INNER JOIN dbo.Item_back_h ibh ON ibh.ibh_id = ibd.ibd_ibh_id
LEFT JOIN dbo.Vendor v ON v.ven_id = ibh.ibh_ven_id
LEFT JOIN dbo.Store s ON s.sto_id = ibd.ibd_s_id
WHERE ibd.ibd_itm_id IN ({placeholders})
"""

SQL_STOCK_OPEN = """
SELECT
    so.so_id AS doc_id,
    so.so_code,
    so.so_sto_id AS sto_id,
    s.sto_name_ar,
    so.sec_insert_date AS trans_date,
    so.sec_insert_uid AS entry_uid,
    sod.itm_id,
    sod.c_id,
    sod.itm_qty AS qty_boxes,
    sod.itm_expiry_date,
    sod.pharm_price,
    sod.sell_price,
    so.so_notes AS notes
FROM dbo.Stock_Open_d sod
INNER JOIN dbo.Stock_Open so ON so.so_id = sod.so_id
LEFT JOIN dbo.Store s ON s.sto_id = so.so_sto_id
WHERE sod.itm_id IN ({placeholders})
"""

SQL_TRANSFERS = """
SELECT
    st.st_id,
    st.stnh_id,
    st.st_from_store,
    sf.sto_name_ar AS from_store_name,
    st.st_to_store,
    st_s.sto_name_ar AS to_store_name,
    st.sec_insert_date AS trans_date,
    st.sec_insert_uid AS entry_uid,
    st.st_itm_id AS itm_id,
    st.st_c_id AS c_id,
    st.st_itm_quantity AS qty_boxes,
    st.st_itm_unit,
    st.st_itm_expiry,
    sth.stnh_flag,
    sth.stnh_notes AS notes
FROM dbo.Store_Trans st
LEFT JOIN dbo.Store_Trans_h sth
    ON sth.stnh_id = st.stnh_id AND sth.stnh_f_Sto_id = st.st_from_store
LEFT JOIN dbo.Store sf ON sf.sto_id = st.st_from_store
LEFT JOIN dbo.Store st_s ON st_s.sto_id = st.st_to_store
WHERE st.st_itm_id IN ({placeholders})
"""

SQL_QTY_CHANGES = """
SELECT
    iqc.iqc_id AS doc_id,
    iqc.iqc_store_id AS sto_id,
    s.sto_name_ar,
    iqc.sec_insert_date AS trans_date,
    iqc.sec_insert_uid AS entry_uid,
    iqc.iqc_itm_id AS itm_id,
    iqc.iqc_c_id AS c_id,
    iqc.iqc_old_quantity,
    iqc.iqc_new_quantity,
    (ISNULL(iqc.iqc_new_quantity, 0) - ISNULL(iqc.iqc_old_quantity, 0)) AS delta_qty_boxes,
    dc.dc_name_ar AS cause_name,
    iqc.iqc_notes AS notes
FROM dbo.Item_Quantity_Changes iqc
LEFT JOIN dbo.Store s ON s.sto_id = iqc.iqc_store_id
LEFT JOIN dbo.destroy_causes dc ON dc.dc_id = iqc.iqc_dc_id
WHERE iqc.iqc_itm_id IN ({placeholders})
"""

SQL_STOCKTAKE = """
SELECT
    ih.inv_id AS doc_id,
    ih.inv_sto_id AS sto_id,
    s.sto_name_ar,
    ih.sec_insert_date AS trans_date,
    ih.sec_insert_uid AS entry_uid,
    id.invd_itm_id AS itm_id,
    id.invd_c_id AS c_id,
    id.invd_old_qty,
    id.invd_new_qty,
    (ISNULL(id.invd_new_qty, 0) - ISNULL(id.invd_old_qty, 0)) AS delta_qty_raw,
    id.invd_itm_unit AS unit_code,
    ih.inv_notes AS notes
FROM dbo.Inventory_d id
INNER JOIN dbo.Inventory_h ih ON ih.inv_id = id.invd_inv_id
LEFT JOIN dbo.Store s ON s.sto_id = ih.inv_sto_id
WHERE id.invd_itm_id IN ({placeholders})
  AND ih.inv_flag = 'C'
  AND (ISNULL(id.invd_new_qty, 0) - ISNULL(id.invd_old_qty, 0)) <> 0
"""


# ==============================================================================
# 5. EXCEL & HTML PRESENTABLE REPORT BUILDERS
# ==============================================================================
NAVY_FILL = PatternFill("solid", fgColor="1B365D")
SUBHEADER_FILL = PatternFill("solid", fgColor="2C5282")
ZEBRA_FILL = PatternFill("solid", fgColor="F7FAFC")
AMBER_FILL = PatternFill("solid", fgColor="FEF3C7")
RED_FILL = PatternFill("solid", fgColor="FEE2E2")
GREEN_FILL = PatternFill("solid", fgColor="DCFCE7")
WHITE_BOLD = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
TITLE_FONT = Font(name="Calibri", size=15, bold=True, color="1B365D")
BODY_FONT = Font(name="Calibri", size=10)
BOLD_FONT = Font(name="Calibri", size=10, bold=True)
THIN_BORDER = Border(
    left=Side(style="thin", color="CBD5E1"),
    right=Side(style="thin", color="CBD5E1"),
    top=Side(style="thin", color="CBD5E1"),
    bottom=Side(style="thin", color="CBD5E1"),
)


def write_df_sheet(wb, sheet_name, df, title_text, highlight_fn=None):
    ws = wb.create_sheet(title=sheet_name[:31])
    ws.views.sheetView[0].showGridLines = True

    ws.cell(row=1, column=1, value=title_text).font = TITLE_FONT
    ws.cell(
        row=2, column=1, value=f"Generated: {datetime.now().strftime('%Y-%m-%d %H:%M')}"
    ).font = Font(name="Calibri", size=9, italic=True, color="64748B")

    if df.empty:
        ws.cell(row=4, column=1, value="No records found.").font = BOLD_FONT
        return ws

    start_row = 4
    cols = list(df.columns)
    for c_idx, col_name in enumerate(cols, start=1):
        cell = ws.cell(row=start_row, column=c_idx, value=col_name)
        cell.font = WHITE_BOLD
        cell.fill = NAVY_FILL
        cell.alignment = Alignment(
            horizontal="center", vertical="center", wrap_text=True
        )
        cell.border = THIN_BORDER
    ws.row_dimensions[start_row].height = 28

    for r_offset, row in enumerate(df.itertuples(index=False), start=1):
        r_num = start_row + r_offset
        row_fill = ZEBRA_FILL if r_offset % 2 == 0 else None
        if highlight_fn:
            custom = highlight_fn(dict(zip(cols, row)))
            if custom is not None:
                row_fill = custom

        for c_idx, val in enumerate(row, start=1):
            if pd.isna(val):
                cell_val = None
            elif isinstance(val, pd.Timestamp):
                cell_val = val.to_pydatetime()
            elif isinstance(val, str):
                cell_val = clean_str(val)
            else:
                cell_val = val

            cell = ws.cell(row=r_num, column=c_idx, value=cell_val)
            cell.font = BODY_FONT
            cell.border = THIN_BORDER
            if row_fill:
                cell.fill = row_fill

            if isinstance(cell_val, float):
                cell.number_format = "#,##0.00"
                cell.alignment = Alignment(horizontal="right", vertical="center")
            elif isinstance(cell_val, int):
                cell.number_format = "#,##0"
                cell.alignment = Alignment(horizontal="right", vertical="center")
            elif isinstance(cell_val, datetime):
                cell.number_format = "yyyy-mm-dd"
                cell.alignment = Alignment(horizontal="center", vertical="center")
            else:
                cell.alignment = Alignment(horizontal="left", vertical="center")

    ws.freeze_panes = f"A{start_row + 1}"
    ws.auto_filter.ref = (
        f"A{start_row}:{get_column_letter(len(cols))}{start_row + len(df)}"
    )

    # Auto-width with sensible caps
    for c_idx, col_name in enumerate(cols, start=1):
        max_len = len(str(col_name))
        for r_num in range(
            start_row + 1, min(start_row + len(df) + 1, start_row + 300)
        ):
            v = ws.cell(row=r_num, column=c_idx).value
            if v is not None:
                max_len = max(max_len, len(str(v)[:45]))
        ws.column_dimensions[get_column_letter(c_idx)].width = min(
            max(max_len + 4, 12), 46
        )

    return ws


def build_html_report(
    out_path, ph_name, kpis, ing_summary_df, consolidated_df, batches_df, invoices_df
):
    def df_to_html_table(df):
        if df.empty:
            return "<p class='empty'>No records found.</p>"
        headers = "".join(f"<th>{html.escape(str(c))}</th>" for c in df.columns)
        rows_html = []
        for row in df.itertuples(index=False):
            tds = []
            for v in row:
                if pd.isna(v):
                    txt = ""
                elif isinstance(v, float):
                    txt = f"{v:,.2f}"
                elif isinstance(v, pd.Timestamp):
                    txt = v.strftime("%Y-%m-%d")
                else:
                    txt = html.escape(str(v))
                tds.append(f"<td>{txt}</td>")
            rows_html.append("<tr>" + "".join(tds) + "</tr>")
        return f"<table><thead><tr>{headers}</tr></thead><tbody>{''.join(rows_html)}</tbody></table>"

    kpi_cards = "".join(
        f"<div class='card'><div class='kpi-val'>{html.escape(str(val))}</div><div class='kpi-lbl'>{html.escape(lbl)}</div></div>"
        for lbl, val in kpis
    )

    doc = f"""<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="utf-8">
<title>EDA Controlled Drugs Audit Report - {html.escape(ph_name)}</title>
<style>
  body {{ font-family: 'Segoe UI', Tahoma, Arial, sans-serif; color: #1e293b; margin: 24px; background: #f8fafc; }}
  .container {{ max-width: 1350px; margin: auto; background: #fff; padding: 28px; border-radius: 10px; box-shadow: 0 2px 12px rgba(0,0,0,.06); }}
  h1 {{ color: #1b365d; margin: 0 0 6px; font-size: 22px; }}
  .meta {{ color: #64748b; font-size: 13px; margin-bottom: 20px; border-bottom: 2px solid #e2e8f0; padding-bottom: 12px; }}
  h2 {{ color: #1b365d; margin: 26px 0 10px; font-size: 16px; border-left: 4px solid #2563eb; padding-left: 10px; }}
  .grid {{ display: grid; grid-template-columns: repeat(auto-fit, minmax(180px, 1fr)); gap: 12px; margin-bottom: 20px; }}
  .card {{ background: #f1f5f9; border: 1px solid #cbd5e1; border-radius: 8px; padding: 14px; }}
  .kpi-val {{ font-size: 20px; font-weight: 700; color: #0f172a; }}
  .kpi-lbl {{ font-size: 12px; color: #475569; margin-top: 4px; }}
  .reg-box {{ background: #eff6ff; border: 1px solid #bfdbfe; border-radius: 8px; padding: 12px 16px; font-size: 13px; margin-bottom: 18px; }}
  table {{ width: 100%; border-collapse: collapse; font-size: 12px; margin-bottom: 16px; }}
  th {{ background: #1b365d; color: #fff; text-align: left; padding: 8px; position: sticky; top: 0; }}
  td {{ border: 1px solid #e2e8f0; padding: 6px 8px; vertical-align: top; }}
  tr:nth-child(even) td {{ background: #f8fafc; }}
  @media print {{ body {{ margin: 0; background: #fff; }} .container {{ box-shadow: none; padding: 0; }} }}
</style>
</head>
<body>
<div class="container">
  <h1>EDA Controlled Preparations Audit Report (EDREX: GL.CIP/PPMA.002)</h1>
  <div class="meta">
    Pharmacy: <strong>{html.escape(ph_name)}</strong> |
    Guideline Issue: 1/2026 (Effective 30/06/2026) |
    Generated: {datetime.now().strftime('%Y-%m-%d %H:%M')}
  </div>
  <div class="reg-box">
    <strong>Mandatory Pharmacy Compliance Rules (Page 8, Section iii):</strong>
    Dispense strictly by valid stamped/signed medical prescription (max 1-month supply per dispense, max 3 dispenses per prescription);
    stamp prescription upon dispensing; maintain electronic/manual In-Out stock ledger; retain all purchase invoices.
  </div>
  <div class="grid">{kpi_cards}</div>

  <h2>1. Summary by Active Substance</h2>
  {df_to_html_table(ing_summary_df)}

  <h2>2. Consolidated Drugs Summary (Merging Duplicate Price-Change SKUs)</h2>
  {df_to_html_table(consolidated_df)}

  <h2>3. Current Batch Inventory &amp; Linked Originating Purchase Invoices</h2>
  {df_to_html_table(batches_df)}

  <h2>4. Purchase Invoices Register (Recent / All Matched Lines)</h2>
  {df_to_html_table(invoices_df)}
</div>
</body>
</html>"""
    with open(out_path, "w", encoding="utf-8") as f:
        f.write(doc)


# ==============================================================================
# 6. MAIN PIPELINE
# ==============================================================================
def main():
    os.makedirs(OUTPUT_DIR, exist_ok=True)
    conn = connect_mssql()

    try:
        ph_df = fetch_df(conn, SQL_PHARMACY_INFO)
        ph_name = (
            clean_str(ph_df.iloc[0]["ph_name_ar"]) if not ph_df.empty else "Pharmacy"
        )

        emp_df = fetch_df(conn, SQL_EMPLOYEES)
        emp_map = {
            str(int(r["e_id"])): clean_str(r["e_Name"]) for _, r in emp_df.iterrows()
        }

        print("[1/5] Fetching & decrypting Item_Catalog...")
        cat_df = fetch_df(conn, SQL_CATALOG)
        cat_df["decrypted_name_en"] = cat_df["itm_name_en_encrypt"].apply(
            decode_legacy_bidi_bytes
        )
        cat_df["decrypted_name_ar"] = cat_df["itm_name_ar_encrypt"].apply(
            decode_legacy_bidi_bytes
        )

        matches = cat_df.apply(
            lambda r: match_catalog_row(
                r["decrypted_name_en"],
                r["decrypted_name_ar"],
                r["itm_scientific_n1"],
                r["itm_scientific_n2"],
                r["itm_effictive"],
            ),
            axis=1,
        )
        cat_df["match_tier"] = [m[0] for m in matches]
        cat_df["active_ingredient"] = [m[1] for m in matches]
        cat_df["canonical_brand"] = [m[2] for m in matches]
        cat_df["match_reason"] = [m[3] for m in matches]

        matched_df = cat_df[cat_df["match_tier"].notna()].copy()
        if matched_df.empty:
            print("[WARN] Zero matching items found in Item_Catalog.")
            return

        matched_df["canonical_drug_group"] = matched_df.apply(
            lambda r: extract_canonical_drug_key(
                r["decrypted_name_en"],
                r["decrypted_name_ar"],
                r["active_ingredient"],
                r["canonical_brand"],
                r["itf_name_en"] or r["itf_name_ar"],
                r["itm_unit1_unit3"],
            ),
            axis=1,
        )

        # Lookups per itm_id
        sku_meta = matched_df.set_index("itm_id").to_dict("index")
        all_ids = matched_df["itm_id"].astype(int).tolist()
        confirmed_ids = (
            matched_df[matched_df["match_tier"] == "CONFIRMED"]["itm_id"]
            .astype(int)
            .tolist()
        )
        fuzzy_ids = (
            matched_df[matched_df["match_tier"] == "REVIEW_FUZZY"]["itm_id"]
            .astype(int)
            .tolist()
        )

        print(
            f"[OK] Matched {len(confirmed_ids)} CONFIRMED SKUs + {len(fuzzy_ids)} REVIEW_FUZZY SKUs "
            f"across {matched_df['canonical_drug_group'].nunique()} canonical drugs."
        )

        print("[2/5] Fetching current batch inventory & originating invoices...")
        inv_batches = chunked_fetch_by_ids(conn, SQL_BATCH_INVENTORY, all_ids)

        print("[3/5] Fetching all purchase invoices...")
        pur_df = chunked_fetch_by_ids(conn, SQL_PURCHASE_INVOICES, all_ids)

        print(
            "[4/5] Fetching all outgoing & adjustment movements (Sales, Returns, Transfers, Stocktake)..."
        )
        sales_df = chunked_fetch_by_ids(conn, SQL_SALES, all_ids)
        gen_sret_df = chunked_fetch_by_ids(conn, SQL_GEN_SALES_RETURNS, all_ids)
        vret_df = chunked_fetch_by_ids(conn, SQL_VENDOR_GEN_RETURNS, all_ids)
        sopen_df = chunked_fetch_by_ids(conn, SQL_STOCK_OPEN, all_ids)
        trans_df = chunked_fetch_by_ids(conn, SQL_TRANSFERS, all_ids)
        qtychg_df = chunked_fetch_by_ids(conn, SQL_QTY_CHANGES, all_ids)
        stktake_df = chunked_fetch_by_ids(conn, SQL_STOCKTAKE, all_ids)

        # ----------------------------------------------------------------------
        # Enrich & Normalize Tables
        # ----------------------------------------------------------------------
        def attach_sku_info(df, id_col="itm_id"):
            if df.empty:
                return df
            df = df.copy()
            df["Match_Status"] = df[id_col].map(
                lambda x: sku_meta.get(x, {}).get("match_tier", "")
            )
            df["Active_Ingredient"] = df[id_col].map(
                lambda x: sku_meta.get(x, {}).get("active_ingredient", "")
            )
            df["Canonical_Drug"] = df[id_col].map(
                lambda x: sku_meta.get(x, {}).get("canonical_drug_group", "")
            )
            df["Decrypted_Name_EN"] = df[id_col].map(
                lambda x: sku_meta.get(x, {}).get("decrypted_name_en", "")
            )
            df["Decrypted_Name_AR"] = df[id_col].map(
                lambda x: sku_meta.get(x, {}).get("decrypted_name_ar", "")
            )
            return df

        def map_uid(uid):
            s = clean_str(uid)
            if s.endswith(".0"):
                s = s[:-2]
            return emp_map.get(s, s)

        # --- Current Inventory (Non-Zero Live Batches) ---
        if not inv_batches.empty:
            inv_batches = attach_sku_info(inv_batches, "itm_id")
            inv_batches["current_qty_boxes"] = pd.to_numeric(
                inv_batches["current_qty_boxes"], errors="coerce"
            ).fillna(0.0)
            inv_batches["u1_u3"] = inv_batches["itm_id"].map(
                lambda x: float(sku_meta.get(x, {}).get("itm_unit1_unit3") or 1.0)
            )
            inv_batches["est_smallest_units"] = (
                inv_batches["current_qty_boxes"] * inv_batches["u1_u3"]
            ).round(2)
            inv_batches["stock_value_pharm"] = (
                inv_batches["current_qty_boxes"]
                * pd.to_numeric(inv_batches["pharm_price"], errors="coerce").fillna(0.0)
            ).round(2)
            inv_batches["stock_value_sell"] = (
                inv_batches["current_qty_boxes"]
                * pd.to_numeric(inv_batches["sell_price"], errors="coerce").fillna(0.0)
            ).round(2)
            inv_batches["origin_source"] = inv_batches.apply(
                lambda r: (
                    f"Purchase Inv #{clean_str(r['origin_ven_bill_no'])} (pth_id={int(r['origin_bill_id'])})"
                    if clean_str(r["batch_origin_flag"]) == "A"
                    and pd.notna(r["origin_bill_id"])
                    else (
                        f"Opening Stock #{clean_str(r['origin_stock_open_code'])}"
                        if clean_str(r["batch_origin_flag"]) == "B"
                        else f"Flag={clean_str(r['batch_origin_flag'])} / ID={clean_str(r['origin_bill_id'])}"
                    )
                ),
                axis=1,
            )
            live_batches_df = inv_batches[inv_batches["current_qty_boxes"] != 0].copy()
        else:
            live_batches_df = pd.DataFrame()

        # --- Purchase Invoices Enrichment ---
        if not pur_df.empty:
            pur_df = attach_sku_info(pur_df, "itm_id")
            pur_df["inserted_by"] = pur_df["entry_uid"].apply(map_uid)
            pur_df["net_qty_boxes"] = pur_df.apply(
                lambda r: round(
                    float(r["net_qty_raw"] or 0.0)
                    * unit_to_box_factor(
                        r["ptd_itm_purchase_unit"],
                        r["ptd_itm_unit1_unit2"]
                        or sku_meta.get(r["itm_id"], {}).get("itm_unit1_unit2"),
                        r["ptd_itm_unit1_unit3"]
                        or sku_meta.get(r["itm_id"], {}).get("itm_unit1_unit3"),
                    ),
                    3,
                ),
                axis=1,
            )

        # --- Build Unified In/Out Ledger (Page 8 Compliance) ---
        mov_rows = []
        if not sopen_df.empty:
            for _, r in sopen_df.iterrows():
                mov_rows.append(
                    {
                        "Date": r["trans_date"],
                        "Direction": "IN",
                        "Movement_Type": "Opening Stock",
                        "Store": clean_str(r["sto_name_ar"]),
                        "Doc_ID": f"SO-{clean_str(r['so_code'])}",
                        "Party": "Opening Balance",
                        "itm_id": int(r["itm_id"]),
                        "Batch_c_id": int(r["c_id"]),
                        "Qty_Boxes": float(r["qty_boxes"] or 0.0),
                        "Expiry": r["itm_expiry_date"],
                        "User": map_uid(r["entry_uid"]),
                        "Notes": clean_str(r["notes"]),
                    }
                )
        if not pur_df.empty:
            for _, r in pur_df.iterrows():
                qty_in = round(
                    (float(r["pur_qty"] or 0.0) + float(r["bonus_qty"] or 0.0))
                    * unit_to_box_factor(
                        r["ptd_itm_purchase_unit"],
                        r["ptd_itm_unit1_unit2"],
                        r["ptd_itm_unit1_unit3"],
                    ),
                    3,
                )
                mov_rows.append(
                    {
                        "Date": r["ven_bill_date"] or r["entry_date"],
                        "Direction": "IN",
                        "Movement_Type": "Purchase Invoice",
                        "Store": clean_str(r["sto_name_ar"]),
                        "Doc_ID": f"INV-{clean_str(r['ven_bill_no'])} (pth={int(r['pth_id'])})",
                        "Party": clean_str(r["ven_name_ar"]),
                        "itm_id": int(r["itm_id"]),
                        "Batch_c_id": int(r["c_id"]),
                        "Qty_Boxes": qty_in,
                        "Expiry": r["exp_date"],
                        "User": map_uid(r["entry_uid"]),
                        "Notes": clean_str(r["pth_notice"]),
                    }
                )
                if float(r["returned_qty"] or 0.0) > 0:
                    qty_ret = round(
                        float(r["returned_qty"])
                        * unit_to_box_factor(
                            r["ptd_itm_purchase_unit"],
                            r["ptd_itm_unit1_unit2"],
                            r["ptd_itm_unit1_unit3"],
                        ),
                        3,
                    )
                    mov_rows.append(
                        {
                            "Date": r["entry_date"],
                            "Direction": "OUT",
                            "Movement_Type": "Purchase Return (On Invoice)",
                            "Store": clean_str(r["sto_name_ar"]),
                            "Doc_ID": f"INV-{clean_str(r['ven_bill_no'])} (pth={int(r['pth_id'])})",
                            "Party": clean_str(r["ven_name_ar"]),
                            "itm_id": int(r["itm_id"]),
                            "Batch_c_id": int(r["c_id"]),
                            "Qty_Boxes": -qty_ret,
                            "Expiry": r["exp_date"],
                            "User": map_uid(r["entry_uid"]),
                            "Notes": "Returned on purchase invoice",
                        }
                    )
        if not vret_df.empty:
            for _, r in vret_df.iterrows():
                meta = sku_meta.get(r["itm_id"], {})
                q = round(
                    float(r["qty_raw"] or 0.0)
                    * unit_to_box_factor(
                        r["unit_code"],
                        meta.get("itm_unit1_unit2"),
                        meta.get("itm_unit1_unit3"),
                    ),
                    3,
                )
                mov_rows.append(
                    {
                        "Date": r["trans_date"],
                        "Direction": "OUT",
                        "Movement_Type": "General Vendor Return",
                        "Store": clean_str(r["sto_name_ar"]),
                        "Doc_ID": f"IBH-{int(r['doc_id'])}",
                        "Party": clean_str(r["ven_name_ar"]),
                        "itm_id": int(r["itm_id"]),
                        "Batch_c_id": int(r["c_id"]),
                        "Qty_Boxes": -q,
                        "Expiry": None,
                        "User": map_uid(r["entry_uid"]),
                        "Notes": clean_str(r["notes"]),
                    }
                )
        if not sales_df.empty:
            for _, r in sales_df.iterrows():
                meta = sku_meta.get(r["itm_id"], {})
                fac = unit_to_box_factor(
                    r["itm_unit"],
                    meta.get("itm_unit1_unit2"),
                    meta.get("itm_unit1_unit3"),
                )
                sold_b = round(float(r["sold_qty"] or 0.0) * fac, 3)
                party = (
                    clean_str(r["cust_name_ar"])
                    if pd.notna(r["cust_id"]) and float(r["cust_id"]) > 0
                    else "Walk-in Cash"
                )
                mov_rows.append(
                    {
                        "Date": r["trans_date"],
                        "Direction": "OUT",
                        "Movement_Type": "POS Sale",
                        "Store": clean_str(r["sto_name_ar"]),
                        "Doc_ID": f"SALE-{int(r['sth_id'])}",
                        "Party": party,
                        "itm_id": int(r["itm_id"]),
                        "Batch_c_id": int(r["c_id"]),
                        "Qty_Boxes": -sold_b,
                        "Expiry": r["exp_date"],
                        "User": map_uid(r["entry_uid"]),
                        "Notes": "",
                    }
                )
                if float(r["returned_qty"] or 0.0) > 0:
                    ret_b = round(float(r["returned_qty"]) * fac, 3)
                    mov_rows.append(
                        {
                            "Date": r["return_date"] or r["trans_date"],
                            "Direction": "IN",
                            "Movement_Type": "Sales Return (On Bill)",
                            "Store": clean_str(r["sto_name_ar"]),
                            "Doc_ID": f"SALE-{int(r['sth_id'])}",
                            "Party": party,
                            "itm_id": int(r["itm_id"]),
                            "Batch_c_id": int(r["c_id"]),
                            "Qty_Boxes": ret_b,
                            "Expiry": r["exp_date"],
                            "User": map_uid(r["entry_uid"]),
                            "Notes": "In-place sales return",
                        }
                    )
        if not gen_sret_df.empty:
            for _, r in gen_sret_df.iterrows():
                meta = sku_meta.get(r["itm_id"], {})
                q = round(
                    float(r["qty_raw"] or 0.0)
                    * unit_to_box_factor(
                        r["unit_code"],
                        meta.get("itm_unit1_unit2"),
                        meta.get("itm_unit1_unit3"),
                    ),
                    3,
                )
                mov_rows.append(
                    {
                        "Date": r["trans_date"],
                        "Direction": "IN",
                        "Movement_Type": "General Sales Return",
                        "Store": clean_str(r["sto_name_ar"]),
                        "Doc_ID": f"PTH-RET-{int(r['doc_id'])}",
                        "Party": clean_str(r["cust_name_ar"]) or "Customer",
                        "itm_id": int(r["itm_id"]),
                        "Batch_c_id": int(r["c_id"]),
                        "Qty_Boxes": q,
                        "Expiry": None,
                        "User": map_uid(r["entry_uid"]),
                        "Notes": clean_str(r["notes"]),
                    }
                )
        if not trans_df.empty:
            for _, r in trans_df.iterrows():
                q = float(r["qty_boxes"] or 0.0)
                mov_rows.append(
                    {
                        "Date": r["trans_date"],
                        "Direction": "TRANSFER",
                        "Movement_Type": f"Transfer ({clean_str(r['from_store_name'])} -> {clean_str(r['to_store_name'])})",
                        "Store": f"{clean_str(r['from_store_name'])} -> {clean_str(r['to_store_name'])}",
                        "Doc_ID": f"ST-{int(r['stnh_id'] or r['st_id'])}",
                        "Party": clean_str(r["stnh_flag"]),
                        "itm_id": int(r["itm_id"]),
                        "Batch_c_id": int(r["c_id"]),
                        "Qty_Boxes": q,
                        "Expiry": r["st_itm_expiry"],
                        "User": map_uid(r["entry_uid"]),
                        "Notes": clean_str(r["notes"]),
                    }
                )
        if not qtychg_df.empty:
            for _, r in qtychg_df.iterrows():
                d_qty = float(r["delta_qty_boxes"] or 0.0)
                mov_rows.append(
                    {
                        "Date": r["trans_date"],
                        "Direction": "ADJ_IN" if d_qty > 0 else "ADJ_OUT",
                        "Movement_Type": f"Qty Adjustment ({clean_str(r['cause_name'])})",
                        "Store": clean_str(r["sto_name_ar"]),
                        "Doc_ID": f"IQC-{int(r['doc_id'])}",
                        "Party": clean_str(r["cause_name"]),
                        "itm_id": int(r["itm_id"]),
                        "Batch_c_id": int(r["c_id"]),
                        "Qty_Boxes": d_qty,
                        "Expiry": None,
                        "User": map_uid(r["entry_uid"]),
                        "Notes": clean_str(r["notes"]),
                    }
                )
        if not stktake_df.empty:
            for _, r in stktake_df.iterrows():
                meta = sku_meta.get(r["itm_id"], {})
                d_qty = round(
                    float(r["delta_qty_raw"] or 0.0)
                    * unit_to_box_factor(
                        r["unit_code"],
                        meta.get("itm_unit1_unit2"),
                        meta.get("itm_unit1_unit3"),
                    ),
                    3,
                )
                mov_rows.append(
                    {
                        "Date": r["trans_date"],
                        "Direction": "ADJ_IN" if d_qty > 0 else "ADJ_OUT",
                        "Movement_Type": "Stocktake Variance",
                        "Store": clean_str(r["sto_name_ar"]),
                        "Doc_ID": f"INVCHK-{int(r['doc_id'])}",
                        "Party": "Inventory Audit",
                        "itm_id": int(r["itm_id"]),
                        "Batch_c_id": int(r["c_id"]),
                        "Qty_Boxes": d_qty,
                        "Expiry": None,
                        "User": map_uid(r["entry_uid"]),
                        "Notes": clean_str(r["notes"]),
                    }
                )

        movements_df = pd.DataFrame(mov_rows)
        if not movements_df.empty:
            movements_df = attach_sku_info(movements_df, "itm_id")
            movements_df["Date"] = pd.to_datetime(movements_df["Date"], errors="coerce")
            movements_df = movements_df.sort_values("Date", ascending=False)

        # ----------------------------------------------------------------------
        # Build Consolidated Summary (Collapsing Price-Change Duplicate SKUs!)
        # ----------------------------------------------------------------------
        cons_rows = []
        for grp_name, grp_skus in matched_df.groupby("canonical_drug_group"):
            grp_ids = grp_skus["itm_id"].astype(int).tolist()
            tier = (
                "CONFIRMED"
                if (grp_skus["match_tier"] == "CONFIRMED").any()
                else "REVIEW_FUZZY"
            )
            ing = grp_skus["active_ingredient"].iloc[0]

            b_sub = (
                live_batches_df[live_batches_df["itm_id"].isin(grp_ids)]
                if not live_batches_df.empty
                else pd.DataFrame()
            )
            p_sub = (
                pur_df[pur_df["itm_id"].isin(grp_ids)]
                if not pur_df.empty
                else pd.DataFrame()
            )
            s_sub = (
                sales_df[sales_df["itm_id"].isin(grp_ids)]
                if not sales_df.empty
                else pd.DataFrame()
            )

            sto47_qty = (
                float(b_sub[b_sub["sto_id"] == 47]["current_qty_boxes"].sum())
                if not b_sub.empty
                else 0.0
            )
            sto48_qty = (
                float(b_sub[b_sub["sto_id"] == 48]["current_qty_boxes"].sum())
                if not b_sub.empty
                else 0.0
            )
            tot_qty = (
                float(b_sub["current_qty_boxes"].sum()) if not b_sub.empty else 0.0
            )
            tot_val_sell = (
                float(b_sub["stock_value_sell"].sum()) if not b_sub.empty else 0.0
            )

            pur_boxes = float(p_sub["net_qty_boxes"].sum()) if not p_sub.empty else 0.0
            pur_inv_cnt = int(p_sub["pth_id"].nunique()) if not p_sub.empty else 0
            latest_inv = ""
            if not p_sub.empty:
                top_p = p_sub.iloc[0]
                dt_txt = (
                    pd.to_datetime(top_p["ven_bill_date"]).strftime("%Y-%m-%d")
                    if pd.notna(top_p["ven_bill_date"])
                    else ""
                )
                latest_inv = f"#{clean_str(top_p['ven_bill_no'])} ({dt_txt}) - {clean_str(top_p['ven_name_ar'])}"

            sold_boxes = 0.0
            if not s_sub.empty:
                for _, sr in s_sub.iterrows():
                    m = sku_meta.get(sr["itm_id"], {})
                    fac = unit_to_box_factor(
                        sr["itm_unit"],
                        m.get("itm_unit1_unit2"),
                        m.get("itm_unit1_unit3"),
                    )
                    sold_boxes += (
                        float(sr["sold_qty"] or 0.0) - float(sr["returned_qty"] or 0.0)
                    ) * fac

            # Include only drugs that have stock OR purchase/sales history (or keep all if you want zero-history catalog too)
            has_activity = (tot_qty != 0) or (pur_inv_cnt > 0) or (sold_boxes != 0)
            sample_names_ar = " / ".join(
                dict.fromkeys(
                    [
                        clean_str(x)
                        for x in grp_skus["decrypted_name_ar"]
                        if clean_str(x)
                    ]
                )
            )
            sample_names_en = " / ".join(
                dict.fromkeys(
                    [
                        clean_str(x)
                        for x in grp_skus["decrypted_name_en"]
                        if clean_str(x)
                    ]
                )
            )

            cons_rows.append(
                {
                    "Match_Status": tier,
                    "Active_Ingredient": ing,
                    "Canonical_Drug_Group": grp_name,
                    "Catalog_Duplicate_SKUs": len(grp_ids),
                    "Merged_itm_ids": ", ".join(str(x) for x in sorted(grp_ids)),
                    "Decrypted_Names_EN": sample_names_en[:180],
                    "Decrypted_Names_AR": sample_names_ar[:180],
                    "Latest_Sell_Price": float(
                        grp_skus["itm_def_sell_price"].max() or 0.0
                    ),
                    "Current_Stock_Store47_Boxes": round(sto47_qty, 2),
                    "Current_Stock_Store48_Boxes": round(sto48_qty, 2),
                    "Total_Current_Stock_Boxes": round(tot_qty, 2),
                    "Current_Stock_Sell_Value": round(tot_val_sell, 2),
                    "Total_Purchased_Net_Boxes": round(pur_boxes, 2),
                    "Purchase_Invoice_Count": pur_inv_cnt,
                    "Total_Sold_Net_Boxes": round(sold_boxes, 2),
                    "Latest_Purchase_Invoice": latest_inv,
                    "Has_Activity": "YES" if has_activity else "CATALOG_ONLY",
                }
            )

        consolidated_df = pd.DataFrame(cons_rows)
        if not consolidated_df.empty:
            consolidated_df = consolidated_df.sort_values(
                by=[
                    "Has_Activity",
                    "Total_Current_Stock_Boxes",
                    "Purchase_Invoice_Count",
                    "Active_Ingredient",
                ],
                ascending=[False, False, False, True],
            )

        # Active Ingredient Rollup
        ing_summary_df = (
            consolidated_df[consolidated_df["Match_Status"] == "CONFIRMED"]
            .groupby("Active_Ingredient", as_index=False)
            .agg(
                Canonical_Drugs=("Canonical_Drug_Group", "count"),
                Catalog_SKUs=("Catalog_Duplicate_SKUs", "sum"),
                Active_Products_With_Stock=(
                    "Total_Current_Stock_Boxes",
                    lambda s: int((s > 0).sum()),
                ),
                Total_Current_Boxes=("Total_Current_Stock_Boxes", "sum"),
                Total_Stock_Sell_Value=("Current_Stock_Sell_Value", "sum"),
                Total_Purchased_Boxes=("Total_Purchased_Net_Boxes", "sum"),
                Total_Sold_Boxes=("Total_Sold_Net_Boxes", "sum"),
            )
            if not consolidated_df.empty
            else pd.DataFrame()
        )

        # Prepare neat display columns for each Excel sheet
        batch_cols = [
            "Match_Status",
            "Active_Ingredient",
            "Canonical_Drug",
            "itm_id",
            "Decrypted_Name_EN",
            "Decrypted_Name_AR",
            "sto_id",
            "sto_name_ar",
            "c_id",
            "current_qty_boxes",
            "est_smallest_units",
            "itm_expiry_date",
            "manufacturer_batch_no",
            "pharm_price",
            "sell_price",
            "stock_value_pharm",
            "stock_value_sell",
            "origin_source",
            "origin_ven_bill_no",
            "origin_ven_bill_date",
            "batch_vendor_name",
            "batch_updated_at",
        ]
        batches_export = (
            live_batches_df[
                [c for c in batch_cols if c in live_batches_df.columns]
            ].copy()
            if not live_batches_df.empty
            else pd.DataFrame()
        )

        pur_cols = [
            "Match_Status",
            "Active_Ingredient",
            "Canonical_Drug",
            "itm_id",
            "Decrypted_Name_EN",
            "Decrypted_Name_AR",
            "pth_id",
            "ven_bill_no",
            "ven_bill_date",
            "entry_date",
            "sto_name_ar",
            "ven_id",
            "ven_code",
            "ven_name_ar",
            "c_id",
            "exp_date",
            "ptd_batch",
            "pur_qty",
            "bonus_qty",
            "returned_qty",
            "net_qty_raw",
            "net_qty_boxes",
            "itm_pur_price",
            "itm_tax_price",
            "itm_extra_dis",
            "bill_disc_pct",
            "itm_cost",
            "itm_sell",
            "line_net_cost",
            "inserted_by",
            "pth_notice",
        ]
        pur_export = (
            pur_df[[c for c in pur_cols if c in pur_df.columns]].copy()
            if not pur_df.empty
            else pd.DataFrame()
        )

        cat_review_cols = [
            "match_tier",
            "match_reason",
            "active_ingredient",
            "canonical_brand",
            "canonical_drug_group",
            "itm_id",
            "itm_code",
            "decrypted_name_en",
            "decrypted_name_ar",
            "itm_scientific_n1",
            "itm_effictive",
            "com_name_ar",
            "itf_name_en",
            "itm_unit1_unit2",
            "itm_unit1_unit3",
            "itm_def_pharm_price",
            "itm_def_sell_price",
            "itm_active",
            "sec_insert_date",
            "sec_update_date",
        ]
        cat_review_export = matched_df[
            [c for c in cat_review_cols if c in matched_df.columns]
        ].sort_values(
            ["match_tier", "active_ingredient", "canonical_drug_group", "itm_id"]
        )

        # ----------------------------------------------------------------------
        # Save Excel Workbook & Printable HTML Report
        # ----------------------------------------------------------------------
        print("[5/5] Building Excel & HTML reports...")
        ts = datetime.now().strftime("%Y%m%d_%H%M%S")
        xlsx_path = os.path.join(OUTPUT_DIR, f"EDA_Controlled_Drugs_Audit_{ts}.xlsx")
        html_path = os.path.join(OUTPUT_DIR, f"EDA_Controlled_Drugs_Report_{ts}.html")

        wb = openpyxl.Workbook()
        ws_sum = wb.active
        ws_sum.title = "1_Executive_Summary"
        ws_sum.views.sheetView[0].showGridLines = True

        ws_sum["A1"] = f"EDA Controlled Preparations Audit — {ph_name}"
        ws_sum["A1"].font = TITLE_FONT
        ws_sum["A2"] = (
            f"Regulation: EDREX GL.CIP/PPMA.002 (Issue 1/2026, Effective 30/06/2026) | Generated: {datetime.now().strftime('%Y-%m-%d %H:%M')}"
        )
        ws_sum["A2"].font = Font(name="Calibri", size=10, italic=True, color="475569")

        kpis = [
            ("Confirmed Matched SKUs (Catalog)", len(confirmed_ids)),
            ("Fuzzy Candidates (Verify Sheet 6)", len(fuzzy_ids)),
            (
                "Unique Drugs (After Price-Merge)",
                (
                    int(
                        consolidated_df[
                            consolidated_df["Match_Status"] == "CONFIRMED"
                        ].shape[0]
                    )
                    if not consolidated_df.empty
                    else 0
                ),
            ),
            ("Live Stock Batches (Non-Zero)", int(len(batches_export))),
            (
                "Total Current Boxes On Hand",
                (
                    round(float(batches_export["current_qty_boxes"].sum()), 2)
                    if not batches_export.empty
                    else 0.0
                ),
            ),
            ("Total Purchase Invoice Lines", int(len(pur_export))),
            (
                "Unique Purchase Invoices",
                int(pur_export["pth_id"].nunique()) if not pur_export.empty else 0,
            ),
        ]

        for idx, (lbl, val) in enumerate(kpis, start=4):
            c1 = ws_sum.cell(row=idx, column=1, value=lbl)
            c2 = ws_sum.cell(row=idx, column=2, value=val)
            c1.font = BOLD_FONT
            c1.fill = ZEBRA_FILL
            c1.border = THIN_BORDER
            c2.font = Font(name="Calibri", size=11, bold=True, color="1B365D")
            c2.border = THIN_BORDER
            c2.alignment = Alignment(horizontal="right")

        # Write Ingredient Summary starting row 13
        ws_sum.cell(
            row=13, column=1, value="Breakdown by Active Substance (Confirmed Matches)"
        ).font = Font(name="Calibri", size=12, bold=True, color="1B365D")
        if not ing_summary_df.empty:
            for c_i, col in enumerate(ing_summary_df.columns, start=1):
                cell = ws_sum.cell(row=14, column=c_i, value=col)
                cell.font = WHITE_BOLD
                cell.fill = NAVY_FILL
                cell.border = THIN_BORDER
            for r_o, r_vals in enumerate(
                ing_summary_df.itertuples(index=False), start=15
            ):
                for c_i, v in enumerate(r_vals, start=1):
                    cell = ws_sum.cell(row=r_o, column=c_i, value=v)
                    cell.font = BODY_FONT
                    cell.border = THIN_BORDER
                    if isinstance(v, float):
                        cell.number_format = "#,##0.00"
        ws_sum.column_dimensions["A"].width = 40
        for col_let in ["B", "C", "D", "E", "F", "G", "H"]:
            ws_sum.column_dimensions[col_let].width = 24

        now_dt = pd.Timestamp.now()

        def batch_highlight(row_dict):
            exp = row_dict.get("itm_expiry_date")
            if row_dict.get("Match_Status") == "REVIEW_FUZZY":
                return AMBER_FILL
            if exp is not None and not pd.isna(exp):
                exp_ts = pd.Timestamp(exp)
                if exp_ts <= now_dt + pd.Timedelta(days=90):
                    return RED_FILL
            return None

        def status_highlight(row_dict):
            if (
                row_dict.get("Match_Status") == "REVIEW_FUZZY"
                or row_dict.get("match_tier") == "REVIEW_FUZZY"
            ):
                return AMBER_FILL
            return None

        write_df_sheet(
            wb,
            "2_Drugs_Consolidated",
            (
                consolidated_df[consolidated_df["Has_Activity"] == "YES"]
                if not consolidated_df.empty
                else consolidated_df
            ),
            "Consolidated Controlled Drugs (Price-Change Duplicate SKUs Merged) — Active & Historical",
            highlight_fn=status_highlight,
        )
        write_df_sheet(
            wb,
            "3_Current_Inventory_Batches",
            batches_export,
            "Current Live Batch Inventory Linked to Originating Purchase Invoices",
            highlight_fn=batch_highlight,
        )
        write_df_sheet(
            wb,
            "4_Purchase_Invoices",
            pur_export,
            "All Supplier Purchase Invoices for Controlled Preparations",
            highlight_fn=status_highlight,
        )
        write_df_sheet(
            wb,
            "5_Movements_In_Out",
            movements_df,
            "Complete Incoming & Outgoing Audit Register (Page 8 Compliance)",
            highlight_fn=status_highlight,
        )
        write_df_sheet(
            wb,
            "6_Catalog_Matches_Review",
            cat_review_export,
            "All Matched Catalog SKUs & Fuzzy Candidates (Amber = Verify Manually)",
            highlight_fn=status_highlight,
        )

        wb.save(xlsx_path)

        # HTML report focused on active/live items so it prints cleanly
        active_cons = (
            consolidated_df[consolidated_df["Has_Activity"] == "YES"]
            if not consolidated_df.empty
            else consolidated_df
        )
        cons_html_cols = [
            "Active_Ingredient",
            "Canonical_Drug_Group",
            "Merged_itm_ids",
            "Current_Stock_Store47_Boxes",
            "Current_Stock_Store48_Boxes",
            "Total_Current_Stock_Boxes",
            "Current_Stock_Sell_Value",
            "Total_Purchased_Net_Boxes",
            "Purchase_Invoice_Count",
            "Latest_Purchase_Invoice",
        ]
        batch_html_cols = [
            "Active_Ingredient",
            "Canonical_Drug",
            "itm_id",
            "sto_name_ar",
            "c_id",
            "current_qty_boxes",
            "itm_expiry_date",
            "sell_price",
            "origin_source",
            "origin_ven_bill_date",
            "batch_vendor_name",
        ]
        pur_html_cols = [
            "Active_Ingredient",
            "Canonical_Drug",
            "itm_id",
            "ven_bill_no",
            "ven_bill_date",
            "ven_name_ar",
            "sto_name_ar",
            "pur_qty",
            "bonus_qty",
            "returned_qty",
            "net_qty_boxes",
            "itm_pur_price",
            "line_net_cost",
            "exp_date",
        ]
        build_html_report(
            html_path,
            ph_name,
            kpis,
            ing_summary_df,
            (
                active_cons[[c for c in cons_html_cols if c in active_cons.columns]]
                if not active_cons.empty
                else active_cons
            ),
            (
                batches_export[
                    [c for c in batch_html_cols if c in batches_export.columns]
                ]
                if not batches_export.empty
                else batches_export
            ),
            (
                pur_export[[c for c in pur_html_cols if c in pur_export.columns]]
                if not pur_export.empty
                else pur_export
            ),
        )

        print("\n=== AUDIT COMPLETE ===")
        print(f"Excel Workbook : {os.path.abspath(xlsx_path)}")
        print(f"HTML Printable : {os.path.abspath(html_path)}")

    finally:
        conn.close()


if __name__ == "__main__":
    main()
