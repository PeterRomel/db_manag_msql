import os
import re
import urllib.parse
from difflib import SequenceMatcher
from datetime import datetime
import pandas as pd
from sqlalchemy import create_engine, text

# =============================================================================
# SEARCH CONFIGURATION (change these anytime to search another product)
# =============================================================================
SEARCH_TERM_EN = "magnis"
ARABIC_HINTS = []  # optional fallback
FUZZY_THRESHOLD = 0.85  # 0.70–0.80 catches typos without drowning in noise

# =============================================================================
# CONNECTION SETTINGS (System Instructions V4.0)
# =============================================================================
SERVER = os.getenv("GENIUS_DB_SERVER", "localhost,1433")
DATABASE = os.getenv("GENIUS_DB_NAME", "genius")
USERNAME = os.getenv("GENIUS_DB_USER", "sa")
PASSWORD = os.getenv("GENIUS_DB_PASSWORD", "Emma@2015")
PASSPHRASE = os.getenv("GENIUS_PASSPHRASE", "Eplu$_Ph@rm@cy#2000")

OUT_DIR = "outputs"
os.makedirs(OUT_DIR, exist_ok=True)

params = urllib.parse.quote_plus(
    f"DRIVER={{ODBC Driver 18 for SQL Server}};"
    f"SERVER={SERVER};DATABASE={DATABASE};UID={USERNAME};PWD={PASSWORD};"
    f"TrustServerCertificate=yes;"
)
engine = create_engine(f"mssql+pyodbc:///?odbc_connect={params}", pool_pre_ping=True)

ILLEGAL_XML_RE = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f]")
NON_ALNUM_RE = re.compile(r"[^a-z0-9]+")


def clean_str(val) -> str:
    if not isinstance(val, str):
        return ""
    return ILLEGAL_XML_RE.sub("", val).strip()


def phonetic_key(word: str) -> str:
    """Normalize common English/Egyptian-transliteration spelling variations."""
    w = NON_ALNUM_RE.sub("", word.lower())
    w = (
        w.replace("ph", "f")
        .replace("c", "s")
        .replace("y", "i")
        .replace("e", "i")
        .replace("a", "a")
    )
    w = re.sub(r"(.)\1+", r"\1", w)  # collapse double letters (nn -> n, rr -> r)
    if len(w) > 4 and w.endswith("i"):
        w = w[
            :-1
        ]  # handles trailing silent 'e' normalized to 'i' (sinomarine -> sinomarin)
    return w


def score_english_match(text_en: str, target: str) -> tuple:
    """Return (score, match_type, matched_token)."""
    if not text_en:
        return 0.0, "", ""
    low = text_en.lower()
    t_low = target.lower()
    t_compact = NON_ALNUM_RE.sub("", t_low)
    t_phon = phonetic_key(t_low)

    # 1. Exact substring (anywhere in name)
    if t_low in low:
        return 1.00, "EXACT_SUBSTRING", t_low

    # 2. Exact match ignoring spaces/hyphens (e.g., "SINO-MARIN", "SINO MARIN")
    compact = NON_ALNUM_RE.sub("", low)
    if t_compact and t_compact in compact:
        return 0.98, "EXACT_NO_SPACES", t_compact

    # 3. Phonetic + fuzzy matching over tokens AND adjacent token pairs
    tokens = [tok for tok in NON_ALNUM_RE.split(low) if len(tok) >= 3]
    candidates = list(tokens) + [
        tokens[i] + tokens[i + 1] for i in range(len(tokens) - 1)
    ]

    best_score = 0.0
    best_type = ""
    best_tok = ""
    t_len = len(t_compact)

    for cand in candidates:
        if abs(len(cand) - t_len) > 4:
            continue
        c_phon = phonetic_key(cand)
        if t_phon and t_phon in c_phon:
            sc, mt = 0.94, "PHONETIC_MATCH"
        else:
            raw_r = SequenceMatcher(None, t_compact, cand).ratio()
            phon_r = SequenceMatcher(None, t_phon, c_phon).ratio() if c_phon else 0.0
            sc = max(raw_r, phon_r)
            mt = "FUZZY_EN"
        if sc > best_score:
            best_score, best_type, best_tok = sc, mt, cand

    return best_score, best_type, best_tok


SQL_CATALOG = """
WITH dedup_barcode AS (
    SELECT io_itm_id, MIN(io_itm_int) AS primary_barcode
    FROM dbo.Item_Objects WITH (NOLOCK)
    GROUP BY io_itm_id
),
stock_split AS (
    SELECT ics.itm_id,
           SUM(CASE WHEN ics.sto_id = 47 AND ics.itm_qty > 0 THEN ics.itm_qty ELSE 0 END) AS qty_u3_s47,
           SUM(CASE WHEN ics.sto_id = 48 AND ics.itm_qty > 0 THEN ics.itm_qty ELSE 0 END) AS qty_u3_s48
    FROM dbo.Item_Class_Store ics WITH (NOLOCK)
    GROUP BY ics.itm_id
),
sales_stat AS (
    SELECT d.itm_id,
           COUNT(DISTINCT h.sth_id) AS sale_bills,
           MAX(h.sec_insert_date) AS last_sale_date
    FROM dbo.sales_trans_d d WITH (NOLOCK)
    JOIN dbo.sales_trans_h h WITH (NOLOCK) ON h.sth_id = d.sth_id
    WHERE h.sth_flag = 'C'
    GROUP BY d.itm_id
),
pur_stat AS (
    SELECT d.itm_id,
           MAX(h.sec_insert_date) AS last_pur_date
    FROM dbo.pur_trans_d d WITH (NOLOCK)
    JOIN dbo.pur_trans_h h WITH (NOLOCK) ON h.pth_id = d.pth_id
    WHERE h.bill_status <> 1 AND ISNULL(h.pth_sell_back, 0) = 0
    GROUP BY d.itm_id
)
SELECT
    ic.itm_id,
    ic.itm_code,
    db.primary_barcode,
    CAST(DECRYPTBYPASSPHRASE(CAST(:pp AS VARCHAR(100)), ic.itm_name_en_encrypt) AS VARCHAR(200))
        COLLATE SQL_Latin1_General_CP1256_CI_AS AS itm_name_en,
    CAST(DECRYPTBYPASSPHRASE(CAST(:pp AS VARCHAR(100)), ic.itm_name_ar_encrypt) AS VARCHAR(200))
        COLLATE SQL_Latin1_General_CP1256_CI_AS AS itm_name_ar,
    com.com_name_ar AS company_name,
    ic.itm_active,
    ic.itm_def_sell_price AS box_sell_price,
    ic.itm_def_pharm_price AS box_pharm_price,
    ROUND(ISNULL(ss.qty_u3_s47, 0) / NULLIF(ISNULL(ic.itm_unit1_unit3, 1), 0), 2) AS boxes_s47_owned,
    ROUND(ISNULL(ss.qty_u3_s48, 0) / NULLIF(ISNULL(ic.itm_unit1_unit3, 1), 0), 2) AS boxes_s48_consign,
    ISNULL(sa.sale_bills, 0) AS sale_bills,
    CAST(sa.last_sale_date AS DATE) AS last_sale_date,
    CAST(pu.last_pur_date AS DATE) AS last_pur_date,
    ic.itm_scientific_n1,
    ic.itm_effictive
FROM dbo.Item_Catalog ic WITH (NOLOCK)
LEFT JOIN dedup_barcode db ON db.io_itm_id = ic.itm_id
LEFT JOIN dbo.Company com WITH (NOLOCK) ON com.com_id = ic.com_id
LEFT JOIN stock_split ss ON ss.itm_id = ic.itm_id
LEFT JOIN sales_stat sa ON sa.itm_id = ic.itm_id
LEFT JOIN pur_stat pu ON pu.itm_id = ic.itm_id
"""


def main():
    with engine.connect() as conn:
        conn.execute(text("SET TRANSACTION ISOLATION LEVEL READ UNCOMMITTED"))
        df = pd.read_sql(text(SQL_CATALOG), conn, params={"pp": PASSPHRASE})

    en_ok = int(df["itm_name_en"].notna().sum())
    ar_ok = int(df["itm_name_ar"].notna().sum())
    if en_ok == 0 and ar_ok == 0:
        raise RuntimeError(
            "Decryption returned 0 names — check GENIUS_PASSPHRASE in .env "
            "(must be single-quoted: GENIUS_PASSPHRASE='Eplu$_Ph@rm@cy#2000')."
        )

    matches = []
    for _, row in df.iterrows():
        en = clean_str(row["itm_name_en"])
        ar = clean_str(row["itm_name_ar"])

        sc, mtype, mtok = score_english_match(en, SEARCH_TERM_EN)
        if sc < FUZZY_THRESHOLD:
            # Optional Arabic transliteration safety net
            ar_hit = next((h for h in ARABIC_HINTS if h in ar), "")
            if ar_hit:
                sc, mtype, mtok = 0.70, "ARABIC_HINT", ar_hit
            else:
                continue

        matches.append(
            {
                "match_score": round(sc, 3),
                "match_type": mtype,
                "matched_on": mtok,
                "itm_id": int(row["itm_id"]),
                "itm_code": clean_str(row["itm_code"]),
                "primary_barcode": clean_str(row["primary_barcode"]),
                "itm_name_en": en,
                "itm_name_ar": ar,
                "company_name": clean_str(row["company_name"]),
                "itm_active": row["itm_active"],
                "box_sell_price": row["box_sell_price"],
                "box_pharm_price": row["box_pharm_price"],
                "boxes_s47_owned": row["boxes_s47_owned"],
                "boxes_s48_consign": row["boxes_s48_consign"],
                "sale_bills": int(row["sale_bills"]),
                "last_sale_date": row["last_sale_date"],
                "last_pur_date": row["last_pur_date"],
                "itm_scientific_n1": clean_str(row["itm_scientific_n1"]),
                "itm_effictive": clean_str(row["itm_effictive"]),
            }
        )

    res_df = pd.DataFrame(matches)
    if not res_df.empty:
        res_df = res_df.sort_values(
            ["match_score", "boxes_s47_owned", "sale_bills"],
            ascending=[False, False, False],
        ).reset_index(drop=True)

    slug = re.sub(r"[^a-z0-9]+", "_", SEARCH_TERM_EN.lower()).strip("_")
    csv_path = os.path.join(OUT_DIR, f"search_{slug}.csv")
    txt_path = os.path.join(OUT_DIR, f"search_{slug}.txt")

    res_df.to_csv(csv_path, index=False, encoding="utf-8-sig")
    with open(txt_path, "w", encoding="utf-8") as f:
        f.write(f"ITEM SEARCH: '{SEARCH_TERM_EN}' (threshold={FUZZY_THRESHOLD})\n")
        f.write(
            f"Generated: {datetime.now():%Y-%m-%d %H:%M} | Decrypted: EN={en_ok:,} / AR={ar_ok:,}\n"
        )
        f.write(f"Matches found: {len(res_df)}\n" + "=" * 95 + "\n\n")
        if res_df.empty:
            f.write("(no matches — try lowering FUZZY_THRESHOLD to 0.60)\n")
        else:
            f.write(
                res_df[
                    [
                        "match_score",
                        "match_type",
                        "itm_id",
                        "primary_barcode",
                        "itm_name_en",
                        "itm_name_ar",
                        "box_sell_price",
                        "boxes_s47_owned",
                        "boxes_s48_consign",
                        "sale_bills",
                        "last_sale_date",
                    ]
                ].to_string(index=False)
                + "\n"
            )

    print(f"Found {len(res_df)} match(es) -> {csv_path} and {txt_path}")


if __name__ == "__main__":
    main()
