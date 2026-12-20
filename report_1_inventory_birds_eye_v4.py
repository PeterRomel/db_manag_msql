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
PASSPHRASE = os.getenv(
    "GENIUS_PASSPHRASE",
    os.getenv("GENIUS_DB_PASSPHRASE", "Eplu$_Ph@rm@cy#2000"),
)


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
    if (
        raw_bytes is None
        or (isinstance(raw_bytes, float) and pd.isna(raw_bytes))
        or not raw_bytes
    ):
        return ""
    try:
        raw_b = bytes(raw_bytes)
        half = len(raw_b) // 2
        txt = (
            (raw_b[:half][::-1] + raw_b[half:][::-1])
            .decode("windows-1256", errors="replace")
            .strip()
        )
        return ILLEGAL_XML_RE.sub("", txt)
    except Exception:
        return "Decoding Error"


def resolve_item_name(sql_val, raw_bytes) -> str:
    if isinstance(sql_val, str) and sql_val.strip():
        return ILLEGAL_XML_RE.sub("", sql_val.strip())
    if raw_bytes is not None and not (
        isinstance(raw_bytes, float) and pd.isna(raw_bytes)
    ):
        b = bytes(raw_bytes)
        if len(b) > 0 and b[:4] != b"\x01\x00\x00\x00":
            return decode_legacy_bidi_bytes(b)
    return ""


def clean_df_strings(df: pd.DataFrame) -> pd.DataFrame:
    df = df.copy()
    for col in df.select_dtypes(include=["object", "string"]).columns:
        df[col] = df[col].map(
            lambda x: ILLEGAL_XML_RE.sub("", x) if isinstance(x, str) else x
        )
    return df


def read_df(conn, sql: str, bind: dict = None) -> pd.DataFrame:
    stmt = text(sql)
    try:
        return pd.read_sql(stmt, conn, params=bind or {})
    except Exception:
        res = conn.execute(stmt, bind or {})
        rows = [
            [str(v) if isinstance(v, datetime) else v for v in r]
            for r in res.fetchall()
        ]
        return pd.DataFrame(rows, columns=list(res.keys()))


def write_excel_workbook(sheets: dict, xlsx_path: str, csv_dir: str) -> bool:
    if not HAS_OPENPYXL:
        os.makedirs(csv_dir, exist_ok=True)
        for name, df in sheets.items():
            clean_df_strings(df).to_csv(
                os.path.join(csv_dir, f"{name}.csv"), index=False, encoding="utf-8-sig"
            )
        return False

    header_fill = PatternFill("solid", fgColor="1F3864")
    header_font = Font(bold=True, color="FFFFFF", size=10)
    with pd.ExcelWriter(xlsx_path, engine="openpyxl") as writer:
        for name, df in sheets.items():
            df_clean = clean_df_strings(df)
            sheet_name = name[:31]
            df_clean.to_excel(writer, sheet_name=sheet_name, index=False)
            ws = writer.sheets[sheet_name]
            ws.freeze_panes = "A2"
            ws.auto_filter.ref = ws.dimensions
            for cell in ws[1]:
                cell.fill = header_fill
                cell.font = header_font
                cell.alignment = Alignment(
                    horizontal="center", vertical="center", wrap_text=True
                )

            for col_idx, col_name in enumerate(df_clean.columns, start=1):
                col_letter = get_column_letter(col_idx)
                is_float = pd.api.types.is_float_dtype(df_clean[col_name])
                is_int = pd.api.types.is_integer_dtype(df_clean[col_name])
                max_len = max(
                    [len(str(col_name))]
                    + [len(str(v)) for v in df_clean[col_name].head(200).tolist()]
                )
                ws.column_dimensions[col_letter].width = min(max(max_len + 3, 11), 42)
                if is_float:
                    for row in range(2, ws.max_row + 1):
                        ws.cell(row=row, column=col_idx).number_format = "#,##0.00"
                elif is_int:
                    for row in range(2, ws.max_row + 1):
                        ws.cell(row=row, column=col_idx).number_format = "#,##0"
    return True


SQL_AS_OF = """
SELECT
    CAST(MAX(sec_insert_date) AS DATE) AS as_of_date,
    MAX(sec_insert_date) AS latest_sale_ts,
    GETDATE() AS server_now
FROM sales_trans_h WITH (NOLOCK)
"""


SQL_BATCH_INVENTORY = """
WITH as_of_ref AS (
    SELECT CAST(MAX(sec_insert_date) AS DATE) AS as_of_dt FROM sales_trans_h WITH (NOLOCK)
),
dedup_barcode AS (
    SELECT io_itm_id, MIN(io_itm_int) AS primary_barcode
    FROM Item_Objects WITH (NOLOCK)
    GROUP BY io_itm_id
),
pur_batch AS (
    SELECT pth.sto_id, ptd.itm_id, ptd.c_id,
           MAX(pth.sec_insert_date) AS last_batch_pur_date,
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
                   (ptd.itm_pur_price * (1.0 - ISNULL(ptd.itm_extra_dis, 0) / 100.0)
                                      * (1.0 - ISNULL(pth.total_dis_per, 0) / 100.0))
                   + ISNULL(ptd.itm_tax_price, 0)
               ))
               + (ISNULL(ptd.itm_tax_price, 0) * ISNULL(ptd.bonus, 0))
               - ISNULL(ISNULL(pth.total_des_mon, 0) / NULLIF(pth.no_of_items, 0), 0)
               + CASE WHEN ISNULL(pth.p_other_expenses_cost, 0) = 1
                      THEN ISNULL(ISNULL(pth.p_other_expenses, 0) / NULLIF(pth.no_of_items, 0), 0)
                      ELSE 0 END
               + (ptd.qnty * ptd.itm_pur_price * (ISNULL(pth.pth_source_tax, 0) / 100.0))
               - CASE WHEN ISNULL(ptd.itm_back_qty, 0) > 0 THEN
                      (CASE WHEN (ptd.itm_back_qty - ISNULL(ptd.itm_back_bonus, 0)) < ptd.qnty OR ISNULL(ptd.bonus, 0) = 0
                            THEN ((ptd.itm_back_qty - ISNULL(ptd.itm_back_bonus, 0)) * (ISNULL(ptd.itm_back_pharm, 0) + ISNULL(ptd.itm_back_tax, 0)))
                                 + (ISNULL(ptd.itm_back_bonus, 0) * ISNULL(ptd.itm_back_tax, 0))
                            ELSE (ptd.qnty * (ISNULL(ptd.itm_back_pharm, 0) + ISNULL(ptd.itm_back_tax, 0)))
                                 + ((ptd.itm_back_qty - ptd.qnty) * ISNULL(ptd.itm_back_tax, 0))
                       END)
                      + ((CASE WHEN ptd.itm_back_qty < ptd.qnty THEN ptd.itm_back_qty ELSE ptd.qnty END)
                         * ptd.itm_pur_price * (ISNULL(pth.pth_source_tax_return, 0) / 100.0))
                 ELSE 0 END
           ) AS net_pur_payable,
           SUM(
               (ptd.qnty * (
                   (ptd.itm_pur_price * (1.0 - ISNULL(ptd.itm_extra_dis, 0) / 100.0)
                                      * (1.0 - ISNULL(pth.total_dis_per, 0) / 100.0))
                   + ISNULL(ptd.itm_tax_price, 0)
               ))
               + (ISNULL(ptd.itm_tax_price, 0) * ISNULL(ptd.bonus, 0))
               - ISNULL(ISNULL(pth.total_des_mon, 0) / NULLIF(pth.no_of_items, 0), 0)
               + CASE WHEN ISNULL(pth.p_other_expenses_cost, 0) = 1
                      THEN ISNULL(ISNULL(pth.p_other_expenses, 0) / NULLIF(pth.no_of_items, 0), 0)
                      ELSE 0 END
               + (ptd.qnty * ptd.itm_pur_price * (ISNULL(pth.pth_source_tax, 0) / 100.0))
           ) AS gross_pur_payable
    FROM pur_trans_d ptd WITH (NOLOCK)
    JOIN pur_trans_h pth WITH (NOLOCK) ON pth.pth_id = ptd.pth_id
    WHERE pth.bill_status <> 1 AND ISNULL(pth.pth_sell_back, 0) = 0
    GROUP BY pth.sto_id, ptd.itm_id, ptd.c_id
),
open_batch AS (
    SELECT so.so_sto_id AS sto_id, sod.itm_id, sod.c_id,
           AVG(sod.pharm_price) AS open_pharm_price,
           MIN(so.sec_insert_date) AS open_date
    FROM Stock_Open_d sod WITH (NOLOCK)
    JOIN Stock_Open so WITH (NOLOCK) ON so.so_id = sod.so_id
    GROUP BY so.so_sto_id, sod.itm_id, sod.c_id
),
sales_vel AS (
    SELECT h.sto_id, d.itm_id,
           MAX(h.sec_insert_date) AS last_sale_date,
           SUM(CASE WHEN h.sec_insert_date >= DATEADD(day, -30, r.as_of_dt)
                    THEN (d.qnty - ISNULL(d.itm_back, 0)) *
                         CASE ISNULL(d.itm_unit, 1)
                             WHEN 3 THEN 1.0 / NULLIF(ISNULL(cat.itm_unit1_unit3, 1), 0)
                             WHEN 2 THEN 1.0 / NULLIF(ISNULL(cat.itm_unit1_unit2, 1), 0)
                             ELSE 1.0
                         END
                    ELSE 0 END) AS sold_boxes_30d,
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
    WHERE h.sth_flag = 'C' AND ISNULL(d.itm_nexist, 0) <> 1
    GROUP BY h.sto_id, d.itm_id
),
pur_vel AS (
    SELECT pth.sto_id, ptd.itm_id, MAX(pth.sec_insert_date) AS last_pur_date
    FROM pur_trans_d ptd WITH (NOLOCK)
    JOIN pur_trans_h pth WITH (NOLOCK) ON pth.pth_id = ptd.pth_id
    WHERE pth.bill_status <> 1 AND ISNULL(pth.pth_sell_back, 0) = 0
    GROUP BY pth.sto_id, ptd.itm_id
),
item_store_totals AS (
    SELECT ics.sto_id, ics.itm_id,
           SUM(ics.itm_qty / NULLIF(ISNULL(cat.itm_unit1_unit3, 1), 0)) AS item_total_boxes
    FROM Item_Class_Store ics WITH (NOLOCK)
    JOIN Item_Catalog cat WITH (NOLOCK) ON cat.itm_id = ics.itm_id
    WHERE ics.itm_qty > 0
    GROUP BY ics.sto_id, ics.itm_id
)
SELECT
    ics.sto_id,
    st.sto_name_ar AS store_name,
    ics.itm_id,
    cat.itm_code,
    db.primary_barcode,
    CASE WHEN SUBSTRING(cat.itm_name_ar_encrypt, 1, 4) = 0x01000000
         THEN CAST(DECRYPTBYPASSPHRASE(CAST(:passphrase AS VARCHAR(100)), cat.itm_name_ar_encrypt) AS VARCHAR(200)) COLLATE SQL_Latin1_General_CP1256_CI_AS
         ELSE cat.itm_name_ar
    END AS itm_name_ar_sql,
    CASE WHEN SUBSTRING(cat.itm_name_en_encrypt, 1, 4) = 0x01000000
         THEN CAST(DECRYPTBYPASSPHRASE(CAST(:passphrase AS VARCHAR(100)), cat.itm_name_en_encrypt) AS VARCHAR(200)) COLLATE SQL_Latin1_General_CP1256_CI_AS
         ELSE cat.itm_name_en
    END AS itm_name_en_sql,
    cat.itm_name_ar_encrypt,
    cat.itm_name_en_encrypt,
    com.com_name_ar AS company_name,
    sg.sg_name_ar AS scientific_group,
    io.io_text_ar AS item_origin,
    ics.c_id,
    ISNULL(icl.active_flg, 'NO_IC') AS batch_origin_flag,
    COALESCE(v_icl.ven_name_ar, v_ics.ven_name_ar, N'رصيد إفتتاحي / غير محدد') AS vendor_name,
    cat.itm_unit1_unit2 AS strips_per_box,
    cat.itm_unit1_unit3 AS small_units_per_box,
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
    CASE
        WHEN ISNULL(icl.active_flg, 'A') = 'B' AND ob.open_pharm_price IS NOT NULL THEN 'OPENING_COST'
        WHEN pb.net_pur_boxes > 0.0001 AND pb.net_pur_payable >= 0 THEN 'PURCHASE_INVOICE'
        WHEN pb.gross_pur_boxes > 0.0001 AND pb.gross_pur_payable >= 0 THEN 'PURCHASE_GROSS_FALLBACK'
        WHEN ob.open_pharm_price IS NOT NULL THEN 'OPENING_COST'
        ELSE 'FALLBACK_AVG'
    END AS real_cost_source,
    ROUND(ics.pharm_price, 4) AS avg_box_cost,
    ROUND(cat.itm_def_sell_price, 2) AS catalog_box_sell,
    ROUND(ics.sell_price, 2) AS batch_box_sell,
    ROUND((ics.itm_qty / NULLIF(ISNULL(cat.itm_unit1_unit3, 1), 0)) *
        CASE
            WHEN ISNULL(icl.active_flg, 'A') = 'B' AND ob.open_pharm_price IS NOT NULL THEN ob.open_pharm_price
            WHEN pb.net_pur_boxes > 0.0001 AND pb.net_pur_payable >= 0 THEN pb.net_pur_payable / pb.net_pur_boxes
            WHEN pb.gross_pur_boxes > 0.0001 AND pb.gross_pur_payable >= 0 THEN pb.gross_pur_payable / pb.gross_pur_boxes
            WHEN ob.open_pharm_price IS NOT NULL THEN ob.open_pharm_price
            ELSE ics.pharm_price
        END, 2) AS real_cost_value,
    ROUND((ics.itm_qty / NULLIF(ISNULL(cat.itm_unit1_unit3, 1), 0)) * ics.pharm_price, 2) AS avg_cost_value,
    ROUND((ics.itm_qty / NULLIF(ISNULL(cat.itm_unit1_unit3, 1), 0)) * cat.itm_def_sell_price, 2) AS retail_value,
    CAST(sv.last_sale_date AS DATE) AS last_sale_date,
    DATEDIFF(day, CAST(sv.last_sale_date AS DATE), r.as_of_dt) AS days_since_last_sale,
    CAST(COALESCE(pv.last_pur_date, ob.open_date, ics.sec_insert_date) AS DATE) AS last_stock_intake_date,
    ROUND(ISNULL(sv.sold_boxes_30d, 0), 2) AS item_sold_30d,
    ROUND(ISNULL(sv.sold_boxes_90d, 0), 2) AS item_sold_90d,
    ROUND(ISNULL(sv.sold_boxes_180d, 0), 2) AS item_sold_180d,
    ROUND(ISNULL(sv.sold_boxes_365d, 0), 2) AS item_sold_365d,
    ROUND(ist.item_total_boxes, 2) AS item_total_boxes_in_store,
    CASE
        WHEN ISNULL(sv.sold_boxes_90d, 0) > 0
        THEN ROUND(ist.item_total_boxes / (sv.sold_boxes_90d / 90.0), 1)
        ELSE NULL
    END AS days_of_supply_90d_vel,
    CASE
        WHEN sv.last_sale_date IS NULL THEN
            CASE WHEN DATEDIFF(day, CAST(COALESCE(pv.last_pur_date, ob.open_date, ics.sec_insert_date) AS DATE), r.as_of_dt) < 90
                 THEN '5_NEW_ARRIVAL_UNSOLD_LT90D'
                 ELSE '1_DEAD_NEVER_SOLD'
            END
        WHEN DATEDIFF(day, CAST(sv.last_sale_date AS DATE), r.as_of_dt) > 365 THEN '1_DEAD_365D_PLUS'
        WHEN DATEDIFF(day, CAST(sv.last_sale_date AS DATE), r.as_of_dt) > 180 THEN '2_DEAD_181_365D'
        WHEN ISNULL(sv.sold_boxes_90d, 0) > 0 AND (ist.item_total_boxes / (sv.sold_boxes_90d / 90.0)) > 180 THEN '3_SLOW_OVERSTOCK_GT180D'
        WHEN ISNULL(sv.sold_boxes_180d, 0) <= 0 THEN '2_DEAD_181_365D'
        ELSE '4_HEALTHY_ACTIVE'
    END AS movement_bucket
FROM Item_Class_Store ics WITH (NOLOCK)
JOIN Store st WITH (NOLOCK) ON st.sto_id = ics.sto_id
JOIN Item_Catalog cat WITH (NOLOCK) ON cat.itm_id = ics.itm_id
CROSS JOIN as_of_ref r
LEFT JOIN dedup_barcode db ON db.io_itm_id = ics.itm_id
LEFT JOIN Company com WITH (NOLOCK) ON com.com_id = cat.com_id
LEFT JOIN Scientific_Groups sg WITH (NOLOCK) ON sg.sg_id = cat.itm_scientific_group_id
LEFT JOIN Item_Origins io WITH (NOLOCK) ON io.io_id = cat.itm_origin
LEFT JOIN Item_Class icl WITH (NOLOCK) ON icl.c_id = ics.c_id AND icl.itm_id = ics.itm_id AND icl.stock_id = ics.sto_id
LEFT JOIN Vendor v_icl WITH (NOLOCK) ON v_icl.ven_id = icl.ven_id
LEFT JOIN Vendor v_ics WITH (NOLOCK) ON v_ics.ven_id = ics.ven_id
LEFT JOIN pur_batch pb ON pb.sto_id = ics.sto_id AND pb.itm_id = ics.itm_id AND pb.c_id = ics.c_id
LEFT JOIN open_batch ob ON ob.sto_id = ics.sto_id AND ob.itm_id = ics.itm_id AND ob.c_id = ics.c_id
LEFT JOIN sales_vel sv ON sv.sto_id = ics.sto_id AND sv.itm_id = ics.itm_id
LEFT JOIN pur_vel pv ON pv.sto_id = ics.sto_id AND pv.itm_id = ics.itm_id
LEFT JOIN item_store_totals ist ON ist.sto_id = ics.sto_id AND ist.itm_id = ics.itm_id
WHERE ics.itm_qty > 0
ORDER BY ics.sto_id, real_cost_value DESC
"""


def main():
    with engine.connect() as conn:
        conn.execute(text("SET TRANSACTION ISOLATION LEVEL READ UNCOMMITTED"))
        as_of_df = read_df(conn, SQL_AS_OF)
        batches_df = read_df(conn, SQL_BATCH_INVENTORY, {"passphrase": PASSPHRASE})

    as_of_date = as_of_df["as_of_date"].iloc[0]
    latest_sale_ts = as_of_df["latest_sale_ts"].iloc[0]

    ar_decoded = batches_df.apply(
        lambda r: resolve_item_name(r["itm_name_ar_sql"], r["itm_name_ar_encrypt"]),
        axis=1,
    )
    en_decoded = batches_df.apply(
        lambda r: resolve_item_name(r["itm_name_en_sql"], r["itm_name_en_encrypt"]),
        axis=1,
    )
    dec_ok_cnt = int(((ar_decoded != "") | (en_decoded != "")).sum())
    batches_df["itm_name_ar"] = ar_decoded.where(ar_decoded != "", en_decoded)
    batches_df["itm_name_en"] = en_decoded.where(en_decoded != "", ar_decoded)
    batches_df = batches_df.drop(
        columns=[
            "itm_name_ar_sql",
            "itm_name_en_sql",
            "itm_name_ar_encrypt",
            "itm_name_en_encrypt",
        ]
    )

    batches_df["cost_drift_real_minus_avg"] = (
        batches_df["real_cost_value"] - batches_df["avg_cost_value"]
    ).round(2)
    batches_df["potential_margin_val"] = (
        batches_df["retail_value"] - batches_df["real_cost_value"]
    ).round(2)

    front_cols = [
        "sto_id",
        "store_name",
        "itm_id",
        "itm_code",
        "primary_barcode",
        "itm_name_ar",
        "itm_name_en",
        "company_name",
        "scientific_group",
        "item_origin",
        "c_id",
        "batch_origin_flag",
        "vendor_name",
        "strips_per_box",
        "small_units_per_box",
        "qty_smallest_unit",
        "boxes_on_hand",
        "expiry_date",
        "days_to_expiry",
        "expiry_bucket",
        "real_box_cost",
        "avg_box_cost",
        "real_cost_source",
        "catalog_box_sell",
        "batch_box_sell",
        "real_cost_value",
        "avg_cost_value",
        "cost_drift_real_minus_avg",
        "retail_value",
        "potential_margin_val",
        "last_sale_date",
        "days_since_last_sale",
        "last_stock_intake_date",
        "item_sold_30d",
        "item_sold_90d",
        "item_sold_180d",
        "item_sold_365d",
        "item_total_boxes_in_store",
        "days_of_supply_90d_vel",
        "movement_bucket",
    ]
    batches_df = batches_df[front_cols]

    store_summary = batches_df.groupby(["sto_id", "store_name"], as_index=False).agg(
        distinct_skus=("itm_id", "nunique"),
        active_batches=("c_id", "count"),
        total_boxes=("boxes_on_hand", "sum"),
        real_cost_value=("real_cost_value", "sum"),
        avg_cost_value=("avg_cost_value", "sum"),
        cost_drift_real_minus_avg=("cost_drift_real_minus_avg", "sum"),
        retail_value=("retail_value", "sum"),
        potential_gross_profit=("potential_margin_val", "sum"),
    )
    store_summary["ownership_role"] = store_summary["sto_id"].map(
        {
            47: "PHARMACY_OWNED_ASSET",
            48: "CONSIGNMENT_VENDOR_OWNED",
        }
    )
    store_summary["gross_margin_pct"] = (
        (
            store_summary["potential_gross_profit"]
            / store_summary["retail_value"].replace(0, pd.NA)
        )
        * 100
    ).round(2)

    exp_summary = (
        batches_df.groupby(["sto_id", "store_name", "expiry_bucket"], as_index=False)
        .agg(
            batches=("c_id", "count"),
            boxes=("boxes_on_hand", "sum"),
            real_cost_value=("real_cost_value", "sum"),
            avg_cost_value=("avg_cost_value", "sum"),
            retail_value=("retail_value", "sum"),
        )
        .sort_values(["sto_id", "expiry_bucket"])
    )

    mov_summary = (
        batches_df.groupby(["sto_id", "store_name", "movement_bucket"], as_index=False)
        .agg(
            distinct_skus=("itm_id", "nunique"),
            batches=("c_id", "count"),
            boxes=("boxes_on_hand", "sum"),
            real_cost_value=("real_cost_value", "sum"),
            avg_cost_value=("avg_cost_value", "sum"),
            retail_value=("retail_value", "sum"),
        )
        .sort_values(["sto_id", "movement_bucket"])
    )

    exec_combined = pd.concat(
        [
            store_summary.assign(section="A_STORE_TOTALS"),
            exp_summary.assign(section="B_EXPIRY_RISK_BUCKETS"),
            mov_summary.assign(section="C_DEAD_AND_MOVEMENT_BUCKETS"),
        ],
        ignore_index=True,
    )

    s47_exp = batches_df[
        (batches_df["sto_id"] == 47)
        & (
            batches_df["expiry_bucket"].isin(
                ["1_EXPIRED", "2_EXPIRING_0_90D", "3_EXPIRING_91_180D"]
            )
        )
    ].sort_values(
        ["expiry_bucket", "days_to_expiry", "real_cost_value"],
        ascending=[True, True, False],
    )

    s47 = batches_df[batches_df["sto_id"] == 47]
    s47_items = s47.groupby(
        [
            "itm_id",
            "itm_code",
            "primary_barcode",
            "itm_name_ar",
            "itm_name_en",
            "company_name",
            "scientific_group",
            "movement_bucket",
            "last_sale_date",
            "days_since_last_sale",
            "last_stock_intake_date",
            "item_sold_30d",
            "item_sold_90d",
            "item_sold_180d",
            "item_sold_365d",
            "days_of_supply_90d_vel",
        ],
        dropna=False,
        as_index=False,
    ).agg(
        batches=("c_id", "count"),
        boxes_on_hand=("boxes_on_hand", "sum"),
        real_cost_value=("real_cost_value", "sum"),
        avg_cost_value=("avg_cost_value", "sum"),
        retail_value=("retail_value", "sum"),
        earliest_expiry=("expiry_date", "min"),
        vendors=(
            "vendor_name",
            lambda s: ", ".join(sorted(set(str(x) for x in s if pd.notna(x)))),
        ),
    )
    s47_dead = s47_items[
        s47_items["movement_bucket"].isin(
            [
                "1_DEAD_NEVER_SOLD",
                "1_DEAD_365D_PLUS",
                "2_DEAD_181_365D",
                "3_SLOW_OVERSTOCK_GT180D",
            ]
        )
    ].sort_values(["movement_bucket", "real_cost_value"], ascending=[True, False])

    s48_batches = batches_df[batches_df["sto_id"] == 48].sort_values(
        ["real_cost_value"], ascending=False
    )

    s47_velocity = s47_items.copy()
    s47_velocity["stock_alert"] = s47_velocity.apply(
        lambda r: (
            "CRITICAL_LT_7D_SUPPLY"
            if pd.notna(r["days_of_supply_90d_vel"])
            and r["days_of_supply_90d_vel"] < 7
            and r["item_sold_90d"] >= 3
            else (
                "REORDER_7_14D_SUPPLY"
                if pd.notna(r["days_of_supply_90d_vel"])
                and r["days_of_supply_90d_vel"] <= 14
                and r["item_sold_90d"] >= 3
                else "OK"
            )
        ),
        axis=1,
    )
    s47_velocity = s47_velocity.sort_values(
        ["item_sold_90d", "real_cost_value"], ascending=[False, False]
    )

    top_sg_s47 = (
        s47.groupby("scientific_group", dropna=False, as_index=False)
        .agg(
            skus=("itm_id", "nunique"),
            boxes=("boxes_on_hand", "sum"),
            real_cost_value=("real_cost_value", "sum"),
            retail_value=("retail_value", "sum"),
        )
        .sort_values("real_cost_value", ascending=False)
        .head(15)
    )
    top_com_s47 = (
        s47.groupby("company_name", dropna=False, as_index=False)
        .agg(
            skus=("itm_id", "nunique"),
            boxes=("boxes_on_hand", "sum"),
            real_cost_value=("real_cost_value", "sum"),
            retail_value=("retail_value", "sum"),
        )
        .sort_values("real_cost_value", ascending=False)
        .head(15)
    )

    watchdog = batches_df[
        (batches_df["small_units_per_box"].fillna(1) <= 0)
        | (
            (batches_df["small_units_per_box"].fillna(1) >= 20)
            & (batches_df["real_box_cost"] < 5)
        )
        | (batches_df["real_box_cost"] <= 0)
        | (
            batches_df["real_box_cost"]
            > batches_df["catalog_box_sell"].fillna(0) * 1.10
        )
        | (batches_df["batch_origin_flag"] == "NO_IC")
    ].copy()

    sheets = {
        "1_Executive_Summary": exec_combined,
        "2_S47_Expired_Expiring": s47_exp,
        "3_S47_Dead_Slow_Stock": s47_dead,
        "4_S48_Consignment_Stock": s48_batches,
        "5_S47_Reorder_Velocity": s47_velocity,
        "6_All_Batches_47_48": batches_df,
        "7_Unit_Cost_Watchdog": watchdog,
    }

    xlsx_path = os.path.join(OUT_DIR, "Report_1_Inventory_Birds_Eye_V4.xlsx")
    csv_dir = os.path.join(OUT_DIR, "Report_1_V4_CSVs")
    used_excel = write_excel_workbook(sheets, xlsx_path, csv_dir)

    txt_path = os.path.join(OUT_DIR, "Report_1_Inventory_Summary_V4.txt")
    prov = batches_df.groupby(["sto_id", "real_cost_source"], as_index=False).agg(
        batches=("c_id", "count"), real_cost_value=("real_cost_value", "sum")
    )
    alerts_df = s47_velocity[s47_velocity["stock_alert"] != "OK"].sort_values(
        ["stock_alert", "days_of_supply_90d_vel", "item_sold_90d"],
        ascending=[True, True, False],
    )

    with open(txt_path, "w", encoding="utf-8") as f:
        f.write(
            "GENIUS PHARMACY ERP — REPORT 1: PHYSICAL INVENTORY BIRD'S-EYE VIEW (V4.0 — e-Plus 13.0.92)\n"
        )
        f.write(
            f"As-Of Date: {as_of_date} (Latest Sale: {latest_sale_ts}) | Generated: {datetime.now():%Y-%m-%d %H:%M}\n"
        )
        f.write(
            f"Name Decryption Coverage: {dec_ok_cnt:,} / {len(batches_df):,} active batches\n"
        )
        f.write("=" * 98 + "\n\n")

        f.write("1. STRICT STORE SEPARATION TOTALS (REAL BATCH COST VS. MOVING AVG)\n")
        f.write(store_summary.to_string(index=False) + "\n\n")

        f.write("2. EXPIRY RISK BREAKDOWN (BY STORE)\n")
        f.write(exp_summary.to_string(index=False) + "\n\n")

        f.write("3. DEAD STOCK & MOVEMENT VELOCITY BREAKDOWN (BY STORE)\n")
        f.write(mov_summary.to_string(index=False) + "\n\n")

        f.write("4. COST PROVENANCE AUDIT (WHERE REAL BATCH COST CAME FROM)\n")
        f.write(prov.to_string(index=False) + "\n\n")

        f.write("5. TOP 15 STORE 47 EXPIRED / EXPIRING 0-90D BATCHES (BY REAL COST)\n")
        exp_top = s47_exp[
            s47_exp["expiry_bucket"].isin(["1_EXPIRED", "2_EXPIRING_0_90D"])
        ].head(15)
        f.write(
            (
                exp_top[
                    [
                        "itm_id",
                        "itm_name_ar",
                        "c_id",
                        "boxes_on_hand",
                        "expiry_date",
                        "expiry_bucket",
                        "real_cost_value",
                        "vendor_name",
                    ]
                ].to_string(index=False)
                if not exp_top.empty
                else "(none)"
            )
            + "\n\n"
        )

        f.write("6. TOP 15 STORE 47 DEAD / SLOW-OVERSTOCK SKUS (BY REAL COST)\n")
        f.write(
            (
                s47_dead.head(15)[
                    [
                        "itm_id",
                        "itm_name_ar",
                        "movement_bucket",
                        "boxes_on_hand",
                        "last_sale_date",
                        "days_since_last_sale",
                        "item_sold_180d",
                        "real_cost_value",
                    ]
                ].to_string(index=False)
                if not s47_dead.empty
                else "(none)"
            )
            + "\n\n"
        )

        f.write(
            f"7. STORE 47 REORDER ALERTS (TOTAL FLAGGED: {len(alerts_df)}, SHOWING TOP 15)\n"
        )
        f.write(
            (
                alerts_df.head(15)[
                    [
                        "itm_id",
                        "itm_name_ar",
                        "stock_alert",
                        "boxes_on_hand",
                        "item_sold_30d",
                        "item_sold_90d",
                        "days_of_supply_90d_vel",
                        "real_cost_value",
                    ]
                ].to_string(index=False)
                if not alerts_df.empty
                else "(none)"
            )
            + "\n\n"
        )

        f.write(
            "8. TOP 15 STORE 48 CONSIGNMENT BATCHES (VENDOR-OWNED — BY REAL COST)\n"
        )
        f.write(
            (
                s48_batches.head(15)[
                    [
                        "itm_id",
                        "itm_name_ar",
                        "vendor_name",
                        "boxes_on_hand",
                        "expiry_date",
                        "item_sold_90d",
                        "real_cost_value",
                        "movement_bucket",
                    ]
                ].to_string(index=False)
                if not s48_batches.empty
                else "(none)"
            )
            + "\n\n"
        )

        f.write("9. TOP 10 SCIENTIFIC GROUPS & COMPANIES IN STORE 47 (BY REAL COST)\n")
        f.write(top_sg_s47.head(10).to_string(index=False) + "\n\n")
        f.write(top_com_s47.head(10).to_string(index=False) + "\n\n")

        f.write(f"10. UNIT, COST & ORPHAN WATCHDOG ROWS FLAGGED: {len(watchdog)}\n")
        if not watchdog.empty:
            f.write(
                watchdog[
                    [
                        "sto_id",
                        "itm_id",
                        "c_id",
                        "itm_name_ar",
                        "batch_origin_flag",
                        "small_units_per_box",
                        "boxes_on_hand",
                        "real_box_cost",
                        "catalog_box_sell",
                        "real_cost_value",
                    ]
                ]
                .head(30)
                .to_string(index=False)
                + "\n"
            )

    print(f"Report 1 V4 saved: {xlsx_path if used_excel else csv_dir} and {txt_path}")


if __name__ == "__main__":
    main()
