import os
import re
import urllib.parse
from datetime import datetime
import pandas as pd
from sqlalchemy import create_engine, text

from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

SERVER = os.getenv("GENIUS_DB_SERVER", "localhost,1433")
DATABASE = os.getenv("GENIUS_DB_NAME", "genius")
USERNAME = os.getenv("GENIUS_DB_USER", "sa")
PASSWORD = os.getenv("GENIUS_DB_PASSWORD", "Emma@2015")
DEFAULT_PASSPHRASE = "Eplu$_Ph@rm@cy#2000"

OUT_DIR = "outputs"
os.makedirs(OUT_DIR, exist_ok=True)
XLSX_PATH = os.path.join(OUT_DIR, "Genius_Inventory_Workbook.xlsx")
TXT_PATH = os.path.join(OUT_DIR, "Genius_Inventory_Workbook_Summary.txt")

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
        return ""


def resolve_name(sql_val, raw_bytes) -> str:
    if isinstance(sql_val, str) and sql_val.strip():
        return ILLEGAL_XML_RE.sub("", sql_val.strip())
    if raw_bytes is not None and not (isinstance(raw_bytes, float) and pd.isna(raw_bytes)):
        b = bytes(raw_bytes)
        if len(b) > 0 and b[:4] != b"\x01\x00\x00\x00":
            return decode_legacy_bidi_bytes(b)
    return ""


def resolve_working_passphrase(conn) -> str:
    candidates = []
    for val in (os.getenv("GENIUS_PASSPHRASE"), os.getenv("GENIUS_DB_PASSPHRASE"), DEFAULT_PASSPHRASE):
        if val and val not in candidates:
            candidates.append(val)

    probe_sql = text("""
        SELECT TOP 1 DECRYPTBYPASSPHRASE(CAST(:pp AS VARCHAR(100)), itm_name_en_encrypt)
        FROM Item_Catalog WITH (NOLOCK)
        WHERE itm_name_en_encrypt IS NOT NULL
          AND SUBSTRING(itm_name_en_encrypt, 1, 4) = 0x01000000
    """)
    for idx, pp in enumerate(candidates):
        if conn.execute(probe_sql, {"pp": pp}).scalar() is not None:
            if idx > 0 and (os.getenv("GENIUS_PASSPHRASE") or os.getenv("GENIUS_DB_PASSPHRASE")):
                print("Note: env passphrase failed decryption; fell back to verified default.")
            return pp
    return DEFAULT_PASSPHRASE


def read_df(conn, sql: str, bind: dict = None) -> pd.DataFrame:
    stmt = text(sql)
    try:
        return pd.read_sql(stmt, conn, params=bind or {})
    except Exception:
        res = conn.execute(stmt, bind or {})
        rows = [[str(v) if isinstance(v, datetime) else v for v in r] for r in res.fetchall()]
        return pd.DataFrame(rows, columns=list(res.keys()))


def clean_df_strings(df: pd.DataFrame) -> pd.DataFrame:
    df = df.copy()
    for col in df.select_dtypes(include=["object", "string"]).columns:
        df[col] = df[col].map(lambda x: ILLEGAL_XML_RE.sub("", x) if isinstance(x, str) else x)
    return df


SQL_AS_OF = """
SELECT CAST(MAX(sec_insert_date) AS DATE) AS as_of_dt, MAX(sec_insert_date) AS latest_sale_ts
FROM sales_trans_h WITH (NOLOCK)
"""

SQL_ACTIVE_BATCHES = """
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
           AVG(sod.pharm_price) AS open_pharm_price
    FROM Stock_Open_d sod WITH (NOLOCK)
    JOIN Stock_Open so WITH (NOLOCK) ON so.so_id = sod.so_id
    GROUP BY so.so_sto_id, sod.itm_id, sod.c_id
),
last_sale AS (
    SELECT h.sto_id, d.itm_id,
           MAX(CAST(h.sec_insert_date AS DATE)) AS date_last_sold
    FROM sales_trans_d d WITH (NOLOCK)
    JOIN sales_trans_h h WITH (NOLOCK) ON h.sth_id = d.sth_id
    WHERE h.sth_flag = 'C'
      AND ISNULL(d.itm_nexist, 0) <> 1
      AND (d.qnty - ISNULL(d.itm_back, 0)) > 0
    GROUP BY h.sto_id, d.itm_id
),
last_pur AS (
    SELECT pth.sto_id, ptd.itm_id,
           MAX(CAST(pth.sec_insert_date AS DATE)) AS date_last_purchased
    FROM pur_trans_d ptd WITH (NOLOCK)
    JOIN pur_trans_h pth WITH (NOLOCK) ON pth.pth_id = ptd.pth_id
    WHERE pth.bill_status <> 1 AND ISNULL(pth.pth_sell_back, 0) = 0
    GROUP BY pth.sto_id, ptd.itm_id
)
SELECT
    ics.sto_id,
    ics.itm_id,
    COALESCE(NULLIF(LTRIM(RTRIM(cat.itm_code)), ''), CAST(ics.itm_id AS VARCHAR(20))) AS code,
    db.primary_barcode,
    CASE WHEN SUBSTRING(cat.itm_name_en_encrypt, 1, 4) = 0x01000000
         THEN CAST(DECRYPTBYPASSPHRASE(CAST(:passphrase AS VARCHAR(100)), cat.itm_name_en_encrypt) AS VARCHAR(200)) COLLATE SQL_Latin1_General_CP1256_CI_AS
         ELSE cat.itm_name_en
    END AS name_en_sql,
    CASE WHEN SUBSTRING(cat.itm_name_ar_encrypt, 1, 4) = 0x01000000
         THEN CAST(DECRYPTBYPASSPHRASE(CAST(:passphrase AS VARCHAR(100)), cat.itm_name_ar_encrypt) AS VARCHAR(200)) COLLATE SQL_Latin1_General_CP1256_CI_AS
         ELSE cat.itm_name_ar
    END AS name_ar_sql,
    cat.itm_name_en_encrypt,
    cat.itm_name_ar_encrypt,
    ics.c_id,
    COALESCE(v_icl.ven_name_ar, v_ics.ven_name_ar, N'رصيد إفتتاحي / غير محدد') AS vendor_name,
    CAST(ISNULL(cat.itm_unit1_unit2, 1) AS FLOAT) AS unit1_unit2,
    CAST(ISNULL(cat.itm_unit1_unit3, 1) AS FLOAT) AS unit1_unit3,
    CAST(ics.itm_qty AS FLOAT) AS qty_unit3,
    CAST(ics.itm_qty / NULLIF(ISNULL(cat.itm_unit1_unit3, 1), 0) AS FLOAT) AS qty_unit1,
    CAST(ISNULL(cat.itm_def_sell_price, 0) AS FLOAT) AS catalog_unit1_price,
    CAST(ISNULL(ics.sell_price, 0) AS FLOAT) AS batch_sell_price,
    CAST(
        CASE
            WHEN ISNULL(icl.active_flg, 'A') = 'B' AND ob.open_pharm_price IS NOT NULL THEN ob.open_pharm_price
            WHEN pb.net_pur_boxes > 0.0001 AND pb.net_pur_payable >= 0 THEN pb.net_pur_payable / pb.net_pur_boxes
            WHEN pb.gross_pur_boxes > 0.0001 AND pb.gross_pur_payable >= 0 THEN pb.gross_pur_payable / pb.gross_pur_boxes
            WHEN ob.open_pharm_price IS NOT NULL THEN ob.open_pharm_price
            ELSE ISNULL(ics.pharm_price, 0)
        END AS FLOAT
    ) AS real_box_cost,
    CAST(ics.itm_expiry_date AS DATE) AS expiry_date,
    CASE
        WHEN ics.itm_expiry_date IS NOT NULL AND CAST(ics.itm_expiry_date AS DATE) < r.as_of_dt THEN 1
        ELSE 0
    END AS is_expired,
    CASE
        WHEN ics.itm_expiry_date IS NOT NULL AND CAST(ics.itm_expiry_date AS DATE) < r.as_of_dt
        THEN DATEDIFF(day, CAST(ics.itm_expiry_date AS DATE), r.as_of_dt)
        ELSE 0
    END AS days_expired,
    ls.date_last_sold,
    lp.date_last_purchased
FROM Item_Class_Store ics WITH (NOLOCK)
JOIN Item_Catalog cat WITH (NOLOCK) ON cat.itm_id = ics.itm_id
CROSS JOIN as_of_ref r
LEFT JOIN dedup_barcode db ON db.io_itm_id = ics.itm_id
LEFT JOIN Item_Class icl WITH (NOLOCK) ON icl.stock_id = ics.sto_id AND icl.itm_id = ics.itm_id AND icl.c_id = ics.c_id
LEFT JOIN Vendor v_icl WITH (NOLOCK) ON v_icl.ven_id = icl.ven_id
LEFT JOIN Vendor v_ics WITH (NOLOCK) ON v_ics.ven_id = ics.ven_id
LEFT JOIN pur_batch pb ON pb.sto_id = ics.sto_id AND pb.itm_id = ics.itm_id AND pb.c_id = ics.c_id
LEFT JOIN open_batch ob ON ob.sto_id = ics.sto_id AND ob.itm_id = ics.itm_id AND ob.c_id = ics.c_id
LEFT JOIN last_sale ls ON ls.sto_id = ics.sto_id AND ls.itm_id = ics.itm_id
LEFT JOIN last_pur lp ON lp.sto_id = ics.sto_id AND lp.itm_id = ics.itm_id
WHERE ics.sto_id IN (47, 48)
  AND ics.itm_qty > 0
ORDER BY ics.sto_id, ics.itm_id, ics.c_id
"""


def build_store_item_summary(df_batches: pd.DataFrame, sto_id: int) -> pd.DataFrame:
    sub = df_batches[df_batches["sto_id"] == sto_id].copy()
    sub["exp_qty_u1"] = sub["qty_unit1"].where(sub["is_expired"] == 1, 0.0)

    agg = sub.groupby(
        ["itm_id", "code", "english_name", "catalog_unit1_price", "unit1_unit2", "unit1_unit3"],
        as_index=False,
        dropna=False,
    ).agg(
        qty_unit1=("qty_unit1", "sum"),
        qty_expired_u1=("exp_qty_u1", "sum"),
        date_last_sold=("date_last_sold", "max"),
        date_last_purchased=("date_last_purchased", "max"),
    )
    agg["qty_unit1"] = agg["qty_unit1"].round(4)
    agg["qty_expired_u1"] = agg["qty_expired_u1"].round(4)
    agg["catalog_unit1_price"] = agg["catalog_unit1_price"].round(2)
    agg["expired_flag"] = agg["qty_expired_u1"].apply(lambda q: "Yes" if q > 0 else "No")
    agg = agg.sort_values(["english_name", "code"], ascending=[True, True]).reset_index(drop=True)
    return agg


def format_inventory_sheet(df: pd.DataFrame) -> pd.DataFrame:
    return df[[
        "code",
        "english_name",
        "qty_unit1",
        "catalog_unit1_price",
        "unit1_unit2",
        "unit1_unit3",
        "date_last_sold",
        "date_last_purchased",
        "expired_flag",
        "qty_expired_u1",
    ]].rename(columns={
        "code": "Code",
        "english_name": "English Name",
        "qty_unit1": "Qty (Unit 1)",
        "catalog_unit1_price": "Unit Price (Unit 1)",
        "unit1_unit2": "Unit1_unit2",
        "unit1_unit3": "Unit1_unit3",
        "date_last_sold": "Date Last Sold",
        "date_last_purchased": "Date Last Purchased",
        "expired_flag": "Expired?",
        "qty_expired_u1": "Qty Expired (Unit 1)",
    })


def format_price_sheet(df: pd.DataFrame) -> pd.DataFrame:
    return df[["code", "english_name", "catalog_unit1_price"]].rename(columns={
        "code": "Code",
        "english_name": "English Name",
        "catalog_unit1_price": "Unit Price (Unit 1)",
    })


def build_common_sheet(s47: pd.DataFrame, s48: pd.DataFrame) -> pd.DataFrame:
    merged = s47.merge(s48, on="itm_id", how="inner", suffixes=("_47", "_48"))
    out = pd.DataFrame({
        "Code": merged["code_47"],
        "English Name": merged["english_name_47"],
        "Qty (Unit 1) Total": (merged["qty_unit1_47"] + merged["qty_unit1_48"]).round(4),
        "Qty (Unit 1) S47": merged["qty_unit1_47"].round(4),
        "Qty (Unit 1) S48": merged["qty_unit1_48"].round(4),
        "Unit Price (Unit 1)": merged["catalog_unit1_price_47"].round(2),
        "Unit1_unit2": merged["unit1_unit2_47"],
        "Unit1_unit3": merged["unit1_unit3_47"],
        "Date Last Sold": pd.concat(
            [pd.to_datetime(merged["date_last_sold_47"]), pd.to_datetime(merged["date_last_sold_48"])],
            axis=1,
        ).max(axis=1),
        "Date Last Purchased": pd.concat(
            [pd.to_datetime(merged["date_last_purchased_47"]), pd.to_datetime(merged["date_last_purchased_48"])],
            axis=1,
        ).max(axis=1),
        "Qty Expired (Unit 1) Total": (merged["qty_expired_u1_47"] + merged["qty_expired_u1_48"]).round(4),
        "Qty Expired S47": merged["qty_expired_u1_47"].round(4),
        "Qty Expired S48": merged["qty_expired_u1_48"].round(4),
    })
    out["Expired?"] = out["Qty Expired (Unit 1) Total"].apply(lambda q: "Yes" if q > 0 else "No")
    cols = [
        "Code", "English Name", "Qty (Unit 1) Total", "Qty (Unit 1) S47", "Qty (Unit 1) S48",
        "Unit Price (Unit 1)", "Unit1_unit2", "Unit1_unit3", "Date Last Sold", "Date Last Purchased",
        "Expired?", "Qty Expired (Unit 1) Total", "Qty Expired S47", "Qty Expired S48",
    ]
    return out[cols].sort_values(["English Name", "Code"], ascending=[True, True]).reset_index(drop=True)


def build_expired_detail(df_batches: pd.DataFrame, sto_id: int) -> pd.DataFrame:
    sub = df_batches[(df_batches["sto_id"] == sto_id) & (df_batches["is_expired"] == 1)].copy()
    sub["expired_retail_val"] = (sub["qty_unit1"] * sub["catalog_unit1_price"]).round(2)
    sub["expired_real_cost_val"] = (sub["qty_unit1"] * sub["real_box_cost"]).round(2)
    sub["qty_unit1"] = sub["qty_unit1"].round(4)
    sub["qty_unit3"] = sub["qty_unit3"].round(2)
    sub["catalog_unit1_price"] = sub["catalog_unit1_price"].round(2)
    sub["batch_sell_price"] = sub["batch_sell_price"].round(2)
    sub["real_box_cost"] = sub["real_box_cost"].round(4)
    sub = sub.sort_values(["expiry_date", "expired_real_cost_val"], ascending=[True, False]).reset_index(drop=True)
    return sub[[
        "code", "primary_barcode", "english_name", "arabic_name", "c_id", "vendor_name",
        "qty_unit1", "qty_unit3", "unit1_unit2", "unit1_unit3",
        "expiry_date", "days_expired", "catalog_unit1_price", "batch_sell_price", "real_box_cost",
        "expired_retail_val", "expired_real_cost_val", "date_last_sold", "date_last_purchased",
    ]].rename(columns={
        "code": "Code",
        "primary_barcode": "Primary Barcode",
        "english_name": "English Name",
        "arabic_name": "Arabic Name",
        "c_id": "Batch ID",
        "vendor_name": "Vendor",
        "qty_unit1": "Qty Expired (Unit 1)",
        "qty_unit3": "Qty Expired (Unit 3)",
        "unit1_unit2": "Unit1_unit2",
        "unit1_unit3": "Unit1_unit3",
        "expiry_date": "Expiry Date",
        "days_expired": "Days Expired",
        "catalog_unit1_price": "Unit Price (Unit 1 - Catalog)",
        "batch_sell_price": "Batch Sell Price (Unit 1)",
        "real_box_cost": "Real Box Cost (Unit 1)",
        "expired_retail_val": "Expired Retail Value",
        "expired_real_cost_val": "Expired Real Cost Value",
        "date_last_sold": "Date Last Sold",
        "date_last_purchased": "Date Last Purchased",
    })


def write_styled_workbook(sheets: dict, xlsx_path: str):
    header_fill = PatternFill("solid", fgColor="1F3864")
    header_font = Font(bold=True, color="FFFFFF", size=10)
    expired_fill = PatternFill("solid", fgColor="FCE4D6")

    text_cols = {"Code", "Primary Barcode"}
    date_cols = {"Date Last Sold", "Date Last Purchased", "Expiry Date"}
    int_cols = {"Unit1_unit2", "Unit1_unit3", "Batch ID", "Days Expired"}
    qty_cols = {
        "Qty (Unit 1)", "Qty (Unit 1) Total", "Qty (Unit 1) S47", "Qty (Unit 1) S48",
        "Qty Expired (Unit 1)", "Qty Expired (Unit 1) Total", "Qty Expired S47", "Qty Expired S48",
        "Qty Expired (Unit 3)",
    }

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
                cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

            exp_col_idx = None
            for col_idx, col_name in enumerate(df_clean.columns, start=1):
                col_letter = get_column_letter(col_idx)
                sample_vals = [len(str(v)) for v in df_clean[col_name].head(250).tolist()]
                max_len = max([len(str(col_name))] + sample_vals) if sample_vals else len(str(col_name))
                ws.column_dimensions[col_letter].width = min(max(max_len + 3, 12), 46)

                if col_name == "Expired?":
                    exp_col_idx = col_idx

                if col_name in text_cols:
                    for row in range(2, ws.max_row + 1):
                        c = ws.cell(row=row, column=col_idx)
                        c.number_format = "@"
                        if c.value is not None:
                            c.value = str(c.value)
                elif col_name in date_cols:
                    for row in range(2, ws.max_row + 1):
                        ws.cell(row=row, column=col_idx).number_format = "yyyy-mm-dd"
                elif col_name in int_cols:
                    for row in range(2, ws.max_row + 1):
                        ws.cell(row=row, column=col_idx).number_format = "#,##0"
                elif col_name in qty_cols or pd.api.types.is_float_dtype(df_clean[col_name]):
                    for row in range(2, ws.max_row + 1):
                        ws.cell(row=row, column=col_idx).number_format = "#,##0.00"

            if exp_col_idx is not None:
                for row in range(2, ws.max_row + 1):
                    if ws.cell(row=row, column=exp_col_idx).value == "Yes":
                        for col_idx in range(1, ws.max_column + 1):
                            ws.cell(row=row, column=col_idx).fill = expired_fill


def main():
    with engine.connect() as conn:
        conn.execute(text("SET TRANSACTION ISOLATION LEVEL READ UNCOMMITTED"))
        pp = resolve_working_passphrase(conn)
        as_of_df = read_df(conn, SQL_AS_OF)
        batches = read_df(conn, SQL_ACTIVE_BATCHES, {"passphrase": pp})

    as_of_dt = as_of_df["as_of_dt"].iloc[0]
    latest_sale_ts = as_of_df["latest_sale_ts"].iloc[0]

    en_dec = batches.apply(lambda r: resolve_name(r["name_en_sql"], r["itm_name_en_encrypt"]), axis=1)
    ar_dec = batches.apply(lambda r: resolve_name(r["name_ar_sql"], r["itm_name_ar_encrypt"]), axis=1)
    dec_ok = int(((en_dec != "") | (ar_dec != "")).sum())

    batches["english_name"] = en_dec.where(en_dec != "", ar_dec)
    batches["arabic_name"] = ar_dec.where(ar_dec != "", en_dec)
    batches["code"] = batches["code"].astype(str)
    batches["primary_barcode"] = batches["primary_barcode"].fillna("").astype(str)
    batches["date_last_sold"] = pd.to_datetime(batches["date_last_sold"])
    batches["date_last_purchased"] = pd.to_datetime(batches["date_last_purchased"])
    batches["expiry_date"] = pd.to_datetime(batches["expiry_date"])
    batches = batches.drop(columns=["name_en_sql", "name_ar_sql", "itm_name_en_encrypt", "itm_name_ar_encrypt"])

    s47_agg = build_store_item_summary(batches, 47)
    s48_agg = build_store_item_summary(batches, 48)

    sheet1 = format_inventory_sheet(s47_agg)
    sheet2 = format_price_sheet(s47_agg)
    sheet3 = format_inventory_sheet(s48_agg)
    sheet4 = format_price_sheet(s48_agg)
    sheet5 = build_common_sheet(s47_agg, s48_agg)
    sheet6 = build_expired_detail(batches, 47)
    sheet7 = build_expired_detail(batches, 48)

    sheets = {
        "Sheet1_S47_Inventory": sheet1,
        "Sheet2_S47_Prices": sheet2,
        "Sheet3_S48_Inventory": sheet3,
        "Sheet4_S48_Prices": sheet4,
        "Sheet5_Common_47_48": sheet5,
        "Sheet6_S47_Expired_Detail": sheet6,
        "Sheet7_S48_Expired_Detail": sheet7,
    }
    write_styled_workbook(sheets, XLSX_PATH)

    with open(TXT_PATH, "w", encoding="utf-8") as f:
        f.write("GENIUS INVENTORY WORKBOOK — SUMMARY\n")
        f.write(f"As-Of Date: {as_of_dt} (Latest Sale: {latest_sale_ts}) | Generated: {datetime.now():%Y-%m-%d %H:%M}\n")
        f.write(f"Name Decryption Coverage: {dec_ok:,} / {len(batches):,} active batches\n")
        f.write("=" * 72 + "\n")
        f.write(f"Sheet1_S47_Inventory      : {len(sheet1):,} SKUs | Total Boxes: {sheet1['Qty (Unit 1)'].sum():,.2f} | Expired SKUs: {(sheet1['Expired?']=='Yes').sum():,}\n")
        f.write(f"Sheet2_S47_Prices         : {len(sheet2):,} SKUs\n")
        f.write(f"Sheet3_S48_Inventory      : {len(sheet3):,} SKUs | Total Boxes: {sheet3['Qty (Unit 1)'].sum():,.2f} | Expired SKUs: {(sheet3['Expired?']=='Yes').sum():,}\n")
        f.write(f"Sheet4_S48_Prices         : {len(sheet4):,} SKUs\n")
        f.write(f"Sheet5_Common_47_48       : {len(sheet5):,} SKUs | Expired SKUs: {(sheet5['Expired?']=='Yes').sum():,}\n")
        f.write(f"Sheet6_S47_Expired_Detail : {len(sheet6):,} batches | Boxes: {sheet6['Qty Expired (Unit 1)'].sum():,.2f} | Real Cost: {sheet6['Expired Real Cost Value'].sum():,.2f} | Retail: {sheet6['Expired Retail Value'].sum():,.2f}\n")
        f.write(f"Sheet7_S48_Expired_Detail : {len(sheet7):,} batches | Boxes: {sheet7['Qty Expired (Unit 1)'].sum():,.2f} | Real Cost: {sheet7['Expired Real Cost Value'].sum():,.2f} | Retail: {sheet7['Expired Retail Value'].sum():,.2f}\n")

    print(f"Workbook saved: {XLSX_PATH} and {TXT_PATH}")


if __name__ == "__main__":
    main()