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

OUT_DIR = "outputs"
os.makedirs(OUT_DIR, exist_ok=True)

params = urllib.parse.quote_plus(
    f"DRIVER={{ODBC Driver 18 for SQL Server}};"
    f"SERVER={SERVER};DATABASE={DATABASE};UID={USERNAME};PWD={PASSWORD};"
    f"TrustServerCertificate=yes;"
)
engine = create_engine(f"mssql+pyodbc:///?odbc_connect={params}", pool_pre_ping=True)

ILLEGAL_XML_RE = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f]")


def clean_df_strings(df: pd.DataFrame) -> pd.DataFrame:
    df = df.copy()
    for col in df.select_dtypes(include=["object", "string"]).columns:
        df[col] = df[col].map(
            lambda x: ILLEGAL_XML_RE.sub("", x) if isinstance(x, str) else x
        )
    return df


def write_excel_workbook(sheets: dict, xlsx_path: str, csv_dir: str):
    if not HAS_OPENPYXL:
        os.makedirs(csv_dir, exist_ok=True)
        for name, df in sheets.items():
            clean_df_strings(df).to_csv(
                os.path.join(csv_dir, f"{name}.csv"), index=False, encoding="utf-8-sig"
            )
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


SQL_MONTHLY_PNL = """
WITH pur_batch AS (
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
    WHERE pth.bill_status <> 1 AND ISNULL(pth.pth_sell_back, 0) = 0
    GROUP BY pth.sto_id, ptd.itm_id, ptd.c_id
),
open_batch AS (
    SELECT so.so_sto_id AS sto_id, sod.itm_id, sod.c_id, AVG(sod.pharm_price) AS open_pharm_price
    FROM Stock_Open_d sod WITH (NOLOCK)
    JOIN Stock_Open so WITH (NOLOCK) ON so.so_id = sod.so_id
    GROUP BY so.so_sto_id, sod.itm_id, sod.c_id
),
batch_flags AS (
    SELECT stock_id AS sto_id, itm_id, c_id, MAX(active_flg) AS active_flg
    FROM Item_Class WITH (NOLOCK)
    GROUP BY stock_id, itm_id, c_id
),
sales_lines_m AS (
    SELECT FORMAT(h.sec_insert_date, 'yyyy-MM') AS ym,
           SUM(d.qnty * d.itm_sell) AS gross_line_sales,
           SUM(d.qnty * d.itm_sell) - SUM(((d.qnty * d.itm_sell) * (1.0 - ISNULL(d.itm_dis_per, 0)/100.0)) - ISNULL(d.itm_dis_mon, 0)) AS line_discounts,
           SUM(((d.qnty * d.itm_sell) * (1.0 - ISNULL(d.itm_dis_per, 0)/100.0)) - ISNULL(d.itm_dis_mon, 0))
             - SUM((((d.qnty * d.itm_sell) * (1.0 - ISNULL(d.itm_dis_per, 0)/100.0)) - ISNULL(d.itm_dis_mon, 0)) * (1.0 - ISNULL(h.total_dis_per, 0)/100.0)) AS hdr_pct_discounts,
           SUM((((d.qnty * d.itm_sell) * (1.0 - ISNULL(d.itm_dis_per, 0)/100.0)) - ISNULL(d.itm_dis_mon, 0)) * (1.0 - ISNULL(h.total_dis_per, 0)/100.0)) AS sales_after_pct_disc,
           SUM(CASE WHEN h.sto_id = 47 THEN (((d.qnty * d.itm_sell) * (1.0 - ISNULL(d.itm_dis_per, 0)/100.0)) - ISNULL(d.itm_dis_mon, 0)) * (1.0 - ISNULL(h.total_dis_per, 0)/100.0) ELSE 0 END) AS s47_sales_after_pct,
           SUM(CASE WHEN h.sto_id = 48 THEN (((d.qnty * d.itm_sell) * (1.0 - ISNULL(d.itm_dis_per, 0)/100.0)) - ISNULL(d.itm_dis_mon, 0)) * (1.0 - ISNULL(h.total_dis_per, 0)/100.0) ELSE 0 END) AS s48_sales_after_pct,
           SUM(d.qnty * ISNULL(d.itm_cost, 0)) AS gross_avg_cogs,
           SUM(d.qnty *
               CASE ISNULL(d.itm_unit, 1)
                   WHEN 3 THEN 1.0 / NULLIF(ISNULL(cat.itm_unit1_unit3, 1), 0)
                   WHEN 2 THEN 1.0 / NULLIF(ISNULL(cat.itm_unit1_unit2, 1), 0)
                   ELSE 1.0
               END *
               CASE
                   WHEN ISNULL(bf.active_flg, 'A') = 'B' AND ob.open_pharm_price IS NOT NULL THEN ob.open_pharm_price
                   WHEN pb.net_pur_boxes > 0.0001 AND pb.net_pur_payable >= 0 THEN pb.net_pur_payable / pb.net_pur_boxes
                   WHEN pb.gross_pur_boxes > 0.0001 AND pb.gross_pur_payable >= 0 THEN pb.gross_pur_payable / pb.gross_pur_boxes
                   WHEN ob.open_pharm_price IS NOT NULL THEN ob.open_pharm_price
                   ELSE ISNULL(d.itm_cost, 0) * CASE ISNULL(d.itm_unit, 1)
                       WHEN 3 THEN ISNULL(cat.itm_unit1_unit3, 1)
                       WHEN 2 THEN ISNULL(cat.itm_unit1_unit2, 1)
                       ELSE 1.0
                   END
               END
           ) AS gross_real_cogs
    FROM sales_trans_d d WITH (NOLOCK)
    JOIN sales_trans_h h WITH (NOLOCK) ON h.sth_id = d.sth_id
    JOIN Item_Catalog cat WITH (NOLOCK) ON cat.itm_id = d.itm_id
    LEFT JOIN batch_flags bf ON bf.sto_id = h.sto_id AND bf.itm_id = d.itm_id AND bf.c_id = d.c_id
    LEFT JOIN pur_batch pb ON pb.sto_id = h.sto_id AND pb.itm_id = d.itm_id AND pb.c_id = d.c_id
    LEFT JOIN open_batch ob ON ob.sto_id = h.sto_id AND ob.itm_id = d.itm_id AND ob.c_id = d.c_id
    WHERE h.sth_flag = 'C'
    GROUP BY FORMAT(h.sec_insert_date, 'yyyy-MM')
),
sales_hdr_m AS (
    SELECT FORMAT(sec_insert_date, 'yyyy-MM') AS ym,
           COUNT(*) AS invoice_count,
           SUM(ISNULL(total_des_mon, 0)) AS hdr_mon_discounts,
           SUM(CASE WHEN sto_id = 47 THEN ISNULL(total_des_mon, 0) ELSE 0 END) AS s47_hdr_mon_disc,
           SUM(CASE WHEN sto_id = 48 THEN ISNULL(total_des_mon, 0) ELSE 0 END) AS s48_hdr_mon_disc,
           SUM(CASE WHEN sth_id = 140062 OR ISNULL(sth_extra_expenses, 0) > 50000 THEN 0 ELSE ISNULL(sth_extra_expenses, 0) END) AS clean_extra_expenses,
           SUM(CASE WHEN sth_id = 140062 OR ISNULL(sth_extra_expenses, 0) > 50000 THEN 0 WHEN sto_id = 47 THEN ISNULL(sth_extra_expenses, 0) ELSE 0 END) AS s47_clean_extra,
           SUM(CASE WHEN sth_id = 140062 OR ISNULL(sth_extra_expenses, 0) > 50000 THEN 0 WHEN sto_id = 48 THEN ISNULL(sth_extra_expenses, 0) ELSE 0 END) AS s48_clean_extra
    FROM sales_trans_h WITH (NOLOCK)
    WHERE sth_flag = 'C'
    GROUP BY FORMAT(sec_insert_date, 'yyyy-MM')
),
sales_ret_m AS (
    SELECT FORMAT(sr.sec_insert_date, 'yyyy-MM') AS ym,
           COUNT(*) AS return_docs,
           SUM(ISNULL(sr.returned_items_value, 0) + ISNULL(sr.sth_extra_expenses_back, 0)) AS sales_returns_val,
           SUM(CASE WHEN h.sto_id = 47 THEN ISNULL(sr.returned_items_value, 0) + ISNULL(sr.sth_extra_expenses_back, 0) ELSE 0 END) AS s47_returns_val,
           SUM(CASE WHEN h.sto_id = 48 THEN ISNULL(sr.returned_items_value, 0) + ISNULL(sr.sth_extra_expenses_back, 0) ELSE 0 END) AS s48_returns_val,
           SUM(ISNULL(sr.new_items_value, 0)) AS exchange_new_items_val
    FROM sales_return sr WITH (NOLOCK)
    JOIN sales_trans_h h WITH (NOLOCK) ON h.sth_id = sr.sth_id
    GROUP BY FORMAT(sr.sec_insert_date, 'yyyy-MM')
),
gen_sales_ret_m AS (
    SELECT FORMAT(sec_insert_date, 'yyyy-MM') AS ym,
           SUM(ISNULL(total_bill, 0)) AS gen_sales_ret_val
    FROM pur_trans_h WITH (NOLOCK)
    WHERE pth_sell_back = 1 AND bill_status <> 1
    GROUP BY FORMAT(sec_insert_date, 'yyyy-MM')
),
ret_cogs_m AS (
    SELECT FORMAT(COALESCE(d.sec_update_date, h.sec_insert_date), 'yyyy-MM') AS ym,
           SUM(ISNULL(d.itm_back, 0) * ISNULL(d.itm_cost, 0)) AS ret_avg_cogs,
           SUM(ISNULL(d.itm_back, 0) *
               CASE ISNULL(d.itm_unit, 1)
                   WHEN 3 THEN 1.0 / NULLIF(ISNULL(cat.itm_unit1_unit3, 1), 0)
                   WHEN 2 THEN 1.0 / NULLIF(ISNULL(cat.itm_unit1_unit2, 1), 0)
                   ELSE 1.0
               END *
               CASE
                   WHEN ISNULL(bf.active_flg, 'A') = 'B' AND ob.open_pharm_price IS NOT NULL THEN ob.open_pharm_price
                   WHEN pb.net_pur_boxes > 0.0001 AND pb.net_pur_payable >= 0 THEN pb.net_pur_payable / pb.net_pur_boxes
                   WHEN pb.gross_pur_boxes > 0.0001 AND pb.gross_pur_payable >= 0 THEN pb.gross_pur_payable / pb.gross_pur_boxes
                   WHEN ob.open_pharm_price IS NOT NULL THEN ob.open_pharm_price
                   ELSE ISNULL(d.itm_cost, 0) * CASE ISNULL(d.itm_unit, 1)
                       WHEN 3 THEN ISNULL(cat.itm_unit1_unit3, 1)
                       WHEN 2 THEN ISNULL(cat.itm_unit1_unit2, 1)
                       ELSE 1.0
                   END
               END
           ) AS ret_real_cogs
    FROM sales_trans_d d WITH (NOLOCK)
    JOIN sales_trans_h h WITH (NOLOCK) ON h.sth_id = d.sth_id
    JOIN Item_Catalog cat WITH (NOLOCK) ON cat.itm_id = d.itm_id
    LEFT JOIN batch_flags bf ON bf.sto_id = h.sto_id AND bf.itm_id = d.itm_id AND bf.c_id = d.c_id
    LEFT JOIN pur_batch pb ON pb.sto_id = h.sto_id AND pb.itm_id = d.itm_id AND pb.c_id = d.c_id
    LEFT JOIN open_batch ob ON ob.sto_id = h.sto_id AND ob.itm_id = d.itm_id AND ob.c_id = d.c_id
    WHERE ISNULL(d.itm_back, 0) > 0
    GROUP BY FORMAT(COALESCE(d.sec_update_date, h.sec_insert_date), 'yyyy-MM')
),
petty_m AS (
    SELECT FORMAT(sec_insert_date, 'yyyy-MM') AS ym,
           SUM(fh_value) AS petty_expenses
    FROM F_Transaction_Header WITH (NOLOCK)
    WHERE fh_to_type = '5'
    GROUP BY FORMAT(sec_insert_date, 'yyyy-MM')
),
iqc_m AS (
    SELECT FORMAT(iqc.sec_insert_date, 'yyyy-MM') AS ym,
           SUM(CASE WHEN ISNULL(iqc.iqc_dc_id, 0) <> 5
                    THEN ((iqc.iqc_new_quantity - iqc.iqc_old_quantity) / NULLIF(ISNULL(cat.itm_unit1_unit3, 1), 0)) * iqc.iqc_pharm_price
                    ELSE 0 END) AS true_stock_adj_gain_loss,
           SUM(CASE WHEN ISNULL(iqc.iqc_dc_id, 0) = 5
                    THEN ((iqc.iqc_new_quantity - iqc.iqc_old_quantity) / NULLIF(ISNULL(cat.itm_unit1_unit3, 1), 0)) * iqc.iqc_pharm_price
                    ELSE 0 END) AS rounding_dust_val
    FROM Item_Quantity_Changes iqc WITH (NOLOCK)
    JOIN Item_Catalog cat WITH (NOLOCK) ON cat.itm_id = iqc.iqc_itm_id
    GROUP BY FORMAT(iqc.sec_insert_date, 'yyyy-MM')
),
inv_m AS (
    SELECT FORMAT(ih.sec_insert_date, 'yyyy-MM') AS ym,
           SUM((id.invd_new_qty - id.invd_old_qty) *
               CASE ISNULL(id.invd_itm_unit, 1)
                   WHEN 3 THEN 1.0 / NULLIF(ISNULL(cat.itm_unit1_unit3, 1), 0)
                   WHEN 2 THEN 1.0 / NULLIF(ISNULL(cat.itm_unit1_unit2, 1), 0)
                   ELSE 1.0
               END * id.invd_pharm_price) AS physical_count_gain_loss
    FROM Inventory_d id WITH (NOLOCK)
    JOIN Inventory_h ih WITH (NOLOCK) ON ih.inv_id = id.invd_inv_id
    JOIN Item_Catalog cat WITH (NOLOCK) ON cat.itm_id = id.invd_itm_id
    WHERE ih.inv_flag = 'C' AND (id.invd_new_qty - id.invd_old_qty) <> 0
    GROUP BY FORMAT(ih.sec_insert_date, 'yyyy-MM')
),
all_months AS (
    SELECT ym FROM sales_lines_m
    UNION SELECT ym FROM sales_ret_m
    UNION SELECT ym FROM petty_m
    UNION SELECT ym FROM iqc_m
    UNION SELECT ym FROM inv_m
)
SELECT
    m.ym,
    LEFT(m.ym, 4) AS yr,
    ISNULL(sh.invoice_count, 0) AS invoice_count,
    ROUND(ISNULL(sl.gross_line_sales, 0), 2) AS gross_line_sales,
    ROUND(ISNULL(sl.line_discounts, 0), 2) AS line_discounts,
    ROUND(ISNULL(sl.hdr_pct_discounts, 0), 2) AS hdr_pct_discounts,
    ROUND(ISNULL(sh.hdr_mon_discounts, 0), 2) AS hdr_mon_discounts,
    ROUND(ISNULL(sh.clean_extra_expenses, 0), 2) AS hdr_extra_expenses_clean,
    ROUND(ISNULL(sr.sales_returns_val, 0), 2) AS sales_returns_val,
    ROUND(ISNULL(gsr.gen_sales_ret_val, 0), 2) AS gen_sales_returns_val,
    ROUND(ISNULL(sr.exchange_new_items_val, 0), 2) AS exchange_new_items_val,
    ROUND(ISNULL(sl.s47_sales_after_pct, 0) - ISNULL(sh.s47_hdr_mon_disc, 0) + ISNULL(sh.s47_clean_extra, 0) - ISNULL(sr.s47_returns_val, 0) - ISNULL(gsr.gen_sales_ret_val, 0), 2) AS net_revenue_s47,
    ROUND(ISNULL(sl.s48_sales_after_pct, 0) - ISNULL(sh.s48_hdr_mon_disc, 0) + ISNULL(sh.s48_clean_extra, 0) - ISNULL(sr.s48_returns_val, 0), 2) AS net_revenue_s48,
    ROUND(ISNULL(sl.sales_after_pct_disc, 0) - ISNULL(sh.hdr_mon_discounts, 0) + ISNULL(sh.clean_extra_expenses, 0) - ISNULL(sr.sales_returns_val, 0) - ISNULL(gsr.gen_sales_ret_val, 0), 2) AS total_net_revenue,
    ROUND(ISNULL(sl.gross_real_cogs, 0) - ISNULL(rc.ret_real_cogs, 0), 2) AS real_batch_net_cogs,
    ROUND(ISNULL(sl.gross_avg_cogs, 0) - ISNULL(rc.ret_avg_cogs, 0), 2) AS eplus_avg_net_cogs,
    ROUND(ISNULL(p.petty_expenses, 0), 2) AS petty_cash_expenses,
    ROUND(ISNULL(iq.true_stock_adj_gain_loss, 0), 2) AS stock_adj_gain_loss,
    ROUND(ISNULL(iv.physical_count_gain_loss, 0), 2) AS phys_count_gain_loss,
    ROUND(ISNULL(iq.rounding_dust_val, 0), 2) AS rounding_dust_val
FROM all_months m
LEFT JOIN sales_lines_m sl ON sl.ym = m.ym
LEFT JOIN sales_hdr_m sh ON sh.ym = m.ym
LEFT JOIN sales_ret_m sr ON sr.ym = m.ym
LEFT JOIN gen_sales_ret_m gsr ON gsr.ym = m.ym
LEFT JOIN ret_cogs_m rc ON rc.ym = m.ym
LEFT JOIN petty_m p ON p.ym = m.ym
LEFT JOIN iqc_m iq ON iq.ym = m.ym
LEFT JOIN inv_m iv ON iv.ym = m.ym
ORDER BY m.ym
"""

SQL_MONTHLY_CASHFLOW = """
WITH outlier_fh AS (
    SELECT ISNULL(fh_id, -1) AS bad_fh_id FROM sales_trans_h WITH (NOLOCK) WHERE sth_id = 140062
),
fth_m AS (
    SELECT FORMAT(f.sec_insert_date, 'yyyy-MM') AS ym,
           SUM(CASE WHEN f.fh_from_type='1' AND f.fh_to_type='3' AND f.fh_form_type=1
                         AND f.fh_id <> o.bad_fh_id AND NOT (f.fh_value > 1000000)
                    THEN f.fh_value ELSE 0 END) AS pos_cash_sales_in,
           SUM(CASE WHEN f.fh_from_type='1' AND f.fh_to_type='3' AND f.fh_form_type=0
                         AND ISNULL(c_from.cust_code, '') NOT IN ('18','35','32','55','29','31')
                    THEN f.fh_value ELSE 0 END) AS real_cust_collections_in,
           SUM(CASE WHEN f.fh_from_type='1' AND f.fh_to_type='3' AND f.fh_form_type=0
                         AND c_from.cust_code IN ('18','35','32')
                    THEN f.fh_value ELSE 0 END) AS services_cash_in,
           SUM(CASE WHEN f.fh_from_type='1' AND f.fh_to_type='3' AND f.fh_form_type=0
                         AND c_from.cust_code IN ('55','29','31')
                    THEN f.fh_value ELSE 0 END) AS reg_buffer_cash_in,
           SUM(CASE WHEN f.fh_from_type='1' AND f.fh_to_type='3' AND f.fh_form_type=2 THEN f.fh_value ELSE 0 END) AS exchange_cash_in,
           SUM(CASE WHEN f.fh_from_type='2' AND f.fh_to_type='3' AND f.fh_trans_type='1' THEN f.fh_value ELSE 0 END) AS vendor_cash_in,
           SUM(CASE WHEN f.fh_from_type='3' AND f.fh_to_type='1' AND f.fh_form_type=2 THEN f.fh_value ELSE 0 END) AS pos_cash_refund_out,
           SUM(CASE WHEN f.fh_from_type='3' AND f.fh_to_type='1' AND f.fh_form_type=3 THEN f.fh_value ELSE 0 END) AS gen_sales_ret_cash_out,
           SUM(CASE WHEN f.fh_from_type='3' AND f.fh_to_type='1' AND f.fh_form_type=0
                         AND ISNULL(c_to.cust_code, '') NOT IN ('18','35','32','55','29','31')
                    THEN f.fh_value ELSE 0 END) AS real_cust_manual_cash_out,
           SUM(CASE WHEN f.fh_from_type='3' AND f.fh_to_type='1' AND f.fh_form_type=0
                         AND c_to.cust_code IN ('18','35','32')
                    THEN f.fh_value ELSE 0 END) AS services_cash_out,
           SUM(CASE WHEN f.fh_from_type='3' AND f.fh_to_type='1' AND f.fh_form_type=0
                         AND c_to.cust_code IN ('55','29','31')
                    THEN f.fh_value ELSE 0 END) AS reg_buffer_cash_out,
           SUM(CASE WHEN f.fh_from_type='3' AND f.fh_to_type='2' AND f.fh_trans_type='1' AND f.fh_form_type=4 THEN f.fh_value ELSE 0 END) AS cash_pur_bills_out,
           SUM(CASE WHEN f.fh_from_type='3' AND f.fh_to_type='2' AND f.fh_trans_type='1' AND f.fh_form_type=0 THEN f.fh_value ELSE 0 END) AS manual_vendor_cash_out,
           SUM(CASE WHEN f.fh_to_type='5' AND f.fh_trans_type='1' THEN f.fh_value ELSE 0 END) AS petty_cash_expenses_out,
           SUM(CASE WHEN f.fh_from_type='3' AND f.fh_to_type='3' AND f.fh_form_type=9 THEN f.fh_value ELSE 0 END) AS shift_vault_drops
    FROM F_Transaction_Header f WITH (NOLOCK)
    CROSS JOIN outlier_fh o
    LEFT JOIN Customer c_from WITH (NOLOCK) ON f.fh_from_type = '1' AND c_from.cust_id = f.fh_from_id
    LEFT JOIN Customer c_to WITH (NOLOCK) ON f.fh_to_type = '1' AND c_to.cust_id = f.fh_to_id
    GROUP BY FORMAT(f.sec_insert_date, 'yyyy-MM')
),
pay_m AS (
    SELECT FORMAT(stp_insert_date, 'yyyy-MM') AS ym,
           SUM(CASE WHEN stp_pt_id = 3 THEN stp_value ELSE 0 END) AS visa_sales_gross,
           SUM(CASE WHEN stp_pt_id = 2 THEN stp_value ELSE 0 END) AS credit_sales_issued
    FROM sales_trans_payment WITH (NOLOCK)
    GROUP BY FORMAT(stp_insert_date, 'yyyy-MM')
),
ret_pay_m AS (
    SELECT FORMAT(srp_insert_date, 'yyyy-MM') AS ym,
           SUM(CASE WHEN srp_pt_id = 3 THEN -srp_value ELSE 0 END) AS visa_returns,
           SUM(CASE WHEN srp_pt_id = 2 THEN -srp_value ELSE 0 END) AS credit_returns
    FROM sales_return_payment WITH (NOLOCK)
    GROUP BY FORMAT(srp_insert_date, 'yyyy-MM')
),
shifts_m AS (
    SELECT FORMAT(sec_insert_date, 'yyyy-MM') AS ym,
           COUNT(*) AS shift_count,
           SUM(sc_trans_value) AS sc_vault_drops,
           SUM(CASE
               WHEN sc_act_cash = 0 AND sc_trans_value > 0 THEN 0
               WHEN ABS(sc_act_cash - sc_curr_cash) < 0.05 THEN 0
               ELSE (sc_act_cash + sc_start_cash) - sc_curr_cash
           END) AS cash_count_variance
    FROM Shift_Changes WITH (NOLOCK)
    GROUP BY FORMAT(sec_insert_date, 'yyyy-MM')
)
SELECT f.ym,
       LEFT(f.ym, 4) AS yr,
       ROUND(f.pos_cash_sales_in, 2) AS pos_cash_sales_in,
       ROUND(f.real_cust_collections_in, 2) AS old_credit_collections_in,
       ROUND(f.services_cash_in, 2) AS services_cash_in,
       ROUND(f.reg_buffer_cash_in, 2) AS reg_buffer_cash_in,
       ROUND(f.exchange_cash_in + f.vendor_cash_in, 2) AS other_cash_in,
       ROUND(f.pos_cash_sales_in + f.real_cust_collections_in + f.services_cash_in + f.reg_buffer_cash_in + f.exchange_cash_in + f.vendor_cash_in, 2) AS total_cash_in,
       ROUND(f.pos_cash_refund_out + f.gen_sales_ret_cash_out, 2) AS sales_cash_refunds_out,
       ROUND(f.real_cust_manual_cash_out, 2) AS real_cust_manual_cash_out,
       ROUND(f.services_cash_out + f.reg_buffer_cash_out, 2) AS services_and_buffer_out,
       ROUND(f.cash_pur_bills_out + f.manual_vendor_cash_out, 2) AS vendor_cash_paid_out,
       ROUND(f.petty_cash_expenses_out, 2) AS petty_cash_expenses_out,
       ROUND(f.pos_cash_refund_out + f.gen_sales_ret_cash_out + f.real_cust_manual_cash_out + f.services_cash_out + f.reg_buffer_cash_out + f.cash_pur_bills_out + f.manual_vendor_cash_out + f.petty_cash_expenses_out, 2) AS total_cash_out,
       ROUND((f.pos_cash_sales_in + f.real_cust_collections_in + f.services_cash_in + f.reg_buffer_cash_in + f.exchange_cash_in + f.vendor_cash_in)
             - (f.pos_cash_refund_out + f.gen_sales_ret_cash_out + f.real_cust_manual_cash_out + f.services_cash_out + f.reg_buffer_cash_out + f.cash_pur_bills_out + f.manual_vendor_cash_out + f.petty_cash_expenses_out), 2) AS net_drawer_cash_flow,
       ROUND(f.shift_vault_drops, 2) AS shift_vault_drops_fth,
       ISNULL(s.shift_count, 0) AS shift_count,
       ROUND(ISNULL(s.cash_count_variance, 0), 2) AS shift_cash_variance,
       ROUND(ISNULL(p.visa_sales_gross, 0) - ISNULL(rp.visa_returns, 0), 2) AS net_visa_sales,
       ROUND(ISNULL(p.credit_sales_issued, 0) - ISNULL(rp.credit_returns, 0), 2) AS net_new_credit_issued
FROM fth_m f
LEFT JOIN pay_m p ON p.ym = f.ym
LEFT JOIN ret_pay_m rp ON rp.ym = f.ym
LEFT JOIN shifts_m s ON s.ym = f.ym
ORDER BY f.ym
"""

SQL_MULTISOURCE_AUDIT = """
WITH gl AS (
    SELECT YEAR(h.sec_insert_date) AS yr,
           SUM(CASE WHEN d.fad_C_Account_id = 64 THEN d.fad_value ELSE 0 END) - SUM(CASE WHEN d.fad_D_Account_id = 64 THEN d.fad_value ELSE 0 END) AS gl_net_sales_30101,
           SUM(CASE WHEN d.fad_D_Account_id IN (78, 127) THEN d.fad_value ELSE 0 END) - SUM(CASE WHEN d.fad_C_Account_id IN (78, 127) THEN d.fad_value ELSE 0 END) AS gl_sales_discounts,
           SUM(CASE WHEN d.fad_D_Account_id IN (74, 75) AND h.fah_type <> 'Notices' THEN d.fad_value ELSE 0 END) - SUM(CASE WHEN d.fad_C_Account_id IN (74, 75) AND h.fah_type <> 'Notices' THEN d.fad_value ELSE 0 END) AS gl_cogs_excl_notices,
           SUM(CASE WHEN d.fad_D_Account_id IN (74, 75) AND h.fah_type = 'Notices' THEN d.fad_value ELSE 0 END) - SUM(CASE WHEN d.fad_C_Account_id IN (74, 75) AND h.fah_type = 'Notices' THEN d.fad_value ELSE 0 END) AS gl_cogs_notices_only,
           SUM(CASE WHEN d.fad_C_Account_id = 143 THEN d.fad_value ELSE 0 END) AS gl_pur_cash_disc_143,
           SUM(CASE WHEN d.fad_D_Account_id BETWEEN 194 AND 221 OR d.fad_D_Account_id = 667 THEN d.fad_value ELSE 0 END) AS gl_petty_exp
    FROM F_Auto_Doc_d d WITH (NOLOCK)
    JOIN F_Auto_Doc_h h WITH (NOLOCK) ON h.fah_id = d.fad_fah_id
    GROUP BY YEAR(h.sec_insert_date)
),
pur AS (
    SELECT YEAR(sec_insert_date) AS yr,
           SUM(CASE WHEN sto_id = 47 AND ISNULL(ven_id, 0) <> 157 THEN total_bill ELSE 0 END) AS pur_47_gross,
           SUM(CASE WHEN sto_id = 47 AND ISNULL(ven_id, 0) <> 157 THEN total_after_back ELSE 0 END) AS pur_47_net_after_bill_ret,
           SUM(CASE WHEN sto_id = 48 THEN total_bill ELSE 0 END) AS pur_48_gross,
           SUM(CASE WHEN sto_id = 48 THEN total_after_back ELSE 0 END) AS pur_48_net_after_bill_ret,
           SUM(CASE WHEN ven_id = 157 THEN total_after_back ELSE 0 END) AS pur_dummy157_net,
           SUM(ISNULL(total_des_mon, 0)) AS pur_hdr_des_mon
    FROM pur_trans_h WITH (NOLOCK)
    WHERE bill_status <> 1 AND ISNULL(pth_sell_back, 0) = 0
    GROUP BY YEAR(sec_insert_date)
),
ib AS (
    SELECT YEAR(sec_insert_date) AS yr,
           SUM(CASE WHEN ibh_sto_id = 47 THEN ibh_total_value ELSE 0 END) AS gen_pur_ret_47,
           SUM(CASE WHEN ibh_sto_id = 48 THEN ibh_total_value ELSE 0 END) AS gen_pur_ret_48
    FROM Item_back_h WITH (NOLOCK)
    GROUP BY YEAR(sec_insert_date)
),
scd AS (
    SELECT YEAR(scd_end) AS yr,
           SUM(scd_d_sales - scd_c_salesReturn - scd_c_salesReturnGen + scd_d_salesfromreturn) AS scd_net_cash_sales,
           SUM(scd_o_salesVisa) AS scd_visa,
           SUM(scd_o_salesCredit) AS scd_credit,
           SUM(scd_d_cashIn - scd_c_cashOut) AS scd_net_manual_cash,
           SUM(scd_c_purchases - scd_d_purReturn - scd_d_purReturnGen) AS scd_net_cash_pur
    FROM Shift_Changes_d WITH (NOLOCK)
    GROUP BY YEAR(scd_end)
)
SELECT CAST(gl.yr AS VARCHAR(10)) AS yr,
       ROUND(gl.gl_net_sales_30101 - gl.gl_sales_discounts, 2) AS gl_net_sales,
       ROUND(gl.gl_cogs_excl_notices, 2) AS gl_cogs_excl_notices,
       ROUND(gl.gl_cogs_notices_only, 2) AS gl_cogs_notices_2024_adj,
       ROUND(gl.gl_petty_exp, 2) AS gl_petty_exp,
       ROUND(gl.gl_pur_cash_disc_143, 2) AS gl_pur_disc_143,
       ROUND(ISNULL(p.pur_hdr_des_mon, 0), 2) AS pur_hdr_des_mon,
       ROUND(ISNULL(p.pur_47_net_after_bill_ret, 0), 2) AS pur_47_net_after_bill_ret,
       ROUND(ISNULL(ib.gen_pur_ret_47, 0), 2) AS gen_pur_ret_47,
       ROUND(ISNULL(p.pur_48_net_after_bill_ret, 0), 2) AS pur_48_net_after_bill_ret,
       ROUND(ISNULL(ib.gen_pur_ret_48, 0), 2) AS gen_pur_ret_48,
       ROUND(ISNULL(p.pur_dummy157_net, 0), 2) AS pur_dummy157_net,
       ROUND(ISNULL(s.scd_net_cash_sales, 0), 2) AS scd_net_cash_sales,
       ROUND(ISNULL(s.scd_visa, 0), 2) AS scd_visa,
       ROUND(ISNULL(s.scd_credit, 0), 2) AS scd_credit
FROM gl
LEFT JOIN pur p ON p.yr = gl.yr
LEFT JOIN ib ON ib.yr = gl.yr
LEFT JOIN scd s ON s.yr = gl.yr
ORDER BY gl.yr
"""

SQL_PETTY_EXPENSES = """
SELECT YEAR(h.sec_insert_date) AS yr,
       FORMAT(h.sec_insert_date, 'yyyy-MM') AS ym,
       oe.oe_id, oe.oe_code, oe.oe_name_ar, oe.oe_ac_id,
       COUNT(*) AS tx_count,
       ROUND(SUM(h.fh_value), 2) AS amount
FROM F_Transaction_Header h WITH (NOLOCK)
LEFT JOIN Other_Expenses oe WITH (NOLOCK) ON oe.oe_id = h.fh_to_id
WHERE h.fh_to_type = '5'
GROUP BY YEAR(h.sec_insert_date), FORMAT(h.sec_insert_date, 'yyyy-MM'),
         oe.oe_id, oe.oe_code, oe.oe_name_ar, oe.oe_ac_id
ORDER BY ym, amount DESC
"""

SQL_SERVICES_AND_CUSTOMERS = """
WITH tx AS (
    SELECT c.cust_id, c.cust_code, c.cust_name_ar,
           CASE WHEN c.cust_code IN ('18', '35', '32') THEN '1_CLINICAL_SERVICE'
                WHEN c.cust_code IN ('55', '29', '31') THEN '2_REGISTER_BUFFER'
                ELSE '3_REAL_CUSTOMER'
           END AS customer_class,
           c.cust_current_credit,
           ISNULL(f.cash_in_2023_2025, 0) AS manual_cash_in_23_25,
           ISNULL(f.cash_in_2026, 0) AS manual_cash_in_2026,
           ISNULL(f.cash_out_2023_2025, 0) AS manual_cash_out_23_25,
           ISNULL(f.cash_out_2026, 0) AS manual_cash_out_2026,
           ISNULL(s.credit_sales, 0) AS total_sales_to_cust,
           ISNULL(sr.sales_ret_credit, 0) AS sales_returns_to_cust
    FROM Customer c WITH (NOLOCK)
    LEFT JOIN (
        SELECT CASE WHEN fh_from_type = '1' THEN fh_from_id ELSE fh_to_id END AS cid,
               SUM(CASE WHEN fh_from_type = '1' AND fh_to_type = '3' AND fh_form_type = 0 AND YEAR(sec_insert_date) < 2026 THEN fh_value ELSE 0 END) AS cash_in_2023_2025,
               SUM(CASE WHEN fh_from_type = '1' AND fh_to_type = '3' AND fh_form_type = 0 AND YEAR(sec_insert_date) = 2026 THEN fh_value ELSE 0 END) AS cash_in_2026,
               SUM(CASE WHEN fh_from_type = '3' AND fh_to_type = '1' AND fh_form_type = 0 AND YEAR(sec_insert_date) < 2026 THEN fh_value ELSE 0 END) AS cash_out_2023_2025,
               SUM(CASE WHEN fh_from_type = '3' AND fh_to_type = '1' AND fh_form_type = 0 AND YEAR(sec_insert_date) = 2026 THEN fh_value ELSE 0 END) AS cash_out_2026
        FROM F_Transaction_Header WITH (NOLOCK)
        WHERE (fh_from_type = '1' OR fh_to_type = '1') AND fh_form_type = 0
        GROUP BY CASE WHEN fh_from_type = '1' THEN fh_from_id ELSE fh_to_id END
    ) f ON f.cid = c.cust_id
    LEFT JOIN (
        SELECT h.cust_id, SUM(p.stp_value) AS credit_sales
        FROM sales_trans_h h WITH (NOLOCK)
        JOIN sales_trans_payment p WITH (NOLOCK) ON p.stp_sth_id = h.sth_id
        WHERE h.cust_id > 0 AND p.stp_pt_id = 2
        GROUP BY h.cust_id
    ) s ON s.cust_id = c.cust_id
    LEFT JOIN (
        SELECT h.cust_id, SUM(-rp.srp_value) AS sales_ret_credit
        FROM sales_return sr WITH (NOLOCK)
        JOIN sales_trans_h h WITH (NOLOCK) ON h.sth_id = sr.sth_id
        JOIN sales_return_payment rp WITH (NOLOCK) ON rp.srp_sr_id = sr.sr_id
        WHERE h.cust_id > 0 AND rp.srp_pt_id = 2
        GROUP BY h.cust_id
    ) sr ON sr.cust_id = c.cust_id
)
SELECT *,
       ROUND((manual_cash_in_23_25 + manual_cash_in_2026) - (manual_cash_out_23_25 + manual_cash_out_2026), 2) AS net_manual_cash_inflow
FROM tx
ORDER BY customer_class, (manual_cash_out_2026 + manual_cash_in_2026 + ABS(cust_current_credit)) DESC
"""

SQL_ANOMALIES = """
SELECT '1_OUTLIER_INVOICE' AS category, sth_id AS doc_id, sec_insert_date AS dt,
       total_bill, sth_extra_expenses AS val, total_bill_after_disc, sth_notice AS notes
FROM sales_trans_h WITH (NOLOCK)
WHERE sth_id = 140062 OR ISNULL(sth_extra_expenses, 0) > 5000
UNION ALL
SELECT '2_DELETED_SALES_BILL', sth_id, sth_delTime, total_bill, total_bill_after_disc, total_bill_net,
       CONCAT('Deleted by ', sec_update_uid, ' on ', sth_del_pc_name)
FROM sales_trans_h_del WITH (NOLOCK)
UNION ALL
SELECT CONCAT('3_NOTICE_type', fn_type, '_who', fn_who_type), fn_id, sec_insert_date, NULL, fn_value, fn_who_id, fn_notes
FROM F_Notices WITH (NOLOCK)
WHERE fn_value >= 5000 OR fn_who_type = '3'
ORDER BY category, dt DESC
"""

with engine.connect() as conn:
    m_pnl = pd.read_sql(text(SQL_MONTHLY_PNL), conn)
    m_cf = pd.read_sql(text(SQL_MONTHLY_CASHFLOW), conn)
    audit_df = pd.read_sql(text(SQL_MULTISOURCE_AUDIT), conn)
    petty_df = pd.read_sql(text(SQL_PETTY_EXPENSES), conn)
    cust_df = pd.read_sql(text(SQL_SERVICES_AND_CUSTOMERS), conn)
    anom_df = pd.read_sql(text(SQL_ANOMALIES), conn)

# Compute derived P&L margins
m_pnl["real_gross_profit"] = (
    m_pnl["total_net_revenue"] - m_pnl["real_batch_net_cogs"]
).round(2)
m_pnl["avg_gross_profit"] = (
    m_pnl["total_net_revenue"] - m_pnl["eplus_avg_net_cogs"]
).round(2)
m_pnl["cogs_drift_real_minus_avg"] = (
    m_pnl["real_batch_net_cogs"] - m_pnl["eplus_avg_net_cogs"]
).round(2)
m_pnl["real_gross_margin_pct"] = (
    (m_pnl["real_gross_profit"] / m_pnl["total_net_revenue"].replace(0, pd.NA)) * 100
).round(2)
m_pnl["real_net_op_profit"] = (
    m_pnl["real_gross_profit"]
    - m_pnl["petty_cash_expenses"]
    + m_pnl["stock_adj_gain_loss"]
    + m_pnl["phys_count_gain_loss"]
).round(2)
m_pnl["avg_net_op_profit"] = (
    m_pnl["avg_gross_profit"]
    - m_pnl["petty_cash_expenses"]
    + m_pnl["stock_adj_gain_loss"]
    + m_pnl["phys_count_gain_loss"]
).round(2)
m_pnl["real_net_margin_pct"] = (
    (m_pnl["real_net_op_profit"] / m_pnl["total_net_revenue"].replace(0, pd.NA)) * 100
).round(2)

# Merge cash flow highlights onto Annual summary
combined_m = m_pnl.merge(m_cf.drop(columns=["yr"]), on="ym", how="outer").fillna(0)
combined_m["yr"] = combined_m["ym"].str[:4]
sum_cols = [
    c for c in combined_m.columns if c not in ("ym", "yr") and not c.endswith("_pct")
]
annual_pnl = combined_m.groupby("yr", as_index=False)[sum_cols].sum()
all_time_row = pd.DataFrame(
    [{"yr": "ALL_TIME", **annual_pnl[sum_cols].sum().to_dict()}]
)
annual_pnl = pd.concat([annual_pnl, all_time_row], ignore_index=True)
annual_pnl["real_gross_margin_pct"] = (
    (
        annual_pnl["real_gross_profit"]
        / annual_pnl["total_net_revenue"].replace(0, pd.NA)
    )
    * 100
).round(2)
annual_pnl["real_net_margin_pct"] = (
    (
        annual_pnl["real_net_op_profit"]
        / annual_pnl["total_net_revenue"].replace(0, pd.NA)
    )
    * 100
).round(2)

# Enrich MultiSource Audit with Operational Totals for side-by-side comparison
annual_op_subset = annual_pnl[annual_pnl["yr"] != "ALL_TIME"][
    [
        "yr",
        "total_net_revenue",
        "hdr_extra_expenses_clean",
        "real_batch_net_cogs",
        "eplus_avg_net_cogs",
        "petty_cash_expenses",
        "pos_cash_sales_in",
        "net_visa_sales",
        "net_new_credit_issued",
        "old_credit_collections_in",
        "shift_vault_drops_fth",
    ]
].copy()
audit_full = audit_df.merge(annual_op_subset, on="yr", how="outer")
audit_full["rev_diff_op_minus_gl_excl_extra"] = (
    audit_full["total_net_revenue"]
    - audit_full["hdr_extra_expenses_clean"]
    - audit_full["gl_net_sales"]
).round(2)
audit_full["cogs_diff_avg_minus_gl_clean"] = (
    audit_full["eplus_avg_net_cogs"] - audit_full["gl_cogs_excl_notices"]
).round(2)
audit_full["petty_diff_fth_minus_gl"] = (
    audit_full["petty_cash_expenses"] - audit_full["gl_petty_exp"]
).round(2)

# Petty expenses pivot-friendly summary
petty_annual = (
    petty_df.groupby(
        ["yr", "oe_id", "oe_code", "oe_name_ar"], dropna=False, as_index=False
    )
    .agg(tx_count=("tx_count", "sum"), amount=("amount", "sum"))
    .sort_values(["yr", "amount"], ascending=[True, False])
)
petty_all = pd.concat(
    [
        petty_annual.assign(view="ANNUAL_BY_CATEGORY"),
        petty_df.assign(view="MONTHLY_DETAIL"),
    ],
    ignore_index=True,
)

sheets = {
    "1_Annual_PnL_Summary": annual_pnl,
    "2_Monthly_PnL_Detail": m_pnl,
    "3_Monthly_Cash_Flow": m_cf,
    "4_MultiSource_Audit": audit_full,
    "5_Petty_Expenses": petty_all,
    "6_Services_Customers": cust_df,
    "7_Anomalies_Notices": anom_df,
}

xlsx_path = os.path.join(OUT_DIR, "Report_2_Operational_Profit_And_Cashflow.xlsx")
csv_dir = os.path.join(OUT_DIR, "Report_2_CSVs")
used_excel = write_excel_workbook(sheets, xlsx_path, csv_dir)

txt_path = os.path.join(OUT_DIR, "Report_2_Operational_Profit_Summary.txt")
with open(txt_path, "w", encoding="utf-8") as f:
    f.write(
        "GENIUS PHARMACY ERP — REPORT 2: INSIDE-PHARMACY OPERATIONAL PROFIT & CASH FLOW\n"
    )
    f.write(f"Generated: {datetime.now():%Y-%m-%d %H:%M}\n")
    f.write("=" * 96 + "\n\n")
    f.write("1. ANNUAL P&L SUMMARY (REAL BATCH COST VS. E-PLUS MOVING AVG)\n")
    key_pnl_cols = [
        "yr",
        "invoice_count",
        "gross_line_sales",
        "line_discounts",
        "hdr_pct_discounts",
        "hdr_mon_discounts",
        "hdr_extra_expenses_clean",
        "sales_returns_val",
        "gen_sales_returns_val",
        "total_net_revenue",
        "real_batch_net_cogs",
        "eplus_avg_net_cogs",
        "real_gross_profit",
        "real_gross_margin_pct",
        "petty_cash_expenses",
        "stock_adj_gain_loss",
        "phys_count_gain_loss",
        "real_net_op_profit",
        "real_net_margin_pct",
    ]
    f.write(annual_pnl[key_pnl_cols].to_string(index=False) + "\n\n")
    f.write("2. ANNUAL INSIDE-PHARMACY CASH FLOW & CREDIT SUMMARY\n")
    key_cf_cols = [
        "yr",
        "pos_cash_sales_in",
        "old_credit_collections_in",
        "services_cash_in",
        "reg_buffer_cash_in",
        "total_cash_in",
        "sales_cash_refunds_out",
        "real_cust_manual_cash_out",
        "services_and_buffer_out",
        "vendor_cash_paid_out",
        "petty_cash_expenses_out",
        "total_cash_out",
        "net_drawer_cash_flow",
        "shift_vault_drops_fth",
        "shift_cash_variance",
        "net_visa_sales",
        "net_new_credit_issued",
    ]
    f.write(annual_pnl[key_cf_cols].to_string(index=False) + "\n\n")
    f.write("3. MULTI-SOURCE RECONCILIATION (OPERATIONAL VS. GL VS. SHIFTS)\n")
    f.write(audit_full.to_string(index=False) + "\n\n")
    f.write("4. CLINICAL SERVICES, REGISTER BUFFERS & TOP REAL CUSTOMER MOVEMENTS\n")
    f.write(cust_df.head(30).to_string(index=False) + "\n")

print(f"Report 2 saved: {xlsx_path if used_excel else csv_dir} and {txt_path}")
