import os
import urllib.parse
import pandas as pd
from sqlalchemy import create_engine, text

SERVER = os.getenv("GENIUS_DB_SERVER", "localhost,1433")
DATABASE = os.getenv("GENIUS_DB_NAME", "Genius")
USERNAME = os.getenv("GENIUS_DB_USER", "sa")
PASSWORD = os.getenv("GENIUS_DB_PASSWORD", "Emma@2015")

params = urllib.parse.quote_plus(
    f"DRIVER={{ODBC Driver 18 for SQL Server}};"
    f"SERVER={SERVER};DATABASE={DATABASE};UID={USERNAME};PWD={PASSWORD};"
    f"TrustServerCertificate=yes;"
)
engine = create_engine(f"mssql+pyodbc:///?odbc_connect={params}", pool_pre_ping=True)

def decode_legacy_bidi_bytes(raw_bytes) -> str:
    if raw_bytes is None or (isinstance(raw_bytes, float) and pd.isna(raw_bytes)) or not raw_bytes:
        return ""
    try:
        raw_b = bytes(raw_bytes)
        half = len(raw_b) // 2
        return (raw_b[:half][::-1] + raw_b[half:][::-1]).decode("windows-1256", errors="replace").strip()
    except Exception:
        return "Decoding Error"

queries = {
    "1_live_stock_origin_and_flags": """
        SELECT ics.sto_id,
               ISNULL(icl.active_flg, 'NO_IC_ROW') AS active_flg,
               CASE WHEN ics.pharm_price <= 0 THEN 'ZERO_OR_NEG_COST' ELSE 'POSITIVE_COST' END AS cost_flag,
               COUNT(*) AS batch_rows,
               SUM(ics.itm_qty / NULLIF(ISNULL(cat.itm_unit1_unit3, 1), 0)) AS boxes_on_hand,
               SUM((ics.itm_qty / NULLIF(ISNULL(cat.itm_unit1_unit3, 1), 0)) * ics.pharm_price) AS avg_cost_val,
               SUM((ics.itm_qty / NULLIF(ISNULL(cat.itm_unit1_unit3, 1), 0)) * cat.itm_def_sell_price) AS retail_val
        FROM Item_Class_Store ics WITH (NOLOCK)
        JOIN Item_Catalog cat WITH (NOLOCK) ON cat.itm_id = ics.itm_id
        LEFT JOIN Item_Class icl WITH (NOLOCK)
               ON icl.c_id = ics.c_id AND icl.itm_id = ics.itm_id AND icl.stock_id = ics.sto_id
        WHERE ics.itm_qty > 0
        GROUP BY ics.sto_id, ISNULL(icl.active_flg, 'NO_IC_ROW'),
                 CASE WHEN ics.pharm_price <= 0 THEN 'ZERO_OR_NEG_COST' ELSE 'POSITIVE_COST' END
        ORDER BY ics.sto_id, batch_rows DESC
    """,
    "2_store_48_live_stock_sample_top30": """
        SELECT TOP 30 ics.itm_id, ics.c_id, cat.itm_name_ar_encrypt,
               cat.itm_unit1_unit2, cat.itm_unit1_unit3,
               ics.itm_qty AS qty_u3,
               (ics.itm_qty / NULLIF(ISNULL(cat.itm_unit1_unit3, 1), 0)) AS boxes,
               ics.pharm_price, ics.sell_price, cat.itm_def_sell_price,
               icl.active_flg, icl.Pur_bill_id,
               (ics.itm_qty / NULLIF(ISNULL(cat.itm_unit1_unit3, 1), 0)) * ics.pharm_price AS scaled_cost_val
        FROM Item_Class_Store ics WITH (NOLOCK)
        JOIN Item_Catalog cat WITH (NOLOCK) ON cat.itm_id = ics.itm_id
        LEFT JOIN Item_Class icl WITH (NOLOCK)
               ON icl.c_id = ics.c_id AND icl.itm_id = ics.itm_id AND icl.stock_id = ics.sto_id
        WHERE ics.sto_id = 48 AND ics.itm_qty > 0
        ORDER BY (ics.itm_qty / NULLIF(ISNULL(cat.itm_unit1_unit3, 1), 0)) * cat.itm_def_sell_price DESC
    """,
    "3_pur_trans_d_units_and_discounts_profile": """
        SELECT ISNULL(ptd.ptd_itm_purchase_unit, -1) AS ptd_unit,
               COUNT(*) AS line_cnt,
               SUM(CASE WHEN ISNULL(ptd.itm_extra_dis, 0) <> 0 THEN 1 ELSE 0 END) AS has_extra_dis,
               SUM(CASE WHEN ISNULL(ptd.itm_dis_per, 0) <> 0 THEN 1 ELSE 0 END) AS has_line_dis_per,
               SUM(CASE WHEN ISNULL(ptd.itm_dis_mon, 0) <> 0 THEN 1 ELSE 0 END) AS has_line_dis_mon,
               SUM(CASE WHEN ISNULL(pth.total_dis_per, 0) <> 0 THEN 1 ELSE 0 END) AS has_hdr_dis_per,
               SUM(CASE WHEN ISNULL(pth.total_des_mon, 0) <> 0 THEN 1 ELSE 0 END) AS has_hdr_dis_mon,
               SUM(CASE WHEN ISNULL(ptd.bonus, 0) <> 0 THEN 1 ELSE 0 END) AS has_bonus,
               SUM(CASE WHEN ISNULL(pth.pth_source_tax, 0) <> 0 THEN 1 ELSE 0 END) AS has_src_tax,
               SUM(CASE WHEN ISNULL(ptd.ptd_itm_unit1_unit3, cat.itm_unit1_unit3) <> cat.itm_unit1_unit3 THEN 1 ELSE 0 END) AS u3_diff_from_catalog
        FROM pur_trans_d ptd WITH (NOLOCK)
        JOIN pur_trans_h pth WITH (NOLOCK) ON pth.pth_id = ptd.pth_id
        JOIN Item_Catalog cat WITH (NOLOCK) ON cat.itm_id = ptd.itm_id
        WHERE pth.bill_status <> 1 AND ISNULL(pth.pth_sell_back, 0) = 0
        GROUP BY ISNULL(ptd.ptd_itm_purchase_unit, -1)
    """,
    "4_live_batches_real_cost_traceability": """
        WITH pur_batch AS (
            SELECT pth.sto_id, ptd.itm_id, ptd.c_id,
                   COUNT(*) AS pur_lines,
                   SUM((ptd.qnty + ISNULL(ptd.bonus, 0) - ISNULL(ptd.itm_back_qty, 0)) *
                       CASE ISNULL(ptd.ptd_itm_purchase_unit, 1)
                           WHEN 3 THEN 1.0 / NULLIF(ISNULL(ptd.ptd_itm_unit1_unit3, 1), 0)
                           WHEN 2 THEN 1.0 / NULLIF(ISNULL(ptd.ptd_itm_unit1_unit2, 1), 0)
                           ELSE 1.0
                       END) AS net_pur_boxes,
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
                   ) AS gross_pur_payable,
                   SUM(ptd.qnty * ptd.itm_cost) AS sum_ptd_itm_cost
            FROM pur_trans_d ptd WITH (NOLOCK)
            JOIN pur_trans_h pth WITH (NOLOCK) ON pth.pth_id = ptd.pth_id
            WHERE pth.bill_status <> 1 AND ISNULL(pth.pth_sell_back, 0) = 0
            GROUP BY pth.sto_id, ptd.itm_id, ptd.c_id
        ),
        open_batch AS (
            SELECT so.so_sto_id AS sto_id, sod.itm_id, sod.c_id,
                   AVG(sod.pharm_price) AS open_pharm_price,
                   MAX(ISNULL(sod.sod_itm_unit, 1)) AS sod_unit,
                   MAX(ISNULL(sod.sod_itm_unit1_unit3, 1)) AS sod_u3
            FROM Stock_Open_d sod WITH (NOLOCK)
            JOIN Stock_Open so WITH (NOLOCK) ON so.so_id = sod.so_id
            GROUP BY so.so_sto_id, sod.itm_id, sod.c_id
        )
        SELECT ics.sto_id,
               CASE
                   WHEN pb.itm_id IS NOT NULL AND ob.itm_id IS NOT NULL THEN 'BOTH_PUR_AND_OPEN'
                   WHEN pb.itm_id IS NOT NULL THEN 'PUR_MATCHED'
                   WHEN ob.itm_id IS NOT NULL THEN 'OPEN_MATCHED'
                   ELSE 'UNMATCHED_OTHER'
               END AS origin_match,
               COUNT(*) AS live_batches,
               SUM(ics.itm_qty / NULLIF(ISNULL(cat.itm_unit1_unit3, 1), 0)) AS boxes_on_hand,
               SUM((ics.itm_qty / NULLIF(ISNULL(cat.itm_unit1_unit3, 1), 0)) * ics.pharm_price) AS avg_cost_total,
               SUM((ics.itm_qty / NULLIF(ISNULL(cat.itm_unit1_unit3, 1), 0)) *
                   COALESCE(
                       CASE WHEN pb.net_pur_boxes > 0 THEN pb.gross_pur_payable / pb.net_pur_boxes END,
                       ob.open_pharm_price,
                       ics.pharm_price
                   )
               ) AS real_cost_total
        FROM Item_Class_Store ics WITH (NOLOCK)
        JOIN Item_Catalog cat WITH (NOLOCK) ON cat.itm_id = ics.itm_id
        LEFT JOIN pur_batch pb ON pb.sto_id = ics.sto_id AND pb.itm_id = ics.itm_id AND pb.c_id = ics.c_id
        LEFT JOIN open_batch ob ON ob.sto_id = ics.sto_id AND ob.itm_id = ics.itm_id AND ob.c_id = ics.c_id
        WHERE ics.itm_qty > 0
        GROUP BY ics.sto_id,
                 CASE
                     WHEN pb.itm_id IS NOT NULL AND ob.itm_id IS NOT NULL THEN 'BOTH_PUR_AND_OPEN'
                     WHEN pb.itm_id IS NOT NULL THEN 'PUR_MATCHED'
                     WHEN ob.itm_id IS NOT NULL THEN 'OPEN_MATCHED'
                     ELSE 'UNMATCHED_OTHER'
                 END
        ORDER BY ics.sto_id, live_batches DESC
    """,
    "5_unit_and_price_anomalies_in_live_stock": """
        SELECT ics.sto_id, ics.itm_id, ics.c_id, cat.itm_name_ar_encrypt,
               cat.itm_unit1_unit2, cat.itm_unit1_unit3,
               ics.itm_qty, ics.pharm_price, cat.itm_def_sell_price,
               (ics.itm_qty / NULLIF(ISNULL(cat.itm_unit1_unit3, 1), 0)) * ics.pharm_price AS scaled_cost
        FROM Item_Class_Store ics WITH (NOLOCK)
        JOIN Item_Catalog cat WITH (NOLOCK) ON cat.itm_id = ics.itm_id
        WHERE ics.itm_qty > 0
          AND (
              ISNULL(cat.itm_unit1_unit3, 0) <= 0
              OR ics.pharm_price > ISNULL(cat.itm_def_sell_price, 0) * 1.25
              OR (cat.itm_unit1_unit3 >= 20 AND ics.pharm_price < 5)
              OR ics.pharm_price <= 0
          )
        ORDER BY scaled_cost DESC
    """,
    "6_sales_batch_real_cost_vs_avg_cogs_by_year": """
        WITH pur_batch AS (
            SELECT pth.sto_id, ptd.itm_id, ptd.c_id,
                   SUM((ptd.qnty + ISNULL(ptd.bonus, 0)) *
                       CASE ISNULL(ptd.ptd_itm_purchase_unit, 1)
                           WHEN 3 THEN 1.0 / NULLIF(ISNULL(ptd.ptd_itm_unit1_unit3, 1), 0)
                           WHEN 2 THEN 1.0 / NULLIF(ISNULL(ptd.ptd_itm_unit1_unit2, 1), 0)
                           ELSE 1.0
                       END) AS pur_boxes,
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
        )
        SELECT YEAR(sth.sec_insert_date) AS yr,
               COUNT(*) AS sales_lines,
               SUM(CASE WHEN pb.itm_id IS NOT NULL THEN 1 ELSE 0 END) AS matched_pur,
               SUM(CASE WHEN pb.itm_id IS NULL AND ob.itm_id IS NOT NULL THEN 1 ELSE 0 END) AS matched_open,
               SUM(CASE WHEN pb.itm_id IS NULL AND ob.itm_id IS NULL THEN 1 ELSE 0 END) AS unmatched_lines,
               SUM((std.qnty - ISNULL(std.itm_back, 0)) * ISNULL(std.itm_cost, 0)) AS eplus_avg_net_cogs,
               SUM((std.qnty - ISNULL(std.itm_back, 0)) *
                   CASE ISNULL(std.itm_unit, 1)
                       WHEN 3 THEN 1.0 / NULLIF(ISNULL(cat.itm_unit1_unit3, 1), 0)
                       WHEN 2 THEN 1.0 / NULLIF(ISNULL(cat.itm_unit1_unit2, 1), 0)
                       ELSE 1.0
                   END *
                   COALESCE(
                       CASE WHEN pb.pur_boxes > 0 THEN pb.gross_pur_payable / pb.pur_boxes END,
                       ob.open_pharm_price,
                       std.itm_cost * CASE ISNULL(std.itm_unit, 1)
                           WHEN 3 THEN ISNULL(cat.itm_unit1_unit3, 1)
                           WHEN 2 THEN ISNULL(cat.itm_unit1_unit2, 1)
                           ELSE 1.0
                       END
                   )
               ) AS real_batch_net_cogs
        FROM sales_trans_d std WITH (NOLOCK)
        JOIN sales_trans_h sth WITH (NOLOCK) ON sth.sth_id = std.sth_id
        JOIN Item_Catalog cat WITH (NOLOCK) ON cat.itm_id = std.itm_id
        LEFT JOIN pur_batch pb ON pb.sto_id = sth.sto_id AND pb.itm_id = std.itm_id AND pb.c_id = std.c_id
        LEFT JOIN open_batch ob ON ob.sto_id = sth.sto_id AND ob.itm_id = std.itm_id AND ob.c_id = std.c_id
        WHERE sth.sth_flag = 'C'
        GROUP BY YEAR(sth.sec_insert_date)
        ORDER BY yr
    """,
    "7_multi_source_reconciliation_by_year": """
        WITH sales_lines AS (
            SELECT YEAR(h.sec_insert_date) AS yr,
                   SUM(d.qnty * d.itm_sell) AS gross_line_sales,
                   SUM(
                       (((d.qnty * d.itm_sell) * (1.0 - ISNULL(d.itm_dis_per, 0)/100.0)) - ISNULL(d.itm_dis_mon, 0))
                       * (1.0 - ISNULL(h.total_dis_per, 0)/100.0)
                   ) AS net_lines_after_pct_disc,
                   SUM(d.qnty * ISNULL(d.itm_cost, 0)) AS gross_avg_cogs
            FROM sales_trans_d d WITH (NOLOCK)
            JOIN sales_trans_h h WITH (NOLOCK) ON h.sth_id = d.sth_id
            WHERE h.sth_flag = 'C'
            GROUP BY YEAR(h.sec_insert_date)
        ),
        sales_hdr AS (
            SELECT YEAR(sec_insert_date) AS yr,
                   SUM(ISNULL(total_des_mon, 0)) AS hdr_mon_disc,
                   SUM(CASE WHEN sth_id = 140062 THEN 0 ELSE ISNULL(sth_extra_expenses, 0) END) AS clean_extra_exp,
                   SUM(CASE WHEN sth_id = 140062 THEN ISNULL(sth_extra_expenses, 0) ELSE 0 END) AS outlier_extra_exp,
                   SUM(ISNULL(total_bill_after_disc, 0)) AS hdr_after_disc_mutated
            FROM sales_trans_h WITH (NOLOCK)
            WHERE sth_flag = 'C'
            GROUP BY YEAR(sec_insert_date)
        ),
        ret_hdr AS (
            SELECT YEAR(sr.sec_insert_date) AS yr,
                   SUM(ISNULL(sr.returned_items_value, 0)) AS ret_val,
                   SUM(ISNULL(sr.sth_extra_expenses_back, 0)) AS ret_extra_exp
            FROM sales_return sr WITH (NOLOCK)
            GROUP BY YEAR(sr.sec_insert_date)
        ),
        ret_cogs AS (
            SELECT YEAR(d.sec_update_date) AS yr,
                   SUM(ISNULL(d.itm_back, 0) * ISNULL(d.itm_cost, 0)) AS ret_avg_cogs
            FROM sales_trans_d d WITH (NOLOCK)
            WHERE ISNULL(d.itm_back, 0) > 0
            GROUP BY YEAR(d.sec_update_date)
        ),
        gen_sales_ret AS (
            SELECT YEAR(sec_insert_date) AS yr, SUM(ISNULL(total_bill, 0)) AS gen_ret_val
            FROM pur_trans_h WITH (NOLOCK)
            WHERE pth_sell_back = 1 AND bill_status <> 1
            GROUP BY YEAR(sec_insert_date)
        ),
        gl_docs AS (
            SELECT YEAR(h.sec_insert_date) AS yr,
                   SUM(CASE WHEN d.fad_C_Account_id = 64 THEN d.fad_value ELSE 0 END) - SUM(CASE WHEN d.fad_D_Account_id = 64 THEN d.fad_value ELSE 0 END) AS gl_net_sales_30101,
                   SUM(CASE WHEN d.fad_D_Account_id IN (78, 127) THEN d.fad_value ELSE 0 END) - SUM(CASE WHEN d.fad_C_Account_id IN (78, 127) THEN d.fad_value ELSE 0 END) AS gl_sales_disc,
                   SUM(CASE WHEN d.fad_D_Account_id IN (74, 75) THEN d.fad_value ELSE 0 END) - SUM(CASE WHEN d.fad_C_Account_id IN (74, 75) THEN d.fad_value ELSE 0 END) AS gl_net_cogs,
                   SUM(CASE WHEN d.fad_C_Account_id = 143 THEN d.fad_value ELSE 0 END) AS gl_pur_cash_disc,
                   SUM(CASE WHEN d.fad_D_Account_id BETWEEN 194 AND 221 OR d.fad_D_Account_id = 667 THEN d.fad_value ELSE 0 END) AS gl_petty_exp
            FROM F_Auto_Doc_d d WITH (NOLOCK)
            JOIN F_Auto_Doc_h h WITH (NOLOCK) ON h.fah_id = d.fad_fah_id
            GROUP BY YEAR(h.sec_insert_date)
        )
        SELECT COALESCE(sl.yr, gl.yr) AS yr,
               sl.gross_line_sales,
               sl.net_lines_after_pct_disc - ISNULL(sh.hdr_mon_disc, 0) + ISNULL(sh.clean_extra_exp, 0)
                 - ISNULL(rh.ret_val, 0) - ISNULL(rh.ret_extra_exp, 0) - ISNULL(gsr.gen_ret_val, 0) AS op_net_revenue_clean,
               sh.hdr_after_disc_mutated AS mutated_hdr_incl_outlier,
               gl.gl_net_sales_30101 - ISNULL(gl.gl_sales_disc, 0) AS gl_sales_minus_disc,
               sl.gross_avg_cogs - ISNULL(rc.ret_avg_cogs, 0) AS op_avg_cogs,
               gl.gl_net_cogs,
               gl.gl_pur_cash_disc,
               gl.gl_petty_exp
        FROM sales_lines sl
        FULL OUTER JOIN sales_hdr sh ON sh.yr = sl.yr
        LEFT JOIN ret_hdr rh ON rh.yr = COALESCE(sl.yr, sh.yr)
        LEFT JOIN ret_cogs rc ON rc.yr = COALESCE(sl.yr, sh.yr)
        LEFT JOIN gen_sales_ret gsr ON gsr.yr = COALESCE(sl.yr, sh.yr)
        FULL OUTER JOIN gl_docs gl ON gl.yr = COALESCE(sl.yr, sh.yr)
        ORDER BY yr
    """,
    "8_cash_flow_and_pur_returns_by_year": """
        SELECT YEAR(sec_insert_date) AS yr,
               SUM(CASE WHEN fh_from_type='1' AND fh_to_type='3' AND fh_form_type=1 THEN fh_value ELSE 0 END) AS pos_cash_sales_in,
               SUM(CASE WHEN fh_from_type='1' AND fh_to_type='3' AND fh_form_type=0 THEN fh_value ELSE 0 END) AS manual_cust_cash_in,
               SUM(CASE WHEN fh_from_type='3' AND fh_to_type='1' AND fh_form_type=2 THEN fh_value ELSE 0 END) AS pos_cash_return_out,
               SUM(CASE WHEN fh_from_type='3' AND fh_to_type='1' AND fh_form_type=0 THEN fh_value ELSE 0 END) AS manual_cust_cash_out,
               SUM(CASE WHEN fh_from_type='3' AND fh_to_type='2' AND fh_trans_type='1' AND fh_form_type=4 THEN fh_value ELSE 0 END) AS cash_pur_bill_out,
               SUM(CASE WHEN fh_from_type='3' AND fh_to_type='2' AND fh_trans_type='1' AND fh_form_type=0 THEN fh_value ELSE 0 END) AS manual_vendor_cash_out,
               SUM(CASE WHEN fh_from_type='2' AND fh_to_type='3' AND fh_trans_type='1' THEN fh_value ELSE 0 END) AS vendor_cash_in,
               SUM(CASE WHEN fh_to_type='5' THEN fh_value ELSE 0 END) AS petty_expenses_out,
               SUM(CASE WHEN fh_from_type='3' AND fh_to_type='3' AND fh_form_type=9 THEN fh_value ELSE 0 END) AS shift_vault_drops
        FROM F_Transaction_Header WITH (NOLOCK)
        GROUP BY YEAR(sec_insert_date)
        ORDER BY yr
    """
}

out_path = "genius_forensic_audit_report.txt"
with engine.connect() as conn, open(out_path, "w", encoding="utf-8") as f:
    for name, sql in queries.items():
        df = pd.read_sql(text(sql), conn)
        if "itm_name_ar_encrypt" in df.columns:
            df["itm_name_ar"] = df["itm_name_ar_encrypt"].apply(decode_legacy_bidi_bytes)
            df = df.drop(columns=["itm_name_ar_encrypt"])
        f.write(f"\n=== {name} ===\n")
        f.write(df.to_string(index=False))
        f.write("\n")

print(f"Audit complete. Output written to {out_path}")