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
    "1_gl_cogs_74_75_by_year_and_fah_type": """
        SELECT YEAR(h.sec_insert_date) AS yr, h.fah_type,
               SUM(CASE WHEN d.fad_D_Account_id IN (74, 75) THEN d.fad_value ELSE 0 END) AS debit_74_75,
               SUM(CASE WHEN d.fad_C_Account_id IN (74, 75) THEN d.fad_value ELSE 0 END) AS credit_74_75,
               SUM(CASE WHEN d.fad_D_Account_id IN (74, 75) THEN d.fad_value ELSE 0 END) -
               SUM(CASE WHEN d.fad_C_Account_id IN (74, 75) THEN d.fad_value ELSE 0 END) AS net_74_75
        FROM F_Auto_Doc_d d WITH (NOLOCK)
        JOIN F_Auto_Doc_h h WITH (NOLOCK) ON h.fah_id = d.fad_fah_id
        WHERE d.fad_D_Account_id IN (74, 75) OR d.fad_C_Account_id IN (74, 75)
        GROUP BY YEAR(h.sec_insert_date), h.fah_type
        ORDER BY yr, ABS(SUM(CASE WHEN d.fad_D_Account_id IN (74, 75) THEN d.fad_value ELSE 0 END) -
                         SUM(CASE WHEN d.fad_C_Account_id IN (74, 75) THEN d.fad_value ELSE 0 END)) DESC
    """,
    "2_real_batch_cost_fixed_returns_vs_avg_cost": """
        WITH pur_batch AS (
            SELECT pth.sto_id, ptd.itm_id, ptd.c_id,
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
                   ) AS net_pur_payable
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
        SELECT ics.sto_id,
               ISNULL(icl.active_flg, 'NO_IC') AS active_flg,
               COUNT(*) AS batches,
               SUM(ics.itm_qty / NULLIF(ISNULL(cat.itm_unit1_unit3, 1), 0)) AS boxes,
               SUM((ics.itm_qty / NULLIF(ISNULL(cat.itm_unit1_unit3, 1), 0)) * ics.pharm_price) AS avg_cost_val,
               SUM((ics.itm_qty / NULLIF(ISNULL(cat.itm_unit1_unit3, 1), 0)) *
                   CASE
                       WHEN ISNULL(icl.active_flg, 'A') = 'B' AND ob.open_pharm_price IS NOT NULL THEN ob.open_pharm_price
                       WHEN pb.net_pur_boxes > 0 THEN pb.net_pur_payable / pb.net_pur_boxes
                       WHEN ob.open_pharm_price IS NOT NULL THEN ob.open_pharm_price
                       ELSE ics.pharm_price
                   END
               ) AS real_cost_val
        FROM Item_Class_Store ics WITH (NOLOCK)
        JOIN Item_Catalog cat WITH (NOLOCK) ON cat.itm_id = ics.itm_id
        LEFT JOIN Item_Class icl WITH (NOLOCK) ON icl.c_id = ics.c_id AND icl.itm_id = ics.itm_id AND icl.stock_id = ics.sto_id
        LEFT JOIN pur_batch pb ON pb.sto_id = ics.sto_id AND pb.itm_id = ics.itm_id AND pb.c_id = ics.c_id
        LEFT JOIN open_batch ob ON ob.sto_id = ics.sto_id AND ob.itm_id = ics.itm_id AND ob.c_id = ics.c_id
        WHERE ics.itm_qty > 0
        GROUP BY ics.sto_id, ISNULL(icl.active_flg, 'NO_IC')
        ORDER BY ics.sto_id, active_flg
    """,
    "3_top15_real_vs_avg_cost_diffs_in_live_stock": """
        WITH pur_batch AS (
            SELECT pth.sto_id, ptd.itm_id, ptd.c_id,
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
                   ) AS net_pur_payable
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
        SELECT TOP 15 ics.sto_id, ics.itm_id, ics.c_id, cat.itm_name_ar_encrypt,
               ISNULL(icl.active_flg, 'NO_IC') AS active_flg,
               (ics.itm_qty / NULLIF(ISNULL(cat.itm_unit1_unit3, 1), 0)) AS boxes,
               ics.pharm_price AS avg_box_cost,
               CASE
                   WHEN ISNULL(icl.active_flg, 'A') = 'B' AND ob.open_pharm_price IS NOT NULL THEN ob.open_pharm_price
                   WHEN pb.net_pur_boxes > 0 THEN pb.net_pur_payable / pb.net_pur_boxes
                   WHEN ob.open_pharm_price IS NOT NULL THEN ob.open_pharm_price
                   ELSE ics.pharm_price
               END AS real_box_cost,
               ((ics.itm_qty / NULLIF(ISNULL(cat.itm_unit1_unit3, 1), 0)) *
                (CASE
                    WHEN ISNULL(icl.active_flg, 'A') = 'B' AND ob.open_pharm_price IS NOT NULL THEN ob.open_pharm_price
                    WHEN pb.net_pur_boxes > 0 THEN pb.net_pur_payable / pb.net_pur_boxes
                    WHEN ob.open_pharm_price IS NOT NULL THEN ob.open_pharm_price
                    ELSE ics.pharm_price
                 END - ics.pharm_price)) AS val_diff
        FROM Item_Class_Store ics WITH (NOLOCK)
        JOIN Item_Catalog cat WITH (NOLOCK) ON cat.itm_id = ics.itm_id
        LEFT JOIN Item_Class icl WITH (NOLOCK) ON icl.c_id = ics.c_id AND icl.itm_id = ics.itm_id AND icl.stock_id = ics.sto_id
        LEFT JOIN pur_batch pb ON pb.sto_id = ics.sto_id AND pb.itm_id = ics.itm_id AND pb.c_id = ics.c_id
        LEFT JOIN open_batch ob ON ob.sto_id = ics.sto_id AND ob.itm_id = ics.itm_id AND ob.c_id = ics.c_id
        WHERE ics.itm_qty > 0
        ORDER BY ABS((ics.itm_qty / NULLIF(ISNULL(cat.itm_unit1_unit3, 1), 0)) *
                 (CASE
                    WHEN ISNULL(icl.active_flg, 'A') = 'B' AND ob.open_pharm_price IS NOT NULL THEN ob.open_pharm_price
                    WHEN pb.net_pur_boxes > 0 THEN pb.net_pur_payable / pb.net_pur_boxes
                    WHEN ob.open_pharm_price IS NOT NULL THEN ob.open_pharm_price
                    ELSE ics.pharm_price
                  END - ics.pharm_price)) DESC
    """,
    "4_pseudo_vs_real_customer_cash_flows_by_year": """
        SELECT YEAR(h.sec_insert_date) AS yr,
               CASE WHEN c.cust_code IN ('18', '35', '32') THEN 'CLINICAL_SERVICE(18,35,32)'
                    WHEN c.cust_code IN ('55', '29', '31') THEN 'REGISTER_EMERGENCY(55,29,31)'
                    ELSE 'REAL_CUSTOMER'
               END AS bucket,
               SUM(CASE WHEN h.fh_from_type = '1' AND h.fh_to_type = '3' AND h.fh_form_type = 0 THEN h.fh_value ELSE 0 END) AS manual_cash_in,
               SUM(CASE WHEN h.fh_from_type = '3' AND h.fh_to_type = '1' AND h.fh_form_type = 0 THEN h.fh_value ELSE 0 END) AS manual_cash_out
        FROM F_Transaction_Header h WITH (NOLOCK)
        LEFT JOIN Customer c WITH (NOLOCK) ON c.cust_id = CASE WHEN h.fh_from_type = '1' THEN h.fh_from_id ELSE h.fh_to_id END
        WHERE (h.fh_from_type = '1' OR h.fh_to_type = '1') AND h.fh_form_type = 0
        GROUP BY YEAR(h.sec_insert_date),
                 CASE WHEN c.cust_code IN ('18', '35', '32') THEN 'CLINICAL_SERVICE(18,35,32)'
                      WHEN c.cust_code IN ('55', '29', '31') THEN 'REGISTER_EMERGENCY(55,29,31)'
                      ELSE 'REAL_CUSTOMER'
                 END
        ORDER BY yr, bucket
    """,
    "5_purchase_returns_and_vendor_notices_by_year": """
        WITH bill_ret AS (
            SELECT YEAR(d.sec_update_date) AS yr,
                   SUM(CASE WHEN (d.itm_back_qty - ISNULL(d.itm_back_bonus, 0)) < d.qnty OR ISNULL(d.bonus, 0) = 0
                            THEN ((d.itm_back_qty - ISNULL(d.itm_back_bonus, 0)) * (ISNULL(d.itm_back_pharm, 0) + ISNULL(d.itm_back_tax, 0)))
                                 + (ISNULL(d.itm_back_bonus, 0) * ISNULL(d.itm_back_tax, 0))
                            ELSE (d.qnty * (ISNULL(d.itm_back_pharm, 0) + ISNULL(d.itm_back_tax, 0)))
                                 + ((d.itm_back_qty - d.qnty) * ISNULL(d.itm_back_tax, 0))
                       END) AS pur_bill_ret_val
            FROM pur_trans_d d WITH (NOLOCK)
            JOIN pur_trans_h h WITH (NOLOCK) ON h.pth_id = d.pth_id
            WHERE d.itm_back > 0 AND h.bill_status <> 1
            GROUP BY YEAR(d.sec_update_date)
        ),
        gen_ret AS (
            SELECT YEAR(sec_insert_date) AS yr,
                   SUM(CASE WHEN ibh_sto_id = 47 THEN ibh_total_value ELSE 0 END) AS gen_pur_ret_47,
                   SUM(CASE WHEN ibh_sto_id = 48 THEN ibh_total_value ELSE 0 END) AS gen_pur_ret_48
            FROM Item_back_h WITH (NOLOCK)
            GROUP BY YEAR(sec_insert_date)
        ),
        ven_not AS (
            SELECT YEAR(sec_insert_date) AS yr,
                   SUM(CASE WHEN fn_type = '1' THEN fn_value ELSE 0 END) AS ven_credit_add_notices,
                   SUM(CASE WHEN fn_type = '2' THEN fn_value ELSE 0 END) AS ven_debit_disc_notices
            FROM F_Notices WITH (NOLOCK)
            WHERE fn_who_type = '1'
            GROUP BY YEAR(sec_insert_date)
        )
        SELECT COALESCE(b.yr, g.yr, v.yr) AS yr,
               ISNULL(b.pur_bill_ret_val, 0) AS pur_bill_ret_val,
               ISNULL(g.gen_pur_ret_47, 0) AS gen_pur_ret_47,
               ISNULL(g.gen_pur_ret_48, 0) AS gen_pur_ret_48,
               ISNULL(v.ven_credit_add_notices, 0) AS ven_credit_add_notices,
               ISNULL(v.ven_debit_disc_notices, 0) AS ven_debit_disc_notices
        FROM bill_ret b
        FULL OUTER JOIN gen_ret g ON g.yr = b.yr
        FULL OUTER JOIN ven_not v ON v.yr = COALESCE(b.yr, g.yr)
        ORDER BY yr
    """
}

out_path = "genius_reconcile_microcheck.txt"
with engine.connect() as conn, open(out_path, "w", encoding="utf-8") as f:
    for name, sql in queries.items():
        df = pd.read_sql(text(sql), conn)
        if "itm_name_ar_encrypt" in df.columns:
            df["itm_name_ar"] = df["itm_name_ar_encrypt"].apply(decode_legacy_bidi_bytes)
            df = df.drop(columns=["itm_name_ar_encrypt"])
        f.write(f"\n=== {name} ===\n")
        f.write(df.to_string(index=False))
        f.write("\n")

print(f"Done. Written to {out_path}")