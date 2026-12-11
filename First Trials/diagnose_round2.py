#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
GENIUS ERP - ROUND 2 TARGETED FORENSIC PROBE (READ-ONLY)
Resolves:
  1. Inventory 3.15M vs e-Plus 1.05M report & 642k/518M qty outliers
  2. Sales typo (8,010,871), extra_expenses > 500, and sales_trans_h vs sales_trans_d on returned bills
  3. Fixed Vendor Balance Forensics (5.3) + 470/492/74/595 + PharmaOverseas(38) check
  4. Shift_Changes (-63,826) outlier shifts
  5. Petty Cash Expenses (Other_Expenses + fh_to_type=5) & sales_return_payment split
"""

import os
import urllib.parse
import pandas as pd
from sqlalchemy import create_engine, text

pd.set_option("display.max_columns", None)
pd.set_option("display.width", 240)
pd.set_option("display.max_colwidth", 70)

SERVER = os.getenv("GENIUS_DB_SERVER", "localhost,1433")
DATABASE = os.getenv("GENIUS_DB_NAME", "Genius")
USERNAME = os.getenv("GENIUS_DB_USER", "sa")
PASSWORD = os.getenv("GENIUS_DB_PASSWORD", "Emma@2015")

params = urllib.parse.quote_plus(
    f"DRIVER={{ODBC Driver 18 for SQL Server}};SERVER={SERVER};DATABASE={DATABASE};"
    f"UID={USERNAME};PWD={PASSWORD};TrustServerCertificate=yes;"
)
ENGINE = create_engine(f"mssql+pyodbc:///?odbc_connect={params}", pool_pre_ping=True)

OUT = []


def decode_bidi(raw_bytes):
    if pd.isna(raw_bytes) or not raw_bytes:
        return ""
    try:
        b = bytes(raw_bytes)
        n = len(b) // 2
        return (b[:n][::-1] + b[n:][::-1]).decode("windows-1256", errors="replace").strip()
    except Exception:
        return ""


def load_names():
    df = pd.read_sql(
        "SELECT itm_id, itm_name_ar, itm_name_ar_encrypt FROM Item_Catalog WITH (NOLOCK)",
        ENGINE,
    )
    m = {}
    for _, r in df.iterrows():
        if pd.isna(r["itm_id"]):
            continue
        k = int(float(r["itm_id"]))
        nm = r["itm_name_ar"]
        m[k] = str(nm).strip() if pd.notna(nm) and str(nm).strip() else decode_bidi(r["itm_name_ar_encrypt"])
    return m


def q(title, sql, names=None):
    hdr = f"\n=== {title} ==="
    print(hdr)
    OUT.append(hdr)
    try:
        df = pd.read_sql(sql, ENGINE)
        if names is not None and not df.empty:
            for col in ["itm_id", "Item_ID"]:
                if col in df.columns:
                    keys = pd.to_numeric(df[col], errors="coerce").fillna(-1).astype("int64")
                    df.insert(df.columns.get_loc(col) + 1, "Item_Name", keys.map(names).fillna(""))
                    break
        txt = "(0 rows)" if df.empty else df.to_string(index=False)
        print(txt)
        OUT.append(txt)
    except Exception as e:
        err = f"[ERROR]: {e}"
        print(err)
        OUT.append(err)


def main():
    with ENGINE.connect() as c:
        c.execute(text("SELECT 1"))
    names = load_names()

    # 1. INVENTORY OUTLIERS & 3.15M VS 1.05M CHECK
    q("1A. Top 15 Items in Store 47 by Total Cost Value (Plus Def Price Check)", """
        SELECT TOP 15
            ics.itm_id, ic.itm_code, ic.itm_ismedicine, ic.itm_unit1_unit2, ic.itm_unit1_unit3,
            CAST(SUM(ics.itm_qty) AS DECIMAL(18,2)) AS Sum_Qty,
            CAST(AVG(ics.pharm_price) AS DECIMAL(18,2)) AS Avg_Batch_Cost,
            CAST(MAX(ic.itm_def_pharm_price) AS DECIMAL(18,2)) AS Def_Pharm_Price,
            CAST(SUM(ics.itm_qty * ics.pharm_price) AS DECIMAL(18,2)) AS Batch_Cost_Val,
            CAST(SUM(ics.itm_qty * ic.itm_def_pharm_price) AS DECIMAL(18,2)) AS Def_Cost_Val,
            CAST(SUM(ics.itm_qty * ics.sell_price) AS DECIMAL(18,2)) AS Batch_Retail_Val
        FROM Item_Class_Store ics WITH (NOLOCK)
        JOIN Item_Catalog ic WITH (NOLOCK) ON ic.itm_id = ics.itm_id
        WHERE ics.sto_id = 47 AND ics.itm_qty > 0
        GROUP BY ics.itm_id, ic.itm_code, ic.itm_ismedicine, ic.itm_unit1_unit2, ic.itm_unit1_unit3
        ORDER BY Batch_Cost_Val DESC;
    """, names)

    q("1B. Top 10 Items in Store 47 by Sum_Qty (Why 642k Boxes & 518M Smallest?)", """
        SELECT TOP 10
            ics.itm_id, ic.itm_code, ic.itm_ismedicine, ic.itm_unit1_unit2, ic.itm_unit1_unit3,
            CAST(SUM(ics.itm_qty) AS DECIMAL(18,2)) AS Sum_Qty,
            CAST(SUM(ics.itm_qty * ISNULL(NULLIF(ic.itm_unit1_unit3,0),1)) AS DECIMAL(18,2)) AS Smallest_Qty,
            CAST(SUM(ics.itm_qty * ics.pharm_price) AS DECIMAL(18,2)) AS Cost_Val,
            CAST(SUM(ics.itm_qty * ics.sell_price) AS DECIMAL(18,2)) AS Retail_Val
        FROM Item_Class_Store ics WITH (NOLOCK)
        JOIN Item_Catalog ic WITH (NOLOCK) ON ic.itm_id = ics.itm_id
        WHERE ics.sto_id = 47 AND ics.itm_qty > 0
        GROUP BY ics.itm_id, ic.itm_code, ic.itm_ismedicine, ic.itm_unit1_unit2, ic.itm_unit1_unit3
        ORDER BY Sum_Qty DESC;
    """, names)

    q("1C. Store 47 & 48 Valuation Split by itm_ismedicine, itm_active & Null/Expired", """
        SELECT 
            ics.sto_id,
            ic.itm_ismedicine,
            ic.itm_active,
            CASE WHEN ics.itm_expiry_date < GETDATE() THEN 'Expired' ELSE 'Valid/NullExp' END AS ExpState,
            COUNT(DISTINCT ics.itm_id) AS Items,
            CAST(SUM(ics.itm_qty * ics.pharm_price) AS DECIMAL(18,2)) AS Batch_Cost_Val,
            CAST(SUM(ics.itm_qty * ics.sell_price) AS DECIMAL(18,2)) AS Batch_Retail_Val,
            CAST(SUM(ics.itm_qty * ic.itm_def_pharm_price) AS DECIMAL(18,2)) AS Def_Cost_Val,
            CAST(SUM(ics.itm_qty * ic.itm_def_sell_price) AS DECIMAL(18,2)) AS Def_Retail_Val
        FROM Item_Class_Store ics WITH (NOLOCK)
        JOIN Item_Catalog ic WITH (NOLOCK) ON ic.itm_id = ics.itm_id
        WHERE ics.itm_qty > 0
        GROUP BY ics.sto_id, ic.itm_ismedicine, ic.itm_active,
                 CASE WHEN ics.itm_expiry_date < GETDATE() THEN 'Expired' ELSE 'Valid/NullExp' END
        ORDER BY ics.sto_id, Batch_Cost_Val DESC;
    """)

    # 2. SALES ANOMALIES, EXTRA EXPENSES & RETURNED INVOICE HEADER MATH
    q("2A. Sales Invoices with sth_extra_expenses > 100 (Catching Typos)", """
        SELECT TOP 20
            sth_id, sto_id, bill_typ, cust_id, sec_insert_date,
            total_bill, total_des_mon, sth_extra_expenses, total_bill_after_disc, total_bill_net, sth_notice
        FROM sales_trans_h WITH (NOLOCK)
        WHERE sth_extra_expenses > 100
        ORDER BY sth_extra_expenses DESC;
    """)

    q("2B. Header vs Line Math on Invoices WITH Returns vs WITHOUT Returns", """
        SELECT 
            CASE WHEN EXISTS (SELECT 1 FROM sales_trans_d d2 WITH (NOLOCK) WHERE d2.sth_id = h.sth_id AND ISNULL(d2.itm_back,0) > 0)
                 THEN 'Has_Returns' ELSE 'No_Returns' END AS Return_Bucket,
            COUNT(DISTINCT h.sth_id) AS Bills,
            CAST(SUM(h.total_bill) AS DECIMAL(18,2)) AS H_Total_Bill,
            CAST(SUM(h.total_bill_after_disc - ISNULL(h.sth_extra_expenses,0)) AS DECIMAL(18,2)) AS H_Net_Excl_ExtraExp,
            CAST(SUM(d_agg.Orig_Gross) AS DECIMAL(18,2)) AS D_Orig_Gross,
            CAST(SUM(d_agg.Net_Gross_After_Back) AS DECIMAL(18,2)) AS D_Net_Gross_After_Back,
            CAST(SUM(d_agg.Net_Billed_After_Back_And_Disc) AS DECIMAL(18,2)) AS D_Net_Billed_After_Back_And_Disc
        FROM sales_trans_h h WITH (NOLOCK)
        JOIN (
            SELECT d.sth_id,
                SUM(d.qnty * d.itm_sell) AS Orig_Gross,
                SUM((d.qnty - ISNULL(d.itm_back,0)) * d.itm_sell) AS Net_Gross_After_Back,
                SUM((((d.qnty - ISNULL(d.itm_back,0)) * d.itm_sell * (1.0 - ISNULL(d.itm_dis_per,0)/100.0)) - ISNULL(d.itm_dis_mon,0)) * (1.0 - ISNULL(h2.total_dis_per,0)/100.0)) AS Net_Billed_After_Back_And_Disc
            FROM sales_trans_d d WITH (NOLOCK)
            JOIN sales_trans_h h2 WITH (NOLOCK) ON h2.sth_id = d.sth_id
            GROUP BY d.sth_id
        ) d_agg ON d_agg.sth_id = h.sth_id
        WHERE h.sth_flag = 'C'
        GROUP BY CASE WHEN EXISTS (SELECT 1 FROM sales_trans_d d2 WITH (NOLOCK) WHERE d2.sth_id = h.sth_id AND ISNULL(d2.itm_back,0) > 0)
                      THEN 'Has_Returns' ELSE 'No_Returns' END;
    """)

    q("2C. sales_return_payment Breakdown (srp_sr_type, srp_pt_id, srp_fcs_id)", """
        SELECT srp_sr_type, srp_pt_id, srp_fcs_id, COUNT(*) AS Rows, CAST(SUM(srp_value) AS DECIMAL(18,2)) AS Total_Val
        FROM sales_return_payment WITH (NOLOCK)
        GROUP BY srp_sr_type, srp_pt_id, srp_fcs_id
        ORDER BY Total_Val ASC;
    """)

    # 3. FIXED VENDOR BALANCE FORENSICS (5.3)
    q("3A. VENDOR BALANCE FORENSICS (Fixed): Top 25 by ABS(Stored Credit)", """
        WITH VT AS (
            SELECT VenID,
                CAST(SUM(CASE WHEN Tr = 1 THEN TransValue ELSE 0 END) AS DECIMAL(18,2)) AS VT_Pur,
                CAST(SUM(CASE WHEN Tr IN (2, 3) THEN TransValue ELSE 0 END) AS DECIMAL(18,2)) AS VT_Ret,
                CAST(SUM(CASE WHEN Tr IN (4, 5) THEN TransValue ELSE 0 END) AS DECIMAL(18,2)) AS VT_Cash,
                CAST(SUM(CASE WHEN Tr IN (6, 7, 8, 9) THEN TransValue ELSE 0 END) AS DECIMAL(18,2)) AS VT_Papers,
                CAST(SUM(CASE WHEN Tr IN (10, 11) THEN TransValue ELSE 0 END) AS DECIMAL(18,2)) AS VT_Notices,
                CAST(SUM(TransValue) AS DECIMAL(18,2)) AS VT_Bal
            FROM v_VenTrans GROUP BY VenID
        ),
        PurSplit AS (
            SELECT ven_id,
                CAST(SUM(CASE WHEN sto_id = 47 THEN total_after_back ELSE 0 END) AS DECIMAL(18,2)) AS Pur_47,
                CAST(SUM(CASE WHEN sto_id = 48 THEN total_after_back ELSE 0 END) AS DECIMAL(18,2)) AS Pur_48
            FROM pur_trans_h WITH (NOLOCK)
            WHERE bill_status <> 1 AND ISNULL(pth_sell_back, 0) = 0
            GROUP BY ven_id
        ),
        NoticesAll AS (
            SELECT fn_who_id AS ven_id,
                CAST(SUM(CASE WHEN fn_type = '1' THEN fn_value ELSE -fn_value END) AS DECIMAL(18,2)) AS All_Notices
            FROM F_Notices WITH (NOLOCK) WHERE fn_who_type = '1'
            GROUP BY fn_who_id
        )
        SELECT TOP 25
            v.ven_id, v.ven_name_ar, v.ven_parent_ven_id,
            CAST(v.ven_start_credit - v.ven_start_debit AS DECIMAL(18,2)) AS Start_Bal,
            v.ven_current_credit AS Stored_Credit,
            ISNULL(vt.VT_Bal, 0) AS vVenTrans_Bal,
            CAST(v.ven_current_credit - ISNULL(vt.VT_Bal, 0) AS DECIMAL(18,2)) AS Diff,
            ISNULL(p.Pur_47, 0) AS Pur_47,
            ISNULL(p.Pur_48, 0) AS Pur_48,
            ISNULL(vt.VT_Ret, 0) AS Ret,
            ISNULL(vt.VT_Cash, 0) AS Cash_Net,
            ISNULL(vt.VT_Papers, 0) AS Papers_Net,
            ISNULL(na.All_Notices, 0) AS Notices_All
        FROM Vendor v WITH (NOLOCK)
        LEFT JOIN VT vt ON vt.VenID = v.ven_id
        LEFT JOIN PurSplit p ON p.ven_id = v.ven_id
        LEFT JOIN NoticesAll na ON na.ven_id = v.ven_id
        WHERE v.ven_current_credit <> 0 OR ISNULL(vt.VT_Bal, 0) <> 0
        ORDER BY ABS(v.ven_current_credit) DESC;
    """)

    q("3B. Check Vendor 38 (PharmaOverseas), 29 (IbnSina), 48 (ElMasriya), 470 (2M), 492 (Malik), 74 (UCP), 595 (SanPeter) Parent Links & Cash-Purchase Bills", """
        SELECT 
            v.ven_id, v.ven_name_ar, v.ven_parent_ven_id,
            p.pur_typ, p.sto_id,
            COUNT(*) AS Bills,
            CAST(SUM(p.total_after_back) AS DECIMAL(18,2)) AS Net_Pur
        FROM Vendor v WITH (NOLOCK)
        LEFT JOIN pur_trans_h p WITH (NOLOCK) ON p.ven_id = v.ven_id AND p.bill_status <> 1 AND ISNULL(p.pth_sell_back, 0) = 0
        WHERE v.ven_id IN (29, 38, 48, 74, 470, 492, 595, 385)
        GROUP BY v.ven_id, v.ven_name_ar, v.ven_parent_ven_id, p.pur_typ, p.sto_id
        ORDER BY v.ven_id, p.pur_typ, p.sto_id;
    """)

    # 4. SHIFT_CHANGES OUTLIERS (-63,826)
    q("4. Top 15 Largest Shift Cash Discrepancies in Shift_Changes", """
        SELECT TOP 15
            sc_id, sec_insert_uid, sc_to_employee,
            sc_start_cash, sc_curr_cash, sc_act_cash, sc_trans_value,
            CAST((sc_act_cash + sc_start_cash) - sc_curr_cash AS DECIMAL(18,2)) AS Var_Excl_Float,
            CAST(sc_act_cash - sc_curr_cash AS DECIMAL(18,2)) AS Var_Incl_Float,
            sc_notes, sec_insert_date
        FROM Shift_Changes WITH (NOLOCK)
        ORDER BY ABS((sc_act_cash + sc_start_cash) - sc_curr_cash) DESC;
    """)

    # 5. ACTIVE OTHER_EXPENSES & F_TRANSACTION_HEADER NON-SALES CATEGORIES
    q("5A. Active Other_Expenses & Total GL Posting per Expense Account", """
        SELECT oe.oe_id, oe.oe_code, oe.oe_name_ar, oe.oe_active, oe.oe_ac_id,
            ISNULL(SUM(fad.fad_value), 0) AS Total_GL_Debits
        FROM Other_Expenses oe WITH (NOLOCK)
        LEFT JOIN F_Auto_Doc_d fad WITH (NOLOCK) ON fad.fad_D_Account_id = oe.oe_ac_id
        WHERE oe.oe_active = '1' OR fad.fad_D_Account_id IS NOT NULL
        GROUP BY oe.oe_id, oe.oe_code, oe.oe_name_ar, oe.oe_active, oe.oe_ac_id
        ORDER BY Total_GL_Debits DESC;
    """)

    q("5B. Sample F_Transaction_Header where fh_to_type = '5' (Expenses/Accounts) & fh_from_type='1', fh_form_type=0 (Cash In)", """
        SELECT TOP 15 fh_id, fh_trans_type, fh_from_type, fh_from_id, fh_to_type, fh_to_id, fh_value, fh_notes, fh_actual_date
        FROM F_Transaction_Header WITH (NOLOCK)
        WHERE fh_to_type = '5'
        ORDER BY fh_id DESC;
    """)

    with open("genius_round2_report.txt", "w", encoding="utf-8") as f:
        f.write("\n".join(OUT))
    print("\n[DONE] Saved to genius_round2_report.txt")


if __name__ == "__main__":
    main()