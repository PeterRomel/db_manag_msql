#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
====================================================================================
GENIUS (e-Plus) ERP - PHASE 1/2 READ-ONLY DIAGNOSTIC & RECONCILIATION PROBE
====================================================================================
Purpose: Empirically verify table semantics, unit conversions, vendor/customer
balance anomalies, shift cash math, sales/return reconciliation, and GL mappings.
Safety: 100% Read-Only queries using WITH (NOLOCK). Zero writes to SQL Server.
Output: genius_diagnostic_report.txt (UTF-8)
====================================================================================
"""

import os
import sys
import urllib.parse
from datetime import datetime
import pandas as pd
from sqlalchemy import create_engine, text

pd.set_option("display.max_columns", None)
pd.set_option("display.max_rows", 200)
pd.set_option("display.width", 220)
pd.set_option("display.max_colwidth", 80)

SERVER = os.getenv("GENIUS_DB_SERVER", "localhost,1433")
DATABASE = os.getenv("GENIUS_DB_NAME", "Genius")
USERNAME = os.getenv("GENIUS_DB_USER", "sa")
PASSWORD = os.getenv("GENIUS_DB_PASSWORD", "Emma@2015")

params = urllib.parse.quote_plus(
    f"DRIVER={{ODBC Driver 18 for SQL Server}};"
    f"SERVER={SERVER};"
    f"DATABASE={DATABASE};"
    f"UID={USERNAME};"
    f"PWD={PASSWORD};"
    f"TrustServerCertificate=yes;"
)
ENGINE = create_engine(f"mssql+pyodbc:///?odbc_connect={params}", pool_pre_ping=True)

REPORT_PATH = "genius_diagnostic_report.txt"
OUT_LINES = []


def log_section(title: str):
    bar = "=" * 95
    block = f"\n{bar}\n{title}\n{bar}"
    print(block)
    OUT_LINES.append(block)


def log_sub(title: str):
    block = f"\n--- {title} ---"
    print(block)
    OUT_LINES.append(block)


def decode_legacy_bidi_bytes(raw_bytes):
    if pd.isna(raw_bytes) or not raw_bytes:
        return ""
    try:
        raw_b = bytes(raw_bytes)
        n = len(raw_b)
        half = n // 2
        corrected = raw_b[:half][::-1] + raw_b[half:][::-1]
        return corrected.decode("windows-1256", errors="replace").strip()
    except Exception:
        return "Decoding Error"


def load_item_names() -> dict:
    try:
        df = pd.read_sql(
            "SELECT itm_id, itm_name_ar, itm_name_ar_encrypt FROM Item_Catalog WITH (NOLOCK)",
            ENGINE,
        )
        mapping = {}
        for _, r in df.iterrows():
            if pd.isna(r["itm_id"]):
                continue
            try:
                k = int(float(r["itm_id"]))
            except (ValueError, TypeError):
                continue
            nm = r["itm_name_ar"]
            if pd.isna(nm) or not str(nm).strip():
                nm = decode_legacy_bidi_bytes(r["itm_name_ar_encrypt"])
            mapping[k] = str(nm).strip()
        return mapping
    except Exception as e:
        print(f"Warning: could not load Item_Catalog names: {e}")
        return {}


def run_query(label: str, sql: str, item_cache: dict = None):
    log_sub(label)
    try:
        df = pd.read_sql(sql, ENGINE)
        if item_cache is not None and len(df) > 0:
            for col in ["itm_id", "Item_ID", "st_itm_id", "iqc_itm_id", "str_itm_id"]:
                if col in df.columns:
                    keys = pd.to_numeric(df[col], errors="coerce").fillna(-1).astype("int64")
                    df.insert(
                        df.columns.get_loc(col) + 1,
                        "Item_Name_Decrypted",
                        keys.map(item_cache).fillna(""),
                    )
                    break
        if df.empty:
            txt = "(0 rows returned)"
        else:
            txt = df.to_string(index=False)
        print(txt)
        OUT_LINES.append(txt)
        return df
    except Exception as e:
        err = f"[ERROR running '{label}']: {e}"
        print(err)
        OUT_LINES.append(err)
        return pd.DataFrame()


def main():
    header = (
        f"GENIUS ERP DIAGNOSTIC REPORT\n"
        f"Generated At: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}\n"
        f"Target: {SERVER} / DB: {DATABASE}"
    )
    print(header)
    OUT_LINES.append(header)

    with ENGINE.connect() as conn:
        conn.execute(text("SELECT 1"))

    item_cache = load_item_names()

    # ==============================================================================
    # PILLAR 1: TIMELINE, RESET BOUNDARY & LEGACY ARTIFACTS
    # ==============================================================================
    log_section("PILLAR 1: TIMELINE, DEC-2023 RESET BOUNDARY & LEGACY ARTIFACTS")

    run_query(
        "1.1 Core Transaction Date Ranges & Row Counts",
        """
        SELECT 'sales_trans_h' AS TableName, COUNT(*) AS Rows, MIN(sec_insert_date) AS MinDate, MAX(sec_insert_date) AS MaxDate FROM sales_trans_h WITH (NOLOCK)
        UNION ALL SELECT 'sales_return', COUNT(*), MIN(sec_insert_date), MAX(sec_insert_date) FROM sales_return WITH (NOLOCK)
        UNION ALL SELECT 'pur_trans_h', COUNT(*), MIN(sec_insert_date), MAX(sec_insert_date) FROM pur_trans_h WITH (NOLOCK)
        UNION ALL SELECT 'Item_back_h', COUNT(*), MIN(sec_insert_date), MAX(sec_insert_date) FROM Item_back_h WITH (NOLOCK)
        UNION ALL SELECT 'Stock_Open', COUNT(*), MIN(sec_insert_date), MAX(sec_insert_date) FROM Stock_Open WITH (NOLOCK)
        UNION ALL SELECT 'F_Transaction_Header', COUNT(*), MIN(sec_insert_date), MAX(sec_insert_date) FROM F_Transaction_Header WITH (NOLOCK)
        UNION ALL SELECT 'F_Auto_Doc_h', COUNT(*), MIN(sec_insert_date), MAX(sec_insert_date) FROM F_Auto_Doc_h WITH (NOLOCK)
        UNION ALL SELECT 'Shift_Changes', COUNT(*), MIN(sec_insert_date), MAX(sec_insert_date) FROM Shift_Changes WITH (NOLOCK)
        UNION ALL SELECT 'ICS_Month_Close', COUNT(*), MIN(sec_insert_date), MAX(sec_insert_date) FROM ICS_Month_Close WITH (NOLOCK)
        UNION ALL SELECT 'watch_qty_chng', COUNT(*), MIN(insert_dt), MAX(insert_dt) FROM watch_qty_chng WITH (NOLOCK)
        UNION ALL SELECT 'Shortage', COUNT(*), MIN(sec_insert_date), MAX(sec_insert_date) FROM Shortage WITH (NOLOCK)
        UNION ALL SELECT 'mon_sal', COUNT(*), MIN(sec_insert_date), MAX(sec_insert_date) FROM mon_sal WITH (NOLOCK)
        UNION ALL SELECT 'Other_Expenses', COUNT(*), MIN(sec_insert_date), MAX(sec_insert_date) FROM Other_Expenses WITH (NOLOCK)
        UNION ALL SELECT 'Item_Changes', COUNT(*), MIN(sec_insert_date), MAX(sec_insert_date) FROM Item_Changes WITH (NOLOCK)
        UNION ALL SELECT 'Store_Trans_Repeated_del', COUNT(*), MIN(sec_insert_date), MAX(sec_insert_date) FROM Store_Trans_Repeated_del WITH (NOLOCK);
        """,
    )

    run_query(
        "1.2 Legacy vs Active Check on mon_sal, Other_Expenses, Shortage, Store_Trans_Repeated_del",
        """
        SELECT 'mon_sal years' AS CheckItem, CAST(sal_year AS VARCHAR(20)) AS Val, COUNT(*) AS Cnt FROM mon_sal WITH (NOLOCK) GROUP BY sal_year
        UNION ALL
        SELECT 'Other_Expenses active', ISNULL(oe_active, 'NULL'), COUNT(*) FROM Other_Expenses WITH (NOLOCK) GROUP BY oe_active
        UNION ALL
        SELECT 'Shortage str_requested', CAST(str_requested AS VARCHAR(20)), COUNT(*) FROM Shortage WITH (NOLOCK) GROUP BY str_requested
        UNION ALL
        SELECT 'Store_Trans_Repeated_del stores', CAST(st_from_store AS VARCHAR(10)) + '->' + CAST(st_to_store AS VARCHAR(10)), COUNT(*) FROM Store_Trans_Repeated_del WITH (NOLOCK) GROUP BY st_from_store, st_to_store;
        """,
    )

    # ==============================================================================
    # PILLAR 2: PRODUCT CATALOG, _cat_disc, UNITS & TAXONOMY
    # ==============================================================================
    log_section("PILLAR 2: CATALOG HEALTH, _cat_disc, UNITS & CLINICAL TAXONOMY")

    run_query(
        "2.1 Item_Catalog Completeness & Configuration Flags",
        """
        SELECT 
            COUNT(*) AS Total_Items,
            SUM(CASE WHEN itm_active = '1' THEN 1 ELSE 0 END) AS Active_Items,
            SUM(CASE WHEN ISNULL(itm_srvc, 0) = 1 THEN 1 ELSE 0 END) AS Service_Items,
            SUM(CASE WHEN ISNULL(itm_freez, 0) = 1 THEN 1 ELSE 0 END) AS Fridge_Items,
            SUM(CASE WHEN ISNULL(itm_nopurreturn, 0) = 1 THEN 1 ELSE 0 END) AS NoPurReturn_Items,
            SUM(CASE WHEN ISNULL(itm_scientific_group_id, 0) > 0 THEN 1 ELSE 0 END) AS Has_Scientific_Group,
            SUM(CASE WHEN ISNULL(itm_request_limit, 0) > 0 THEN 1 ELSE 0 END) AS Has_Request_Limit,
            SUM(CASE WHEN ISNULL(itm_min_limit, 0) > 1 THEN 1 ELSE 0 END) AS Has_Custom_Min_Limit,
            SUM(CASE WHEN ISNULL(itm_unit1_unit2, 1) > 1 OR ISNULL(itm_unit1_unit3, 1) > 1 THEN 1 ELSE 0 END) AS Multi_Unit_Items,
            SUM(CASE WHEN ISNULL(itm_unit1_unit2, 0) = 0 OR ISNULL(itm_unit1_unit3, 0) = 0 THEN 1 ELSE 0 END) AS Zero_Unit_Factor_Items
        FROM Item_Catalog WITH (NOLOCK);
        """,
    )

    run_query(
        "2.2 Investigation of _cat_disc (138k rows)",
        """
        SELECT 
            COUNT(*) AS Total_Rows,
            COUNT(DISTINCT itm) AS Distinct_Itm,
            SUM(CASE WHEN ISNULL(disPer, 0) <> 0 THEN 1 ELSE 0 END) AS NonZero_DisPer,
            SUM(CASE WHEN ISNULL(disVal, 0) <> 0 THEN 1 ELSE 0 END) AS NonZero_DisVal,
            SUM(CASE WHEN Allowdis = 0 THEN 1 ELSE 0 END) AS Disallow_Discount_Rows,
            SUM(CASE WHEN Allowdis = 1 THEN 1 ELSE 0 END) AS Allow_Discount_Rows,
            MAX(disPer) AS Max_DisPer,
            MAX(disVal) AS Max_DisVal
        FROM _cat_disc WITH (NOLOCK);
        """,
    )

    run_query(
        "2.3 Top 15 Item_Usage_Causes Breakdown",
        """
        SELECT TOP 15
            iuc.iuc_uc_id AS UC_ID,
            uc.uc_name_ar AS Indication_Ar,
            COUNT(*) AS Item_Mappings
        FROM Item_Usage_Causes iuc WITH (NOLOCK)
        LEFT JOIN Usage_Causes uc WITH (NOLOCK) ON uc.uc_id = iuc.iuc_uc_id
        GROUP BY iuc.iuc_uc_id, uc.uc_name_ar
        ORDER BY Item_Mappings DESC;
        """,
    )

    # ==============================================================================
    # PILLAR 3: INVENTORY, STORE 47 VS 48, ICS_MONTH_CLOSE & STOCK RECONCILIATION
    # ==============================================================================
    log_section("PILLAR 3: INVENTORY (STORE 47 VS 48), BATCHES, TRANSFERS & MONTH CLOSE")

    run_query(
        "3.1 Live Item_Class_Store Breakdown by Store & Qty Sign (Owned 47 vs Consignment 48)",
        """
        SELECT 
            ics.sto_id,
            st.sto_name_ar,
            CASE WHEN ics.itm_qty > 0 THEN 'Positive' WHEN ics.itm_qty = 0 THEN 'Zero' ELSE 'Negative' END AS Qty_Bucket,
            COUNT(*) AS Batch_Rows,
            COUNT(DISTINCT ics.itm_id) AS Distinct_Items,
            CAST(SUM(ics.itm_qty) AS DECIMAL(18,2)) AS Sum_Qty,
            CAST(SUM(ics.itm_qty * ics.pharm_price) AS DECIMAL(18,2)) AS Cost_Val,
            CAST(SUM(ics.itm_qty * ics.sell_price) AS DECIMAL(18,2)) AS Retail_Val,
            SUM(CASE WHEN ics.itm_qty > 0 AND ics.ven_id = 0 THEN 1 ELSE 0 END) AS Pos_Batches_ICS_Ven0,
            SUM(CASE WHEN ics.itm_qty > 0 AND ics.ven_id = 0 AND ISNULL(ic.ven_id, 0) > 0 THEN 1 ELSE 0 END) AS Recoverable_From_ItemClass
        FROM Item_Class_Store ics WITH (NOLOCK)
        LEFT JOIN Store st WITH (NOLOCK) ON st.sto_id = ics.sto_id
        LEFT JOIN Item_Class ic WITH (NOLOCK) ON ic.c_id = ics.c_id AND ic.itm_id = ics.itm_id AND ic.stock_id = ics.sto_id
        GROUP BY ics.sto_id, st.sto_name_ar, CASE WHEN ics.itm_qty > 0 THEN 'Positive' WHEN ics.itm_qty = 0 THEN 'Zero' ELSE 'Negative' END
        ORDER BY ics.sto_id, Qty_Bucket;
        """,
    )

    run_query(
        "3.2 Expiry Health Breakdown for Positive Stock (Store 47 vs 48)",
        """
        SELECT 
            sto_id,
            CASE 
                WHEN itm_expiry_date IS NULL THEN 'No Expiry Date'
                WHEN itm_expiry_date < GETDATE() THEN '1. Already Expired'
                WHEN itm_expiry_date <= DATEADD(DAY, 30, GETDATE()) THEN '2. <= 30 Days'
                WHEN itm_expiry_date <= DATEADD(DAY, 90, GETDATE()) THEN '3. 31-90 Days'
                WHEN itm_expiry_date <= DATEADD(DAY, 180, GETDATE()) THEN '4. 91-180 Days'
                ELSE '5. > 180 Days'
            END AS Expiry_Window,
            COUNT(*) AS Batches,
            CAST(SUM(itm_qty * pharm_price) AS DECIMAL(18,2)) AS Cost_Value,
            CAST(SUM(itm_qty * sell_price) AS DECIMAL(18,2)) AS Retail_Value
        FROM Item_Class_Store WITH (NOLOCK)
        WHERE itm_qty > 0
        GROUP BY sto_id,
            CASE 
                WHEN itm_expiry_date IS NULL THEN 'No Expiry Date'
                WHEN itm_expiry_date < GETDATE() THEN '1. Already Expired'
                WHEN itm_expiry_date <= DATEADD(DAY, 30, GETDATE()) THEN '2. <= 30 Days'
                WHEN itm_expiry_date <= DATEADD(DAY, 90, GETDATE()) THEN '3. 31-90 Days'
                WHEN itm_expiry_date <= DATEADD(DAY, 180, GETDATE()) THEN '4. 91-180 Days'
                ELSE '5. > 180 Days'
            END
        ORDER BY sto_id, Expiry_Window;
        """,
    )

    run_query(
        "3.3 Item_Class_Store vs Native View v_ItemsTrans Reconciliation (Converted to Smallest Unit vs Boxes)",
        """
        WITH LiveSmallest AS (
            SELECT 
                ics.sto_id,
                CAST(SUM(ics.itm_qty) AS DECIMAL(18,2)) AS Live_Box_Qty,
                CAST(SUM(ics.itm_qty * ISNULL(NULLIF(ic.itm_unit1_unit3, 0), 1)) AS DECIMAL(18,2)) AS Live_Smallest_Qty
            FROM Item_Class_Store ics WITH (NOLOCK)
            JOIN Item_Catalog ic WITH (NOLOCK) ON ic.itm_id = ics.itm_id
            WHERE ics.sto_id IN (47, 48)
            GROUP BY ics.sto_id
        ),
        TransView AS (
            SELECT 
                t_sto_Id AS sto_id,
                CAST(SUM(t_qty) AS DECIMAL(18,2)) AS View_Sum_Qty
            FROM v_ItemsTrans
            GROUP BY t_sto_Id
        )
        SELECT 
            l.sto_id,
            l.Live_Box_Qty,
            l.Live_Smallest_Qty,
            t.View_Sum_Qty,
            CAST(l.Live_Smallest_Qty - t.View_Sum_Qty AS DECIMAL(18,2)) AS Diff_Smallest_Vs_View
        FROM LiveSmallest l
        LEFT JOIN TransView t ON t.sto_id = l.sto_id
        ORDER BY l.sto_id;
        """,
    )

    run_query(
        "3.4 Native View v_ItemsTrans Breakdown by Movement Type (t_id / t_text)",
        """
        SELECT 
            t_sto_Id AS sto_id,
            t_id,
            t_text,
            COUNT(*) AS Item_Count,
            CAST(SUM(t_qty) AS DECIMAL(18,2)) AS Total_Qty_In_Smallest_Unit
        FROM v_ItemsTrans
        GROUP BY t_sto_Id, t_id, t_text
        ORDER BY t_sto_Id, t_id;
        """,
    )

    run_query(
        "3.5 All Store_Trans & Store_Trans_h Rows (Check Unit Scaling & Consignment Transfers)",
        """
        SELECT 
            h.stnh_id, h.stnh_f_Sto_id, h.stnh_t_Sto_id, h.stnh_flag,
            h.stnh_tot_cost_value, h.stnh_tot_sell_value,
            d.st_id, d.st_itm_id, d.st_itm_quantity, d.st_itm_unit,
            d.st_f_itm_unit1_unit2, d.st_f_itm_unit1_unit3,
            d.st_itm_pharm_price, d.st_itm_cost, d.st_itm_sell,
            CAST(h.sec_insert_date AS DATE) AS Trans_Date
        FROM Store_Trans_h h WITH (NOLOCK)
        JOIN Store_Trans d WITH (NOLOCK) ON d.stnh_id = h.stnh_id AND d.st_from_store = h.stnh_f_Sto_id
        ORDER BY h.stnh_id, d.st_id;
        """,
        item_cache=item_cache,
    )

    run_query(
        "3.6 ICS_Month_Close Monthly Snapshot Trajectory",
        """
        SELECT 
            YEAR(sec_insert_date) AS Snap_Year,
            MONTH(sec_insert_date) AS Snap_Month,
            sto_id,
            COUNT(*) AS Batches,
            CAST(SUM(itm_qty * pharm_price) AS DECIMAL(18,2)) AS Cost_Val,
            CAST(SUM(itm_qty * sell_price) AS DECIMAL(18,2)) AS Retail_Val
        FROM ICS_Month_Close WITH (NOLOCK)
        GROUP BY YEAR(sec_insert_date), MONTH(sec_insert_date), sto_id
        ORDER BY Snap_Year DESC, Snap_Month DESC, sto_id;
        """,
    )

    run_query(
        "3.7 Item_Quantity_Changes (By Cause & Fractional vs Real) + Item_Changes (By Type)",
        """
        SELECT 
            ISNULL(dc.dc_name_ar, 'No Cause (' + CAST(ISNULL(iqc.iqc_dc_id, -1) AS VARCHAR(10)) + ')') AS Cause,
            COUNT(*) AS Rows,
            SUM(CASE WHEN ABS(iqc.iqc_new_quantity - iqc.iqc_old_quantity) <= 0.05 THEN 1 ELSE 0 END) AS Fractional_Dust_Rows,
            CAST(SUM(iqc.iqc_new_quantity - iqc.iqc_old_quantity) AS DECIMAL(18,2)) AS Net_Qty_Delta,
            CAST(SUM((iqc.iqc_new_quantity - iqc.iqc_old_quantity) * iqc.iqc_pharm_price) AS DECIMAL(18,2)) AS Net_Cost_Impact
        FROM Item_Quantity_Changes iqc WITH (NOLOCK)
        LEFT JOIN destroy_causes dc WITH (NOLOCK) ON dc.dc_id = iqc.iqc_dc_id
        GROUP BY ISNULL(dc.dc_name_ar, 'No Cause (' + CAST(ISNULL(iqc.iqc_dc_id, -1) AS VARCHAR(10)) + ')')
        ORDER BY Rows DESC;
        """,
    )

    run_query(
        "3.8 Item_Changes Repricing Summary by ich_type",
        """
        SELECT 
            ich_type,
            COUNT(*) AS Total_Rows,
            SUM(CASE WHEN ich_sell_price <> ich_sell_price_old THEN 1 ELSE 0 END) AS Price_Changed_Rows,
            SUM(CASE WHEN ISNULL(ich_qty, 0) > 0 AND ich_sell_price <> ich_sell_price_old THEN 1 ELSE 0 END) AS Price_Changed_With_Stock,
            CAST(SUM(CASE WHEN ISNULL(ich_qty, 0) > 0 THEN ich_qty * (ich_sell_price - ich_sell_price_old) ELSE 0 END) AS DECIMAL(18,2)) AS Retail_Reval_Gain,
            CAST(SUM(CASE WHEN ISNULL(ich_qty, 0) > 0 THEN ich_qty * (ich_pharm_price - ich_pharm_price_old) ELSE 0 END) AS DECIMAL(18,2)) AS Cost_Reval_Gain
        FROM Item_Changes WITH (NOLOCK)
        GROUP BY ich_type
        ORDER BY ich_type;
        """,
    )

    # ==============================================================================
    # PILLAR 4: SALES HEADER VS LINES, EXTRA EXPENSES, RETURNS & ITM_NEXIST
    # ==============================================================================
    log_section("PILLAR 4: SALES, EXTRA EXPENSES, RETURNS, EXCHANGES & ITM_NEXIST")

    run_query(
        "4.1 Sales Header Breakdown by sth_flag, bill_typ, sto_id",
        """
        SELECT 
            sth_flag,
            bill_typ,
            sto_id,
            COUNT(*) AS Bills,
            CAST(SUM(total_bill) AS DECIMAL(18,2)) AS Sum_Total_Bill,
            CAST(SUM(total_des_mon) AS DECIMAL(18,2)) AS Sum_Total_Des_Mon,
            CAST(SUM(total_bill - (total_bill_after_disc - ISNULL(sth_extra_expenses, 0))) AS DECIMAL(18,2)) AS True_Header_Discounts,
            CAST(SUM(ISNULL(sth_extra_expenses, 0)) AS DECIMAL(18,2)) AS Sum_Extra_Expenses,
            CAST(SUM(total_bill_after_disc) AS DECIMAL(18,2)) AS Sum_After_Disc,
            CAST(SUM(total_bill_net) AS DECIMAL(18,2)) AS Sum_Net,
            CAST(SUM(ISNULL(total_tax, 0)) AS DECIMAL(18,2)) AS Sum_Tax,
            CAST(SUM(ISNULL(fh_company_part, 0)) AS DECIMAL(18,2)) AS Sum_Company_Part,
            SUM(CASE WHEN ISNULL(fh_contract_id, 0) > 0 THEN 1 ELSE 0 END) AS With_Contract
        FROM sales_trans_h WITH (NOLOCK)
        GROUP BY sth_flag, bill_typ, sto_id
        ORDER BY Bills DESC;
        """,
    )

    run_query(
        "4.2 Header vs Line Items & Payments Mathematical Reconciliation",
        """
        WITH H AS (
            SELECT 
                COUNT(*) AS Bills,
                CAST(SUM(total_bill) AS DECIMAL(18,2)) AS H_Gross_Bill,
                CAST(SUM(ISNULL(sth_extra_expenses, 0)) AS DECIMAL(18,2)) AS H_Extra_Exp,
                CAST(SUM(total_bill_after_disc) AS DECIMAL(18,2)) AS H_After_Disc,
                CAST(SUM(total_bill_net) AS DECIMAL(18,2)) AS H_Net
            FROM sales_trans_h WITH (NOLOCK) WHERE sth_flag = 'C'
        ),
        D AS (
            SELECT 
                COUNT(*) AS Lines,
                CAST(SUM(d.qnty * d.itm_sell) AS DECIMAL(18,2)) AS D_Raw_Gross,
                CAST(SUM(((d.qnty * d.itm_sell * (1.0 - (ISNULL(d.itm_dis_per, 0)/100.0))) - ISNULL(d.itm_dis_mon, 0)) * (1.0 - (ISNULL(h.total_dis_per, 0)/100.0)) - ISNULL(h.total_des_mon * ((d.qnty * d.itm_sell) / NULLIF(h.total_bill, 0)), 0.0)) AS DECIMAL(18,2)) AS D_Net_Billed_Before_ExtraExp,
                CAST(SUM(d.qnty * d.itm_cost) AS DECIMAL(18,2)) AS D_Gross_COGS,
                CAST(SUM((d.qnty - ISNULL(d.itm_back, 0)) * d.itm_cost) AS DECIMAL(18,2)) AS D_Net_COGS,
                CAST(SUM(ISNULL(d.itm_back, 0) * d.itm_cost) AS DECIMAL(18,2)) AS D_Returned_COGS
            FROM sales_trans_d d WITH (NOLOCK)
            JOIN sales_trans_h h WITH (NOLOCK) ON h.sth_id = d.sth_id
            WHERE h.sth_flag = 'C'
        ),
        P AS (
            SELECT 
                CAST(SUM(stp_value) AS DECIMAL(18,2)) AS P_Total_Payments
            FROM sales_trans_payment WITH (NOLOCK)
        )
        SELECT * FROM H CROSS JOIN D CROSS JOIN P;
        """,
    )

    run_query(
        "4.3 Sales Payments Breakdown (stp_pt_id, stp_fcs_id)",
        """
        SELECT 
            stp.stp_pt_id,
            stp.stp_fcs_id,
            fcs.fcs_name_ar,
            COUNT(*) AS Payment_Rows,
            CAST(SUM(stp.stp_value) AS DECIMAL(18,2)) AS Total_Value
        FROM sales_trans_payment stp WITH (NOLOCK)
        LEFT JOIN F_Cash_Store fcs WITH (NOLOCK) ON fcs.fcs_id = stp.stp_fcs_id
        GROUP BY stp.stp_pt_id, stp.stp_fcs_id, fcs.fcs_name_ar
        ORDER BY Total_Value DESC;
        """,
    )

    run_query(
        "4.4 Returns & Exchanges Deep-Dive (sales_return vs sales_trans_d.itm_back vs sales_return_payment vs pth_sell_back)",
        """
        SELECT 'sales_return Summary' AS Source,
            COUNT(*) AS Rows,
            CAST(SUM(returned_items_value) AS DECIMAL(18,2)) AS Returned_Val,
            CAST(SUM(ISNULL(new_items_value, 0)) AS DECIMAL(18,2)) AS Exchange_New_Items_Val,
            CAST(SUM(ISNULL(sth_extra_expenses_back, 0)) AS DECIMAL(18,2)) AS Extra_Exp_Back,
            CAST(SUM(ISNULL(total_back_tax, 0)) AS DECIMAL(18,2)) AS Back_Tax,
            SUM(CASE WHEN ISNULL(new_items_value, 0) > 0 THEN 1 ELSE 0 END) AS Exchange_Events_Count
        FROM sales_return WITH (NOLOCK)
        UNION ALL
        SELECT 'sales_return_payment',
            COUNT(*),
            CAST(SUM(srp_value) AS DECIMAL(18,2)),
            0, 0, 0, 0
        FROM sales_return_payment WITH (NOLOCK)
        UNION ALL
        SELECT 'sales_trans_d (itm_back>0, discounted)',
            COUNT(*),
            CAST(SUM(((d.itm_back * d.itm_back_price * (1.0 - (ISNULL(d.itm_dis_per, 0)/100.0))) - ISNULL(d.itm_dis_mon, 0)) * (1.0 - (ISNULL(h.total_dis_per, 0)/100.0))) AS DECIMAL(18,2)),
            0, 0, 0, 0
        FROM sales_trans_d d WITH (NOLOCK)
        JOIN sales_trans_h h WITH (NOLOCK) ON h.sth_id = d.sth_id
        WHERE h.sth_flag = 'C' AND ISNULL(d.itm_back, 0) > 0
        UNION ALL
        SELECT 'sales_trans_d (std_issale_inreturn>0)',
            COUNT(*),
            CAST(SUM(d.qnty * d.itm_sell) AS DECIMAL(18,2)),
            0, 0, 0, 0
        FROM sales_trans_d d WITH (NOLOCK)
        WHERE ISNULL(d.std_issale_inreturn, 0) > 0
        UNION ALL
        SELECT 'pur_trans_h (pth_sell_back=1 General Return)',
            COUNT(*),
            CAST(SUM(total_bill) AS DECIMAL(18,2)),
            0, 0, 0, 0
        FROM pur_trans_h WITH (NOLOCK)
        WHERE ISNULL(pth_sell_back, 0) = 1;
        """,
    )

    run_query(
        "4.5 Check itm_nexist = 1, itm_srvc = 1, and sales_return_payment types",
        """
        SELECT 
            ISNULL(d.itm_nexist, 0) AS itm_nexist,
            ISNULL(ic.itm_srvc, 0) AS itm_srvc,
            COUNT(*) AS Lines,
            MIN(h.sec_insert_date) AS Min_Date,
            MAX(h.sec_insert_date) AS Max_Date,
            CAST(SUM((d.qnty - ISNULL(d.itm_back, 0)) * d.itm_sell) AS DECIMAL(18,2)) AS Gross_Line_Val,
            CAST(SUM((d.qnty - ISNULL(d.itm_back, 0)) * d.itm_cost) AS DECIMAL(18,2)) AS Line_COGS
        FROM sales_trans_d d WITH (NOLOCK)
        JOIN sales_trans_h h WITH (NOLOCK) ON h.sth_id = d.sth_id
        JOIN Item_Catalog ic WITH (NOLOCK) ON ic.itm_id = d.itm_id
        WHERE ISNULL(d.itm_nexist, 0) <> 0 OR ISNULL(ic.itm_srvc, 0) <> 0
        GROUP BY ISNULL(d.itm_nexist, 0), ISNULL(ic.itm_srvc, 0);
        """,
    )

    run_query(
        "4.6 Monthly Sales vs Return-Date Returns & COGS Check (Last 18 Months)",
        """
        WITH MS AS (
            SELECT YEAR(sec_insert_date) Yr, MONTH(sec_insert_date) Mo,
                COUNT(*) AS Bills,
                CAST(SUM(total_bill) AS DECIMAL(18,2)) AS Gross_Bill,
                CAST(SUM(total_bill_after_disc) AS DECIMAL(18,2)) AS Billed_Incl_ExtraExp,
                CAST(SUM(ISNULL(sth_extra_expenses, 0)) AS DECIMAL(18,2)) AS Extra_Exp
            FROM sales_trans_h WITH (NOLOCK) WHERE sth_flag = 'C'
            GROUP BY YEAR(sec_insert_date), MONTH(sec_insert_date)
        ),
        MR AS (
            SELECT YEAR(sec_insert_date) Yr, MONTH(sec_insert_date) Mo,
                CAST(SUM(returned_items_value) AS DECIMAL(18,2)) AS Ret_Val_In_Month,
                CAST(SUM(ISNULL(new_items_value, 0)) AS DECIMAL(18,2)) AS Exch_New_Val
            FROM sales_return WITH (NOLOCK)
            GROUP BY YEAR(sec_insert_date), MONTH(sec_insert_date)
        ),
        MC AS (
            SELECT YEAR(h.sec_insert_date) Yr, MONTH(h.sec_insert_date) Mo,
                CAST(SUM(d.qnty * d.itm_cost) AS DECIMAL(18,2)) AS Gross_COGS,
                CAST(SUM((d.qnty - ISNULL(d.itm_back, 0)) * d.itm_cost) AS DECIMAL(18,2)) AS Net_COGS_SaleMonth
            FROM sales_trans_d d WITH (NOLOCK)
            JOIN sales_trans_h h WITH (NOLOCK) ON h.sth_id = d.sth_id
            WHERE h.sth_flag = 'C'
            GROUP BY YEAR(h.sec_insert_date), MONTH(h.sec_insert_date)
        )
        SELECT TOP 18
            MS.Yr, MS.Mo, MS.Bills, MS.Gross_Bill, MS.Extra_Exp, MS.Billed_Incl_ExtraExp,
            ISNULL(MR.Ret_Val_In_Month, 0) AS Ret_Val_In_Month,
            ISNULL(MR.Exch_New_Val, 0) AS Exch_New_Val,
            CAST(MS.Billed_Incl_ExtraExp - ISNULL(MR.Ret_Val_In_Month, 0) AS DECIMAL(18,2)) AS Net_Rev_ReturnMonth,
            MC.Gross_COGS,
            MC.Net_COGS_SaleMonth
        FROM MS
        LEFT JOIN MR ON MR.Yr = MS.Yr AND MR.Mo = MS.Mo
        LEFT JOIN MC ON MC.Yr = MS.Yr AND MC.Mo = MS.Mo
        ORDER BY MS.Yr DESC, MS.Mo DESC;
        """,
    )

    # ==============================================================================
    # PILLAR 5: PROCUREMENT & THE NEGATIVE VENDOR BALANCE INVESTIGATION
    # ==============================================================================
    log_section("PILLAR 5: PROCUREMENT, VENDOR 157 & NEGATIVE VENDOR BALANCE FORENSICS")

    run_query(
        "5.1 pur_trans_h Breakdown by Store, Status, SellBack & Vendor 157",
        """
        SELECT 
            pth.sto_id,
            st.sto_name_ar,
            pth.bill_status,
            ISNULL(pth.pth_sell_back, 0) AS pth_sell_back,
            CASE WHEN pth.ven_id = 157 THEN '157_Gard' ELSE 'Commercial' END AS Vendor_Group,
            COUNT(*) AS Bills,
            CAST(SUM(pth.total_bill) AS DECIMAL(18,2)) AS Gross_Total,
            CAST(SUM(pth.total_after_back) AS DECIMAL(18,2)) AS Total_After_Back,
            CAST(SUM(pth.pth_paid) AS DECIMAL(18,2)) AS Pth_Paid
        FROM pur_trans_h pth WITH (NOLOCK)
        LEFT JOIN Store st WITH (NOLOCK) ON st.sto_id = pth.sto_id
        GROUP BY pth.sto_id, st.sto_name_ar, pth.bill_status, ISNULL(pth.pth_sell_back, 0),
                 CASE WHEN pth.ven_id = 157 THEN '157_Gard' ELSE 'Commercial' END
        ORDER BY Bills DESC;
        """,
    )

    run_query(
        "5.2 Item_Vendor Price vs Discount Structure Check (Does itm_pharm_price already include itm_disc1?)",
        """
        SELECT 
            COUNT(*) AS Total_Rows,
            MAX(itm_pricing_date) AS Max_Pricing_Date,
            MAX(last_price_update) AS Max_Last_Price_Update,
            SUM(CASE WHEN itm_disc1 > 0 THEN 1 ELSE 0 END) AS Rows_With_Disc1,
            SUM(CASE WHEN itm_disc2 > 0 OR itm_disc3 > 0 THEN 1 ELSE 0 END) AS Rows_With_Disc2_or_3,
            SUM(CASE WHEN itm_disc1 > 0 AND ABS(itm_pharm_price - (itm_sell_price * (1.0 - itm_disc1/100.0))) < 0.05 THEN 1 ELSE 0 END) AS Pharm_Equals_Sell_Minus_Disc1,
            SUM(CASE WHEN itm_disc1 > 0 AND ABS(itm_pharm_price - itm_sell_price) < 0.05 THEN 1 ELSE 0 END) AS Pharm_Equals_Sell_Ignoring_Disc1
        FROM Item_Vendor WITH (NOLOCK)
        WHERE itm_sell_price > 0;
        """,
    )

    run_query(
        "5.3 VENDOR BALANCE FORENSICS: Stored ven_current_credit vs v_VenTrans vs Raw Component Flows (Top 25 by ABS)",
        """
        WITH VT AS (
            SELECT 
                VenID,
                CAST(SUM(CASE WHEN Tr = 1 THEN TransValue ELSE 0 END) AS DECIMAL(18,2)) AS VT_Purchases,
                CAST(SUM(CASE WHEN Tr IN (2, 3) THEN TransValue ELSE 0 END) AS DECIMAL(18,2)) AS VT_Returns,
                CAST(SUM(CASE WHEN Tr IN (4, 5) THEN TransValue ELSE 0 END) AS DECIMAL(18,2)) AS VT_Cash_Net,
                CAST(SUM(CASE WHEN Tr IN (6, 7, 8, 9) THEN TransValue ELSE 0 END) AS DECIMAL(18,2)) AS VT_Papers_Net,
                CAST(SUM(CASE WHEN Tr IN (10, 11) THEN TransValue ELSE 0 END) AS DECIMAL(18,2)) AS VT_Notices_Net,
                CAST(SUM(TransValue) AS DECIMAL(18,2)) AS VT_Calculated_Balance
            FROM v_VenTrans
            GROUP BY VenID
        ),
        PurStoreSplit AS (
            SELECT 
                ven_id,
                CAST(SUM(CASE WHEN sto_id = 47 THEN total_after_back ELSE 0 END) AS DECIMAL(18,2)) AS Pur_Sto47,
                CAST(SUM(CASE WHEN sto_id = 48 THEN total_after_back ELSE 0 END) AS DECIMAL(18,2)) AS Pur_Sto48
            FROM pur_trans_h WITH (NOLOCK)
            WHERE bill_status <> 1 AND ISNULL(pth_sell_back, 0) = 0
            GROUP BY ven_id
        ),
        DirectPay AS (
            SELECT 
                CASE WHEN fh_to_type = '2' THEN fh_to_id ELSE fh_from_id END AS ven_id,
                CAST(SUM(CASE WHEN fh_to_type = '2' AND fh_trans_type = '1' THEN fh_value ELSE 0 END) AS DECIMAL(18,2)) AS Cash_Out_Paid,
                CAST(SUM(CASE WHEN fh_from_type = '2' AND fh_trans_type = '1' THEN fh_value ELSE 0 END) AS DECIMAL(18,2)) AS Cash_In_Recv,
                CAST(SUM(CASE WHEN fh_to_type = '2' AND fh_trans_type = '2' THEN fh_value ELSE 0 END) AS DECIMAL(18,2)) AS Papers_Out
            FROM F_Transaction_Header WITH (NOLOCK)
            WHERE fh_to_type = '2' OR fh_from_type = '2'
            GROUP BY CASE WHEN fh_to_type = '2' THEN fh_to_id ELSE fh_from_id END
        ),
        NoticesAll AS (
            SELECT 
                fn_who_id AS ven_id,
                CAST(SUM(CASE WHEN fn_type = '1' THEN fn_value ELSE -fn_value END) AS DECIMAL(18,2)) AS All_Notices_Net
            FROM F_Notices WITH (NOLOCK)
            WHERE fn_who_type = '1'
            GROUP BY fn_who_id
        )
        SELECT TOP 25
            v.ven_id,
            v.ven_name_ar,
            v.ven_parent_ven_id,
            CAST(v.ven_start_credit - v.ven_start_debit AS DECIMAL(18,2)) AS Start_Bal,
            v.ven_current_credit AS Stored_Credit,
            ISNULL(vt.VT_Calculated_Balance, 0) AS vVenTrans_Bal,
            CAST(v.ven_current_credit - ISNULL(vt.VT_Calculated_Balance, 0) AS DECIMAL(18,2)) AS Stored_Minus_View,
            ISNULL(p.Pur_Sto47, 0) AS Pur_47,
            ISNULL(p.Pur_48, 0) AS Pur_48,
            ISNULL(vt.VT_Returns, 0) AS Returns,
            ISNULL(dp.Cash_Out_Paid, 0) AS Cash_Paid,
            ISNULL(dp.Papers_Out, 0) AS Papers_Out,
            ISNULL(na.All_Notices_Net, 0) AS Notices_All
        FROM Vendor v WITH (NOLOCK)
        LEFT JOIN VT vt ON vt.VenID = v.ven_id
        LEFT JOIN PurStoreSplit p ON p.ven_id = v.ven_id
        LEFT JOIN DirectPay dp ON dp.ven_id = v.ven_id
        LEFT JOIN NoticesAll na ON na.ven_id = v.ven_id
        WHERE v.ven_current_credit <> 0 OR ISNULL(vt.VT_Calculated_Balance, 0) <> 0
        ORDER BY ABS(v.ven_current_credit) DESC;
        """,
    )

    run_query(
        "5.4 vendor_credit_chng Audit Summary & Top Unexplained/Negative Jumps",
        """
        SELECT 
            vc_operation,
            vc_prog_name,
            COUNT(*) AS Events,
            CAST(SUM(vc_new_credit - vc_old_credit) AS DECIMAL(18,2)) AS Net_Credit_Change,
            MIN(vc_insert_date) AS First_Event,
            MAX(vc_insert_date) AS Last_Event
        FROM vendor_credit_chng WITH (NOLOCK)
        GROUP BY vc_operation, vc_prog_name
        ORDER BY Events DESC;
        """,
    )

    run_query(
        "5.5 First 15 Events Where Top Negative Vendors (470, 492, 74, 595) Dropped Negative in vendor_credit_chng",
        """
        SELECT TOP 20
            vc.vc_id, vc.vc_cust_id AS ven_id, v.ven_name_ar,
            vc.vc_old_credit, vc.vc_new_credit,
            CAST(vc.vc_new_credit - vc.vc_old_credit AS DECIMAL(18,2)) AS Delta,
            vc.vc_operation, vc.vc_pc_name, vc.vc_insert_date
        FROM vendor_credit_chng vc WITH (NOLOCK)
        JOIN Vendor v WITH (NOLOCK) ON v.ven_id = vc.vc_cust_id
        WHERE vc.vc_cust_id IN (470, 492, 74, 595)
          AND vc.vc_old_credit >= 0 AND vc.vc_new_credit < 0
        ORDER BY vc.vc_id ASC;
        """,
    )

    run_query(
        "5.6 Check v_VenTrans Tr 6/7 Bug Impact (F_Transaction_Header_Ext records where fh_from_type <> '2')",
        """
        SELECT 
            fh.fh_from_type, fh.fh_to_type, fh.fh_trans_type, fhe.fhe_paper_status,
            COUNT(*) AS Rows,
            CAST(SUM(fh.fh_value) AS DECIMAL(18,2)) AS Total_Val
        FROM F_Transaction_Header_Ext fhe WITH (NOLOCK)
        JOIN F_Transaction_Header fh WITH (NOLOCK) ON fh.fh_id = fhe.fh_id
        GROUP BY fh.fh_from_type, fh.fh_to_type, fh.fh_trans_type, fhe.fhe_paper_status
        ORDER BY Rows DESC;
        """,
    )

    # ==============================================================================
    # PILLAR 6: ALL 89 CUSTOMERS, SERVICE ACCOUNTS (18,35,32,55) & TRUE AR AGING
    # ==============================================================================
    log_section("PILLAR 6: ALL CUSTOMERS, SERVICE ACCOUNTS (18, 35, 32, 55) & AR RECONCILIATION")

    run_query(
        "6.1 Customer Ledger Audit: All Non-Zero Customers vs v_CustTransClass",
        """
        WITH CT AS (
            SELECT t_cust_id, CAST(SUM(t_current_credit) AS DECIMAL(18,2)) AS View_Bal
            FROM v_CustTransClass
            GROUP BY t_cust_id
        )
        SELECT 
            c.cust_id,
            c.cust_code,
            c.cust_name_ar,
            c.cust_active,
            c.cust_parent,
            CAST(ISNULL(c.cust_start_debit, 0) - ISNULL(c.cust_start_credit, 0) AS DECIMAL(18,2)) AS Start_Bal,
            c.cust_current_credit AS Stored_Credit,
            ISNULL(ct.View_Bal, 0.00) AS View_Calculated_Credit,
            CAST(c.cust_current_credit - ISNULL(ct.View_Bal, 0.00) AS DECIMAL(18,2)) AS Stored_Minus_View,
            CAST(c.sec_update_date AS DATE) AS Last_Trigger_Update
        FROM Customer c WITH (NOLOCK)
        LEFT JOIN CT ct ON ct.t_cust_id = c.cust_id
        WHERE c.cust_current_credit <> 0 OR ISNULL(ct.View_Bal, 0) <> 0 OR c.cust_code IN ('18', '35', '32', '55')
        ORDER BY c.cust_current_credit DESC;
        """,
    )

    run_query(
        "6.2 Detailed Breakdown of Transactions on Pseudo-Customers (cust_code 18, 35, 32, 55)",
        """
        SELECT 
            c.cust_id,
            c.cust_code,
            c.cust_name_ar,
            v.TransType,
            COUNT(*) AS Trans_Count,
            CAST(SUM(v.TransValue) AS DECIMAL(18,2)) AS Net_TransValue,
            MIN(v.TransDate) AS First_Date,
            MAX(v.TransDate) AS Last_Date
        FROM Customer c WITH (NOLOCK)
        JOIN v_CustTrans v ON v.CustId = c.cust_id
        WHERE c.cust_code IN ('18', '35', '32', '55')
        GROUP BY c.cust_id, c.cust_code, c.cust_name_ar, v.TransType
        ORDER BY c.cust_code, v.TransType;
        """,
    )

    # ==============================================================================
    # PILLAR 7: POS SHIFTS, TREASURY, F_CASH_STORE & DOUBLE-ENTRY GL (F_AUTO_DOC)
    # ==============================================================================
    log_section("PILLAR 7: SHIFT CASH MATH, TREASURY CODES, F_CASH_STORE & GL TRIAL BALANCE")

    run_query(
        "7.1 Audit of ALL 2,020 Shifts in Shift_Changes (Cash Float vs Discrepancy Patterns)",
        """
        WITH ShiftCheck AS (
            SELECT 
                sc_id,
                sc_cashier_id,
                sec_insert_uid,
                sc_to_employee,
                sc_start_cash,
                sc_curr_cash,
                sc_act_cash,
                sc_trans_value,
                sc_curr_credit,
                sc_act_credit,
                sc_curr_post_pay,
                sc_act_post_pay,
                LEAD(sc_start_cash) OVER (ORDER BY sc_id) AS next_start_cash
            FROM Shift_Changes WITH (NOLOCK)
        )
        SELECT 
            COUNT(*) AS Total_Shifts,
            SUM(CASE WHEN ABS((sc_act_cash + sc_start_cash) - sc_curr_cash) < 0.05 THEN 1 ELSE 0 END) AS ActPlusStart_Equals_Curr,
            SUM(CASE WHEN ABS(sc_act_cash - sc_curr_cash) < 0.05 THEN 1 ELSE 0 END) AS Act_Equals_Curr_Directly,
            SUM(CASE WHEN ABS((sc_act_cash + sc_start_cash) - sc_curr_cash) >= 0.05 AND ABS(sc_act_cash - sc_curr_cash) >= 0.05 THEN 1 ELSE 0 END) AS True_Cash_Variances,
            CAST(SUM((sc_act_cash + sc_start_cash) - sc_curr_cash) AS DECIMAL(18,2)) AS Sum_ActPlusStart_Minus_Curr,
            CAST(SUM(sc_act_cash - sc_curr_cash) AS DECIMAL(18,2)) AS Sum_OldScript_Fake_Deficit,
            CAST(SUM(sc_act_credit - sc_curr_credit) AS DECIMAL(18,2)) AS Total_Visa_Variance,
            CAST(SUM(sc_act_post_pay - sc_curr_post_pay) AS DECIMAL(18,2)) AS Total_PostPay_Variance,
            SUM(CASE WHEN next_start_cash IS NOT NULL AND ABS((sc_curr_cash - sc_trans_value) - next_start_cash) < 0.05 THEN 1 ELSE 0 END) AS VaultDrop_Chains_To_NextStart
        FROM ShiftCheck;
        """,
    )

    run_query(
        "7.2 Sample of Shifts Where (sc_act_cash + sc_start_cash) <> sc_curr_cash (True Variances if any)",
        """
        SELECT TOP 20
            sc_id, sc_cashier_id, sec_insert_uid, sc_to_employee,
            sc_start_cash, sc_curr_cash, sc_act_cash, sc_trans_value,
            CAST((sc_act_cash + sc_start_cash) - sc_curr_cash AS DECIMAL(18,2)) AS Variance_If_Excl_Float,
            CAST(sc_act_cash - sc_curr_cash AS DECIMAL(18,2)) AS Variance_If_Incl_Float,
            sc_notes, sec_insert_date
        FROM Shift_Changes WITH (NOLOCK)
        WHERE ABS((sc_act_cash + sc_start_cash) - sc_curr_cash) >= 0.05
          AND ABS(sc_act_cash - sc_curr_cash) >= 0.05
        ORDER BY sc_id DESC;
        """,
    )

    run_query(
        "7.3 Shift_Changes_d Annual Cash Outflows & Inflows",
        """
        SELECT 
            YEAR(scd_start) AS Yr,
            COUNT(*) AS Shifts,
            CAST(SUM(scd_d_sales) AS DECIMAL(18,2)) AS Cash_Sales,
            CAST(SUM(scd_d_cashIn) AS DECIMAL(18,2)) AS Cash_In,
            CAST(SUM(scd_d_purReturn + scd_d_purReturnGen) AS DECIMAL(18,2)) AS Pur_Returns,
            CAST(SUM(scd_c_purchases) AS DECIMAL(18,2)) AS Drawer_Purchases,
            CAST(SUM(scd_c_salesReturn + scd_c_salesReturnGen) AS DECIMAL(18,2)) AS Drawer_Sales_Returns,
            CAST(SUM(scd_c_cashOut) AS DECIMAL(18,2)) AS Drawer_Cash_Out_Expenses,
            CAST(SUM(scd_o_salesVisa) AS DECIMAL(18,2)) AS Visa_Sales,
            CAST(SUM(scd_o_salesCredit) AS DECIMAL(18,2)) AS Credit_Sales
        FROM Shift_Changes_d WITH (NOLOCK)
        GROUP BY YEAR(scd_start)
        ORDER BY Yr DESC;
        """,
    )

    run_query(
        "7.4 F_Cash_Store Balances vs F_Transaction_Header Movement Breakdown",
        """
        SELECT 
            fcs_id, fcs_name_ar, fcs_type, fcs_active,
            fcs_start_debit, fcs_start_credit, fcs_current_balance, fcs_ac_id
        FROM F_Cash_Store WITH (NOLOCK)
        ORDER BY fcs_active DESC, fcs_id ASC;
        """,
    )

    run_query(
        "7.5 F_Transaction_Header Distinct Movement Patterns (fh_trans_type, fh_from_type, fh_to_type, fh_form_type)",
        """
        SELECT 
            fh_trans_type,
            fh_trans_type2,
            fh_from_type,
            fh_to_type,
            fh_form_type,
            COUNT(*) AS Tx_Count,
            CAST(SUM(fh_value) AS DECIMAL(18,2)) AS Total_Value,
            MIN(fh_notes) AS Sample_Note_1,
            MAX(fh_notes) AS Sample_Note_2
        FROM F_Transaction_Header WITH (NOLOCK)
        GROUP BY fh_trans_type, fh_trans_type2, fh_from_type, fh_to_type, fh_form_type
        ORDER BY Tx_Count DESC;
        """,
    )

    run_query(
        "7.6 F_Notices Complete Breakdown by fn_type, fn_who_type & Cause",
        """
        SELECT 
            fn.fn_type,
            fn.fn_who_type,
            fnc.fnc_name_ar AS Cause,
            COUNT(*) AS Rows,
            CAST(SUM(fn.fn_value) AS DECIMAL(18,2)) AS Total_Val
        FROM F_Notices fn WITH (NOLOCK)
        LEFT JOIN F_Notices_Causes fnc WITH (NOLOCK) ON fnc.fnc_id = fn.fn_cause_id
        GROUP BY fn.fn_type, fn.fn_who_type, fnc.fnc_name_ar
        ORDER BY Rows DESC;
        """,
    )

    run_query(
        "7.7 F_Auto_Doc_h Trigger Summary & F_Auto_Doc_d GL Trial Balance (Top Accounts)",
        """
        SELECT 
            fah_type,
            fah_form_text,
            fah_form_name,
            COUNT(*) AS Docs,
            CAST(SUM(fah_total_value) AS DECIMAL(18,2)) AS Total_Val
        FROM F_Auto_Doc_h WITH (NOLOCK)
        GROUP BY fah_type, fah_form_text, fah_form_name
        ORDER BY Docs DESC;
        """,
    )

    run_query(
        "7.8 F_Auto_Doc_d Account-Level Debits vs Credits (Complete GL Ledger Check)",
        """
        WITH Legs AS (
            SELECT fad_D_Account_id AS ac_id, fad_D_Account_name AS ac_name, fad_value AS debit_val, 0.0 AS credit_val
            FROM F_Auto_Doc_d WITH (NOLOCK)
            UNION ALL
            SELECT fad_C_Account_id AS ac_id, fad_C_Account_name AS ac_name, 0.0 AS debit_val, fad_value AS credit_val
            FROM F_Auto_Doc_d WITH (NOLOCK)
        )
        SELECT 
            l.ac_id,
            ISNULL(ac.ac_name_ar, l.ac_name) AS Account_Name,
            l.ac_name AS System_Account_Tag,
            COUNT(*) AS Posting_Legs,
            CAST(SUM(l.debit_val) AS DECIMAL(18,2)) AS Total_Debits,
            CAST(SUM(l.credit_val) AS DECIMAL(18,2)) AS Total_Credits,
            CAST(SUM(l.debit_val) - SUM(l.credit_val) AS DECIMAL(18,2)) AS Net_Balance
        FROM Legs l
        LEFT JOIN F_Account_Chart ac WITH (NOLOCK) ON ac.ac_id = l.ac_id
        GROUP BY l.ac_id, ISNULL(ac.ac_name_ar, l.ac_name), l.ac_name
        ORDER BY (SUM(l.debit_val) + SUM(l.credit_val)) DESC;
        """,
    )

    with open(REPORT_PATH, "w", encoding="utf-8") as f:
        f.write("\n".join(OUT_LINES))

    print(f"\n[DONE] Diagnostic report successfully written to: {os.path.abspath(REPORT_PATH)}")


if __name__ == "__main__":
    main()