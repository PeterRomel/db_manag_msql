#!/usr/bin/env python
# -*- coding: utf-8 -*-
import os, urllib.parse
import pandas as pd
from sqlalchemy import create_engine

params = urllib.parse.quote_plus(
    f"DRIVER={{ODBC Driver 18 for SQL Server}};"
    f"SERVER={os.getenv('GENIUS_DB_SERVER', 'localhost,1433')};"
    f"DATABASE={os.getenv('GENIUS_DB_NAME', 'Genius')};"
    f"UID={os.getenv('GENIUS_DB_USER', 'sa')};"
    f"PWD={os.getenv('GENIUS_DB_PASSWORD', 'Emma@2015')};TrustServerCertificate=yes;"
)
ENGINE = create_engine(f"mssql+pyodbc:///?odbc_connect={params}")

print("\n=== CHECK 1: Box-Normalized Stock Valuation (itm_qty / unit1_unit3) vs e-Plus 1,045,570.09 & 115,756.40 ===")
q1 = """
SELECT 
    ics.sto_id,
    COUNT(DISTINCT ics.itm_id) AS Items_In_Stock,
    CAST(SUM(ics.itm_qty / ISNULL(NULLIF(ic.itm_unit1_unit3, 0), 1)) AS DECIMAL(18,2)) AS True_Boxes_Qty,
    CAST(SUM((ics.itm_qty / ISNULL(NULLIF(ic.itm_unit1_unit3, 0), 1)) * ics.pharm_price) AS DECIMAL(18,2)) AS True_Batch_Cost_Val,
    CAST(SUM((ics.itm_qty / ISNULL(NULLIF(ic.itm_unit1_unit3, 0), 1)) * ics.sell_price) AS DECIMAL(18,2)) AS True_Batch_Retail_Val,
    CAST(SUM((ics.itm_qty / ISNULL(NULLIF(ic.itm_unit1_unit3, 0), 1)) * ic.itm_def_pharm_price) AS DECIMAL(18,2)) AS True_Def_Cost_Val,
    CAST(SUM((ics.itm_qty / ISNULL(NULLIF(ic.itm_unit1_unit3, 0), 1)) * ic.itm_def_sell_price) AS DECIMAL(18,2)) AS True_Def_Retail_Val
FROM Item_Class_Store ics WITH (NOLOCK)
JOIN Item_Catalog ic WITH (NOLOCK) ON ic.itm_id = ics.itm_id
WHERE ics.itm_qty > 0
GROUP BY ics.sto_id
ORDER BY ics.sto_id;
"""
print(pd.read_sql(q1, ENGINE).to_string(index=False))

print("\n=== CHECK 2: Sales Header vs Line Math on Returned vs Non-Returned Invoices + Cross-Month Returns ===")
q2 = """
WITH D_Agg AS (
    SELECT 
        d.sth_id,
        MAX(CASE WHEN ISNULL(d.itm_back, 0) > 0 THEN 1 ELSE 0 END) AS Has_Returns,
        SUM(d.qnty * d.itm_sell) AS Orig_Gross,
        SUM((d.qnty - ISNULL(d.itm_back, 0)) * d.itm_sell) AS Net_Gross_After_Back,
        SUM((((d.qnty - ISNULL(d.itm_back, 0)) * d.itm_sell * (1.0 - ISNULL(d.itm_dis_per, 0)/100.0)) - ISNULL(d.itm_dis_mon, 0)) * (1.0 - ISNULL(h.total_dis_per, 0)/100.0)) AS Net_Billed_After_Back_And_Disc
    FROM sales_trans_d d WITH (NOLOCK)
    JOIN sales_trans_h h WITH (NOLOCK) ON h.sth_id = d.sth_id
    WHERE h.sth_flag = 'C'
    GROUP BY d.sth_id
)
SELECT 
    a.Has_Returns,
    COUNT(*) AS Bills,
    CAST(SUM(h.total_bill) AS DECIMAL(18,2)) AS H_Total_Bill,
    CAST(SUM(h.total_bill_after_disc - ISNULL(h.sth_extra_expenses, 0)) AS DECIMAL(18,2)) AS H_Net_Excl_ExtraExp,
    CAST(SUM(a.Orig_Gross) AS DECIMAL(18,2)) AS D_Orig_Gross,
    CAST(SUM(a.Net_Gross_After_Back) AS DECIMAL(18,2)) AS D_Net_Gross_After_Back,
    CAST(SUM(a.Net_Billed_After_Back_And_Disc) AS DECIMAL(18,2)) AS D_Net_Billed_After_Back_And_Disc
FROM D_Agg a
JOIN sales_trans_h h WITH (NOLOCK) ON h.sth_id = a.sth_id
GROUP BY a.Has_Returns;
"""
print(pd.read_sql(q2, ENGINE).to_string(index=False))

print("\n=== CHECK 3: How Many Returns Occurred in a DIFFERENT Month Than Their Original Sale? ===")
q3 = """
SELECT 
    CASE WHEN YEAR(sr.sec_insert_date) = YEAR(h.sec_insert_date) AND MONTH(sr.sec_insert_date) = MONTH(h.sec_insert_date)
         THEN 'Same_Month_Return' ELSE 'Cross_Month_Return' END AS Timing,
    COUNT(*) AS Return_Docs,
    CAST(SUM(sr.returned_items_value) AS DECIMAL(18,2)) AS Returned_Value
FROM sales_return sr WITH (NOLOCK)
JOIN sales_trans_h h WITH (NOLOCK) ON h.sth_id = sr.sth_id
GROUP BY CASE WHEN YEAR(sr.sec_insert_date) = YEAR(h.sec_insert_date) AND MONTH(sr.sec_insert_date) = MONTH(h.sec_insert_date)
              THEN 'Same_Month_Return' ELSE 'Cross_Month_Return' END;
"""
print(pd.read_sql(q3, ENGINE).to_string(index=False))