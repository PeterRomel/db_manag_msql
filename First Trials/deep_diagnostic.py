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

queries = {
    "1_all_populated_tables": """
        SELECT t.name AS table_name, SUM(p.rows) AS row_count
        FROM sys.tables t WITH (NOLOCK)
        JOIN sys.partitions p WITH (NOLOCK) ON t.object_id = p.object_id AND p.index_id IN (0, 1)
        GROUP BY t.name
        HAVING SUM(p.rows) > 0
        ORDER BY row_count DESC, t.name;
    """,
    "2_indexes_on_core_tables": """
        SELECT OBJECT_NAME(i.object_id) AS table_name, i.name AS index_name, i.type_desc, i.is_unique,
               STRING_AGG(c.name, ', ') WITHIN GROUP (ORDER BY ic.key_ordinal) AS key_columns
        FROM sys.indexes i WITH (NOLOCK)
        JOIN sys.index_columns ic WITH (NOLOCK) ON i.object_id = ic.object_id AND i.index_id = ic.index_id AND ic.is_included_column = 0
        JOIN sys.columns c WITH (NOLOCK) ON ic.object_id = c.object_id AND ic.column_id = c.column_id
        WHERE OBJECTPROPERTY(i.object_id, 'IsUserTable') = 1 AND i.type > 0
        GROUP BY OBJECT_NAME(i.object_id), i.name, i.type_desc, i.is_unique
        ORDER BY table_name, i.index_id;
    """,
    "3_stored_procedures": """
        SELECT OBJECT_NAME(object_id) AS proc_name, definition
        FROM sys.sql_modules WITH (NOLOCK)
        WHERE OBJECTPROPERTY(object_id, 'IsProcedure') = 1;
    """,
    "4_clock_and_system_settings": """
        SELECT GETDATE() AS sql_now,
               (SELECT MIN(sec_insert_date) FROM sales_trans_h WITH (NOLOCK)) AS min_sale,
               (SELECT MAX(sec_insert_date) FROM sales_trans_h WITH (NOLOCK)) AS max_sale,
               (SELECT MAX(sec_insert_date) FROM pur_trans_h WITH (NOLOCK)) AS max_pur,
               (SELECT MAX(sec_insert_date) FROM ICS_Month_Close WITH (NOLOCK)) AS max_ics_close;
        SELECT rec_name, ret_days_No, edit_ven_credit, edit_cust_credit, return_freeze,
               stock_avg_cost, stock_avg_cost_all_internal, pur_extra_disc_update_stock,
               prevent_expired_sales, last_maintain_dt, last_month_close_dt, fin_cost_center,
               has_replication, Latestversion
        FROM Sys_setting WITH (NOLOCK);
        SELECT * FROM sys_params WITH (NOLOCK);
        SELECT ss_id, ss_months_before_expiry, ss_def_sell_sto, ss_def_pur_sto,
               ss_def_pur_bonus_save, ss_chk_expire_on_pur, ss_pur_tax_calc, ss_pend_affect_stk
        FROM s_sto WITH (NOLOCK);
    """,
    "5_accounting_brain": """
        SELECT s.acs_id, s.acs_code, s.acs_name_ar, s.acs_name_en, s.acs_ac_id,
               c.ac_code, c.ac_name_ar, c.ac_type
        FROM F_Account_Settings s WITH (NOLOCK)
        LEFT JOIN F_Account_Chart c WITH (NOLOCK) ON c.ac_id = s.acs_ac_id
        ORDER BY s.acs_id;

        SELECT ac_id, ac_code, ac_name_ar, ac_parent, ac_type, ac_type_id,
               open_amount, ac_start_credit, ac_start_debit
        FROM F_Account_Chart WITH (NOLOCK)
        ORDER BY ac_code, ac_id;

        SELECT fah_type, fah_form_name, fah_form_text, fah_starting_doc, fah_manual_doc,
               COUNT(*) AS doc_count, SUM(fah_total_value) AS total_val
        FROM F_Auto_Doc_h WITH (NOLOCK)
        GROUP BY fah_type, fah_form_name, fah_form_text, fah_starting_doc, fah_manual_doc
        ORDER BY doc_count DESC;
    """,
    "6_live_flags_and_enums": """
        SELECT sth_flag, bill_typ, sth_back, sth_return_payment, sth_deliv_closed,
               COUNT(*) AS cnt, SUM(total_bill_after_disc) AS val
        FROM sales_trans_h WITH (NOLOCK)
        GROUP BY sth_flag, bill_typ, sth_back, sth_return_payment, sth_deliv_closed
        ORDER BY cnt DESC;

        SELECT pur_typ, bill_status, pth_sell_back, p_other_expenses_cost, pth_return_payment,
               COUNT(*) AS cnt, SUM(total_after_back) AS val
        FROM pur_trans_h WITH (NOLOCK)
        GROUP BY pur_typ, bill_status, pth_sell_back, p_other_expenses_cost, pth_return_payment
        ORDER BY cnt DESC;

        SELECT fh_trans_type, fh_trans_type2, fh_form_type, fh_from_type, fh_to_type,
               COUNT(*) AS cnt, SUM(fh_value) AS val
        FROM F_Transaction_Header WITH (NOLOCK)
        GROUP BY fh_trans_type, fh_trans_type2, fh_form_type, fh_from_type, fh_to_type
        ORDER BY cnt DESC;

        SELECT fhe_paper_type, fhe_paper_status, fhe_start, COUNT(*) AS cnt
        FROM F_Transaction_Header_Ext WITH (NOLOCK)
        GROUP BY fhe_paper_type, fhe_paper_status, fhe_start;

        SELECT stnh_flag, stnh_f_Sto_id, stnh_t_Sto_id, COUNT(*) AS cnt, SUM(stnh_tot_cost_value) AS cost_val
        FROM Store_Trans_h WITH (NOLOCK)
        GROUP BY stnh_flag, stnh_f_Sto_id, stnh_t_Sto_id;

        SELECT fn_type, fn_who_type, fn_cause_id, COUNT(*) AS cnt, SUM(fn_value) AS val
        FROM F_Notices WITH (NOLOCK)
        GROUP BY fn_type, fn_who_type, fn_cause_id
        ORDER BY cnt DESC;
    """,
    "7_staff_and_forensics": """
        SELECT e.e_id, e.e_Name, j.j_name_ar, u.usr_name, u.usr_active, e.e_active,
               e.e_sto_id, e.e_sell_nexist, e.e_change_sales_prices, e.e_change_pur_prices,
               e.e_allow_return_duration
        FROM Employee e WITH (NOLOCK)
        LEFT JOIN Users u WITH (NOLOCK) ON u.usr_e_id = e.e_id
        LEFT JOIN Jobs j WITH (NOLOCK) ON j.j_id = e.e_job_id;

        SELECT * FROM Emp_cash_store WITH (NOLOCK);

        SELECT prog_nm, oper, COUNT(*) AS cnt
        FROM watch_qty_chng WITH (NOLOCK)
        GROUP BY prog_nm, oper
        ORDER BY cnt DESC;

        SELECT TOP 20 DISTINCT sec_insert_uid
        FROM sales_trans_d WITH (NOLOCK)
        WHERE TRY_CAST(sec_insert_uid AS DECIMAL(18,0)) IS NULL AND sec_insert_uid IS NOT NULL;
    """
}

with engine.connect() as conn:
    for name, sql in queries.items():
        print(f"\n==================== {name} ====================")
        # Split multi-statement batches cleanly if needed via raw DBAPI cursor
        raw_conn = engine.raw_connection()
        try:
            cur = raw_conn.cursor()
            cur.execute(sql)
            idx = 1
            while True:
                if cur.description:
                    cols = [d[0] for d in cur.description]
                    rows = cur.fetchall()
                    df = pd.DataFrame.from_records(rows, columns=cols)
                    print(f"--- Result Set {idx} ({len(df)} rows) ---")
                    print(df.to_string(index=False))
                    idx += 1
                if not cur.nextset():
                    break
        finally:
            raw_conn.close()