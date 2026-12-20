import os
import re
import urllib.parse
from datetime import datetime
import numpy as np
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
        df[col] = df[col].map(lambda x: ILLEGAL_XML_RE.sub("", x) if isinstance(x, str) else x)
    return df


def read_df(conn, sql: str, bind: dict = None) -> pd.DataFrame:
    stmt = text(sql)
    try:
        return pd.read_sql(stmt, conn, params=bind or {})
    except Exception:
        res = conn.execute(stmt, bind or {})
        rows = [[str(v) if isinstance(v, datetime) else v for v in r] for r in res.fetchall()]
        return pd.DataFrame(rows, columns=list(res.keys()))


def write_excel_workbook(sheets: dict, xlsx_path: str, csv_dir: str) -> bool:
    if not HAS_OPENPYXL:
        os.makedirs(csv_dir, exist_ok=True)
        for name, df in sheets.items():
            clean_df_strings(df).to_csv(os.path.join(csv_dir, f"{name}.csv"), index=False, encoding="utf-8-sig")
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
                cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

            for col_idx, col_name in enumerate(df_clean.columns, start=1):
                col_letter = get_column_letter(col_idx)
                is_float = pd.api.types.is_float_dtype(df_clean[col_name])
                is_int = pd.api.types.is_integer_dtype(df_clean[col_name])
                max_len = max([len(str(col_name))] + [len(str(v)) for v in df_clean[col_name].head(200).tolist()])
                ws.column_dimensions[col_letter].width = min(max(max_len + 3, 11), 42)
                if is_float:
                    for row in range(2, ws.max_row + 1):
                        ws.cell(row=row, column=col_idx).number_format = "#,##0.00"
                elif is_int:
                    for row in range(2, ws.max_row + 1):
                        ws.cell(row=row, column=col_idx).number_format = "#,##0"
    return True


def classify_customer(cid) -> str:
    try:
        c = int(cid)
    except Exception:
        return "6_REAL_CUSTOMER"
    if c in (4, 5, 6, 7):
        return "1_CLINICAL_SERVICE"
    if c in (18, 60, 61):
        return "2_REGISTER_BUFFER"
    if c == 27:
        return "3_DELIVERY_BUFFER"
    if c == 54:
        return "4_LEGACY_DIGITAL_TRIAL"
    if c in (2, 9, 10, 11, 12, 24, 28, 62, 67):
        return "5_STAFF_INTERNAL"
    return "6_REAL_CUSTOMER"


# Excludes buggy v_VenTrans Tr=6 and Tr=7 (missing WHERE fh_from_type=2).
SQL_VENDOR_RECON = """
WITH vt AS (
    SELECT VenID AS ven_id,
           SUM(TransValue) AS v_ventrans_balance,
           SUM(CASE WHEN Tr = 1 THEN TransValue ELSE 0 END) AS vt_net_purchases,
           SUM(CASE WHEN Tr = 2 THEN -TransValue ELSE 0 END) AS vt_bill_returns,
           SUM(CASE WHEN Tr = 3 THEN -TransValue ELSE 0 END) AS vt_gen_returns,
           SUM(CASE WHEN Tr = 5 THEN -TransValue ELSE 0 END) AS vt_cash_paid,
           SUM(CASE WHEN Tr = 4 THEN TransValue ELSE 0 END) AS vt_cash_in_from_ven,
           SUM(CASE WHEN Tr = 8 THEN -TransValue ELSE 0 END) AS vt_cheques_issued,
           SUM(CASE WHEN Tr = 9 THEN TransValue ELSE 0 END) AS vt_cheques_cancelled,
           SUM(CASE WHEN Tr IN (10, 11) THEN TransValue ELSE 0 END) AS vt_notices_net
    FROM v_VenTrans WITH (NOLOCK)
    WHERE Tr NOT IN (6, 7)
    GROUP BY VenID
),
pur AS (
    SELECT ven_id,
           COUNT(CASE WHEN sto_id = 47 THEN 1 END) AS bills_47,
           SUM(CASE WHEN sto_id = 47 THEN ISNULL(total_bill, 0) ELSE 0 END) AS gross_pur_47,
           SUM(CASE WHEN sto_id = 47 THEN ISNULL(total_after_back, 0) ELSE 0 END) AS net_after_ret_47,
           COUNT(CASE WHEN sto_id = 48 THEN 1 END) AS bills_48,
           SUM(CASE WHEN sto_id = 48 THEN ISNULL(total_bill, 0) ELSE 0 END) AS gross_pur_48,
           SUM(CASE WHEN sto_id = 48 THEN ISNULL(total_after_back, 0) ELSE 0 END) AS net_after_ret_48,
           SUM(ISNULL(total_des_mon, 0)) AS hdr_cash_disc,
           MAX(sec_insert_date) AS last_pur_date
    FROM pur_trans_h WITH (NOLOCK)
    WHERE bill_status <> 1 AND ISNULL(pth_sell_back, 0) = 0
    GROUP BY ven_id
),
ib AS (
    SELECT ibh_ven_id AS ven_id,
           SUM(CASE WHEN ibh_sto_id = 47 THEN ISNULL(ibh_total_value, 0) ELSE 0 END) AS gen_ret_47,
           SUM(CASE WHEN ibh_sto_id = 48 THEN ISNULL(ibh_total_value, 0) ELSE 0 END) AS gen_ret_48
    FROM Item_back_h WITH (NOLOCK)
    GROUP BY ibh_ven_id
)
SELECT v.ven_id, v.ven_code, v.ven_name_ar, v.ven_active,
       v.ven_parent_ven_id, p.ven_name_ar AS parent_vendor_name,
       CASE WHEN v.ven_id = 157 THEN 'DUMMY_RESET_VENDOR'
            WHEN ISNULL(pu.bills_48, 0) > 0 AND ISNULL(pu.bills_47, 0) = 0 THEN 'CONSIGNMENT_ONLY_48'
            WHEN ISNULL(pu.bills_48, 0) > 0 AND ISNULL(pu.bills_47, 0) > 0 THEN 'HYBRID_47_AND_48'
            WHEN ISNULL(pu.bills_47, 0) > 0 THEN 'OWNED_ONLY_47'
            ELSE 'NO_ACTIVE_PURCHASES'
       END AS vendor_role,
       ROUND(ISNULL(v.ven_current_credit, 0), 2) AS stored_credit,
       ROUND(ISNULL(vt.v_ventrans_balance, 0), 2) AS ledger_credit_v_ventrans,
       ROUND(ISNULL(vt.v_ventrans_balance, 0) - ISNULL(v.ven_current_credit, 0), 2) AS drift_ledger_minus_stored,
       ISNULL(pu.bills_47, 0) AS bills_47,
       ROUND(ISNULL(pu.gross_pur_47, 0), 2) AS gross_pur_47,
       ROUND(ISNULL(ib.gen_ret_47, 0), 2) AS gen_ret_47,
       ISNULL(pu.bills_48, 0) AS bills_48,
       ROUND(ISNULL(pu.gross_pur_48, 0), 2) AS gross_pur_48,
       ROUND(ISNULL(ib.gen_ret_48, 0), 2) AS gen_ret_48,
       ROUND(ISNULL(pu.hdr_cash_disc, 0), 2) AS hdr_cash_disc,
       ROUND(ISNULL(vt.vt_cash_paid, 0), 2) AS cash_paid,
       ROUND(ISNULL(vt.vt_cheques_issued, 0) - ISNULL(vt.vt_cheques_cancelled, 0), 2) AS net_active_cheques,
       ROUND(ISNULL(vt.vt_cheques_cancelled, 0), 2) AS cancelled_cheques,
       ROUND(ISNULL(vt.vt_notices_net, 0), 2) AS notices_net,
       CAST(pu.last_pur_date AS DATE) AS last_pur_date
FROM Vendor v WITH (NOLOCK)
LEFT JOIN Vendor p WITH (NOLOCK) ON p.ven_id = v.ven_parent_ven_id
LEFT JOIN vt ON vt.ven_id = v.ven_id
LEFT JOIN pur pu ON pu.ven_id = v.ven_id
LEFT JOIN ib ON ib.ven_id = v.ven_id
ORDER BY ABS(ISNULL(v.ven_current_credit, 0)) + ISNULL(pu.gross_pur_47, 0) + ISNULL(pu.gross_pur_48, 0) DESC
"""

SQL_CHEQUES = """
SELECT ext.fhe_id, f.fh_id, f.sec_insert_date, YEAR(f.sec_insert_date) AS yr,
       fp.fp_name_ar AS paper_type,
       ext.fhe_paper_number,
       f.fh_to_id AS ven_id, v.ven_name_ar,
       f.fh_value,
       ext.fhe_paper_status,
       CASE ext.fhe_paper_status
           WHEN '0' THEN 'ISSUED_EXTERNAL_CLEARING'
           WHEN '1' THEN 'CLEARED_IN_DB'
           WHEN '2' THEN 'CANCELLED'
           ELSE 'OTHER'
       END AS paper_status_label,
       ext.fhe_paper_create_date,
       ext.fhe_paper_valid_date,
       b.bnk_name_ar AS deposit_bank,
       ext.fhe_start,
       f.fh_notes
FROM F_Transaction_Header_Ext ext WITH (NOLOCK)
JOIN F_Transaction_Header f WITH (NOLOCK) ON f.fh_id = ext.fh_id
LEFT JOIN Vendor v WITH (NOLOCK) ON f.fh_to_type = '2' AND v.ven_id = f.fh_to_id
LEFT JOIN F_Papers fp WITH (NOLOCK) ON fp.fp_id = ext.fhe_paper_type
LEFT JOIN Bank b WITH (NOLOCK) ON b.bnk_id = ext.fhe_paper_deposit_bank_id
ORDER BY f.sec_insert_date DESC, f.fh_id DESC
"""

SQL_CUST_MASTER = """
SELECT cust_id, cust_code, cust_name_ar, cust_active, cust_max_credit,
       CAST(ISNULL(cust_current_credit, 0) AS FLOAT) AS stored_credit,
       sec_insert_date AS created_date
FROM Customer WITH (NOLOCK)
ORDER BY cust_id
"""

# Excludes walk-ins (CustId=0) and quarantined fat-finger reversal pair (148221, 148223)
SQL_CUST_LEDGER = """
SELECT CustId AS cust_id, Tr, TransId, TransDate, CAST(TransValue AS FLOAT) AS trans_value, TransType
FROM v_CustTrans WITH (NOLOCK)
WHERE CustId > 0
  AND NOT (Tr IN (4, 5) AND TransId IN (148221, 148223))
ORDER BY CustId, TransDate, Tr, TransId
"""

SQL_AS_OF = "SELECT CAST(MAX(sec_insert_date) AS DATE) AS as_of_dt FROM sales_trans_h WITH (NOLOCK)"

SQL_SHIFTS = """
SELECT sc.sc_id, sc.sc_fcs_id, sc.sc_shift_start_time, sc.sec_insert_date AS sc_end_time,
       sc.sec_insert_uid,
       e.e_Name AS closing_cashier,
       CAST(ISNULL(sc.sc_start_cash, 0) AS FLOAT) AS sc_start_cash,
       CAST(ISNULL(sc.sc_curr_cash, 0) AS FLOAT) AS sc_curr_cash,
       CAST(ISNULL(sc.sc_act_cash, 0) AS FLOAT) AS sc_act_cash,
       CAST(ISNULL(sc.sc_trans_value, 0) AS FLOAT) AS sc_trans_value,
       CAST(ISNULL(sc.sc_curr_post_pay, 0) AS FLOAT) AS sc_curr_post_pay,
       CAST(ISNULL(sc.sc_act_post_pay, 0) AS FLOAT) AS sc_act_post_pay,
       CAST(ISNULL(sc.sc_curr_credit, 0) AS FLOAT) AS sc_curr_credit,
       CAST(ISNULL(sc.sc_act_credit, 0) AS FLOAT) AS sc_act_credit,
       ISNULL(sc.sc_visa_curr_count, 0) AS sc_visa_curr_count,
       ISNULL(sc.sc_visa_act_count, 0) AS sc_visa_act_count,
       sc.sc_notes
FROM Shift_Changes sc WITH (NOLOCK)
LEFT JOIN Employee e WITH (NOLOCK) ON e.e_id = TRY_CAST(sc.sec_insert_uid AS DECIMAL(18, 0))
ORDER BY sc.sec_insert_date ASC, sc.sc_id ASC
"""

SQL_VISA_TX = """
SELECT svi_id, sth_id, sec_insert_date, CAST(ISNULL(visa_value, 0) AS FLOAT) AS visa_value
FROM sales_visa_info WITH (NOLOCK)
ORDER BY sec_insert_date ASC, svi_id ASC
"""

SQL_VAULT_DROPS = """
SELECT fh_id, sec_insert_date, CAST(ISNULL(fh_value, 0) AS FLOAT) AS fh_value
FROM F_Transaction_Header WITH (NOLOCK)
WHERE fh_trans_type = '1' AND fh_from_type = '3' AND fh_to_type = '3' AND fh_form_type = 9
ORDER BY sec_insert_date ASC, fh_id ASC
"""

SQL_S48_CONSIGNMENT_BY_VEN = """
WITH pur48 AS (
    SELECT pth.ven_id,
           COUNT(DISTINCT pth.pth_id) AS pur_bills_48,
           SUM(ISNULL(pth.total_bill, 0)) AS pur_gross_48
    FROM pur_trans_h pth WITH (NOLOCK)
    WHERE pth.sto_id = 48 AND pth.bill_status <> 1 AND ISNULL(pth.pth_sell_back, 0) = 0
    GROUP BY pth.ven_id
),
sold48 AS (
    SELECT COALESCE(NULLIF(ic.ven_id, 0), NULLIF(ics.ven_id, 0), 0) AS ven_id,
           SUM((d.qnty - ISNULL(d.itm_back, 0)) * d.itm_sell) AS net_retail_sold_48,
           SUM((d.qnty - ISNULL(d.itm_back, 0)) * ISNULL(d.itm_cost, 0)) AS avg_cost_sold_48
    FROM sales_trans_d d WITH (NOLOCK)
    JOIN sales_trans_h h WITH (NOLOCK) ON h.sth_id = d.sth_id
    LEFT JOIN Item_Class ic WITH (NOLOCK) ON ic.stock_id = 48 AND ic.itm_id = d.itm_id AND ic.c_id = d.c_id
    LEFT JOIN Item_Class_Store ics WITH (NOLOCK) ON ics.sto_id = 48 AND ics.itm_id = d.itm_id AND ics.c_id = d.c_id
    WHERE h.sto_id = 48 AND h.sth_flag = 'C'
    GROUP BY COALESCE(NULLIF(ic.ven_id, 0), NULLIF(ics.ven_id, 0), 0)
),
ret48 AS (
    SELECT ibh_ven_id AS ven_id, SUM(ISNULL(ibh_total_value, 0)) AS gen_ret_48
    FROM Item_back_h WITH (NOLOCK)
    WHERE ibh_sto_id = 48
    GROUP BY ibh_ven_id
),
stk48 AS (
    SELECT COALESCE(NULLIF(ic.ven_id, 0), NULLIF(ics.ven_id, 0), 0) AS ven_id,
           COUNT(*) AS active_batches_48,
           SUM((ics.itm_qty / NULLIF(ISNULL(cat.itm_unit1_unit3, 1), 0)) * ics.pharm_price) AS on_hand_avg_cost_48
    FROM Item_Class_Store ics WITH (NOLOCK)
    JOIN Item_Catalog cat WITH (NOLOCK) ON cat.itm_id = ics.itm_id
    LEFT JOIN Item_Class ic WITH (NOLOCK) ON ic.stock_id = 48 AND ic.itm_id = ics.itm_id AND ic.c_id = ics.c_id
    WHERE ics.sto_id = 48 AND ics.itm_qty > 0
    GROUP BY COALESCE(NULLIF(ic.ven_id, 0), NULLIF(ics.ven_id, 0), 0)
)
SELECT COALESCE(p.ven_id, s.ven_id, r.ven_id, k.ven_id) AS ven_id,
       ISNULL(v.ven_name_ar, N'غير محدد') AS vendor_name,
       ISNULL(p.pur_bills_48, 0) AS pur_bills_48,
       ROUND(ISNULL(p.pur_gross_48, 0), 2) AS pur_gross_48,
       ROUND(ISNULL(s.net_retail_sold_48, 0), 2) AS net_retail_sold_48,
       ROUND(ISNULL(s.avg_cost_sold_48, 0), 2) AS avg_cost_sold_48,
       ROUND(ISNULL(r.gen_ret_48, 0), 2) AS gen_ret_48,
       ISNULL(k.active_batches_48, 0) AS active_batches_48,
       ROUND(ISNULL(k.on_hand_avg_cost_48, 0), 2) AS on_hand_avg_cost_48
FROM pur48 p
FULL OUTER JOIN sold48 s ON s.ven_id = p.ven_id
FULL OUTER JOIN ret48 r ON r.ven_id = COALESCE(p.ven_id, s.ven_id)
FULL OUTER JOIN stk48 k ON k.ven_id = COALESCE(p.ven_id, s.ven_id, r.ven_id)
LEFT JOIN Vendor v WITH (NOLOCK) ON v.ven_id = COALESCE(p.ven_id, s.ven_id, r.ven_id, k.ven_id)
ORDER BY ISNULL(p.pur_gross_48, 0) + ISNULL(k.on_hand_avg_cost_48, 0) DESC
"""

SQL_STORE_TRANS = """
SELECT th.stnh_id, th.sec_insert_date, th.stnh_f_Sto_id, th.stnh_t_Sto_id, th.stnh_flag,
       t.st_itm_id, t.st_c_id, t.st_itm_quantity, t.st_itm_unit, t.st_itm_pharm_price, t.st_itm_sell, th.stnh_notes
FROM Store_Trans_h th WITH (NOLOCK)
JOIN Store_Trans t WITH (NOLOCK) ON t.stnh_id = th.stnh_id
ORDER BY th.stnh_id, t.st_id
"""

SQL_STAFF_BASE = """
WITH perms AS (
    SELECT c_usr_id AS e_id, SUM(CASE WHEN c_checked = 1 THEN 1 ELSE 0 END) AS checked_controls
    FROM User_Controls WITH (NOLOCK)
    GROUP BY c_usr_id
),
sales_u AS (
    SELECT TRY_CAST(sec_insert_uid AS DECIMAL(18, 0)) AS e_id,
           COUNT(*) AS sales_bills,
           SUM(CASE WHEN sto_id = 47 THEN 1 ELSE 0 END) AS bills_47,
           SUM(CASE WHEN sto_id = 48 THEN 1 ELSE 0 END) AS bills_48,
           SUM(CASE WHEN ISNULL(total_bill, 0) = 0 THEN 1 ELSE 0 END) AS zero_bills,
           SUM(CASE WHEN sth_id = 140062 THEN total_bill - ISNULL(total_des_mon, 0) ELSE ISNULL(total_bill_after_disc, 0) END) AS clean_bill_after_disc,
           SUM(ISNULL(total_des_mon, 0)) AS hdr_mon_disc
    FROM sales_trans_h WITH (NOLOCK)
    WHERE sth_flag = 'C'
    GROUP BY TRY_CAST(sec_insert_uid AS DECIMAL(18, 0))
),
ret_u AS (
    SELECT TRY_CAST(sec_insert_uid AS DECIMAL(18, 0)) AS e_id,
           COUNT(*) AS return_docs,
           SUM(ISNULL(returned_items_value, 0)) AS return_val
    FROM sales_return WITH (NOLOCK)
    GROUP BY TRY_CAST(sec_insert_uid AS DECIMAL(18, 0))
),
del_u AS (
    SELECT TRY_CAST(sec_update_uid AS DECIMAL(18, 0)) AS e_id, COUNT(*) AS deleted_bills
    FROM sales_trans_h_del WITH (NOLOCK)
    GROUP BY TRY_CAST(sec_update_uid AS DECIMAL(18, 0))
),
log_u AS (
    SELECT TRY_CAST(lg_usr_id AS DECIMAL(18, 0)) AS e_id,
           COUNT(*) AS logins,
           MAX(lg_begin_tm) AS last_login,
           MAX(CASE WHEN computer_nm = 'NABILKAMALCLIEN' THEN prog_ver END) AS nabilclient_ver,
           MAX(CASE WHEN computer_nm = 'KAMALMAIN' THEN prog_ver END) AS kamalmain_ver
    FROM log_users WITH (NOLOCK)
    GROUP BY TRY_CAST(lg_usr_id AS DECIMAL(18, 0))
)
SELECT e.e_id, e.e_Name, u.usr_name, e.e_active, u.usr_active,
       ISNULL(pm.checked_controls, 0) AS checked_controls,
       e.e_bill_disc_perc,
       ISNULL(su.sales_bills, 0) AS sales_bills,
       ISNULL(su.bills_47, 0) AS bills_47,
       ISNULL(su.bills_48, 0) AS bills_48,
       ISNULL(su.zero_bills, 0) AS zero_bills,
       ROUND(ISNULL(su.clean_bill_after_disc, 0), 2) AS clean_bill_after_disc,
       ROUND(ISNULL(su.hdr_mon_disc, 0), 2) AS hdr_mon_disc,
       ISNULL(ru.return_docs, 0) AS return_docs,
       ROUND(ISNULL(ru.return_val, 0), 2) AS return_val,
       ISNULL(du.deleted_bills, 0) AS deleted_bills,
       ISNULL(lu.logins, 0) AS logins,
       lu.last_login,
       lu.kamalmain_ver,
       lu.nabilclient_ver
FROM Employee e WITH (NOLOCK)
LEFT JOIN Users u WITH (NOLOCK) ON u.usr_e_id = e.e_id
LEFT JOIN perms pm ON pm.e_id = e.e_id
LEFT JOIN sales_u su ON su.e_id = e.e_id
LEFT JOIN ret_u ru ON ru.e_id = e.e_id
LEFT JOIN del_u du ON du.e_id = e.e_id
LEFT JOIN log_u lu ON lu.e_id = e.e_id
ORDER BY e.e_active DESC, ISNULL(su.sales_bills, 0) DESC
"""


def compute_fifo_ar(cust_master: pd.DataFrame, ledger: pd.DataFrame, as_of_dt: pd.Timestamp) -> pd.DataFrame:
    ledger = ledger.copy()
    ledger["TransDate"] = pd.to_datetime(ledger["TransDate"]).astype("datetime64[ns]")
    by_cust = {cid: g for cid, g in ledger.groupby("cust_id")}

    rows = []
    for _, cm in cust_master.iterrows():
        cid = int(cm["cust_id"])
        g = by_cust.get(cid)
        if g is None or g.empty:
            rows.append({
                "cust_id": cid, "cust_code": cm["cust_code"], "cust_name_ar": cm["cust_name_ar"],
                "customer_class": classify_customer(cid), "cust_active": cm["cust_active"],
                "stored_credit": round(float(cm["stored_credit"]), 2),
                "ledger_net_credit": 0.0, "drift_ledger_minus_stored": round(-float(cm["stored_credit"]), 2),
                "b_0_30d": 0.0, "b_31_60d": 0.0, "b_61_90d": 0.0, "b_91_180d": 0.0, "b_180p_d": 0.0,
                "oldest_unpaid_date": None, "advance_credit": 0.0,
            })
            continue

        debits = g[g["trans_value"] > 0].sort_values("TransDate")
        total_debits = float(debits["trans_value"].sum())
        total_credits = float(-g[g["trans_value"] < 0]["trans_value"].sum())
        net_credit = total_debits - total_credits

        rem_credits = total_credits
        buckets = {"b_0_30d": 0.0, "b_31_60d": 0.0, "b_61_90d": 0.0, "b_91_180d": 0.0, "b_180p_d": 0.0}
        oldest_unpaid = None
        for _, dr in debits.iterrows():
            amt = float(dr["trans_value"])
            if rem_credits >= amt:
                rem_credits -= amt
                continue
            unpaid = amt - rem_credits
            rem_credits = 0.0
            if oldest_unpaid is None:
                oldest_unpaid = dr["TransDate"].date()
            age = max((as_of_dt - dr["TransDate"]).days, 0)
            if age <= 30:
                buckets["b_0_30d"] += unpaid
            elif age <= 60:
                buckets["b_31_60d"] += unpaid
            elif age <= 90:
                buckets["b_61_90d"] += unpaid
            elif age <= 180:
                buckets["b_91_180d"] += unpaid
            else:
                buckets["b_180p_d"] += unpaid

        rows.append({
            "cust_id": cid, "cust_code": cm["cust_code"], "cust_name_ar": cm["cust_name_ar"],
            "customer_class": classify_customer(cid), "cust_active": cm["cust_active"],
            "stored_credit": round(float(cm["stored_credit"]), 2),
            "ledger_net_credit": round(net_credit, 2),
            "drift_ledger_minus_stored": round(net_credit - float(cm["stored_credit"]), 2),
            **{k: round(v, 2) for k, v in buckets.items()},
            "oldest_unpaid_date": oldest_unpaid,
            "advance_credit": round(-rem_credits, 2) if rem_credits > 0 else 0.0,
        })

    return pd.DataFrame(rows).sort_values(["customer_class", "stored_credit"], ascending=[True, False])


def enrich_shifts(shifts: pd.DataFrame, visa_tx: pd.DataFrame, vault_drops: pd.DataFrame) -> pd.DataFrame:
    shifts = shifts.copy().reset_index(drop=True)
    # Explicit datetime64[ns] normalization prevents pandas 2/3 epoch mismatches across Python 3.14
    shifts["sc_end_time"] = pd.to_datetime(shifts["sc_end_time"]).astype("datetime64[ns]")
    shifts["yr"] = shifts["sc_end_time"].dt.year
    shifts["cashier_id"] = pd.to_numeric(shifts["sec_insert_uid"], errors="coerce")

    # Verified V4 variance formula: e-Plus subtracts sc_start_cash before saving sc_act_cash
    def calc_var(r):
        if r["sc_act_cash"] == 0 and r["sc_trans_value"] > 0:
            return 0.0, "UNCOUNTED_QUICK_CLOSE"
        diff = (r["sc_act_cash"] + r["sc_start_cash"]) - r["sc_curr_cash"]
        if abs(diff) < 0.05:
            return 0.0, "EXACT_MATCH"
        return round(diff, 2), ("SURPLUS" if diff > 0 else "SHORTAGE")

    vc = shifts.apply(calc_var, axis=1)
    shifts["cash_variance"] = [x[0] for x in vc]
    shifts["close_status"] = [x[1] for x in vc]

    prev_expected_float = (shifts["sc_curr_cash"] - shifts["sc_trans_value"]).shift(1)
    shifts["float_continuity_diff"] = (shifts["sc_start_cash"] - prev_expected_float).round(2)
    if len(shifts) > 0:
        shifts.loc[shifts.index[0], "float_continuity_diff"] = 0.0

    shifts["visa_amt_diff"] = (shifts["sc_act_credit"] - shifts["sc_curr_credit"]).round(2)

    # Exact non-overlapping window assignment (prev_close, curr_close] for sales_visa_info
    close_ns = shifts["sc_end_time"].astype("int64").to_numpy()
    v_df = visa_tx.copy()
    v_df["sec_insert_date"] = pd.to_datetime(v_df["sec_insert_date"]).astype("datetime64[ns]")
    v_ns = v_df["sec_insert_date"].astype("int64").to_numpy()
    idx = np.searchsorted(close_ns, v_ns, side="left")
    in_bounds = idx < len(shifts)
    v_assigned = v_df[in_bounds].copy()
    v_assigned["sc_idx"] = idx[in_bounds]
    svi_agg = v_assigned.groupby("sc_idx").agg(
        true_visa_cnt_svi=("svi_id", "count"),
        true_visa_amt_svi=("visa_value", "sum"),
    )
    shifts["true_visa_cnt_svi"] = shifts.index.map(svi_agg["true_visa_cnt_svi"]).fillna(0).astype(int)
    shifts["true_visa_amt_svi"] = shifts.index.map(svi_agg["true_visa_amt_svi"]).fillna(0.0).round(2)
    shifts["visa_curr_cnt_bug_flag"] = (shifts["sc_visa_curr_count"] != shifts["true_visa_cnt_svi"]).astype(int)

    # Vault drop reconciliation against F_Transaction_Header (1,2,3,3,9)
    vd = vault_drops.copy()
    vd["sec_insert_date"] = pd.to_datetime(vd["sec_insert_date"]).astype("datetime64[ns]")
    merged = pd.merge_asof(
        shifts[["sc_end_time"]].reset_index(),
        vd.sort_values("sec_insert_date"),
        left_on="sc_end_time",
        right_on="sec_insert_date",
        direction="nearest",
        tolerance=pd.Timedelta("2min"),
    ).set_index("index")
    shifts["fth_vault_drop"] = merged["fh_value"].fillna(0.0).round(2)
    shifts["vault_drop_diff"] = (shifts["sc_trans_value"] - shifts["fth_vault_drop"]).round(2)
    return shifts


def main():
    with engine.connect() as conn:
        conn.execute(text("SET TRANSACTION ISOLATION LEVEL READ UNCOMMITTED"))
        as_of_dt = pd.to_datetime(read_df(conn, SQL_AS_OF)["as_of_dt"].iloc[0]).tz_localize(None)
        ven_df = read_df(conn, SQL_VENDOR_RECON)
        chq_df = read_df(conn, SQL_CHEQUES)
        cust_master = read_df(conn, SQL_CUST_MASTER)
        cust_ledger = read_df(conn, SQL_CUST_LEDGER)
        shifts_raw = read_df(conn, SQL_SHIFTS)
        visa_tx = read_df(conn, SQL_VISA_TX)
        vault_drops = read_df(conn, SQL_VAULT_DROPS)
        s48_ven_df = read_df(conn, SQL_S48_CONSIGNMENT_BY_VEN)
        store_trans_df = read_df(conn, SQL_STORE_TRANS)
        staff_base = read_df(conn, SQL_STAFF_BASE)

    ar_df = compute_fifo_ar(cust_master, cust_ledger, as_of_dt)
    shifts_df = enrich_shifts(shifts_raw, visa_tx, vault_drops)

    shift_by_u = shifts_df.groupby("cashier_id", as_index=False).agg(
        shifts_closed=("sc_id", "count"),
        shifts_exact=("close_status", lambda s: int((s == "EXACT_MATCH").sum())),
        shifts_quick_close=("close_status", lambda s: int((s == "UNCOUNTED_QUICK_CLOSE").sum())),
        net_cash_variance=("cash_variance", "sum"),
        avg_abs_variance=("cash_variance", lambda s: round(float(s.abs().mean()), 2)),
    )
    staff_df = staff_base.merge(shift_by_u, left_on="e_id", right_on="cashier_id", how="left").drop(columns=["cashier_id"])
    staff_df["shifts_closed"] = staff_df["shifts_closed"].fillna(0).astype(int)
    staff_df["shifts_exact"] = staff_df["shifts_exact"].fillna(0).astype(int)

    # Pure float64/NumPy calculation avoids pandas NAType round() TypeError in Python 3.14
    closed_f = staff_df["shifts_closed"].astype(float).to_numpy()
    exact_f = staff_df["shifts_exact"].astype(float).to_numpy()
    staff_df["exact_pct"] = np.where(
        closed_f > 0,
        np.round((exact_f / np.where(closed_f > 0, closed_f, 1.0)) * 100.0, 1),
        np.nan,
    )

    ven_parents = (
        ven_df[ven_df["ven_parent_ven_id"].fillna(0) > 0][[
            "ven_id", "ven_name_ar", "ven_parent_ven_id", "parent_vendor_name",
            "stored_credit", "gross_pur_47", "gross_pur_48", "net_active_cheques",
        ]]
        .sort_values(["ven_parent_ven_id", "ven_id"])
    )

    chq_summary = chq_df.groupby(["yr", "paper_status_label"], as_index=False).agg(
        cheques=("fh_id", "count"),
        total_value=("fh_value", "sum"),
    )
    chq_top_ven = (
        chq_df[chq_df["fhe_paper_status"] == "0"]
        .groupby(["ven_id", "ven_name_ar"], dropna=False, as_index=False)
        .agg(active_cheques=("fh_id", "count"), total_value=("fh_value", "sum"))
        .sort_values("total_value", ascending=False)
        .head(12)
    )

    ar_class_sum = ar_df.groupby("customer_class", as_index=False).agg(
        accounts=("cust_id", "count"),
        stored_credit=("stored_credit", "sum"),
        ledger_net_credit=("ledger_net_credit", "sum"),
        b_0_30d=("b_0_30d", "sum"),
        b_31_60d=("b_31_60d", "sum"),
        b_61_90d=("b_61_90d", "sum"),
        b_91_180d=("b_91_180d", "sum"),
        b_180p_d=("b_180p_d", "sum"),
        advance_credit=("advance_credit", "sum"),
    )

    shift_yr_sum = shifts_df.groupby("yr", as_index=False).agg(
        shifts=("sc_id", "count"),
        exact=("close_status", lambda s: int((s == "EXACT_MATCH").sum())),
        quick_close=("close_status", lambda s: int((s == "UNCOUNTED_QUICK_CLOSE").sum())),
        surplus_cnt=("close_status", lambda s: int((s == "SURPLUS").sum())),
        shortage_cnt=("close_status", lambda s: int((s == "SHORTAGE").sum())),
        net_cash_var=("cash_variance", "sum"),
        max_abs_var=("cash_variance", lambda s: round(float(s.abs().max()), 2)),
        float_breaks=("float_continuity_diff", lambda s: int((s.abs() >= 0.05).sum())),
        vault_drop_breaks=("vault_drop_diff", lambda s: int((s.abs() >= 0.05).sum())),
        visa_amt_mismatches=("visa_amt_diff", lambda s: int((s.abs() >= 0.05).sum())),
        visa_curr_cnt_bug=("visa_curr_cnt_bug_flag", "sum"),
    )

    sheets = {
        "1_Vendor_Master_Recon": ven_df,
        "2_Cheques_Papers": chq_df,
        "3_Customer_AR_FIFO_Aging": ar_df,
        "4_Shifts_Audit_All": shifts_df,
        "5_Staff_Scorecard": staff_df,
        "6_Vendor_Parent_Groups": ven_parents,
        "7_S48_Consignment_By_Ven": s48_ven_df,
        "8_Store_Transfers_47_48": store_trans_df,
    }

    xlsx_path = os.path.join(OUT_DIR, "Report_3_Vendors_AR_Shifts_V4.xlsx")
    csv_dir = os.path.join(OUT_DIR, "Report_3_V4_CSVs")
    used_excel = write_excel_workbook(sheets, xlsx_path, csv_dir)

    txt_path = os.path.join(OUT_DIR, "Report_3_Vendors_AR_Shifts_Summary_V4.txt")
    ven_drift = ven_df[ven_df["drift_ledger_minus_stored"].abs() > 0.50]
    ar_drift = ar_df[ar_df["drift_ledger_minus_stored"].abs() > 0.50]
    top_ar_real = (
        ar_df[ar_df["customer_class"].isin(["5_STAFF_INTERNAL", "6_REAL_CUSTOMER"]) & (ar_df["stored_credit"] > 0)]
        .sort_values("stored_credit", ascending=False)
        .head(15)
    )
    top_var_2526 = (
        shifts_df[(shifts_df["yr"] >= 2025) & (shifts_df["cash_variance"].abs() > 0)]
        .assign(_abs_var=lambda d: d["cash_variance"].abs())
        .sort_values("_abs_var", ascending=False)
        .drop(columns=["_abs_var"])
        .head(12)
    )

    with open(txt_path, "w", encoding="utf-8") as f:
        f.write("GENIUS PHARMACY ERP — REPORT 3: VENDORS, CHEQUES, AR AGING, SHIFTS & STAFF (V4.0)\n")
        f.write(f"As-Of Date: {as_of_dt.date()} | Generated: {datetime.now():%Y-%m-%d %H:%M}\n")
        f.write("=" * 102 + "\n\n")

        f.write("1. VENDOR LEDGER RECONCILIATION (v_VenTrans EXCL. BUGGY Tr=6,7 VS. Vendor.ven_current_credit)\n")
        f.write(f"Vendors: {len(ven_df)} | Stored Sum: {ven_df['stored_credit'].sum():,.2f} | Ledger Sum: {ven_df['ledger_credit_v_ventrans'].sum():,.2f} | Drift >0.50 Count: {len(ven_drift)}\n")
        if not ven_drift.empty:
            f.write("Drifted Vendors:\n" + ven_drift[["ven_id", "ven_name_ar", "stored_credit", "ledger_credit_v_ventrans", "drift_ledger_minus_stored"]].head(15).to_string(index=False) + "\n")
        f.write("\nTop 15 Vendors by Purchase Volume (47 + 48):\n")
        ven_top = ven_df.assign(tot_pur=ven_df["gross_pur_47"] + ven_df["gross_pur_48"]).sort_values("tot_pur", ascending=False).head(15)
        f.write(ven_top[["ven_id", "ven_name_ar", "vendor_role", "stored_credit", "gross_pur_47", "gen_ret_47", "gross_pur_48", "gen_ret_48", "cash_paid", "net_active_cheques", "cancelled_cheques"]].to_string(index=False) + "\n\n")

        f.write("2. VENDOR PARENT GROUPS (7 LINKED VENDORS)\n")
        f.write(ven_parents.to_string(index=False) + "\n\n")

        f.write("3. STORE 48 CONSIGNMENT LIFECYCLE BY VENDOR (TOP 15)\n")
        f.write(s48_ven_df.head(15).to_string(index=False) + "\n\n")

        f.write("4. COMMERCIAL PAPERS / CHEQUES SUMMARY ('0' EXTERNAL CLEARING VS. '2' CANCELLED)\n")
        f.write(chq_summary.to_string(index=False) + "\n\nTop 12 Vendors by Active Cheques:\n")
        f.write(chq_top_ven.to_string(index=False) + "\n\n")

        f.write("5. CUSTOMER AR TRUE FIFO AGING (EXCL. 148221/148223)\n")
        f.write(f"Accounts: {len(ar_df)} | Stored Sum: {ar_df['stored_credit'].sum():,.2f} | Ledger Sum: {ar_df['ledger_net_credit'].sum():,.2f} | Drift >0.50 Count: {len(ar_drift)}\n")
        f.write(ar_class_sum.to_string(index=False) + "\n")
        if not ar_drift.empty:
            f.write("\nDrifted Customer Balances (Top 10):\n" + ar_drift[["cust_id", "cust_name_ar", "customer_class", "stored_credit", "ledger_net_credit", "drift_ledger_minus_stored"]].head(10).to_string(index=False) + "\n")
        f.write("\nTop 15 Real / Staff Receivable Balances:\n")
        f.write(top_ar_real[["cust_id", "cust_name_ar", "customer_class", "stored_credit", "b_0_30d", "b_31_60d", "b_61_90d", "b_91_180d", "b_180p_d", "oldest_unpaid_date"]].to_string(index=False) + "\n\n")

        f.write("6. SHIFT CLOSE, FLOAT CONTINUITY, VAULT-DROP & VISA-COUNT BUG AUDIT\n")
        f.write(shift_yr_sum.to_string(index=False) + "\n")
        f.write("\nTop 12 Cash Variances (2025-2026):\n")
        f.write(top_var_2526[["sc_id", "sc_end_time", "closing_cashier", "sc_start_cash", "sc_curr_cash", "sc_act_cash", "sc_trans_value", "cash_variance", "close_status", "sc_visa_curr_count", "true_visa_cnt_svi"]].to_string(index=False) + "\n\n")

        f.write("7. STAFF OPERATIONAL SCORECARD & CLIENT VERSION CHECK\n")
        f.write(staff_df[["e_id", "e_Name", "e_active", "checked_controls", "sales_bills", "bills_47", "bills_48", "zero_bills", "clean_bill_after_disc", "hdr_mon_disc", "return_docs", "deleted_bills", "shifts_closed", "exact_pct", "net_cash_variance", "kamalmain_ver", "nabilclient_ver"]].to_string(index=False) + "\n\n")

        f.write(f"8. STORE 47 <-> 48 TRANSFERS (ROWS: {len(store_trans_df)})\n")
        f.write(store_trans_df.to_string(index=False) + "\n")

    print(f"Report 3 V4 saved: {xlsx_path if used_excel else csv_dir} and {txt_path}")


if __name__ == "__main__":
    main()