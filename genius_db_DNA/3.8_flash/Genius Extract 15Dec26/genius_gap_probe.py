import os
import re
import urllib.parse
from datetime import datetime
import pandas as pd
from sqlalchemy import create_engine, text

SERVER = os.getenv("GENIUS_DB_SERVER", "localhost,1433")
DATABASE = os.getenv("GENIUS_DB_NAME", "genius")
USERNAME = os.getenv("GENIUS_DB_USER", "sa")
PASSWORD = os.getenv("GENIUS_DB_PASSWORD", "Emma@2015")

OUT_DIR = "outputs"
os.makedirs(OUT_DIR, exist_ok=True)
OUT_PATH = os.path.join(OUT_DIR, "genius_dec2026_gap_probe.txt")

KEY_OLD = "Eplu$_Ph@rm@cy#2000"
KEY_SCRIPTS = "tAz+fQK7YZLp*nqVI9jE(8bwBPN2sec^&RXmhyvM3$WraD6HF#"

CTRL_RE = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f]")

params = urllib.parse.quote_plus(
    f"DRIVER={{ODBC Driver 18 for SQL Server}};"
    f"SERVER={SERVER};DATABASE={DATABASE};UID={USERNAME};PWD={PASSWORD};"
    f"TrustServerCertificate=yes;"
)
engine = create_engine(f"mssql+pyodbc:///?odbc_connect={params}", pool_pre_ping=True)


def clean_df(df: pd.DataFrame) -> pd.DataFrame:
    df = df.copy()
    for c in df.columns:
        if df[c].dtype == object:
            df[c] = df[c].apply(
                lambda x: (
                    f"<HEX:{len(x)}B:{bytes(x[:24]).hex().upper()}>"
                    if isinstance(x, (bytes, bytearray, memoryview))
                    else (CTRL_RE.sub("", x).replace("\r", " ").replace("\n", " ") if isinstance(x, str) else x)
                )
            )
    return df


def read_df(conn, sql: str, bind: dict = None) -> pd.DataFrame:
    stmt = text(sql)
    try:
        return pd.read_sql(stmt, conn, params=bind or {})
    except Exception:
        res = conn.execute(stmt, bind or {})
        return pd.DataFrame([[str(v) if isinstance(v, datetime) else v for v in r] for r in res.fetchall()], columns=list(res.keys()))


def section(lines, conn, title, sql, bind=None):
    lines.append(f"\n{'='*78}\n{title}\n{'='*78}")
    try:
        df = clean_df(read_df(conn, sql, bind))
        lines.append(df.to_string(index=False) if not df.empty else "(0 rows)")
    except Exception as e:
        lines.append(f"ERROR: {e}")


def main():
    lines = [
        "GENIUS POST-DEC-2026 GAP PROBE",
        f"Generated: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}",
        f"Target: {SERVER} / {DATABASE}",
    ]

    with engine.connect() as conn:
        conn.execute(text("SET TRANSACTION ISOLATION LEVEL READ UNCOMMITTED"))

        # 1. Decryption Key Solver (tests native vs dbo UDF x both keys x VARCHAR vs NVARCHAR)
        lines.append(f"\n{'='*78}\n1. DECRYPTION KEY SOLVER (TOP 200 non-null rows per table)\n{'='*78}")
        combos = [
            ("native_V", "KEY_OLD", KEY_OLD, "CAST(DECRYPTBYPASSPHRASE(CAST(:pp AS VARCHAR(100)), {col}) AS {out})"),
            ("native_N", "KEY_OLD", KEY_OLD, "CAST(DECRYPTBYPASSPHRASE(CAST(:pp AS NVARCHAR(100)), {col}) AS {out})"),
            ("native_V", "KEY_SCRIPTS", KEY_SCRIPTS, "CAST(DECRYPTBYPASSPHRASE(CAST(:pp AS VARCHAR(100)), {col}) AS {out})"),
            ("native_N", "KEY_SCRIPTS", KEY_SCRIPTS, "CAST(DECRYPTBYPASSPHRASE(CAST(:pp AS NVARCHAR(100)), {col}) AS {out})"),
            ("udf_V", "KEY_OLD", KEY_OLD, "dbo.DecryptByPassPhrase(CAST(:pp AS VARCHAR(100)), {col})"),
            ("udf_N", "KEY_OLD", KEY_OLD, "dbo.DecryptByPassPhrase(CAST(:pp AS NVARCHAR(100)), {col})"),
            ("udf_V", "KEY_SCRIPTS", KEY_SCRIPTS, "dbo.DecryptByPassPhrase(CAST(:pp AS VARCHAR(100)), {col})"),
            ("udf_N", "KEY_SCRIPTS", KEY_SCRIPTS, "dbo.DecryptByPassPhrase(CAST(:pp AS NVARCHAR(100)), {col})"),
        ]
        targets = [
            ("Item_Catalog", "itm_name_ar_encrypt", "VARCHAR(200)"),
            ("Item_Catalog", "itm_name_en_encrypt", "VARCHAR(200)"),
            ("Controls", "c_text_ar", "NVARCHAR(200)"),
            ("Controls", "c_form", "NVARCHAR(200)"),
            ("User_Controls", "c_text_ar", "NVARCHAR(200)"),
        ]
        winning_expr = {}
        solver_rows = []
        for tbl, col, out_type in targets:
            for mode, kname, kval, tmpl in combos:
                expr = tmpl.format(col=f"t.{col}", out=out_type)
                if mode.startswith("native") and out_type == "VARCHAR(200)":
                    expr += " COLLATE SQL_Latin1_General_CP1256_CI_AS"
                sql = f"""
                    SELECT COUNT(*) AS tested,
                           SUM(CASE WHEN ({expr}) IS NOT NULL THEN 1 ELSE 0 END) AS ok_cnt,
                           MAX(LEFT(CAST(({expr}) AS NVARCHAR(100)), 40)) AS sample_txt
                    FROM (SELECT TOP 200 {col} FROM dbo.{tbl} WITH (NOLOCK) WHERE {col} IS NOT NULL AND DATALENGTH({col}) >= 28) t
                """
                try:
                    r = read_df(conn, sql, {"pp": kval}).iloc[0]
                    ok = int(r["ok_cnt"] or 0)
                    solver_rows.append({"target": f"{tbl}.{col}", "mode": mode, "key": kname, "tested": r["tested"], "ok": ok, "sample": CTRL_RE.sub("", str(r["sample_txt"]))})
                    if ok > 0 and tbl not in winning_expr:
                        winning_expr[tbl] = (mode, kname, kval, tmpl, out_type)
                except Exception as e:
                    solver_rows.append({"target": f"{tbl}.{col}", "mode": mode, "key": kname, "tested": "ERR", "ok": 0, "sample": str(e)[:80]})
        lines.append(pd.DataFrame(solver_rows).to_string(index=False))

        # 1b. c_text_page_en raw encoding probe
        section(lines, conn, "1b. Controls.c_text_page_en Encoding Probe", """
            SELECT TOP 10 c_id, c_text_en, DATALENGTH(c_text_page_en) AS bytes,
                   c_text_page_en AS raw_hex,
                   CAST(c_text_page_en AS NVARCHAR(100)) AS as_utf16,
                   CAST(c_text_page_en AS VARCHAR(100)) COLLATE SQL_Latin1_General_CP1256_CI_AS AS as_cp1256
            FROM dbo.Controls WITH (NOLOCK)
            WHERE c_text_page_en IS NOT NULL AND DATALENGTH(c_text_page_en) > 4
            ORDER BY c_id
        """)

        # 1c. Functions parameter signatures (including encrypted UDFs)
        section(lines, conn, "1c. Functions Parameter Signatures", """
            SELECT o.name, o.type, ISNULL(OBJECTPROPERTY(o.object_id,'IsEncrypted'),0) AS is_enc,
                   p.parameter_id, p.name AS param_name, tp.name AS data_type, p.max_length, p.is_output
            FROM sys.objects o WITH (NOLOCK)
            LEFT JOIN sys.parameters p WITH (NOLOCK) ON p.object_id = o.object_id
            LEFT JOIN sys.types tp WITH (NOLOCK) ON tp.user_type_id = p.user_type_id
            WHERE o.is_ms_shipped = 0 AND o.type IN ('FN','IF','TF','FS','FT')
            ORDER BY o.name, p.parameter_id
        """)

        # 1d. Controls with widened bitmasks (LEN > 3) + scripts-added Controls (6116, 6119-6122, 7300, 8001)
        if "Controls" in winning_expr:
            _, _, kval, tmpl, out_type = winning_expr["Controls"]
            t_ar = tmpl.format(col="c_text_ar", out=out_type)
            t_fm = tmpl.format(col="c_form", out=out_type)
            section(lines, conn, "1d. Widened Controls (LEN>3) & Recently Added Controls (Decrypted)", f"""
                SELECT c_id, c_parent, c_text_en, c_controls, DATALENGTH(c_controls) AS blen,
                       c_visible, c_checked, c_ceate_date,
                       {t_ar} AS c_text_ar_dec, {t_fm} AS c_form_dec
                FROM dbo.Controls WITH (NOLOCK)
                WHERE LEN(ISNULL(c_controls,'')) > 3
                   OR c_id IN (6116, 6119, 6120, 6121, 6122, 7300, 8001)
                ORDER BY c_id
            """, {"pp": kval})
            section(lines, conn, "1e. User_Controls Where c_allowed_controls <> c_controls OR LEN>3 (Summary)", f"""
                SELECT uc.c_id, c.c_text_en, uc.c_controls, uc.c_allowed_controls, COUNT(*) AS users_cnt,
                       SUM(CASE WHEN uc.c_checked = 1 THEN 1 ELSE 0 END) AS checked_cnt
                FROM dbo.User_Controls uc WITH (NOLOCK)
                LEFT JOIN dbo.Controls c WITH (NOLOCK) ON c.c_id = uc.c_id
                WHERE LEN(ISNULL(uc.c_controls,'')) > 3 OR LEN(ISNULL(uc.c_allowed_controls,'')) > 3
                   OR ISNULL(uc.c_controls,'') <> ISNULL(uc.c_allowed_controls,'')
                GROUP BY uc.c_id, c.c_text_en, uc.c_controls, uc.c_allowed_controls
                ORDER BY uc.c_id
            """)

        # 1f. Full-catalog decryption verification if Item_Catalog solved
        if "Item_Catalog" in winning_expr:
            _, _, kval, tmpl, out_type = winning_expr["Item_Catalog"]
            ar_e = tmpl.format(col="itm_name_ar_encrypt", out=out_type) + (" COLLATE SQL_Latin1_General_CP1256_CI_AS" if winning_expr["Item_Catalog"][0].startswith("native") else "")
            en_e = tmpl.format(col="itm_name_en_encrypt", out=out_type) + (" COLLATE SQL_Latin1_General_CP1256_CI_AS" if winning_expr["Item_Catalog"][0].startswith("native") else "")
            section(lines, conn, "1f. Full Item_Catalog Decryption Coverage + Watchdog Names", f"""
                SELECT COUNT(*) AS total,
                       SUM(CASE WHEN itm_name_ar_encrypt IS NOT NULL THEN 1 ELSE 0 END) AS ar_nonnull,
                       SUM(CASE WHEN ({ar_e}) IS NOT NULL THEN 1 ELSE 0 END) AS ar_dec_ok,
                       SUM(CASE WHEN itm_name_en_encrypt IS NOT NULL THEN 1 ELSE 0 END) AS en_nonnull,
                       SUM(CASE WHEN ({en_e}) IS NOT NULL THEN 1 ELSE 0 END) AS en_dec_ok
                FROM dbo.Item_Catalog WITH (NOLOCK)
            """, {"pp": kval})
            section(lines, conn, "1g. Watchdog Items Decrypted", f"""
                SELECT itm_id, itm_unit1_unit3, itm_def_pharm_price, itm_def_sell_price,
                       {ar_e} AS name_ar, {en_e} AS name_en
                FROM dbo.Item_Catalog WITH (NOLOCK)
                WHERE itm_id IN (38768, 84039, 84179)
            """, {"pp": kval})

        # 2. Fixed sys.assemblies, UQ, CK
        section(lines, conn, "2a. User CLR Assemblies (fixed)", """
            SELECT assembly_id, name, permission_set_desc, clr_name, is_user_defined, create_date, modify_date
            FROM sys.assemblies WITH (NOLOCK) WHERE is_user_defined = 1 ORDER BY name
        """)
        section(lines, conn, "2b. Unique & Check Constraints", """
            SELECT 'UQ' AS kind, OBJECT_NAME(parent_object_id) AS tbl, name, '' AS defn
            FROM sys.key_constraints WITH (NOLOCK) WHERE type = 'UQ'
            UNION ALL
            SELECT 'CK', OBJECT_NAME(parent_object_id), name, definition
            FROM sys.check_constraints WITH (NOLOCK)
        """)

        # 3. New columns population check (Dec 2026)
        section(lines, conn, "3. New Columns Population Check", """
            SELECT 'Employee.e_print_disc' AS col, COUNT(*) AS rows, SUM(CASE WHEN e_print_disc IS NOT NULL THEN 1 ELSE 0 END) AS non_null, MAX(e_print_disc) AS max_val FROM dbo.Employee WITH (NOLOCK)
            UNION ALL
            SELECT 'Item_Catalog.itm_send_to_electronic', COUNT(*), SUM(CASE WHEN itm_send_to_electronic IS NOT NULL THEN 1 ELSE 0 END), MAX(itm_send_to_electronic) FROM dbo.Item_Catalog WITH (NOLOCK)
            UNION ALL
            SELECT 'SendEmail_Jobs.sto_id_str', COUNT(*), SUM(CASE WHEN sto_id_str IS NOT NULL THEN 1 ELSE 0 END), NULL FROM dbo.SendEmail_Jobs WITH (NOLOCK)
        """)

        # 4. Clients still on 13.0.90
        section(lines, conn, "4. Logins on 13.0.90 After 2026-09-22", """
            SELECT lg_usr_id, computer_nm, prog_ver, COUNT(*) AS logins, MIN(lg_begin_tm) AS first_dt, MAX(lg_begin_tm) AS last_dt
            FROM dbo.log_users WITH (NOLOCK)
            WHERE lg_begin_tm >= '2026-09-22'
            GROUP BY lg_usr_id, computer_nm, prog_ver
            ORDER BY prog_ver, last_dt DESC
        """)

        # 5. The 371,909 typo + offsetting activity (2026-09-20) + cust_id 1, 27, 54
        section(lines, conn, "5a. F_Transaction_Header on 2026-09-20 (val > 5000)", """
            SELECT fh_id, fh_trans_type, fh_trans_type2, fh_from_type, fh_from_id, fh_to_type, fh_to_id, fh_form_type, fh_value, fh_notes, sec_insert_uid, sec_insert_date
            FROM dbo.F_Transaction_Header WITH (NOLOCK)
            WHERE sec_insert_date >= '2026-09-20' AND sec_insert_date < '2026-09-21' AND fh_value >= 5000
            ORDER BY sec_insert_date
        """)
        section(lines, conn, "5b. F_Transaction_Header Manual Cash-In/Out by Customer in 2026 (excl 148221, 148223)", """
            SELECT c.cust_id, c.cust_code, c.cust_name_ar,
                   SUM(CASE WHEN f.fh_from_type='1' AND f.fh_form_type=0 THEN f.fh_value ELSE 0 END) AS cash_in_2026,
                   SUM(CASE WHEN f.fh_from_type='1' AND f.fh_form_type=0 THEN 1 ELSE 0 END) AS in_cnt,
                   SUM(CASE WHEN f.fh_to_type='1' AND f.fh_form_type=0 THEN f.fh_value ELSE 0 END) AS cash_out_2026,
                   SUM(CASE WHEN f.fh_to_type='1' AND f.fh_form_type=0 THEN 1 ELSE 0 END) AS out_cnt
            FROM dbo.F_Transaction_Header f WITH (NOLOCK)
            LEFT JOIN dbo.Customer c WITH (NOLOCK)
                ON c.cust_id = CASE WHEN f.fh_from_type='1' THEN f.fh_from_id ELSE f.fh_to_id END
            WHERE f.sec_insert_date >= '2026-01-01'
              AND f.fh_form_type = 0
              AND f.fh_trans_type = '1'
              AND (f.fh_from_type='1' OR f.fh_to_type='1')
              AND f.fh_id NOT IN (148221, 148223)
            GROUP BY c.cust_id, c.cust_code, c.cust_name_ar
            HAVING SUM(CASE WHEN f.fh_to_type='1' THEN f.fh_value ELSE 0 END) >= 100
                OR SUM(CASE WHEN f.fh_from_type='1' THEN f.fh_value ELSE 0 END) >= 5000
            ORDER BY cash_out_2026 DESC, cash_in_2026 DESC
        """)
        section(lines, conn, "5c. All Activity on cust_id = 54 (Instapay - Peter) & Recent F_Notices", """
            SELECT 'FTH' AS src, fh_id AS id, sec_insert_date, fh_trans_type+'-'+fh_trans_type2+'-'+fh_from_type+'-'+fh_to_type AS pat, fh_value AS val, fh_notes AS note
            FROM dbo.F_Transaction_Header WITH (NOLOCK)
            WHERE (fh_from_type='1' AND fh_from_id=54) OR (fh_to_type='1' AND fh_to_id=54)
            ORDER BY sec_insert_date DESC
        """)
        section(lines, conn, "5d. Latest 15 F_Notices (incl. 8.01M offset check)", """
            SELECT TOP 15 fn_id, fn_type, fn_who_type, fn_who_id, fn_value, fn_cause_id, fn_notes, sec_insert_uid, sec_insert_date
            FROM dbo.F_Notices WITH (NOLOCK)
            ORDER BY fn_id DESC
        """)

        # 6. Shift_Changes deep audit (2024 monthly + 2026 mismatches + visa counts)
        section(lines, conn, "6a. Shift_Changes Formula Match by Year-Month (2024-2026)", """
            SELECT YEAR(sec_insert_date) AS yr, MONTH(sec_insert_date) AS mo, COUNT(*) AS shifts,
                   SUM(CASE WHEN ABS((ISNULL(sc_act_cash,0) + ISNULL(sc_start_cash,0)) - ISNULL(sc_curr_cash,0)) < 0.05 THEN 1 ELSE 0 END) AS exact_match,
                   SUM(CASE WHEN ABS((ISNULL(sc_act_cash,0) + ISNULL(sc_start_cash,0)) - ISNULL(sc_curr_cash,0)) >= 0.05 THEN 1 ELSE 0 END) AS diff_cnt,
                   CAST(AVG((ISNULL(sc_act_cash,0) + ISNULL(sc_start_cash,0)) - ISNULL(sc_curr_cash,0)) AS DECIMAL(18,2)) AS avg_diff,
                   CAST(MIN((ISNULL(sc_act_cash,0) + ISNULL(sc_start_cash,0)) - ISNULL(sc_curr_cash,0)) AS DECIMAL(18,2)) AS min_diff,
                   CAST(MAX((ISNULL(sc_act_cash,0) + ISNULL(sc_start_cash,0)) - ISNULL(sc_curr_cash,0)) AS DECIMAL(18,2)) AS max_diff
            FROM dbo.Shift_Changes WITH (NOLOCK)
            GROUP BY YEAR(sec_insert_date), MONTH(sec_insert_date)
            ORDER BY yr, mo
        """)
        section(lines, conn, "6b. Sample 15 Non-Zero Shift Variances in 2026", """
            SELECT TOP 15 sc_id, sec_insert_date, sc_start_cash, sc_curr_cash, sc_act_cash, sc_trans_value,
                   CAST((ISNULL(sc_act_cash,0) + ISNULL(sc_start_cash,0)) - ISNULL(sc_curr_cash,0) AS DECIMAL(18,2)) AS cash_diff,
                   sc_curr_credit, sc_act_credit, sc_visa_curr_count, sc_visa_act_count, sec_insert_uid
            FROM dbo.Shift_Changes WITH (NOLOCK)
            WHERE sec_insert_date >= '2026-01-01'
              AND ABS((ISNULL(sc_act_cash,0) + ISNULL(sc_start_cash,0)) - ISNULL(sc_curr_cash,0)) >= 0.05
            ORDER BY ABS((ISNULL(sc_act_cash,0) + ISNULL(sc_start_cash,0)) - ISNULL(sc_curr_cash,0)) DESC
        """)
        section(lines, conn, "6c. Sample 12 Visa Count Mismatches in 2026", """
            SELECT TOP 12 sc_id, sec_insert_date, sc_curr_credit, sc_act_credit, sc_visa_curr_count, sc_visa_act_count, sec_insert_uid
            FROM dbo.Shift_Changes WITH (NOLOCK)
            WHERE sec_insert_date >= '2026-01-01'
              AND ISNULL(sc_visa_act_count,0) <> ISNULL(sc_visa_curr_count,0)
            ORDER BY sc_id DESC
        """)

        # 7. Remaining small mysteries
        section(lines, conn, "7a. 9 ICS_without_IC Rows", """
            SELECT ics.sto_id, ics.itm_id, ics.c_id, ics.itm_qty, ics.pharm_price, ics.sell_price, ics.sec_insert_date, ics.sec_update_date
            FROM dbo.Item_Class_Store ics WITH (NOLOCK)
            LEFT JOIN dbo.Item_Class ic WITH (NOLOCK)
                ON ic.stock_id = ics.sto_id AND ic.itm_id = ics.itm_id AND ic.c_id = ics.c_id
            WHERE ic.c_id IS NULL
        """)
        section(lines, conn, "7b. 7 Vendors With ven_parent_ven_id > 0", """
            SELECT v.ven_id, v.ven_name_ar, v.ven_parent_ven_id, p.ven_name_ar AS parent_name, v.ven_current_credit, v.ven_active
            FROM dbo.Vendor v WITH (NOLOCK)
            LEFT JOIN dbo.Vendor p WITH (NOLOCK) ON p.ven_id = v.ven_parent_ven_id
            WHERE ISNULL(v.ven_parent_ven_id,0) > 0
        """)
        section(lines, conn, "7c. 2 bill_typ=3 Bills Missing From sales_trans_payment stp_pt_id=3", """
            SELECT h.sth_id, h.sto_id, h.bill_typ, h.total_bill, h.total_bill_after_disc, h.sec_insert_date,
                   p.stp_pt_id, p.stp_value
            FROM dbo.sales_trans_h h WITH (NOLOCK)
            LEFT JOIN dbo.sales_trans_payment p WITH (NOLOCK)
                ON p.stp_sto_id = h.sto_id AND p.stp_sth_id = h.sth_id AND p.stp_pt_id = 3
            WHERE h.bill_typ = 3 AND p.stp_sth_id IS NULL
        """)
        section(lines, conn, "7d. Voided Purchase Bill (bill_status=1) & Rare Cash-Store Transfers", """
            SELECT 'PUR_STATUS1' AS src, pth_id AS id, sec_insert_date, sto_id, total_bill, pth_notice AS note
            FROM dbo.pur_trans_h WITH (NOLOCK) WHERE bill_status = 1
            UNION ALL
            SELECT 'FTH_RARE', fh_id, sec_insert_date, fh_from_id, fh_value,
                   fh_trans_type+'-'+fh_trans_type2+'-'+fh_from_type+'-'+fh_to_type+'-'+CAST(fh_form_type AS VARCHAR(5))+' | '+ISNULL(fh_notes,'')
            FROM dbo.F_Transaction_Header WITH (NOLOCK)
            WHERE (fh_trans_type='2' AND fh_to_type='5')
               OR (fh_from_type='3' AND fh_to_type='3' AND fh_form_type=0)
            ORDER BY src, id
        """)

    with open(OUT_PATH, "w", encoding="utf-8") as f:
        f.write("\n".join(lines) + "\n")
    print(f"Probe complete -> ./{OUT_PATH}")


if __name__ == "__main__":
    main()