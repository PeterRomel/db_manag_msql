import html
import math
import os
import re
import shutil
import subprocess
import urllib.parse
import pandas as pd
from sqlalchemy import create_engine, text

try:
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.worksheet.pagebreak import Break
    HAS_OPENPYXL = True
except ImportError:
    HAS_OPENPYXL = False

# =============================================================================
# 0. CONFIGURATION
# =============================================================================
SERVER = os.getenv("GENIUS_DB_SERVER", "localhost,1433")
DATABASE = os.getenv("GENIUS_DB_NAME", "genius")
USERNAME = os.getenv("GENIUS_DB_USER", "sa")
PASSWORD = os.getenv("GENIUS_DB_PASSWORD", "Emma@2015")

VERIFIED_PASSPHRASE = "Eplu$_Ph@rm@cy#2000"
PASSPHRASE = os.getenv("GENIUS_PASSPHRASE", VERIFIED_PASSPHRASE)

# Report text & layout settings (matches attached e-Plus PDF)
PHARMACY_LABEL = "صيدلية نبيل كمال"
REPORT_TITLE = "كميات أصناف صيدلية نبيل كمال بالوحدة الكبرى"
PRINT_TIMESTAMP_TEXT = "27/12/2026 _ 07:30ص"
PRINT_TIME_LABEL = "وقت الطباعة"

ROWS_PER_PAGE = 50
EXPIRY_CUTOFF_DATE = "2027-05-01"   # Strictly BEFORE May 2027 (expired + through 2027-04-30)

# Scope options:
#   "IN_STOCK_47"       -> Store 47 qty > 0 only (~3,407 items, ~69 pages) [DEFAULT]
#   "IN_STOCK_47_OR_48" -> Store 47 qty > 0 OR Store 48 qty > 0 (shows Store-48-only items too)
#   "EVER_TRANSACTED"   -> Any item with stock, sales, or purchases (like 134-page e-Plus PDF)
INCLUDE_SCOPE = "IN_STOCK_47"

# Display options
BLANK_ZERO_ALERTS = True   # Blank cells in 'منتهي الصلاحية' and 'مخزن ٩' when 0 (easier to scan)
SHOW_THOUSANDS_SEP = True  # Formats 1,234.50 instead of 1234.50

OUT_DIR = "outputs"
os.makedirs(OUT_DIR, exist_ok=True)
HTML_PATH = os.path.join(OUT_DIR, "Store47_Inventory_Print_A4.html")
PDF_PATH = os.path.join(OUT_DIR, "Store47_Inventory_Print_A4.pdf")
XLSX_PATH = os.path.join(OUT_DIR, "Store47_Inventory_Print_A4.xlsx")

# =============================================================================
# 1. DATABASE CONNECTION & SAFE READ
# =============================================================================
params = urllib.parse.quote_plus(
    f"DRIVER={{ODBC Driver 18 for SQL Server}};"
    f"SERVER={SERVER};DATABASE={DATABASE};UID={USERNAME};PWD={PASSWORD};"
    f"TrustServerCertificate=yes;"
)
engine = create_engine(f"mssql+pyodbc:///?odbc_connect={params}", pool_pre_ping=True)

ILLEGAL_XML_RE = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f]")


def clean_str(val) -> str:
    if val is None or (isinstance(val, float) and pd.isna(val)):
        return ""
    return ILLEGAL_XML_RE.sub("", str(val)).strip()


def resolve_working_passphrase(conn) -> tuple:
    test_sql = text(
        """
        SELECT TOP 1
            CAST(DECRYPTBYPASSPHRASE(CAST(:pp AS VARCHAR(100)), itm_name_en_encrypt) AS VARCHAR(200))
        FROM dbo.Item_Catalog WITH (NOLOCK)
        WHERE itm_name_en_encrypt IS NOT NULL
          AND SUBSTRING(itm_name_en_encrypt, 1, 4) = 0x01000000
        """
    )
    for candidate, source in ((PASSPHRASE, "env/default"), (VERIFIED_PASSPHRASE, "verified_fallback")):
        if not candidate:
            continue
        val = conn.execute(test_sql, {"pp": candidate}).scalar()
        if isinstance(val, str) and val.strip():
            return candidate, (source == "verified_fallback" and candidate != PASSPHRASE)
    return PASSPHRASE, False


def build_inventory_sql(scope: str) -> str:
    if scope == "IN_STOCK_47_OR_48":
        where_clause = "WHERE ISNULL(sa.qty_47_u3, 0) > 0 OR ISNULL(sa.qty_48_u3, 0) > 0"
    elif scope == "EVER_TRANSACTED":
        where_clause = """
        WHERE ISNULL(sa.qty_47_u3, 0) > 0
           OR ISNULL(sa.qty_48_u3, 0) > 0
           OR EXISTS (SELECT 1 FROM dbo.sales_trans_d sd WITH (NOLOCK) WHERE sd.itm_id = cat.itm_id)
           OR EXISTS (SELECT 1 FROM dbo.pur_trans_d pd WITH (NOLOCK) WHERE pd.itm_id = cat.itm_id)
        """
    else:  # IN_STOCK_47
        where_clause = "WHERE ISNULL(sa.qty_47_u3, 0) > 0"

    return f"""
    WITH stock_agg AS (
        SELECT
            ics.itm_id,
            SUM(CASE WHEN ics.sto_id = 47 AND ics.itm_qty > 0 THEN ics.itm_qty ELSE 0 END) AS qty_47_u3,
            SUM(CASE WHEN ics.sto_id = 47 AND ics.itm_qty > 0
                          AND ics.itm_expiry_date IS NOT NULL
                          AND CAST(ics.itm_expiry_date AS DATE) < CAST(:exp_cutoff AS DATE)
                     THEN ics.itm_qty ELSE 0 END) AS exp_47_u3,
            SUM(CASE WHEN ics.sto_id = 48 AND ics.itm_qty > 0 THEN ics.itm_qty ELSE 0 END) AS qty_48_u3
        FROM dbo.Item_Class_Store ics WITH (NOLOCK)
        WHERE ics.sto_id IN (47, 48)
        GROUP BY ics.itm_id
    )
    SELECT
        COALESCE(NULLIF(LTRIM(RTRIM(cat.itm_code)), ''), CAST(cat.itm_id AS VARCHAR(20))) AS item_code,
        COALESCE(
            NULLIF(LTRIM(RTRIM(
                CASE WHEN SUBSTRING(cat.itm_name_en_encrypt, 1, 4) = 0x01000000
                     THEN CAST(DECRYPTBYPASSPHRASE(CAST(:pp AS VARCHAR(100)), cat.itm_name_en_encrypt) AS VARCHAR(200)) COLLATE SQL_Latin1_General_CP1256_CI_AS
                     ELSE cat.itm_name_en END
            )), ''),
            NULLIF(LTRIM(RTRIM(
                CASE WHEN SUBSTRING(cat.itm_name_ar_encrypt, 1, 4) = 0x01000000
                     THEN CAST(DECRYPTBYPASSPHRASE(CAST(:pp AS VARCHAR(100)), cat.itm_name_ar_encrypt) AS VARCHAR(200)) COLLATE SQL_Latin1_General_CP1256_CI_AS
                     ELSE cat.itm_name_ar END
            )), ''),
            ''
        ) AS item_name_en,
        COALESCE(
            NULLIF(LTRIM(RTRIM(u1.u_name_ar)), ''),
            NULLIF(LTRIM(RTRIM(u1.u_name_en)), ''),
            ''
        ) AS unit_name,
        ROUND(ISNULL(sa.qty_47_u3, 0) / NULLIF(ISNULL(cat.itm_unit1_unit3, 1), 0), 2) AS qty_47,
        ROUND(ISNULL(cat.itm_def_sell_price, 0), 2) AS sell_price,
        ROUND(ISNULL(sa.exp_47_u3, 0) / NULLIF(ISNULL(cat.itm_unit1_unit3, 1), 0), 2) AS exp_qty,
        ROUND(ISNULL(sa.qty_48_u3, 0) / NULLIF(ISNULL(cat.itm_unit1_unit3, 1), 0), 2) AS qty_48
    FROM dbo.Item_Catalog cat WITH (NOLOCK)
    LEFT JOIN stock_agg sa ON sa.itm_id = cat.itm_id
    LEFT JOIN dbo.Units u1 WITH (NOLOCK) ON u1.u_id = cat.itm_unit1
    {where_clause}
    ORDER BY cat.itm_id
    """


def fmt_num(val, blank_zero: bool = False) -> str:
    try:
        num = float(val)
    except Exception:
        return ""
    if abs(num) < 0.005:
        return "" if blank_zero else "0.00"
    return f"{num:,.2f}" if SHOW_THOUSANDS_SEP else f"{num:.2f}"


def name_font_pt(name: str) -> float:
    n = len(name)
    if n <= 40:
        return 7.8
    if n <= 49:
        return 7.0
    if n <= 58:
        return 6.2
    return 5.5


# =============================================================================
# 2. BUILD EXACT A4 PAGINATED HTML (50 ROWS PER PAGE)
# =============================================================================
def build_html(df: pd.DataFrame) -> tuple:
    total_rows = len(df)
    total_pages = max(1, math.ceil(total_rows / ROWS_PER_PAGE))

    css = f"""
    @page {{
        size: A4 portrait;
        margin: 0;
    }}
    * {{
        box-sizing: border-box;
        -webkit-print-color-adjust: exact;
        print-color-adjust: exact;
    }}
    html, body {{
        margin: 0;
        padding: 0;
        background: #ffffff;
        color: #000000;
        font-family: "DejaVu Sans", "Noto Sans Arabic", "Liberation Sans", Arial, sans-serif;
    }}
    .page {{
        width: 210mm;
        height: 296.4mm;
        padding: 6mm 6mm 5mm 6mm;
        display: flex;
        flex-direction: column;
        page-break-after: always;
        break-after: page;
        overflow: hidden;
    }}
    .page:last-child {{
        page-break-after: auto;
        break-after: auto;
    }}
    .page-header {{
        position: relative;
        height: 15mm;
        margin-bottom: 1.5mm;
        direction: rtl;
    }}
    .hdr-right {{
        position: absolute;
        right: 1mm;
        top: 0;
        font-size: 10.5pt;
        font-weight: 700;
        white-space: nowrap;
    }}
    .hdr-center {{
        position: absolute;
        left: 0;
        right: 0;
        top: 3.5mm;
        text-align: center;
        font-size: 17.5pt;
        font-weight: 800;
        letter-spacing: -0.1pt;
        white-space: nowrap;
    }}
    table.inv-table {{
        width: 198mm;
        border-collapse: collapse;
        table-layout: fixed;
        direction: rtl;
        border: 1.75pt solid #000000;
    }}
    col.c-code  {{ width: 15mm; }}
    col.c-name  {{ width: 88mm; }}
    col.c-unit  {{ width: 14mm; }}
    col.c-qty   {{ width: 18mm; }}
    col.c-price {{ width: 18mm; }}
    col.c-exp   {{ width: 24mm; }}
    col.c-s48   {{ width: 21mm; }}

    table.inv-table thead th {{
        height: 6.4mm;
        background: #ffffff;
        color: #000000;
        font-size: 8.6pt;
        font-weight: 800;
        text-align: center;
        vertical-align: middle;
        padding: 0.8pt 2pt;
        white-space: nowrap;
        border-top: 1.75pt solid #000000;
        border-bottom: 1.75pt solid #000000;
        border-left: 0.6pt solid #222222;
        border-right: 0.6pt solid #222222;
    }}
    table.inv-table thead th:first-child {{ border-right: 1.75pt solid #000000; }}
    table.inv-table thead th:last-child  {{ border-left: 1.75pt solid #000000; }}

    table.inv-table tbody tr {{
        height: 5.0mm;
    }}
    table.inv-table tbody tr:nth-child(even) td {{
        background-color: #efefef;
    }}
    table.inv-table tbody td {{
        height: 5.0mm;
        padding: 0.5pt 2.4pt;
        vertical-align: middle;
        white-space: nowrap;
        overflow: hidden;
        text-overflow: ellipsis;
        border: 0.5pt solid #333333;
        font-size: 7.8pt;
        line-height: 1.0;
    }}
    table.inv-table tbody td:first-child {{ border-right: 1.75pt solid #000000; }}
    table.inv-table tbody td:last-child  {{ border-left: 1.75pt solid #000000; }}
    table.inv-table tbody tr:last-child td {{ border-bottom: 1.75pt solid #000000; }}

    td.col-code  {{ text-align: center; direction: ltr; font-size: 7.6pt; }}
    td.col-name  {{ text-align: left; direction: ltr; padding-left: 3pt; padding-right: 3pt; }}
    td.col-unit  {{ text-align: center; direction: rtl; font-size: 7.4pt; }}
    td.col-num   {{ text-align: right; direction: ltr; font-variant-numeric: tabular-nums; padding-right: 3pt; }}
    td.col-alert {{ text-align: right; direction: ltr; font-variant-numeric: tabular-nums; font-weight: 700; padding-right: 3pt; }}

    .page-footer {{
        margin-top: auto;
        padding-top: 2mm;
        height: 7mm;
        display: flex;
        justify-content: space-between;
        align-items: center;
        direction: ltr;
        font-size: 8.6pt;
    }}
    .ftr-left {{
        text-align: left;
        white-space: nowrap;
    }}
    .ftr-right {{
        text-align: right;
        white-space: nowrap;
    }}
    @media screen {{
        body {{ background: #d9d9d9; padding: 8mm 0; }}
        .page {{ background: #ffffff; margin: 0 auto 8mm auto; box-shadow: 0 2px 10px rgba(0,0,0,0.25); }}
    }}
    """

    page_blocks = []
    for p_idx in range(total_pages):
        start = p_idx * ROWS_PER_PAGE
        chunk = df.iloc[start : start + ROWS_PER_PAGE]
        row_html = []
        for _, r in chunk.iterrows():
            code_txt = html.escape(r["item_code"])
            name_raw = r["item_name_en"]
            name_txt = html.escape(name_raw)
            f_pt = name_font_pt(name_raw)
            unit_txt = html.escape(r["unit_name"])
            qty_txt = fmt_num(r["qty_47"], blank_zero=False)
            price_txt = fmt_num(r["sell_price"], blank_zero=False)
            exp_txt = fmt_num(r["exp_qty"], blank_zero=BLANK_ZERO_ALERTS)
            s48_txt = fmt_num(r["qty_48"], blank_zero=BLANK_ZERO_ALERTS)
            row_html.append(
                "<tr>"
                f"<td class='col-code'>{code_txt}</td>"
                f"<td class='col-name' style='font-size:{f_pt:.1f}pt;'>{name_txt}</td>"
                f"<td class='col-unit'>{unit_txt}</td>"
                f"<td class='col-num'>{qty_txt}</td>"
                f"<td class='col-num'>{price_txt}</td>"
                f"<td class='col-alert'>{exp_txt}</td>"
                f"<td class='col-alert'>{s48_txt}</td>"
                "</tr>"
            )

        block = f"""
        <section class="page">
          <div class="page-header">
            <div class="hdr-right">{html.escape(PHARMACY_LABEL)}</div>
            <div class="hdr-center">{html.escape(REPORT_TITLE)}</div>
          </div>
          <table class="inv-table">
            <colgroup>
              <col class="c-code"><col class="c-name"><col class="c-unit">
              <col class="c-qty"><col class="c-price"><col class="c-exp"><col class="c-s48">
            </colgroup>
            <thead>
              <tr>
                <th>الكود</th>
                <th>إسم الصنف</th>
                <th>الوحدة</th>
                <th>الكمية</th>
                <th>س.البيع</th>
                <th>منتهي الصلاحية</th>
                <th>مخزن ٩</th>
              </tr>
            </thead>
            <tbody>
              {''.join(row_html)}
            </tbody>
          </table>
          <div class="page-footer">
            <div class="ftr-left">Page {p_idx + 1} of {total_pages}</div>
            <div class="ftr-right"><span dir="ltr">{html.escape(PRINT_TIMESTAMP_TEXT)}</span>&nbsp;&nbsp;<span dir="rtl">{html.escape(PRINT_TIME_LABEL)}</span></div>
          </div>
        </section>
        """
        page_blocks.append(block)

    full_html = (
        "<!DOCTYPE html><html lang='ar'><head><meta charset='utf-8'>"
        f"<title>{html.escape(REPORT_TITLE)}</title>"
        f"<style>{css}</style></head><body>{''.join(page_blocks)}</body></html>"
    )
    return full_html, total_pages


def convert_html_to_pdf(html_path: str, pdf_path: str) -> str:
    # 1. Try WeasyPrint (native Pango/HarfBuzz Arabic shaping)
    try:
        from weasyprint import HTML
        HTML(html_path).write_pdf(pdf_path)
        return "weasyprint"
    except Exception:
        pass

    # 2. Try headless Chrome / Chromium CLI
    for bin_name in ("google-chrome", "chromium", "chromium-browser"):
        exe = shutil.which(bin_name)
        if exe:
            abs_html = os.path.abspath(html_path)
            abs_pdf = os.path.abspath(pdf_path)
            cmd = [
                exe,
                "--headless",
                "--disable-gpu",
                "--no-pdf-header-footer",
                f"--print-to-pdf={abs_pdf}",
                f"file://{abs_html}",
            ]
            res = subprocess.run(cmd, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
            if res.returncode == 0 and os.path.isfile(abs_pdf):
                return bin_name
    return "NONE"


# =============================================================================
# 3. BUILD MATCHING PRINT-READY EXCEL WORKBOOK (A4, RTL, 50 ROWS/PAGE)
# =============================================================================
def write_excel(df: pd.DataFrame, xlsx_path: str) -> bool:
    if not HAS_OPENPYXL:
        return False

    from openpyxl import Workbook
    wb = Workbook()
    ws = wb.active
    ws.title = "Inventory_47"
    ws.sheet_view.rightToLeft = True

    headers = ["الكود", "إسم الصنف", "الوحدة", "الكمية", "س.البيع", "منتهي الصلاحية", "مخزن ٩"]
    ws.append(headers)

    thick = Side(style="medium", color="000000")
    thin = Side(style="thin", color="333333")
    band_fill = PatternFill("solid", fgColor="EFEFEF")

    hdr_font = Font(name="Arial", size=9, bold=True, color="000000")
    data_font = Font(name="Arial", size=8, color="000000")
    alert_font = Font(name="Arial", size=8, bold=True, color="000000")

    ws.row_dimensions[1].height = 19
    for c_idx in range(1, 8):
        cell = ws.cell(row=1, column=c_idx)
        cell.font = hdr_font
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = Border(
            top=thick,
            bottom=thick,
            left=thick if c_idx == 1 else thin,
            right=thick if c_idx == 7 else thin,
        )

    total_rows = len(df)
    for i, r in enumerate(df.itertuples(index=False), start=2):
        idx0 = i - 2
        is_page_last = ((idx0 + 1) % ROWS_PER_PAGE == 0) or (idx0 == total_rows - 1)
        is_even_on_page = ((idx0 % ROWS_PER_PAGE) % 2 == 1)

        exp_val = None if (BLANK_ZERO_ALERTS and abs(float(r.exp_qty)) < 0.005) else float(r.exp_qty)
        s48_val = None if (BLANK_ZERO_ALERTS and abs(float(r.qty_48)) < 0.005) else float(r.qty_48)

        vals = [r.item_code, r.item_name_en, r.unit_name, float(r.qty_47), float(r.sell_price), exp_val, s48_val]
        ws.row_dimensions[i].height = 14.2
        for c_idx, val in enumerate(vals, start=1):
            cell = ws.cell(row=i, column=c_idx, value=val)
            cell.font = alert_font if c_idx in (6, 7) else data_font
            if is_even_on_page:
                cell.fill = band_fill
            cell.border = Border(
                top=thin,
                bottom=thick if is_page_last else thin,
                left=thick if c_idx == 1 else thin,
                right=thick if c_idx == 7 else thin,
            )
            if c_idx == 1:
                cell.alignment = Alignment(horizontal="center", vertical="center")
            elif c_idx == 2:
                cell.alignment = Alignment(horizontal="left", vertical="center", shrink_to_fit=True)
            elif c_idx == 3:
                cell.alignment = Alignment(horizontal="center", vertical="center")
            else:
                cell.number_format = "#,##0.00"
                cell.alignment = Alignment(horizontal="right", vertical="center")

        if ((idx0 + 1) % ROWS_PER_PAGE == 0) and (idx0 < total_rows - 1):
            ws.row_breaks.append(Break(id=i))

    # Auto-fit columns cleanly (within A4 portrait budget)
    max_name_len = max([len(str(x)) for x in df["item_name_en"].tolist()] + [20])
    widths = [10, min(max(max_name_len + 2, 42), 54), 9, 11, 11, 14, 12]
    for col_letter, w in zip("ABCDEFG", widths):
        ws.column_dimensions[col_letter].width = w

    # Exact A4 portrait narrow print setup + repeated header row + exact headers/footers
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.orientation = ws.ORIENTATION_PORTRAIT
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.page_margins.left = 0.22
    ws.page_margins.right = 0.22
    ws.page_margins.top = 0.62
    ws.page_margins.bottom = 0.45
    ws.page_margins.header = 0.18
    ws.page_margins.footer = 0.18
    ws.print_title_rows = "1:1"
    ws.print_area = f"A1:G{max(2, total_rows + 1)}"

    ws.oddHeader.right.text = f'&"Arial,Bold"&11{PHARMACY_LABEL}'
    ws.oddHeader.center.text = f'&"Arial,Bold"&17{REPORT_TITLE}'
    ws.oddHeader.left.text = ""
    ws.oddFooter.left.text = '&"Arial,Regular"&9Page &P of &N'
    ws.oddFooter.center.text = ""
    ws.oddFooter.right.text = f'&"Arial,Regular"&9{PRINT_TIMESTAMP_TEXT}   {PRINT_TIME_LABEL}'

    wb.save(xlsx_path)
    return True


def main():
    with engine.connect() as conn:
        conn.execute(text("SET TRANSACTION ISOLATION LEVEL READ UNCOMMITTED"))
        active_pp, used_fallback = resolve_working_passphrase(conn)
        sql = build_inventory_sql(INCLUDE_SCOPE)
        df = pd.read_sql(text(sql), conn, params={"pp": active_pp, "exp_cutoff": EXPIRY_CUTOFF_DATE})

    df["item_code"] = df["item_code"].map(clean_str)
    df["item_name_en"] = df["item_name_en"].map(clean_str)
    df["unit_name"] = df["unit_name"].map(clean_str)

    # Sort alphabetically by English name (matches e-Plus PDF order)
    df["_sort_key"] = df["item_name_en"].str.lower()
    df = df.sort_values(["_sort_key", "item_code"], ascending=[True, True]).drop(columns=["_sort_key"]).reset_index(drop=True)

    full_html, total_pages = build_html(df)
    with open(HTML_PATH, "w", encoding="utf-8") as f:
        f.write(full_html)

    pdf_engine = convert_html_to_pdf(HTML_PATH, PDF_PATH)
    xlsx_ok = write_excel(df, XLSX_PATH)

    dec_ok = int((df["item_name_en"] != "").sum())
    exp_items = int((df["exp_qty"] > 0.005).sum())
    s48_items = int((df["qty_48"] > 0.005).sum())
    pp_note = " (used verified fallback key)" if used_fallback else ""
    pdf_note = f"{PDF_PATH} [{pdf_engine}]" if pdf_engine != "NONE" else f"SKIPPED (open {HTML_PATH} in Chrome/Edge -> Ctrl+P, or pip install weasyprint)"

    print(
        f"Done: {len(df):,} items | {total_pages} pages (50/page) | Decrypted: {dec_ok:,}{pp_note} | "
        f"Expiring<May2027: {exp_items:,} | Store48>0: {s48_items:,}\n"
        f"HTML: {HTML_PATH}\nPDF:  {pdf_note}\nXLSX: {XLSX_PATH if xlsx_ok else 'SKIPPED (openpyxl missing)'}"
    )


if __name__ == "__main__":
    main()