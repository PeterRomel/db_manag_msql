#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
====================================================================================================
GENIUS (e-Plus) PHARMACY ERP - INTERACTIVE EXECUTIVE BI COCKPIT (TIER 3)
====================================================================================================
Modern, high-speed local analytics powered by Streamlit, DuckDB, and Apache Parquet.
Fully updated to modern Streamlit specifications (Zero Deprecation Warnings).
====================================================================================================
"""

import io
import os
import duckdb
import pandas as pd
import plotly.express as px
import streamlit as st

# --------------------------------------------------------------------------------------------------
# 1. PAGE CONFIGURATION & CONTAINED RESPONSIVE STYLING
# --------------------------------------------------------------------------------------------------
st.set_page_config(
    page_title="Genius ERP Executive Cockpit",
    page_icon="💊",
    layout="wide",
    initial_sidebar_state="expanded",
)

st.markdown(
    """
    <style>
    /* Card Container: Strict containment so columns never collide */
    div[data-testid="stMetric"] {
        padding: 6px 10px;
        overflow: hidden;
    }

    /* Label (Title) */
    div[data-testid="stMetricLabel"] p {
        font-size: 0.82rem !important;
        font-weight: 600 !important;
        white-space: normal !important;
        line-height: 1.25 !important;
    }

    /* Primary Headline Number */
    div[data-testid="stMetricValue"] {
        font-size: 1.45rem !important;
        font-weight: 700 !important;
        white-space: nowrap !important;
    }

    /* Subtitle (Exact Ledger Amount) */
    div[data-testid="stMetricDelta"] {
        font-size: 0.78rem !important;
        white-space: normal !important;
    }
    </style>
    """,
    unsafe_allow_html=True,
)

# --------------------------------------------------------------------------------------------------
# 2. DUCKDB LAKEHOUSE CONNECTION & CACHING
# --------------------------------------------------------------------------------------------------
LAKEHOUSE_DIR = os.path.join(
    os.getcwd(), "Genius_Consolidated_Reports", "parquet_lakehouse"
)
PARQUET_SALES_LINES = os.path.join(LAKEHOUSE_DIR, "sales_line_items_complete.parquet")
PARQUET_SALES_H = os.path.join(LAKEHOUSE_DIR, "sales_invoices_complete.parquet")


@st.cache_resource
def get_duckdb_connection():
    """Initializes in-memory DuckDB analytical session."""
    return duckdb.connect(database=":memory:")


con = get_duckdb_connection()

# Guard: Verify Tier 2 Lakehouse availability
if not os.path.exists(PARQUET_SALES_LINES):
    st.error(
        f"⚠️ Parquet Lakehouse file not found at:\n`{PARQUET_SALES_LINES}`\n\n"
        "Please run `python export_genius_intelligence_v101.py 2` first to generate Tier 2 data."
    )
    st.stop()

# --------------------------------------------------------------------------------------------------
# 3. SIDEBAR: DYNAMIC ANALYTICAL CONTROLS
# --------------------------------------------------------------------------------------------------
st.sidebar.title("💊 Genius ERP Cockpit")
st.sidebar.caption("Executive Intelligence & Analytics Engine")

# Date Boundary Probing via fast metadata query
date_bounds = con.query(f"""
    SELECT 
        MIN(CAST(Sale_Date AS DATE)) as min_date,
        MAX(CAST(Sale_Date AS DATE)) as max_date
    FROM '{PARQUET_SALES_LINES}'
""").df()

min_avail_date = date_bounds["min_date"][0]
max_avail_date = date_bounds["max_date"][0]

st.sidebar.subheader("📅 Date Horizon")
date_range = st.sidebar.date_input(
    "Select Transaction Window",
    value=(min_avail_date, max_avail_date),
    min_value=min_avail_date,
    max_value=max_avail_date,
)

if isinstance(date_range, tuple) and len(date_range) == 2:
    start_date, end_date = date_range
else:
    start_date, end_date = min_avail_date, max_avail_date

st.sidebar.subheader("🔍 Medicine Search")
search_query = st.sidebar.text_input(
    "Search Arabic or English Trade Name",
    placeholder="e.g. Panadol, كتافلام...",
).strip()

st.sidebar.subheader("🏥 Store Filter")
store_choice = st.sidebar.selectbox(
    "Select Dispensing Branch",
    ["All Branches (جميع الفروع)", "Dispensary 47 (صيدلية نبيل كمال)"],
)

# --------------------------------------------------------------------------------------------------
# 4. HIGH-SPEED DUCKDB ANALYTICAL QUERY ENGINE
# --------------------------------------------------------------------------------------------------
where_clauses = [f"CAST(Sale_Date AS DATE) BETWEEN '{start_date}' AND '{end_date}'"]

if search_query:
    where_clauses.append(f"""
        (LOWER(Item_Name) LIKE '%{search_query.lower()}%' OR
         CAST(Internal_Code AS VARCHAR) LIKE '%{search_query}%' OR
         CAST(Item_ID AS VARCHAR) LIKE '%{search_query}%')
    """)

where_sql = " AND ".join(where_clauses)

# Executive KPIs Summary Query
kpi_query = f"""
    SELECT 
        COUNT(DISTINCT Bill_ID) AS Total_Invoices,
        COUNT(Line_No) AS Total_Dispensed_Lines,
        SUM(Net_Sold_Units) AS Total_Units_Sold,
        SUM(Net_Line_Revenue) AS Total_Revenue,
        SUM(Net_Line_COGS) AS Total_COGS,
        SUM(Realized_Gross_Profit) AS Total_Gross_Profit,
        SUM(Realized_Gross_Profit) / NULLIF(SUM(Net_Line_Revenue), 0) AS Gross_Margin_Perc
    FROM '{PARQUET_SALES_LINES}'
    WHERE {where_sql}
"""
df_kpi = con.query(kpi_query).df()

# --------------------------------------------------------------------------------------------------
# 5. DASHBOARD LAYOUT: HEADER & TWO-TIER METRIC CARDS
# --------------------------------------------------------------------------------------------------
st.title("Executive Revenue & Gross Profit Cockpit")
st.markdown(
    f"**Active Horizon:** `{start_date}` to `{end_date}` | "
    f"**Data Scope:** 100% Complete Historical Lakehouse"
)


# Helper function for executive compact formatting
def format_compact_curr(val: float) -> str:
    abs_v = abs(val)
    if abs_v >= 1_000_000_000:
        return f"{val / 1_000_000_000:,.2f}B L.E"
    elif abs_v >= 1_000_000:
        return f"{val / 1_000_000:,.2f}M L.E"
    elif abs_v >= 1_000:
        return f"{val / 1_000:,.2f}K L.E"
    else:
        return f"{val:,.2f} L.E"


col1, col2, col3, col4 = st.columns(4)

total_rev = float(df_kpi["Total_Revenue"][0] or 0.0)
total_cogs = float(df_kpi["Total_COGS"][0] or 0.0)
total_profit = float(df_kpi["Total_Gross_Profit"][0] or 0.0)
margin_perc = float((df_kpi["Gross_Margin_Perc"][0] or 0.0) * 100)
total_bills = int(df_kpi["Total_Invoices"][0] or 0)

with col1:
    with st.container(border=True):
        st.metric(
            label="Realized Net Revenue",
            value=format_compact_curr(total_rev),
            delta=f"{total_rev:,.2f} L.E",
            delta_color="off",
            help=f"Exact Realized Net Revenue: {total_rev:,.4f} L.E",
        )

with col2:
    with st.container(border=True):
        st.metric(
            label="Total Product Cost (COGS)",
            value=format_compact_curr(total_cogs),
            delta=f"{total_cogs:,.2f} L.E",
            delta_color="off",
            help=f"Exact Product Cost: {total_cogs:,.4f} L.E",
        )

with col3:
    with st.container(border=True):
        st.metric(
            label="Realized Gross Profit",
            value=format_compact_curr(total_profit),
            delta=f"{total_profit:,.2f} L.E",
            delta_color="off",
            help=f"Exact Gross Profit (Revenue - COGS): {total_profit:,.4f} L.E",
        )

with col4:
    with st.container(border=True):
        st.metric(
            label="Realized Margin %",
            value=f"{margin_perc:.2f}%",
            delta=f"↑ {total_bills:,} Invoices",
            delta_color="normal",
            help=f"Overall Realized Margin: {margin_perc:.4f}% across {total_bills:,} customer invoices",
        )

st.markdown("---")

# --------------------------------------------------------------------------------------------------
# 6. ANALYTICAL TABS (DEEP DRILL-DOWN WITH MODERN SYNTAX)
# --------------------------------------------------------------------------------------------------
tab1, tab2, tab3, tab4 = st.tabs(
    [
        "🏆 Top Revenue Medicines",
        "📈 Daily Profit Trend",
        "🔬 Margin Distribution Matrix",
        "📥 Live Slicer & Excel Export",
    ]
)

# TAB 1: Top Medicines
with tab1:
    st.subheader("Top 20 Dispensed Products by Net Revenue")
    top_items_query = f"""
        SELECT 
            Item_ID,
            Item_Name,
            CAST(SUM(Net_Sold_Units) AS DECIMAL(18,1)) AS Units_Sold,
            CAST(SUM(Net_Line_Revenue) AS DECIMAL(18,2)) AS Revenue,
            CAST(SUM(Net_Line_COGS) AS DECIMAL(18,2)) AS COGS,
            CAST(SUM(Realized_Gross_Profit) AS DECIMAL(18,2)) AS Profit,
            CAST(SUM(Realized_Gross_Profit) / NULLIF(SUM(Net_Line_Revenue), 0) * 100 AS DECIMAL(18,2)) AS Margin_Perc
        FROM '{PARQUET_SALES_LINES}'
        WHERE {where_sql}
        GROUP BY Item_ID, Item_Name
        ORDER BY Revenue DESC
        LIMIT 20
    """
    df_top = con.query(top_items_query).df()

    if not df_top.empty:
        fig_bar = px.bar(
            df_top,
            x="Revenue",
            y="Item_Name",
            orientation="h",
            color="Margin_Perc",
            color_continuous_scale="Viridis",
            labels={
                "Revenue": "Net Revenue (L.E)",
                "Item_Name": "Medicine",
                "Margin_Perc": "Margin %",
            },
            title="Top 20 Medicines (Color Gradient: Profit Margin %)",
        )
        fig_bar.update_layout(yaxis={"autorange": "reversed"}, height=550)

        # Updated modern syntax: width='stretch'
        st.plotly_chart(fig_bar, width="stretch")

        st.dataframe(
            df_top,
            width="stretch",
            hide_index=True,
            column_config={
                "Item_ID": st.column_config.NumberColumn("Item ID", format="%d"),
                "Item_Name": "Medicine Trade Name",
                "Units_Sold": st.column_config.NumberColumn(
                    "Packs Sold", format="%.1f"
                ),
                "Revenue": st.column_config.NumberColumn(
                    "Net Revenue", format="%.2f L.E"
                ),
                "COGS": st.column_config.NumberColumn("Total Cost", format="%.2f L.E"),
                "Profit": st.column_config.NumberColumn(
                    "Gross Profit", format="%.2f L.E"
                ),
                "Margin_Perc": st.column_config.NumberColumn(
                    "Margin %", format="%.2f%%"
                ),
            },
        )
    else:
        st.info("No records match the current filter selection.")

# TAB 2: Daily Trend
with tab2:
    st.subheader("Daily Revenue, COGS & Realized Gross Profit Trend")
    trend_query = f"""
        SELECT 
            CAST(Sale_Date AS DATE) AS Sale_Day,
            CAST(SUM(Net_Line_Revenue) AS DECIMAL(18,2)) AS Daily_Revenue,
            CAST(SUM(Net_Line_COGS) AS DECIMAL(18,2)) AS Daily_COGS,
            CAST(SUM(Realized_Gross_Profit) AS DECIMAL(18,2)) AS Daily_Profit
        FROM '{PARQUET_SALES_LINES}'
        WHERE {where_sql}
        GROUP BY CAST(Sale_Date AS DATE)
        ORDER BY Sale_Day ASC
    """
    df_trend = con.query(trend_query).df()

    if not df_trend.empty:
        fig_line = px.line(
            df_trend,
            x="Sale_Day",
            y=["Daily_Revenue", "Daily_COGS", "Daily_Profit"],
            labels={"value": "Amount (L.E)", "Sale_Day": "Date"},
            title="Operational Trajectory (Revenue vs COGS vs Gross Margin)",
            color_discrete_map={
                "Daily_Revenue": "#1F4E79",
                "Daily_COGS": "#E74C3C",
                "Daily_Profit": "#2ECC71",
            },
        )
        st.plotly_chart(fig_line, width="stretch")
    else:
        st.info("No records found for the selected dates.")

# TAB 3: Margin Matrix
with tab3:
    st.subheader("Profitability Spread & Pricing Power")
    margin_spread_query = f"""
        SELECT 
            CASE 
                WHEN Unit_Sale_Price < 50 THEN '1. Budget (< 50 L.E)'
                WHEN Unit_Sale_Price <= 150 THEN '2. Standard (50 - 150 L.E)'
                WHEN Unit_Sale_Price <= 500 THEN '3. Premium (151 - 500 L.E)'
                ELSE '4. Specialty (> 500 L.E)'
            END AS Price_Tier,
            COUNT(DISTINCT Item_ID) AS Unique_SKUs_Dispensed,
            CAST(SUM(Net_Sold_Units) AS DECIMAL(18,1)) AS Total_Units,
            CAST(SUM(Net_Line_Revenue) AS DECIMAL(18,2)) AS Total_Revenue,
            CAST(SUM(Realized_Gross_Profit) AS DECIMAL(18,2)) AS Total_Profit,
            CAST(SUM(Realized_Gross_Profit) / NULLIF(SUM(Net_Line_Revenue), 0) * 100 AS DECIMAL(18,2)) AS Realized_Margin_Perc
        FROM '{PARQUET_SALES_LINES}'
        WHERE {where_sql}
        GROUP BY 
            CASE 
                WHEN Unit_Sale_Price < 50 THEN '1. Budget (< 50 L.E)'
                WHEN Unit_Sale_Price <= 150 THEN '2. Standard (50 - 150 L.E)'
                WHEN Unit_Sale_Price <= 500 THEN '3. Premium (151 - 500 L.E)'
                ELSE '4. Specialty (> 500 L.E)'
            END
        ORDER BY Price_Tier ASC
    """
    df_margin_matrix = con.query(margin_spread_query).df()
    st.dataframe(
        df_margin_matrix,
        width="stretch",
        hide_index=True,
        column_config={
            "Price_Tier": "Price Tier",
            "Unique_SKUs_Dispensed": st.column_config.NumberColumn(
                "Distinct SKUs", format="%d"
            ),
            "Total_Units": st.column_config.NumberColumn("Total Units", format="%.1f"),
            "Total_Revenue": st.column_config.NumberColumn(
                "Revenue", format="%.2f L.E"
            ),
            "Total_Profit": st.column_config.NumberColumn(
                "Gross Profit", format="%.2f L.E"
            ),
            "Realized_Margin_Perc": st.column_config.NumberColumn(
                "Margin %", format="%.2f%%"
            ),
        },
    )

# TAB 4: Live Slicer & Excel Export (The Best of Both Worlds)
with tab4:
    st.subheader("Ad-Hoc Line Explorer & Instant Custom Excel Export")
    st.caption(
        "Filter and inspect raw transactional lines from the complete multi-year history, then download your exact selection."
    )

    limit_rows = st.slider("Display Row Limit", 100, 5000, 500)

    raw_lines_query = f"""
        SELECT 
            Bill_ID,
            Line_No,
            CAST(Sale_Date AS DATE) as Sale_Date,
            Item_ID,
            Internal_Code,
            International_Barcode,
            Item_Name,
            Net_Sold_Units,
            Unit_Sale_Price,
            Unit_Cost_COGS,
            Net_Line_Revenue,
            Net_Line_COGS,
            Realized_Gross_Profit
        FROM '{PARQUET_SALES_LINES}'
        WHERE {where_sql}
        ORDER BY Bill_ID DESC, Line_No ASC
        LIMIT {limit_rows}
    """
    df_raw = con.query(raw_lines_query).df()
    st.dataframe(df_raw, width="stretch", hide_index=True)

    # In-Memory Excel Export of Filtered Data
    if not df_raw.empty:
        buffer = io.BytesIO()
        with pd.ExcelWriter(buffer, engine="xlsxwriter") as excel_writer:
            df_raw.to_excel(
                excel_writer, sheet_name="Filtered_Sales_Lines", index=False
            )
            wb = excel_writer.book
            ws = excel_writer.sheets["Filtered_Sales_Lines"]
            ws.add_table(
                0,
                0,
                len(df_raw),
                len(df_raw.columns) - 1,
                {
                    "style": "Table Style Medium 9",
                    "columns": [{"header": c} for c in df_raw.columns],
                },
            )

        st.download_button(
            label="📥 Download This Filtered Selection as Styled Excel (.xlsx)",
            data=buffer.getvalue(),
            file_name=f"Genius_Custom_Sales_Extract_{start_date}_to_{end_date}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )
