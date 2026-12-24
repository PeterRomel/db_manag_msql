#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
Automatically trims Genius DNA CSV references (201, 202, 203) to ONLY
active, operationally verified tables—removing all 115 empty tables
and all 34 legacy/UI/abandoned tables. Non-destructive (writes to a new folder).
"""

import os
import pandas as pd

# Adjust if your CSVs live in a different folder
INPUT_DIR = "Genius_DNA_Extraction"
if not os.path.exists(INPUT_DIR):
    INPUT_DIR = "."

OUTPUT_DIR = "Genius_DNA_Extraction_Trimmed"
os.makedirs(OUTPUT_DIR, exist_ok=True)

# Exact whitelist of operationally valid tables (case-insensitive match)
CORE_KEEP_TABLES = {
    # 1. Sales & Returns
    "sales_trans_h", "sales_trans_d", "sales_trans_payment",
    "sales_return", "sales_return_payment", "sales_visa_info",
    "sales_trans_h_del", "sales_trans_d_del",
    "sales_trans_d_modified_qnty", "sales_not_exist_modified",
    # 2. Procurement & Vendors
    "pur_trans_h", "pur_trans_d", "item_back_h", "item_back_d",
    "vendor", "vendor_extn", "vendor_credit_chng",
    "item_vendor", "item_vendor_history",
    # 3. Inventory, Catalog & Forensics
    "item_catalog", "item_objects", "item_class_store", "item_class",
    "ics_month_close", "stock_open", "stock_open_d",
    "store_trans_h", "store_trans", "inventory_h", "inventory_d",
    "item_quantity_changes", "item_expire_change", "item_changes",
    "watch_qty_chng", "destroy_causes", "company", "units",
    "scientific_groups", "groups", "item_formats", "item_origins",
    "item_usage_manner", "usage_causes", "item_usage_causes", "item_alternates",
    # 4. Customers & AR
    "customer", "customer_type", "customer_delivery",
    "customer_visa", "customer_credit_chng",
    # 5. POS Shifts, Treasury & GL
    "shift_changes", "shift_changes_d", "f_cash_store",
    "f_transaction_header", "f_transaction_header_ext",
    "f_transaction_header_savedeleterecords", "f_notices", "f_notices_causes",
    "f_papers", "bank", "f_account_chart", "f_account_settings",
    "other_expenses", "f_auto_doc_h", "f_auto_doc_d",
    # 6. Stores, Staff & Governance
    "ph_info", "store", "s_sto", "sys_setting", "sys_params",
    "employee", "users", "jobs", "qualifications",
    "emp_work_shifts", "emp_stores", "emp_cash_store", "log_users", "emp_salary",
}

FILES = [
    ("201- tables_overview.csv", "201- tables_overview_trimmed.csv"),
    ("202- columns_schema.csv", "202- columns_schema_trimmed.csv"),
    ("203- primary_keys.csv", "203- primary_keys_trimmed.csv"),
]

print(f"Reading from: {os.path.abspath(INPUT_DIR)}")
print(f"Writing to:   {os.path.abspath(OUTPUT_DIR)}\n")

for src_name, dst_name in FILES:
    src_path = os.path.join(INPUT_DIR, src_name)
    dst_path = os.path.join(OUTPUT_DIR, dst_name)
    if not os.path.exists(src_path):
        print(f"[SKIP] Not found: {src_path}")
        continue

    df = pd.read_csv(src_path)
    orig_rows = len(df)
    df_trimmed = df[df["table_name"].astype(str).str.lower().isin(CORE_KEEP_TABLES)].copy()
    new_rows = len(df_trimmed)

    df_trimmed.to_csv(dst_path, index=False)
    pct = (1 - new_rows / orig_rows) * 100 if orig_rows else 0
    print(f"[OK] {src_name:26s}: {orig_rows:4d} -> {new_rows:4d} rows (-{pct:.1f}%) | {df_trimmed['table_name'].nunique()} tables")