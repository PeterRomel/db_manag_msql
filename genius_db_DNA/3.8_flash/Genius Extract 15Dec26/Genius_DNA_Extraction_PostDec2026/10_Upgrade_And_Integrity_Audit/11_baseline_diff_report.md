# Baseline Diff Report (Pre-Dec-2026 vs Current Extraction)
- **Baseline Dir:** `Genius_DNA_Extraction`
- **Generated:** `2026-12-19 19:03:01`

## Tables Added / Dropped
- None (0 tables added/dropped).

## Column Changes
- **MODIFIED:** `dbo.Controls.c_controls` — max_length: 5 -> 6
- **ADDED:** `dbo.Employee.e_print_disc` — decimal(9)
- **ADDED:** `dbo.Item_Catalog.itm_send_to_electronic` — decimal(9)
- **ADDED:** `dbo.Item_Catalog_del.itm_data` — varchar(8000)
- **ADDED:** `dbo.SendEmail_Jobs.sto_id_str` — varchar(1000)
- **MODIFIED:** `dbo.User_Controls.c_allowed_controls` — max_length: 5 -> 6
- **MODIFIED:** `dbo.User_Controls.c_controls` — max_length: 5 -> 6

## Views / Procedures / Triggers Changes
- None.

## Top 20 Table Row-Count Deltas
- `F_Auto_Doc_d`: 393509 -> 423180 (`+29,671`)
- `watch_qty_chng`: 375362 -> 404138 (`+28,776`)
- `sales_trans_d`: 302122 -> 326009 (`+23,887`)
- `F_Auto_Doc_h`: 173626 -> 186595 (`+12,969`)
- `ICS_Month_Close`: 140762 -> 151854 (`+11,092`)
- `sales_trans_h`: 144764 -> 155703 (`+10,939`)
- `sales_trans_payment`: 144780 -> 155711 (`+10,931`)
- `F_Transaction_Header`: 149665 -> 160410 (`+10,745`)
- `pur_trans_d`: 58957 -> 63403 (`+4,446`)
- `Item_Vendor_history`: 95946 -> 99357 (`+3,411`)
- `Item_Class`: 31959 -> 33949 (`+1,990`)
- `Item_Class_Store`: 31993 -> 33958 (`+1,965`)
- `customer_credit_chng`: 12551 -> 13594 (`+1,043`)
- `Item_Vendor`: 84887 -> 85922 (`+1,035`)
- `vendor_credit_chng`: 12783 -> 13751 (`+968`)
- `pur_trans_h`: 11474 -> 12367 (`+893`)
- `sales_visa_info`: 4300 -> 4931 (`+631`)
- `sales_return_payment`: 6138 -> 6594 (`+456`)
- `sales_return`: 6138 -> 6594 (`+456`)
- `log_users`: 3744 -> 4006 (`+262`)
