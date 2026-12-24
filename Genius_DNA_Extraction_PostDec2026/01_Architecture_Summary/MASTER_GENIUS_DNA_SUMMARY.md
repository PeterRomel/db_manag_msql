# GENIUS (e-Plus) Post-Dec-2026 Database Architectural Blueprint

## 1. Environment Snapshot
- **Server / Version:** `aa3aaf58bdb6` — `16.0.4295.3` (RTM, Developer Edition (64-bit))
- **Database / Compat / Collation:** `genius` | Compat `100` | `SQL_Latin1_General_CP1256_CI_AS` | Recovery `SIMPLE`
- **Snapshot Timestamp:** `2026-12-19 17:02:39.247000`

## 2. High-Level Object Inventory
- **Total Tables:** 228 (`113` active / `115` empty)
- **Row-Count Drift (metadata vs exact COUNT(*)):** `11` tables
- **Columns:** 3,382
- **Primary Keys (rows):** 251 | **Foreign Keys:** 0 | **Unique Constraints:** 1 | **Check Constraints:** 1
- **Indexes (incl. HEAPs):** 329
- **Views:** 10 | **Stored Procedures:** 2
- **Functions:** 10 (`4` encrypted)
- **Triggers:** 7
- **CLR Assemblies:** 0 | **Synonyms:** 0 | **Extended Properties:** 0
- **Unresolved Local SQL Dependencies:** 0
- **Failed Upgrade Scripts (`sc_error` non-empty):** 609
- **Extraction Warnings/Errors:** 1

## 3. Top 20 Heaviest Active Tables (Exact Row Counts)

| Schema | Table Name | Exact Rows | Meta Drift | Data (KB) | All Indexes (KB) | Clustered |
| :--- | :--- | ---: | ---: | ---: | ---: | :---: |
| `dbo` | `F_Auto_Doc_d` | 423,180 | 2 | 140,192 | 140,192 | 1 |
| `dbo` | `watch_qty_chng` | 404,138 | 25 | 148,280 | 148,280 | 0 |
| `dbo` | `sales_trans_d` | 326,009 | 1 | 170,144 | 280,704 | 1 |
| `dbo` | `F_Auto_Doc_h` | 186,595 | 1 | 32,256 | 32,256 | 1 |
| `dbo` | `F_Transaction_Header` | 160,410 | 7 | 28,608 | 35,544 | 0 |
| `dbo` | `sales_trans_payment` | 155,711 | 1 | 12,800 | 12,800 | 1 |
| `dbo` | `sales_trans_h` | 155,703 | 11 | 76,336 | 111,224 | 0 |
| `dbo` | `ICS_Month_Close` | 151,854 | 0 | 16,440 | 16,440 | 0 |
| `dbo` | `Regions` | 141,021 | 0 | 17,848 | 17,848 | 1 |
| `dbo` | `_cat_disc` | 138,236 | 0 | 5,512 | 5,512 | 0 |
| `dbo` | `Item_Vendor_history` | 99,357 | 215 | 15,240 | 19,672 | 0 |
| `dbo` | `Item_Vendor` | 85,922 | 0 | 17,616 | 33,248 | 1 |
| `dbo` | `pur_trans_d` | 63,403 | 0 | 24,856 | 42,704 | 1 |
| `dbo` | `Item_Usage_Causes` | 48,457 | 0 | 1,792 | 3,392 | 0 |
| `dbo` | `Item_Catalog` | 43,572 | 2 | 105,720 | 114,552 | 0 |
| `dbo` | `Item_Class_Store` | 33,958 | 0 | 12,984 | 18,104 | 0 |
| `dbo` | `Item_Class` | 33,949 | 3 | 18,816 | 21,568 | 1 |
| `dbo` | `Item_Objects` | 30,912 | 0 | 4,352 | 8,128 | 1 |
| `dbo` | `Vendors_Catalogs` | 20,101 | 0 | 2,240 | 2,240 | 1 |
| `dbo` | `vendor_credit_chng` | 13,751 | 0 | 5,376 | 5,376 | 1 |

## 4. Directory Layout
```text
Genius_DNA_Extraction_PostDec2026/
├── 00_SHARE_WITH_AI_DIGEST.txt      -> Compact executive bundle to share first
├── 01_Architecture_Summary/         -> MASTER_GENIUS_DNA_SUMMARY.md
├── 02_Tables_Structure/             -> Overview, cols, PK/FK/UQ/CK/DF, indexes, types, deps
├── 03_Table_Samples/
│   ├── first10/ & latest10/         -> Chronological & newest rows (with decrypted names)
│   ├── active_tables_list.csv & unused_empty_tables_list.csv
│   └── all_used_samples_first10.txt & all_used_samples_latest10.txt
├── 04_Views/                        -> Metadata, output columns, full SQL DDL
├── 05_Stored_Procedures/            -> Metadata, params, full SQL DDL
├── 06_Functions/                    -> Metadata, params, full SQL DDL (incl. IsEncrypted)
├── 07_Triggers/                     -> Metadata, DML/DDL events, full SQL DDL
├── 08_Security_And_Environment/     -> Server, files, backups, principals, config snapshot
├── 09_Full_Reference_Tables/        -> Full CSVs for small tables + decrypted Controls/GL
└── 10_Upgrade_And_Integrity_Audit/  -> Versions, Dec scripts, encryption, bitmasks, probes, diff
```
