import os
import pyodbc

NEW_SERVER = "localhost,1434"  # Isolated second container ONLY
NEW_USER = "sa"
NEW_PASS = os.getenv("GENIUS_NEW_DB_PASSWORD", "Emma@2015")
BAK_FILENAME = "Genius_20261206_131800.bak"
TARGET_DB = "Genius_New"

os.makedirs("outputs", exist_ok=True)
out_file = "outputs/new_backup_inspection.txt"
bak_path_in_container = f"/backups/{BAK_FILENAME}"

conn_str = (
    f"DRIVER={{ODBC Driver 18 for SQL Server}};"
    f"SERVER={NEW_SERVER};DATABASE=master;UID={NEW_USER};PWD={NEW_PASS};"
    f"TrustServerCertificate=yes;"
)

with open(out_file, "w", encoding="utf-8") as f:
    try:
        conn = pyodbc.connect(conn_str, autocommit=True)
        cur = conn.cursor()

        cur.execute("SELECT @@VERSION")
        f.write("=== CONTAINER SQL VERSION ===\n")
        f.write(cur.fetchone()[0] + "\n\n")

        # 1. Inspect backup header
        f.write("=== RESTORE HEADERONLY ===\n")
        cur.execute(f"RESTORE HEADERONLY FROM DISK = N'{bak_path_in_container}'")
        hdr_cols = [d[0] for d in cur.description]
        hdr_rows = cur.fetchall()
        for r in hdr_rows:
            row_dict = dict(zip(hdr_cols, r))
            for k in [
                "BackupName",
                "BackupType",
                "Compressed",
                "DatabaseName",
                "BackupStartDate",
                "BackupFinishDate",
                "BackupSize",
                "CompressedBackupSize",
                "SoftwareVersionMajor",
                "SoftwareVersionMinor",
                "SoftwareVersionBuild",
                "DatabaseVersion",
                "RecoveryModel",
                "ServerName",
            ]:
                f.write(f"  {k}: {row_dict.get(k)}\n")
            f.write("-" * 50 + "\n")

        # 2. Inspect MDF/LDF logical files
        f.write("\n=== RESTORE FILELISTONLY ===\n")
        cur.execute(f"RESTORE FILELISTONLY FROM DISK = N'{bak_path_in_container}'")
        fl_cols = [d[0] for d in cur.description]
        fl_rows = [dict(zip(fl_cols, r)) for r in cur.fetchall()]
        for r in fl_rows:
            f.write(
                f"  LogicalName={r['LogicalName']} | Type={r['Type']} | "
                f"SizeMB={round(r['Size'] / (1024*1024), 2)} | PhysicalName={r['PhysicalName']}\n"
            )

        # 3. Check if direct restore is safe & supported
        if len(hdr_rows) == 0:
            f.write("\nERROR: No backup sets found in file.\n")
        else:
            hdr0 = dict(zip(hdr_cols, hdr_rows[0]))
            ver_major = int(hdr0.get("SoftwareVersionMajor") or 0)
            bkp_type = int(hdr0.get("BackupType") or 0)

            if bkp_type != 1:
                f.write(
                    f"\nSTOPPED: BackupType={bkp_type} (1=Full, 2=Log, 5=Differential). Not a standalone Full backup.\n"
                )
            elif ver_major < 10:
                f.write(
                    f"\nSTOPPED: SoftwareVersionMajor={ver_major} (SQL 2000=8, 2005=9). "
                    "SQL 2022 cannot restore this directly; run through your Win7/SQL 2008 bridge first, "
                    "then restore the bridged .bak into localhost,1434.\n"
                )
            else:
                move_clauses = []
                for r in fl_rows:
                    ext = (
                        "mdf"
                        if r["Type"] == "D"
                        else ("ldf" if r["Type"] == "L" else f"ndf_{r['FileId']}")
                    )
                    dest = f"/var/opt/mssql/data/{TARGET_DB}_{r['LogicalName']}.{ext}"
                    move_clauses.append(f"MOVE N'{r['LogicalName']}' TO N'{dest}'")
                move_sql = ",\n    ".join(move_clauses)

                restore_sql = f"""
RESTORE DATABASE [{TARGET_DB}]
FROM DISK = N'{bak_path_in_container}'
WITH FILE = 1,
    {move_sql},
    REPLACE, STATS = 25;
"""
                f.write("\n=== EXECUTING RESTORE ===\n")
                f.write(restore_sql + "\n")
                cur.execute(restore_sql)
                while cur.nextset():
                    pass
                f.write(f"SUCCESS: Restored [{TARGET_DB}] on {NEW_SERVER}!\n")

        conn.close()
    except Exception as ex:
        f.write(f"\nEXCEPTION:\n{ex}\n")
        f.write(
            "\nNOTE: If SQL Server rejected the .bak header itself because it is SQL Server 2000 (v8), "
            "run the .bak through your Win7 + SQL 2008 bridge script once, and restore the resulting "
            "SQL-2008 .bak into this new container on port 1434.\n"
        )

print(f"Inspection/restore log written to: {out_file}")
