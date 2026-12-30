# -*- coding: utf-8 -*-
"""
將 CAPTION 目錄內各 Excel 的 CAPTION 分頁整合進 SQLite 資料庫。

- 掃描腳本上階目錄（即 CAPTION 目錄）的 *.xlsx（跳過 ~$ 暫擋與 *.bak* 備份）
- 各檔須含「CAPTION」分頁（由 build-caption.py 產生），欄＝
  欄位次序／TW 欄位名稱／EN 欄位名稱／Field／備註
- 寫入 table SAP_B1_CAPTION：
    Table   = 檔名（轉大寫，如 OCRD／OITM）
    ID      = <TABLE>-<欄位次序補齊3碼>，如 OCRD-001（次序＝匯出欄行次序）
    TW NAME / EN NAME / Field / Remark = CAPTION 各欄（空值 → NULL）
- 資料庫可重現：每次執行 DROP 後重建

用法: python build-db.py [掃描目錄]
  預設: 本腳本的上階目錄（CAPTION 目錄）
"""
import os
import sqlite3
import sys
from glob import glob

import openpyxl

REPO_DIR = os.path.dirname(os.path.abspath(__file__))
DEFAULT_SCAN = os.path.dirname(REPO_DIR)  # CAPTION 目錄
DB_NAME = "SAP_B1_CAPTION.db"


def main():
    scan_dir = sys.argv[1] if len(sys.argv) > 1 else DEFAULT_SCAN
    db_path = os.path.join(REPO_DIR, DB_NAME)

    files = []
    for p in sorted(glob(os.path.join(scan_dir, "*.xlsx"))):
        base = os.path.basename(p)
        if base.startswith("~$") or ".bak" in base:
            continue
        files.append(p)
    if not files:
        raise SystemExit(f"找不到處理的 .xlsx 檔案: {scan_dir}")

    con = sqlite3.connect(db_path)
    cur = con.cursor()
    cur.execute('DROP TABLE IF EXISTS "SAP_B1_CAPTION"')
    cur.execute('''
        CREATE TABLE "SAP_B1_CAPTION" (
            "Table"   TEXT NOT NULL,
            "ID"      TEXT NOT NULL PRIMARY KEY,
            "TW NAME" TEXT,
            "EN NAME" TEXT,
            "Field"   TEXT,
            "Remark"  TEXT
        )
    ''')

    for path in files:
        table = os.path.splitext(os.path.basename(path))[0].upper()
        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
        if "CAPTION" not in wb.sheetnames:
            print(f"跳過 {table}（{os.path.basename(path)}）: 無 CAPTION 分頁")
            wb.close()
            continue
        rows = []
        for r in wb["CAPTION"].iter_rows(min_row=2, values_only=True):
            if r[0] is None:
                continue
            order = int(r[0])
            tw = r[1] if len(r) > 1 else None
            en = r[2] if len(r) > 2 else None
            field = r[3] if len(r) > 3 else None
            remark = r[4] if len(r) > 4 else None
            empty = lambda v: None if v is None or str(v).strip() == "" else str(v).strip()
            rows.append((
                table,
                f"{table}-{order:03d}",
                empty(tw),
                empty(en),
                empty(field),
                empty(remark),
            ))
        wb.close()
        cur.executemany('INSERT INTO "SAP_B1_CAPTION" VALUES (?,?,?,?,?,?)', rows)
        n_field = sum(1 for x in rows if x[4])
        print(f"{table}: {len(rows)} 列（Field 有值 {n_field}）| ID {rows[0][1]} … {rows[-1][1]}")

    con.commit()
    cur.execute('SELECT COUNT(*), COUNT("Field") FROM "SAP_B1_CAPTION"')
    n, nf = cur.fetchone()
    cur.execute('SELECT "Table", COUNT(*) FROM "SAP_B1_CAPTION" GROUP BY "Table" ORDER BY "Table"')
    dist = cur.fetchall()
    con.close()
    print(f"資料庫: {db_path}")
    print(f"總列數 {n} | Field 非 NULL {nf} | 分布 {dist}")


if __name__ == "__main__":
    main()