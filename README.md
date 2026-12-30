# SAP_CAPTION

SAP Business One 10.0 欄位名稱對照資料庫（SQLite），供整合開發時查詢 TW 名稱、EN 名稱與 SAP 標準 Field 的對應。

## 內容

`SAP_B1_CAPTION.db` — 資料表 `SAP_B1_CAPTION`：

| 欄位 | 說明 |
|---|---|
| `Table` | SAP 表名（如 `OCRD`、`OITM`） |
| `ID` | `<TABLE>-<欄位次序補齊3碼>`，如 `OCRD-001`；次序＝欄位匯出之欄行次序 |
| `TW NAME` | 繁體中文欄位名稱（匯出工作簿 TW 分頁表頭） |
| `EN NAME` | 英文欄位名稱（匯出工作簿 EN 分頁表頭） |
| `Field` | SAP 標準 Field 名稱；客戶自訂欄位為 `NULL` |
| `Remark` | 比對註記（同名多 Field 之指派依據、空白正規化、自訂欄位等） |

目前涵蓋：

| Table | 欄數 | Field 有值 | 備註 |
|---|---|---|---|
| OCRD | 423 | 396 | 未匹配 27 欄為客戶自訂欄位 |
| OITM | 392 | 346 | 未匹配 46 欄為客戶自訂欄位 |
| ORDR | 542 | 481 | 未匹配 61 欄為客戶自訂欄位；目錄 489 欄中 8 個巴西在地化欄位（序 482–489）未含於匯出 |
| OACT | 130 | 130 | 全部匹配（無客戶自訂欄位）；目錄 131 欄中 1 個 EU 在地化欄位（EUBPRelvnt）未含於匯出；Tax Definition 同名 2 Field 依目錄順序指派 |

## 資料來源

- **Field 目錄**：SAP B1 10.0 SDK Help 靜態文件
  `https://help.sap.com/doc/089315d8d0f8475a9fc84fb919b501a3/10.0/en-US/SDKHelp/<TABLE>.html`
  （依表名取頁面，解析 Field／Description／Type 目錄表；OCRD 使用工作簿內之目錄分頁）
- **TW／EN 名稱**：欄位匯出工作簿（`OACT.xlsx`、`OCRD.xlsx`、`OITM.xlsx`、`ORDR.xlsx`）之 CAPTION 分頁，由 `build-caption.py`（ORDR 起使用 `build-caption_V2.py`）產生

## 重建

Excel 先經 `build-caption.py`／`build-caption_V2.py` 產生 CAPTION 分頁後，執行：

```bash
python build-db.py
```

掃描上階目錄（CAPTION 目錄）所有 `*.xlsx`（自動排除 `~$` 暫擋與 `*.bak*` 備份），DROP 後重建資料表。

## 查詢範例

```sql
-- 某表全部欄位
SELECT * FROM "SAP_B1_CAPTION" WHERE "Table" = 'OITM' ORDER BY "ID";

-- 客戶自訂欄位（無 SAP 標準 Field）
SELECT "Table", "ID", "TW NAME" FROM "SAP_B1_CAPTION" WHERE "Field" IS NULL;

-- 依 TW 名稱找 Field
SELECT "Table", "Field" FROM "SAP_B1_CAPTION" WHERE "TW NAME" = '存貨計量單位';
```