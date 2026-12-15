# GoSHEETSEDIT AI 自動化介面與內建 MCP 規格書
# GoSHEETSEDIT AI Automation Interface & Built-in MCP Specification

> **版本 / Version**：`2.1.0`  
> **授權 / License**：Apache License 2.0 (`LICENSE`, `NOTICE`, `THIRD_PARTY_NOTICES.txt`)  
> **架構定位 / Model**：100% 離線單一執行檔（`GoSHEETSEDIT.exe`）直接內建 **Headless CLI** 與 **零依賴 `stdio` MCP Server（`GoSHEETSEDIT.exe mcp`）**，目標電腦不必安裝 Python 或 Node.js。

---

## 一、 三模態入口規範 (Three-Mode Entry Routing)

| 呼叫形式 | 執行模式 | 說明 |
| :--- | :--- | :--- |
| `GoSHEETSEDIT.exe mcp` | **Built-in MCP Server** | 啟動行程內零依賴 `stdio` JSON-RPC 2.0（Protocol `2024-11-05`），僅於 `stdout` 輸出標準 JSON-RPC 訊息，毫秒級執行工具且無冷啟動開銷。 |
| `GoSHEETSEDIT.exe <subcommand> ...` 或 `--version` / `--help` | **Headless CLI** | 無視窗背景執行、輸出 UTF-8 JSON、支援 `--report <file.json>` 原子寫入與標準退出碼（`0 / 1 / 2`）。 |
| `GoSHEETSEDIT.exe` 或 `GoSHEETSEDIT.exe <file.xlsx>` | **Desktop GUI** | 啟動桌面視窗（若已有視窗開啟則自動於現有視窗新增分頁）。 |

---

## 二、 四大安全紅線與退出碼契約 (Mandatory Safety Guardrails)

1. **嚴禁覆寫原檔（Non-Overwrite Guardrail）**：`convert`、`batch` 與 `query --output` 一律強制要求獨立 `--output` 路徑或資料夾。單檔輸出等同原檔，或目錄輸出等同／位於來源目錄內部，一律立即拒絕並回傳退出碼 **`2`** 與 `"code": "NON_OVERWRITE_VIOLATION"`（MCP 回傳 `"isError": true`）。
2. **原子寫入（Atomic Write）**：所有輸出試算表、查詢結果檔與 `--report <file.json>` 一律先寫入 `<target>.gosheetsedit.tmp` 再透過 `os.replace()` 原子替換，避免中途斷電或中斷造成檔案毀損。
3. **自動跳過鎖定與暫存檔**：掃描資料夾自動跳過 `~$*`（MS Excel 鎖定檔）、`*.tmp`、隱藏點檔與 `.git` / `node_modules` / `.venv` / `dist` / `build` / `__pycache__`。
4. **統一退出碼契約**：
   * `0`：全部成功（`status: "ok"`）。
   * `1`：`check` 檢出相容性提醒或公式錯誤（`status: "issues_found"`），或批次處理中有部分檔案失敗（`status: "partial_error"` / `"error"`）。
   * `2`：參數錯誤、路徑不存在、格式不支援或觸發 `NON_OVERWRITE_VIOLATION`。

---

## 三、 內建 MCP Server 掛載與 6 大工具 (Built-in stdio MCP)

### 零 Python 掛載設定 (`interfaces/mcp/mcp_config_example.json`)
```json
{
  "mcpServers": {
    "gosheetsedit": {
      "command": "C:\\path\\to\\GoSHEETSEDIT.exe",
      "args": ["mcp"]
    }
  }
}
```
支援標準 JSON-RPC 2.0 方法：`initialize`、`notifications/initialized`、`ping`、`tools/list`、`tools/call`。

### 6 大工具對照表

| MCP 工具名稱 | 對應 CLI 子指令 | 用途與必要參數 |
| :--- | :--- | :--- |
| `gosheetsedit_info` | `info [input]` | 查詢版本、Apache-2.0 授權、支援副檔名、`nonOverwriteGuardrail: true`、`mcpCommand`；選填 `input_path` 可同步檢查單一活頁簿工作表與儲存格數。 |
| `gosheetsedit_audit` | `audit <path>` | 唯讀盤點單檔或目錄（`input_path`, 選填 `mode`: `classic`/`modern`, `recursive`, `extensions`），回傳 `summary` 與 `items[]`。 |
| `gosheetsedit_check` | `check <path>` | 唯讀驗證 Excel 與 Google Sheets 交集相容性、安全字型、編碼提醒與公式錯誤（`#REF!`/`#NAME?`/`#DIV/0!`/`#VALUE!`/`#SPILL!`）；潔淨回 `0`，有問題回 `1`。 |
| `gosheetsedit_convert` | `convert <input> --output <out>` | 單檔安全轉換或 CSV 亂碼還原（`input_path`, `output`, 選填 `encoding`, `dry_run`）。輸入支援 `.xlsx`/`.csv`/`.tsv`/`.ods`/`.json`，輸出支援 `.xlsx`/`.csv`/`.tsv`/`.html`/`.json`。 |
| `gosheetsedit_batch` | `batch <input_dir> --output <out_dir>` | 遞迴安全批次重製整個資料夾為雙平台交集 `.xlsx`（`input_dir`, `output`, 選填 `recursive`, `extensions`, `dry_run`），完整鏡像子目錄結構且絕不修改原檔。 |
| `gosheetsedit_query` | `query <input> --sql <SELECT...>` | 透過內建唯讀 SQLite 對工作表（`sheet_1`, `sheet_2`...；欄位 `col_A`, `col_B`...）執行高速唯讀 `SELECT` 聚合、篩選與跨表關聯（`input_path`, `sql`, 選填獨立 `output` `.json`/`.csv`）。 |

---

## 四、 Headless CLI 指令範例 (PowerShell & Python)

```powershell
# 1. 查詢執行檔版本與能力
Start-Process -FilePath .\GoSHEETSEDIT.exe -ArgumentList 'info','--json','--report','.\info.json' -Wait -PassThru
Get-Content -Encoding UTF8 .\info.json

# 2. 唯讀盤點資料夾（不修改任何原檔）
.\GoSHEETSEDIT.exe audit .\raw_reports --mode classic --json --report .\audit.json | Out-Null

# 3. 單檔修復 Big5 CSV 亂碼並轉存標準 .xlsx
.\GoSHEETSEDIT.exe convert .\legacy_big5.csv --output .\clean\legacy_big5.xlsx --json --report .\conv.json | Out-Null

# 4. 遞迴安全批次重製整個資料夾至獨立輸出目錄
.\GoSHEETSEDIT.exe batch .\raw_reports --output .\clean_reports --json --report .\batch.json | Out-Null

# 5. 檢查重製結果之相容性與公式健康度（exit 0 = 零問題, exit 1 = 檢出問題）
.\GoSHEETSEDIT.exe check .\clean_reports --mode classic --json --report .\check.json | Out-Null

# 6. 對大型試算表執行高速唯讀 SQL 聚合查詢
.\GoSHEETSEDIT.exe query .\clean_reports\sales_100k.xlsx --sql "SELECT col_A, SUM(col_D) AS total FROM sheet_1 GROUP BY col_A" --json --report .\query.json | Out-Null
```

完整範例腳本請參閱：
* PowerShell：[`interfaces/examples/batch_rebuild.ps1`](./examples/batch_rebuild.ps1)
* Python：[`interfaces/examples/batch_rebuild.py`](./examples/batch_rebuild.py)

---

## 五、 雙平台交集相容規範摘要 (Excel & Google Sheets Intersection)

1. **15 款雙平台安全字型**：`Microsoft JhengHei`、`PMingLiU`、`DFKai-SB`、`Calibri`、`Arial`、`Arial Black`、`Verdana`、`Tahoma`、`Trebuchet MS`、`Impact`、`Times New Roman`、`Georgia`、`Cambria`、`Garamond`、`Courier New`。
2. **雙模式函數白名單**：
   * `classic`（預設）：127 個 Excel 2016+ 與 Google Sheets 通用商務函數，舊版企業電腦零 `#NAME?` 報錯。
   * `modern`（選用）：額外解鎖 `XLOOKUP`、`XMATCH`、`TEXTJOIN`、`CONCAT`、`IFS`、`SWITCH`、`MAXIFS`、`MINIFS`、`FILTER`、`SORT`、`UNIQUE`、`SORTBY`、`SEQUENCE`、`LET`（匯出 `.xlsx` 自動補齊標準前綴）。
3. **唯讀 SQL 查詢欄位映射**：工作表依序對應 `sheet_1`、`sheet_2`...，欄名對應 `col_A`、`col_B`...（禁止任何寫入或 DDL 指令）。
