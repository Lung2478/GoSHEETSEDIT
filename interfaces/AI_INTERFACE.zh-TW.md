# GoSHEETSEDIT AI 自動化介面與內建 MCP 技術規格書

> **版本**：`2.1.0` ｜ **授權**：Apache License 2.0（見 `LICENSE`、`NOTICE`、`THIRD_PARTY_NOTICES.txt`）  
> **語言**：繁體中文 ｜ [English](./AI_INTERFACE.md)

**GoSHEETSEDIT.exe** 是完全離線的 Windows 單一執行檔，內建 **無頭命令列（Headless CLI）** 與零依賴的 **模型上下文協定（MCP）** 伺服器（`GoSHEETSEDIT.exe mcp`）。目標電腦不必安裝 Python 或 Node.js，就能直接讓 AI 代理或腳本安全處理試算表。

---

## 一、 三種執行模式

| 呼叫方式 | 執行模式 | 行為說明 |
| :--- | :--- | :--- |
| `GoSHEETSEDIT.exe mcp` | **內建 MCP 伺服器** | 啟動行程內 `stdio` JSON-RPC 2.0 伺服器（協定版本 `2024-11-05`），只在 `stdout` 輸出標準 JSON-RPC 訊息，執行工具免子行程冷啟動。 |
| `GoSHEETSEDIT.exe <子指令> ...` 或 `--version` / `--help` | **無頭命令列** | 不開視窗於背景執行，輸出 UTF-8 JSON，支援以 `--report <file.json>` 寫入報告檔，並回傳標準退出碼（`0`、`1`、`2`）。 |
| `GoSHEETSEDIT.exe` 或 `GoSHEETSEDIT.exe <file.xlsx>` | **桌面視窗** | 啟動桌面編輯畫面；若已有視窗開啟，會自動在同視窗新增分頁。 |

---

## 二、 四項安全紅線與退出碼規則

1. **防覆寫保護（Non-Overwrite Guardrail）**：`convert`、`batch` 與 `query --output` 一律強制指定獨立的 `--output` 路徑或資料夾。只要單檔輸出撞到來源檔，或批次輸出目錄等於、位於來源目錄內部，程式就會拒絕寫入，回傳退出碼 `2` 與 `"code": "NON_OVERWRITE_VIOLATION"`（MCP 模式回傳 `"isError": true`）。
2. **原子寫入（Atomic Write）**：所有輸出的試算表、查詢結果與 `--report` 報告檔，都會先寫入暫存檔，再用 `os.replace()` 一次替換到位，防止中途斷電或中斷損毀檔案。
3. **自動略過鎖定與暫存檔**：掃描目錄時會自動略過 Excel 鎖定檔（`~$*`）、暫存檔（`*.tmp`）、隱藏點檔，以及 `.git`、`node_modules`、`.venv`、`dist`、`build`、`__pycache__`。
4. **退出碼定義**：
   * `0`：全部成功（`status: "ok"`）。
   * `1`：`check` 發現相容性提醒或公式錯誤（`status: "issues_found"`），或 `batch` 有部分檔案處理失敗（`status: "partial_error"` 或 `"error"`）。
   * `2`：參數錯誤、路徑不存在、格式不支援，或觸發 `NON_OVERWRITE_VIOLATION`。

---

## 三、 內建 MCP 掛載與 6 個工具

### 掛載設定範例（`interfaces/mcp/mcp_config_example.json`）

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

### 工具對照表

| MCP 工具名稱 | 對應無頭命令列子指令 | 用途與參數 |
| :--- | :--- | :--- |
| `gosheetsedit_info` | `info [input]` | 查詢版本、Apache-2.0 授權、支援副檔名、`nonOverwriteGuardrail: true` 與 `mcpCommand`；傳入選填參數 `input_path` 可同步檢視單一活頁簿的工作表與儲存格數。 |
| `gosheetsedit_audit` | `audit <path>` | 唯讀盤點單檔或目錄（必要參數 `input_path`；選填 `mode` 為 `classic` 或 `modern`、`recursive`、`extensions`），回傳 `summary` 與 `items[]`。 |
| `gosheetsedit_check` | `check <path>` | 唯讀檢查 Excel 與 Google Sheets 交集相容性、安全字型、編碼提醒與公式錯誤（`#REF!`、`#NAME?`、`#DIV/0!`、`#VALUE!`、`#SPILL!`）；零問題回 `0`，有問題回 `1`。 |
| `gosheetsedit_convert` | `convert <input> --output <out>` | 單檔安全轉換或還原 CSV 亂碼（必要參數 `input_path`、`output`；選填 `encoding`、`dry_run`）。輸入支援 `.xlsx`、`.csv`、`.tsv`、`.ods`、`.json`；輸出支援 `.xlsx`、`.csv`、`.tsv`、`.html`、`.json`。 |
| `gosheetsedit_batch` | `batch <input_dir> --output <out_dir>` | 遞迴將整個資料夾重製為雙平台交集 `.xlsx`（必要參數 `input_dir`、`output`；選填 `recursive`、`extensions`、`dry_run`），完整保留子目錄結構且絕不修改原檔。 |
| `gosheetsedit_query` | `query <input> --sql <SELECT...>` | 透過內建唯讀 SQLite 對工作表（`sheet_1`、`sheet_2`...；欄名 `col_A`、`col_B`...）執行高速唯讀 `SELECT` 聚合、篩選與跨表關聯（必要參數 `input_path`、`sql`；選填獨立 `output` `.json` 或 `.csv`）。 |

---

## 四、 無頭命令列使用範例（PowerShell）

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

# 5. 檢查輸出結果的相容性與公式錯誤（0 表示零問題，1 表示檢出問題）
.\GoSHEETSEDIT.exe check .\clean_reports --mode classic --json --report .\check.json | Out-Null

# 6. 對大型試算表執行唯讀 SQL 聚合查詢
.\GoSHEETSEDIT.exe query .\clean_reports\sales_100k.xlsx --sql "SELECT col_A, SUM(col_D) AS total FROM sheet_1 GROUP BY col_A" --json --report .\query.json | Out-Null
```

完整可執行範例腳本：
* PowerShell：[`interfaces/examples/batch_rebuild.ps1`](./examples/batch_rebuild.ps1)
* Python：[`interfaces/examples/batch_rebuild.py`](./examples/batch_rebuild.py)

---

## 五、 雙平台交集相容規範摘要

1. **15 款雙平台安全字型**：`Microsoft JhengHei`、`PMingLiU`、`DFKai-SB`、`Calibri`、`Arial`、`Arial Black`、`Verdana`、`Tahoma`、`Trebuchet MS`、`Impact`、`Times New Roman`、`Georgia`、`Cambria`、`Garamond`、`Courier New`。
2. **雙模式函數白名單**：
   * `classic`（預設）：127 個 Excel 2016+ 與 Google Sheets 通用商務函數，舊版企業電腦不出現 `#NAME?` 錯誤。
   * `modern`（選用）：額外開放 `XLOOKUP`、`XMATCH`、`TEXTJOIN`、`CONCAT`、`IFS`、`SWITCH`、`MAXIFS`、`MINIFS`、`FILTER`、`SORT`、`UNIQUE`、`SORTBY`、`SEQUENCE`、`LET`，匯出 `.xlsx` 時自動補齊標準相容前綴。
3. **唯讀 SQL 查詢對應規則**：工作表依序對應 `sheet_1`、`sheet_2`...，欄名對應 `col_A`、`col_B`...；禁止任何寫入或資料表結構修改指令。
