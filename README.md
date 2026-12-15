# GoSHEETSEDIT — Excel 與 Google Sheets 交集相容之離線高速試算表 (Offline Cross-Platform Spreadsheet)

> **版本 / Version**：`v2.1.0`  
> **授權 / License**：[Apache License 2.0](./LICENSE) | [版權與商標聲明 (NOTICE)](./NOTICE) | [第三方元件聲明](./THIRD_PARTY_NOTICES.txt)  
> **語言導覽 / Language**：[繁體中文介紹](#一核心特色與下載) | [English Overview](#english-overview) | [快速上手指南 (Quick Start)](./Quick_Start.md) | [AI 自動化與內建 MCP (AI Interface)](./interfaces/AI_INTERFACE.md)

**GoSHEETSEDIT**（`v2.1.0`，Apache License 2.0）是 **GoXEDIT** 離線生產力工具家族的單一執行檔商務試算表軟體。它免安裝、完全不連網、零雲端遙測，以 **Python PyWebView (Edge WebView2) + 內建 SQLite 混合雙引擎 + React 19 + HTML5 Canvas 2D 虛擬網格** 打造，嚴格把關 **Microsoft Excel 與 Google Sheets 雙平台交集相容**。

單一執行檔內建 **無頭命令列接口（Headless CLI）** 與 **零依賴本機 `stdio` MCP 伺服器（`GoSHEETSEDIT.exe mcp`）**。個人、企業團隊與外部 AI 代理不必安裝 Python，就能安全盤點試算表、還原舊版 CSV 中文亂碼、批次轉檔並執行高速唯讀 SQL 查詢。

本倉庫是 **GoSHEETSEDIT 官方公開發行與 AI 操作介面倉庫（不含原始碼）**，提供最新單一執行檔下載（GitHub Releases）、雙語快速上手指南、統一 AI 介面套件（`interfaces/`）與授權聲明。

---

## 一、 核心特色與下載

### 直接下載執行檔（Windows 10 / 11）
* 前往本倉庫 **[Releases 頁面](https://github.com/Lung2478/GoSHEETSEDIT/releases/latest)** 下載最新版 **`GoSHEETSEDIT.exe`**（免安裝單一執行檔，點兩下就能使用）。
* 發行包隨附 `Quick_Start.md`、中英文互動教學活頁簿（`Quick_Start_Manual_zh-TW.xlsx`、`Quick_Start_Manual_en.xlsx`）、`LICENSE`、`NOTICE`、`THIRD_PARTY_NOTICES.txt`、`interfaces/`（AI 規格書、Skill、MCP 設定與範例腳本）與 `SHA256SUMS.txt` 校驗檔。
* 下載後可用 PowerShell 驗證檔案完整性：
  ```powershell
  Get-FileHash .\GoSHEETSEDIT.exe -Algorithm SHA256
  ```

### 核心亮點
1. **內建 SQLite 混合雙引擎 ＋ HTML5 Canvas 2D 虛擬網格**：
   * 採稀疏儲存與自動暫存溢寫，十萬行大表的自動篩選、多層排序、樞紐分析表與唯讀 SQL 查詢都能毫秒級完成。
   * 支援四象限凍結窗格（含畫布拖曳凍結線）、MS Excel 風格 5 分頁「儲存格格式 (`Ctrl + 1`)」、合併儲存格跨格繪製、多樣框線、自動換列、負數紅字／會計格式、格式刷、智慧填滿、選擇性貼上、中文輸入法連續輸入、Windows 系統同步逐行／整頁捲動與 25%–200% 獨立縮放。
2. **完整 Excel 與 Google Sheets 交集相容**：
   * **15 款雙平台安全字型**（含微軟正黑體、新細明體、標楷體及 12 款常用西文字型），換電腦或上傳雲端都不跑版。
   * **雙模式公式引擎**：預設鎖定 127 個 Excel 2016+ 與 Google Sheets 經典通用函數（舊電腦零 `#NAME?` 錯誤）；進階可切換現代模式使用 `XLOOKUP`、`IFS`、`TEXTJOIN` 與動態陣列（`FILTER`、`SORT`、`UNIQUE`、`SEQUENCE`、`LET`），存檔時自動補齊標準前綴。
   * **條件式格式設色與資料驗證**：提供規則管理員、2/3 色漸層色階、翡翠綠資料橫條、自訂公式變色、重複／唯一值醒目提示，以及下拉清單與嚴格禁止／警告驗證。
   * **商務資料工具、樞紐分析表、浮動圖片與 8 類互動圖表**：支援表頭篩選、多層排序、移除重複、資料剖析、列欄群組大綱、樞紐分析表、儲存格附註、工作表保護、進階列印與浮水印 PDF、工作表浮動圖片雙向 `.xlsx`（支援 `Ctrl + V` 貼上截圖與舊檔內嵌附件安全提取），以及 8 類懸停數值提示圖表與 GoXEDIT 家族（`GoMDEDIT` / `GoDOCXEDIT` / `GoSLIDEEDIT`）雙向複製貼上。
   * **舊版 CSV 中文亂碼自動還原**：自動辨識 Big5 / CP950（含許功蓋位元組保護）、GBK、UTF-8 / UTF-16 與雙重編碼亂碼，並啟動非覆寫保護。
3. **AI-Ready 單檔內建 MCP 與無頭 CLI（全面防覆寫原檔）**：
   * **內建 MCP (`GoSHEETSEDIT.exe mcp`)**：免裝 Python，可在 Antigravity / Claude Desktop / Cursor 直接掛載 6 個工具（`gosheetsedit_info`、`gosheetsedit_audit`、`gosheetsedit_check`、`gosheetsedit_convert`、`gosheetsedit_batch`、`gosheetsedit_query`）。
   * **統一 Headless CLI**：直接呼叫 `info` / `audit` / `check` / `convert` / `batch` / `query`，強制指定獨立 `--output` 嚴禁覆寫原檔，全程原子寫入並輸出標準 UTF-8 JSON。

---

## 二、 給 AI 模型與自動化工作流的官方入口 (`interfaces/`)

* **完整 CLI 與 MCP 技術規格書**：[`interfaces/AI_INTERFACE.md`](./interfaces/AI_INTERFACE.md)
* **AI 代理人標準技能檔（Skill）**：[`interfaces/skills/gosheetsedit-operator/SKILL.md`](./interfaces/skills/gosheetsedit-operator/SKILL.md)
* **零 Python 單檔 MCP 掛載設定範例**：[`interfaces/mcp/mcp_config_example.json`](./interfaces/mcp/mcp_config_example.json)
* **安全批次重製範例腳本**：[`interfaces/examples/batch_rebuild.ps1`](./interfaces/examples/batch_rebuild.ps1) | [`interfaces/examples/batch_rebuild.py`](./interfaces/examples/batch_rebuild.py)

```powershell
# 1. 查詢版本、授權與內建 MCP 指令
Start-Process -FilePath .\GoSHEETSEDIT.exe -ArgumentList 'info','--json','--report','.\info.json' -Wait -PassThru
Get-Content -Encoding UTF8 .\info.json

# 2. 唯讀盤點資料夾內試算表與 CSV 的相容性與編碼狀態
.\GoSHEETSEDIT.exe audit .\legacy_sheets --json --report .\audit.json | Out-Null

# 3. 一站式安全批次重製至獨立輸出目錄（絕不覆寫原檔）
.\GoSHEETSEDIT.exe batch .\legacy_sheets --output .\rebuilt_clean --json --report .\batch.json | Out-Null
```

若同時使用 GoXEDIT 四套離線工具，可在 MCP 客戶端以單一設定檔並掛（不需安裝系統 Python）：

```json
{
  "mcpServers": {
    "gosheetsedit": { "command": "C:\\path\\to\\GoSHEETSEDIT.exe", "args": ["mcp"] },
    "godocxedit":   { "command": "C:\\path\\to\\GoDOCXEDIT.exe",   "args": ["mcp"] },
    "goslideedit":  { "command": "C:\\path\\to\\GoSLIDEEDIT.exe",  "args": ["mcp"] },
    "gomdedit":     { "command": "C:\\path\\to\\GoMDEDIT.exe",     "args": ["mcp"] }
  }
}
```

---

## 三、 授權條款與免責聲明 (License & Disclaimer)

本發行套組與公開 AI 介面採用 **[Apache License 2.0](./LICENSE)** 授權釋出，個人與企業皆可免費使用。版權與商標保留條款見 [`NOTICE`](./NOTICE)，內嵌之第三方元件授權聲明見 [`THIRD_PARTY_NOTICES.txt`](./THIRD_PARTY_NOTICES.txt)。

* 本倉庫僅提供發行說明、官方 AI 介面（`interfaces/`）與授權聲明，不含應用程式原始碼。
* 本軟體依現況（AS IS）提供，不附帶明示或默示擔保；執行批次轉換前建議先保留原始檔案備份。
* `Microsoft`、`Microsoft Office`、`Microsoft Excel` 為 Microsoft Corporation 商標；`Google`、`Google Workspace`、`Google Sheets` 為 Google LLC 商標；GoXEDIT 與上述公司無隸屬或背書關係。

---

## English Overview

**GoSHEETSEDIT** (`v2.1.0`, Apache License 2.0) is a portable, single-file, **100% offline** Windows spreadsheet built with **Python PyWebView (Edge WebView2) + embedded SQLite hybrid engine + React 19 + HTML5 Canvas 2D virtualized grid**. It targets the compatibility intersection of **Microsoft Excel and Google Sheets** — while embedding both a **Headless CLI** (with strict non-overwrite `--output` guardrails) and a **built-in zero-dependency `stdio` MCP Server (`GoSHEETSEDIT.exe mcp`)** directly inside the single executable.

This repository serves as the **official public release and AI interface hub (source-free)** for GoSHEETSEDIT, hosting portable executable releases, bilingual Quick Start documentation, AI interface specs (`interfaces/`), and license notices.

* **Download Latest Portable Executable**: [GitHub Releases](https://github.com/Lung2478/GoSHEETSEDIT/releases/latest)
* **Quick Start Guide (Bilingual)**: [`Quick_Start.md`](./Quick_Start.md)
* **AI Automation Interface, Skill & Built-in MCP Config**: [`interfaces/AI_INTERFACE.md`](./interfaces/AI_INTERFACE.md) | [`interfaces/skills/gosheetsedit-operator/SKILL.md`](./interfaces/skills/gosheetsedit-operator/SKILL.md) | [`interfaces/mcp/mcp_config_example.json`](./interfaces/mcp/mcp_config_example.json)
* **License**: [Apache License 2.0](./LICENSE) | [`NOTICE`](./NOTICE) | [`THIRD_PARTY_NOTICES.txt`](./THIRD_PARTY_NOTICES.txt)
