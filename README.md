# GoSHEETSEDIT — Excel 與 Google Sheets 交集相容離線試算表

> **版本**：`v2.1.0` ｜ **授權**：[Apache License 2.0](./LICENSE) ｜ [版權與商標聲明](./NOTICE) ｜ [第三方元件聲明](./THIRD_PARTY_NOTICES.txt)  
> **導覽**：[下載與核心特色](#一-下載與核心特色) ｜ [快速上手指南](./Quick_Start.md) ｜ [AI 介面規格](./interfaces/AI_INTERFACE.zh-TW.md) ｜ [English](#english-overview)

**GoSHEETSEDIT**（`v2.1.0`）是 **GoXEDIT** 離線生產力家族的單檔商務試算表軟體。它免安裝、完全不連網、不回傳任何遙測資料，嚴格把關 **Microsoft Excel 與 Google Sheets 雙平台交集相容**。

程式底層結合 Python、內建 SQLite 資料庫與 HTML5 Canvas 2D 虛擬網格，單一執行檔就能流暢處理十萬行報表。執行檔同時內建 **無頭命令列（Headless CLI）** 與 **模型上下文協定（MCP）** 伺服器（`GoSHEETSEDIT.exe mcp`），個人、企業團隊與外部 AI 代理不必安裝 Python，就能安全盤點試算表、還原舊版 CSV 亂碼、批次轉檔並執行高速唯讀 SQL 查詢。

本倉庫是 **GoSHEETSEDIT 官方公開發行與 AI 操作介面倉庫，不含應用程式原始碼**。這裡提供最新版執行檔下載、快速上手指南、統一 AI 介面套件（`interfaces/`）與授權聲明。

---

## 一、 下載與核心特色

### 直接下載執行檔（Windows 10 / 11）

1. 前往本倉庫 **[發行頁（GitHub Releases）](https://github.com/Lung2478/GoSHEETSEDIT/releases/latest)** 下載最新版 `GoSHEETSEDIT.exe`。
2. 點兩下即可啟動，不必安裝或設定環境。
3. 發行包隨附 `Quick_Start.md`、中英文互動教學活頁簿（`Quick_Start_Manual_zh-TW.xlsx`、`Quick_Start_Manual_en.xlsx`）、授權與聲明檔、`interfaces/` 與校驗檔 `SHA256SUMS.txt`。
4. 下載後可用 PowerShell 核對檔案雜湊值：
   ```powershell
   Get-FileHash .\GoSHEETSEDIT.exe -Algorithm SHA256
   ```

### 核心功能

1. **十萬行高速處理與商務網格手感**：
   * 內建 SQLite 稀疏儲存與自動暫存溢寫，十萬行報表的自動篩選、多層排序、樞紐分析表與唯讀 SQL 查詢都在毫秒級完成。
   * 支援四象限凍結窗格與畫布拖曳凍結線、5 分頁「儲存格格式」（`Ctrl + 1`）、合併格跨格繪製、多樣框線、自動換列、負數紅字與會計格式、格式刷、智慧填滿、選擇性貼上、中文輸入法連續輸入、Windows 系統同步滾輪捲動與 25%–200% 獨立縮放。
2. **完整 Excel 與 Google Sheets 交集相容**：
   * **15 款雙平台安全字型**：包含微軟正黑體、新細明體、標楷體及 12 款常用西文字型，換電腦或上傳雲端不跑版。
   * **雙模式公式引擎**：預設鎖定 127 個 Excel 2016+ 與 Google Sheets 通用函數，舊電腦不出現 `#NAME?` 錯誤。需要進階函數時，可切換現代模式使用 `XLOOKUP`、`IFS`、`TEXTJOIN` 與動態陣列（`FILTER`、`SORT`、`UNIQUE`、`SEQUENCE`、`LET`），存檔自動補齊標準前綴。
   * **條件格式與資料驗證**：支援規則管理員、漸層色階、翡翠綠資料橫條、自訂公式變色、重複或唯一值醒目提示，以及下拉清單與禁止／警告驗證。
   * **資料工具、圖片與 8 類互動圖表**：支援表頭篩選、多層排序、移除重複、資料剖析、群組大綱、樞紐分析表、儲存格附註、工作表保護、進階列印與浮水印 PDF、工作表浮動圖片（支援 `Ctrl + V` 貼上截圖與舊檔內嵌附件安全提取），以及 8 類懸停數值提示圖表與 GoXEDIT 家族雙向複製貼上。
   * **舊版 CSV 中文亂碼自動還原**：自動辨識 Big5、CP950（含許功蓋防錯）、GBK、UTF-8、UTF-16 與雙重編碼亂碼，同時啟動 **防覆寫保護（Non-Overwrite）**。
3. **單檔內建 MCP 與無頭命令列**：
   * **內建 MCP**：在 Antigravity、Claude Desktop 或 Cursor 直接掛載 `GoSHEETSEDIT.exe mcp`，即可使用 6 個工具（`gosheetsedit_info`、`gosheetsedit_audit`、`gosheetsedit_check`、`gosheetsedit_convert`、`gosheetsedit_batch`、`gosheetsedit_query`）。
   * **無頭命令列**：支援 `info`、`audit`、`check`、`convert`、`batch`、`query` 六個指令。所有寫入操作一律強制指定獨立輸出路徑 `--output`，絕不覆寫原檔，全程採 **原子寫入（Atomic Write）** 並輸出 UTF-8 JSON。

---

## 二、 AI 自動化與官方介面入口（`interfaces/`）

* **繁體中文技術規格書**：[`interfaces/AI_INTERFACE.zh-TW.md`](./interfaces/AI_INTERFACE.zh-TW.md)（英文版見 [`interfaces/AI_INTERFACE.md`](./interfaces/AI_INTERFACE.md)）
* **AI 代理標準技能檔（Skill）**：[`interfaces/skills/gosheetsedit-operator/SKILL.md`](./interfaces/skills/gosheetsedit-operator/SKILL.md)
* **MCP 掛載設定範例**：[`interfaces/mcp/mcp_config_example.json`](./interfaces/mcp/mcp_config_example.json)
* **安全批次重製範例腳本**：[PowerShell 版](./interfaces/examples/batch_rebuild.ps1) ｜ [Python 版](./interfaces/examples/batch_rebuild.py)

### 常用無頭命令列指令

```powershell
# 1. 查詢版本、授權與內建 MCP 指令
Start-Process -FilePath .\GoSHEETSEDIT.exe -ArgumentList 'info','--json','--report','.\info.json' -Wait -PassThru
Get-Content -Encoding UTF8 .\info.json

# 2. 唯讀盤點資料夾內試算表與 CSV 的相容性與編碼狀態
.\GoSHEETSEDIT.exe audit .\legacy_sheets --json --report .\audit.json | Out-Null

# 3. 批次重製至獨立輸出目錄（絕不覆寫原檔）
.\GoSHEETSEDIT.exe batch .\legacy_sheets --output .\rebuilt_clean --json --report .\batch.json | Out-Null
```

### 並掛 GoXEDIT 四套工具的 MCP 設定範例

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

## 三、 授權與免責聲明

本發行套組與公開 AI 介面依 **[Apache License 2.0](./LICENSE)** 授權釋出，個人與企業皆可免費使用。版權與商標保留條款見 [`NOTICE`](./NOTICE)，內嵌的第三方元件授權聲明見 [`THIRD_PARTY_NOTICES.txt`](./THIRD_PARTY_NOTICES.txt)。

* 本倉庫僅提供發行說明、官方 AI 介面與授權聲明，不含應用程式原始碼。
* 本軟體依現況提供，不附帶任何明示或默示擔保；執行批次轉檔前請先保留原始檔案備份。
* Microsoft、Microsoft Office、Microsoft Excel 為 Microsoft Corporation 商標；Google、Google Workspace、Google Sheets 為 Google LLC 商標。GoXEDIT 與這兩家公司沒有隸屬或背書關係。

---

## English Overview

**GoSHEETSEDIT** (`v2.1.0`, Apache License 2.0) is a portable, single-file, offline Windows spreadsheet. It requires no installation, makes no network calls, and collects no telemetry.

Built with Python, embedded SQLite, React 19, and an HTML5 Canvas 2D grid, it handles 100,000-row workbooks while keeping strict compatibility across the intersection of **Microsoft Excel and Google Sheets**. The same executable embeds a **Headless CLI** and a zero-dependency **`stdio` MCP Server** (`GoSHEETSEDIT.exe mcp`), so both users and AI agents can audit files, recover garbled CSV encodings, batch-rebuild folders, and run read-only SQL queries without installing Python.

This repository is the **official source-free public release and AI interface hub** for GoSHEETSEDIT. It hosts release notes, quick-start guides, AI interface files (`interfaces/`), and license notices — not application source code.

### Download and Links

* **Latest Windows Executable (`GoSHEETSEDIT.exe`)**: [GitHub Releases](https://github.com/Lung2478/GoSHEETSEDIT/releases/latest)
* **Quick Start Guide**: [English Guide](./Quick_Start.md#english-quick-start-guide) | [繁體中文指南](./Quick_Start.md)
* **AI Interface Specification**: [English Spec (`interfaces/AI_INTERFACE.md`)](./interfaces/AI_INTERFACE.md) | [繁體中文規格 (`interfaces/AI_INTERFACE.zh-TW.md`)](./interfaces/AI_INTERFACE.zh-TW.md)
* **AI Operator Skill & MCP Config**: [`SKILL.md`](./interfaces/skills/gosheetsedit-operator/SKILL.md) | [`mcp_config_example.json`](./interfaces/mcp/mcp_config_example.json)
* **License & Notices**: [Apache License 2.0](./LICENSE) | [`NOTICE`](./NOTICE) | [`THIRD_PARTY_NOTICES.txt`](./THIRD_PARTY_NOTICES.txt)
