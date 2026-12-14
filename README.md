# GoSHEETSEDIT — Excel 與 Google Sheets 交集相容之離線高速試算表 (Offline Cross-Platform Spreadsheet)

> **語言導覽 / Language**：[繁體中文介紹](#一核心特色與下載) | [English Overview](#english-overview) | [快速上手指南 (Quick Start)](./Quick_Start.md) | [AI 自動化與內建 MCP (AI Interface)](./interfaces/AI_INTERFACE.md) | [授權條款 (Apache-2.0)](./LICENSE)

**GoSHEETSEDIT** 是 **GoXEDIT** 離線生產力工具家族旗下的單一執行檔商務試算表軟體，採 **Python PyWebView (Edge WebView2) + 內建 SQLite 混合雙引擎 + React 19 + TypeScript + HTML5 Canvas 2D 虛擬網格** 打造。**免安裝、100% 離線運作、零雲端遙測**，嚴格實現 **Microsoft Excel 與 Google Sheets 雙平台交集相容**，同時在單一執行檔內直接內建 **無頭命令列接口（Headless CLI）** 與 **零依賴 `stdio` MCP Server（`GoSHEETSEDIT.exe mcp`）**，讓個人、團隊與各類 AI Agent 免裝 Python 即可安全稽核、修復 CSV 亂碼、批次轉換與執行高速唯讀 SQL 查詢。

本倉庫為 **GoSHEETSEDIT 公開發行與官方 AI 操作介面倉庫**，提供最新單一執行檔下載（Releases）、雙語快速上手指南、統一 AI 介面規格（`interfaces/`）與授權聲明。

---

## 一、 核心特色與下載

### 直接下載執行檔（Windows 10 / 11）
* 前往本倉庫 **[Releases 頁面](https://github.com/Lung2478/GoSHEETSEDIT/releases/latest)** 下載最新版 **`GoSHEETSEDIT.exe`**（免安裝單一執行檔，雙擊即用）。
* 發行包隨附 `Quick_Start.md`、中英文互動式教學活頁簿（`Quick_Start_Manual_zh-TW.xlsx`、`Quick_Start_Manual_en.xlsx`）、`LICENSE`、`NOTICE`、`THIRD_PARTY_NOTICES.txt`、`interfaces/`（AI 規格書、Skill、MCP 設定與範例腳本）與 `SHA256SUMS.txt` 校驗檔。

### 核心亮點
1. **內建 SQLite 混合雙引擎 ＋ HTML5 Canvas 2D 虛擬網格**：
   * 稀疏儲存與自動暫存溢寫設計，十萬行等級大表之自動篩選、多層排序、樞紐分析表與唯讀 SQL 查詢皆可毫秒級完成。
   * 支援四象限凍結窗格（含畫布拖曳凍結線）、MS Excel 風格 5 分頁「儲存格格式 (`Ctrl + 1`)」、合併儲存格跨格繪製、多樣框線、自動換列、負數紅字／會計格式、格式刷、智慧填滿、選擇性貼上、原生中文輸入法連續輸入、Windows 系統同步逐行／整頁滾輪捲動與 25%–200% 獨立縮放。
2. **完整 Excel 與 Google Sheets 交集功能**：
   * **15 款雙平台安全字型**（含微軟正黑體、新細明體、標楷體及 12 款常用西文字型），跨平台開啟不跑版。
   * **雙模式公式引擎**：預設 127 個 Excel 2016+ 與 Google Sheets 經典通用函數（零 `#NAME?` 報錯）；進階可切換現代模式解鎖 `XLOOKUP`、`IFS`、`TEXTJOIN` 與動態陣列（`FILTER`、`SORT`、`UNIQUE`、`SEQUENCE`、`LET`），存檔自動補齊標準前綴。
   * **條件式格式設色與資料驗證**：完整規則管理員、2/3 色漸層色階、翡翠綠資料橫條、自訂公式變色、重複／唯一值醒目提示，以及下拉清單與嚴格禁止／警告驗證。
   * **商務資料工具、樞紐分析表、浮動圖片與 8 類互動圖表**：互動式表頭篩選、多層排序、移除重複、資料剖析、列欄群組大綱、樞紐分析表、儲存格附註、工作表保護、進階列印與浮水印 PDF、工作表浮動圖片雙向 `.xlsx`（支援 `Ctrl + V` 貼上截圖與舊檔內嵌附件安全提取），以及 8 大類懸停數值提示圖表與 GoXEDIT 家族（`GoMDEDIT` / `GoDOCXEDIT` / `GoSLIDEEDIT`）雙向複製貼上。
   * **舊版 CSV 中文亂碼自動還原**：自動偵測 Big5 / CP950（含許功蓋位元組保護）、GBK、UTF-8 / UTF-16 與雙重編碼亂碼並啟動非覆寫保護。
3. **AI-Ready 單檔內建 MCP 與無頭 CLI（全面防覆寫原檔）**：
   * **內建 MCP (`GoSHEETSEDIT.exe mcp`)**：免裝 Python，直接於 Antigravity / Claude Desktop / Cursor 掛載 6 個工具（`gosheetsedit_info`、`gosheetsedit_audit`、`gosheetsedit_check`、`gosheetsedit_convert`、`gosheetsedit_batch`、`gosheetsedit_query`）。
   * **統一 Headless CLI**：直接呼叫 `info` / `audit` / `check` / `convert` / `batch` / `query`，強制要求獨立 `--output` 嚴禁覆寫原檔，全程原子寫入並輸出標準 UTF-8 JSON。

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

---

## 三、 授權條款 (License)

本發行套組採用 **[Apache License 2.0](./LICENSE)** 授權釋出，詳細版權與商標聲明見 [`NOTICE`](./NOTICE)，內嵌之第三方開源元件致謝清單見 [`THIRD_PARTY_NOTICES.txt`](./THIRD_PARTY_NOTICES.txt)。

---

## English Overview

**GoSHEETSEDIT** is a portable, single-file, **100% offline** Windows spreadsheet built with **Python PyWebView (Edge WebView2) + embedded SQLite hybrid engine + React 19 + TypeScript + HTML5 Canvas 2D virtualized grid**. It targets the compatibility intersection of **Microsoft Excel and Google Sheets** — while embedding both a **Headless CLI** (with strict non-overwrite `--output` guardrails) and a **built-in zero-dependency `stdio` MCP Server (`GoSHEETSEDIT.exe mcp`)** directly inside the single executable.

This repository serves as the **official public release and AI interface hub** for GoSHEETSEDIT (portable executable downloads via GitHub Releases, bilingual Quick Start, AI specifications, and license notices).

* **Download Latest Portable Executable**: [GitHub Releases](https://github.com/Lung2478/GoSHEETSEDIT/releases/latest)
* **Quick Start Guide (Bilingual)**: [`Quick_Start.md`](./Quick_Start.md)
* **AI Automation Interface, Skill & Built-in MCP Config**: [`interfaces/AI_INTERFACE.md`](./interfaces/AI_INTERFACE.md) | [`interfaces/skills/gosheetsedit-operator/SKILL.md`](./interfaces/skills/gosheetsedit-operator/SKILL.md) | [`interfaces/mcp/mcp_config_example.json`](./interfaces/mcp/mcp_config_example.json)
* **License**: [Apache License 2.0](./LICENSE) | [`NOTICE`](./NOTICE) | [`THIRD_PARTY_NOTICES.txt`](./THIRD_PARTY_NOTICES.txt)
