# GoSHEETSEDIT Quick Start / 快速上手指南

> **版本 / Version**：`v2.1.0` | **授權 / License**：Apache License 2.0 (`LICENSE`, `NOTICE`)  
> **語言導覽 / Language Navigation**：[繁體中文快速指南](#繁體中文快速指南) | [English Quick Start Guide](#english-quick-start-guide)

---

## 繁體中文快速指南

### 1. 零安裝立即啟動（純離線運作）
1. **直接執行**：雙擊本資料夾內的 `GoSHEETSEDIT.exe` 即可開啟，無需安裝、無需網路連線、不需額外環境設定。
2. **互動式教學活頁簿**：首次啟動會自動載入內建雙語範例活頁簿，展示凍結窗格、條件式漸層色階與資料橫條、下拉資料驗證、經典公式、商務圖表與唯讀 SQL 查詢範例。
3. **開啟與匯出格式**：
   * 預設儲存格式：`.xlsx`（嚴格維持 Microsoft Excel 與 Google Sheets 雙平台交集相容）。
   * 支援開啟／匯入：`.xlsx`、`.csv`、`.tsv`、`.ods`、`.json`（自動偵測並還原舊版 Big5 / CP950 / GBK / UTF-8 CSV 中文亂碼）。
   * 支援另存／匯出：`.xlsx`、`.csv`、`.tsv`、`.pdf`、`.html`、`.json`。
4. **多檔案分頁**：開啟第二個試算表檔案時會自動於同一視窗新增活頁簿分頁；按 `Ctrl + W` 可關閉目前檔案。

### 2. 核心介面與商務功能
* **頂部工具列**：檔案選單（含一鍵開啟快速入門手冊）、快速存檔、復原／重做、複製格式、15 款雙平台安全字型、字體樣式與調色盤、框線、水平／垂直對齊、自動換列、數值格式、自動加總、兩軸凍結窗格下拉選單、自動篩選、排序、合併／取消合併、插入圖片、尋找取代、自動儲存開關、列印／PDF、主題與雙語切換。
* **中央試算表網格**：支援四象限凍結窗格與拖曳翡翠綠凍結線、工作表浮動圖片（支援 `Ctrl + V` 貼上截圖、拖曳縮放、雙擊原圖燈箱與雙向 `.xlsx` 讀寫）、列高欄寬拖曳與雙擊自動調整、拖曳填滿控點、常駐中文輸入法直覺連續輸入、輸入 `=` 公式時點選儲存格帶入參照與 `F4` 切換絕對鎖定、儲存格附註便利貼、右鍵雙層選單（儲存格格式、選擇性貼上、鎖定儲存格、插入／刪除／隱藏欄列與 GoXEDIT 家族複製）、以及依 Windows 系統設定逐行／整頁對齊捲動。
* **右側屬性面板**：
  * **格式**：安全字型、配色、10 大類別數值格式即時範例預覽（與 `Ctrl + 1` 5 分頁儲存格格式彈窗）、清除範圍、超連結、兩軸凍結窗格與工作表保護。
  * **條件與驗證**：條件式格式規則管理員、資料驗證管理員、8 類即時懸停數值提示商務圖表建立與屬性編輯、多層排序、移除重複、資料剖析、名稱管理與列欄群組大綱。
  * **樞紐與查詢**：樞紐分析表建置器，以及唯讀 SQL 進階資料查詢（可將查詢結果一鍵寫入新工作表）。
  * **相容診斷**：切換經典／現代函數模式，檢視外部檔案之字型對應、編碼還原、舊檔內嵌檔案附件安全預覽／另存提取與跨平台相容提醒。

### 3. 常用快捷鍵速查表

| 快捷鍵 | 功能說明 |
| :--- | :--- |
| `F2` / 雙擊儲存格 | 編輯目前儲存格或公式 |
| `Enter` / `Tab` / 方向鍵 | 確認並移動選取格（自動跟隨捲動） |
| `PageUp` / `PageDown` | 上下翻頁（`Alt + PageUp/PageDown` 左右翻頁） |
| `Home` / `Ctrl + Home` | 移至該列開頭 / 回到 `A1` |
| `Alt + =` | 一鍵自動加總 (`SUM`) |
| `Ctrl + Shift + L` | 開關自動篩選 |
| `Ctrl + 1` | 開啟 MS Excel 風格 5 分頁「儲存格格式」對話框 |
| `Ctrl + B` / `I` / `U` | 粗體 / 斜體 / 底線 |
| `Ctrl + F` / `Ctrl + H` | 尋找 / 尋找與取代 |
| `Ctrl + Z` / `Ctrl + Y` | 多步復原 / 重做 |
| `Ctrl + N` / `Ctrl + O` / `Ctrl + S` | 新增活頁簿 / 開啟檔案 / 儲存 |
| `Ctrl + W` / `Ctrl + P` | 關閉目前檔案 / 列印與浮水印 PDF |
| `Ctrl + 滑鼠滾輪` | 25% ~ 200% 獨立網格縮放 |

### 4. AI 代理人、內建 MCP 與無頭命令列（Headless CLI）
`GoSHEETSEDIT.exe` 直接內建 **零 Python 依賴 `stdio` MCP Server (`GoSHEETSEDIT.exe mcp`)** 與統一 **無頭命令列接口**（全面強制獨立 `--output` 嚴禁覆寫原檔，完整規格見 `interfaces/AI_INTERFACE.md` 與 `interfaces/skills/gosheetsedit-operator/SKILL.md`）：
```powershell
# 查看版本、授權、支援格式與內建 MCP 指令
.\GoSHEETSEDIT.exe info --json --report .\info.json

# 唯讀盤點資料夾內所有試算表與 CSV 的相容性與編碼狀態
.\GoSHEETSEDIT.exe audit .\raw_sheets --json --report .\audit.json

# 一站式安全批次重製至獨立輸出目錄（自動還原 CSV 亂碼並轉為雙平台交集 .xlsx，絕不覆寫原檔）
.\GoSHEETSEDIT.exe batch .\raw_sheets --output .\clean_xlsx --json --report .\batch.json

# 離線驗證重建後的試算表相容性與公式健康度
.\GoSHEETSEDIT.exe check .\clean_xlsx --json --report .\check.json
```

### 5. 隱私與授權
* **完全離線**：`GoSHEETSEDIT.exe` 不連線至任何遠端伺服器，也不回傳遙測或使用紀錄；偏好設定僅存於本機 `%USERPROFILE%\.gosheetsedit\preferences.json`。
* **授權與商標**：本發行套組與公開 AI 介面依 **Apache License 2.0** 授權釋出，個人與企業皆可免費使用；版權、商標保留與第三方元件聲明見 `LICENSE`、`NOTICE` 與 `THIRD_PARTY_NOTICES.txt`。

---

## English Quick Start Guide

### 1. Zero-Install Instant Launch (Offline)
1. **Run Directly**: Double-click `GoSHEETSEDIT.exe` to start immediately — no installation, no internet connection, and no external runtime required.
2. **Built-In Interactive Sample Workbook**: On first launch, GoSHEETSEDIT loads a sample workbook demonstrating Freeze Panes, Conditional Color Scales & Data Bars, Dropdown Data Validation, Classic Formulas, Live Charts, and Read-Only SQL Queries.
3. **Supported File Formats**:
   * Default save format: `.xlsx` (strict Microsoft Excel and Google Sheets intersection compatibility).
   * Open / Import: `.xlsx`, `.csv`, `.tsv`, `.ods`, `.json` (with automatic Big5 / CP950 / GBK / UTF-8 CSV encoding recovery).
   * Save As / Export: `.xlsx`, `.csv`, `.tsv`, `.pdf`, `.html`, `.json`.
4. **Multi-Workbook Tabs**: Opening additional workbooks opens them as tabs in the same window; press `Ctrl + W` to close the active workbook.

### 2. Core Capabilities
* **High-Speed Grid & Navigation**: 4-quadrant Freeze Panes with draggable canvas freeze bars, MS Excel-style 5-tab Format Cells (`Ctrl + 1`), scroll/zoom-synced floating worksheet images (`Ctrl + V` screenshot paste, drag/resize/lightbox, `.xlsx` round-trip) and safe read-only extraction of legacy OLE attachments, merged cells, borders, wrap text, Format Painter, Smart Autofill, Paste Special, Cell Notes, continuous Enter/CJK IME entry, OS-synced line/page mouse wheel scrolling, and 25%–200% independent zoom.
* **Cross-Platform Intersection Engine**: 15 verified safe fonts, 127 Classic Excel 2016+ & Google Sheets functions (plus opt-in Modern Mode for `XLOOKUP`, `IFS`, `TEXTJOIN`, and dynamic arrays `FILTER`/`SORT`/`UNIQUE`/`SEQUENCE`/`LET`), Conditional Formatting & Data Validation managers, AutoFilter, Multi-Level Sort, Remove Duplicates, Text to Columns, Outlines, Pivot Tables, 8 live chart families with interactive hover value tooltips, Sheet Protection, and Advanced Print / Watermark PDF.
* **Built-In MCP & Headless CLI (`interfaces/`)**: Connect any MCP-compatible AI client directly to `GoSHEETSEDIT.exe mcp` (zero Python required) or invoke `info` / `audit` / `check` / `convert` / `batch` / `query` from PowerShell or Python with strict non-overwrite `--output` protection.

### 3. Essential Shortcuts

| Shortcut | Action |
| :--- | :--- |
| `F2` / Double-Click | Edit active cell or formula |
| `Enter` / `Tab` / Arrow Keys | Commit and move selection (auto-scrolls into view) |
| `PageUp` / `PageDown` | Vertical page scroll (`Alt + PageUp/PageDown` horizontal) |
| `Home` / `Ctrl + Home` | Jump to column A / Jump to `A1` |
| `Alt + =` | Auto-Sum (`SUM`) |
| `Ctrl + Shift + L` | Toggle Auto-Filter |
| `Ctrl + 1` | Open 5-Tab Format Cells Dialog |
| `Ctrl + F` / `Ctrl + H` | Find / Find & Replace |
| `Ctrl + Z` / `Ctrl + Y` | Undo / Redo |
| `Ctrl + N` / `Ctrl + O` / `Ctrl + S` | New / Open / Save |
| `Ctrl + W` / `Ctrl + P` | Close active workbook / Print & Export PDF |
| `Ctrl + Mouse Wheel` | 25%–200% independent grid zoom |

### 4. Privacy & License
* **100% Offline**: No remote telemetry or cloud dependency. Preferences are stored locally at `%USERPROFILE%\.gosheetsedit\preferences.json`.
* **License & Trademarks**: Distributed under the **Apache License 2.0** for free personal and enterprise use (`LICENSE`, `NOTICE`, `THIRD_PARTY_NOTICES.txt`).
