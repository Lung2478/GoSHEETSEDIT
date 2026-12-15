# GoSHEETSEDIT 快速上手指南

> **版本**：`v2.1.0` ｜ **授權**：Apache License 2.0（見 `LICENSE`、`NOTICE`） ｜ [English Guide](#english-quick-start-guide)

---

## 一、 立刻開始使用

1. **點兩下直接啟動**：執行本資料夾內的 `GoSHEETSEDIT.exe`，不必安裝、不必連網、不必設定任何環境。
2. **體驗內建教學活頁簿**：首次開啟會自動載入範例活頁簿，示範凍結窗格、條件色階與資料橫條、下拉驗證、常用公式、商務圖表與唯讀 SQL 查詢。
3. **支援檔案格式**：
   * 預設存檔：`.xlsx`（維持 Excel 與 Google Sheets 雙平台交集相容）。
   * 開啟與匯入：`.xlsx`、`.csv`、`.tsv`、`.ods`、`.json`（自動偵測並還原舊版 Big5、CP950、GBK、UTF-8 的 CSV 中文亂碼）。
   * 另存與匯出：`.xlsx`、`.csv`、`.tsv`、`.pdf`、`.html`、`.json`。
4. **多檔案分頁**：開啟第二份試算表時，會自動在同一視窗新增分頁；按 `Ctrl + W` 可關閉目前分頁。

---

## 二、 介面與主要功能

* **頂部工具列**：包含檔案選單（可隨時重開快速入門手冊）、存檔、復原與重做、格式刷、15 款雙平台安全字型、字體樣式與調色盤、框線、對齊、自動換列、數值格式、自動加總、兩軸凍結窗格、自動篩選、排序、合併格、插入圖片、尋找取代、自動儲存開關、列印與 PDF、深淺主題與中英切換。
* **中央試算表網格**：支援四象限凍結窗格與拖曳翡翠綠凍結線、工作表浮動圖片（可用 `Ctrl + V` 貼上截圖、拖曳縮放、點兩下放大檢視並存回 `.xlsx`）、拖曳或點兩下調整欄寬列高、填滿控點、中文輸入法連續打字、輸入 `=` 公式時點格帶入參照並按 `F4` 切換絕對鎖定、儲存格附註、雙層右鍵選單（含 GoXEDIT 家族複製貼上），以及對齊 Windows 系統設定的滾輪捲動。
* **右側屬性面板**：
  * **格式**：字型、配色、10 大類數值格式即時預覽（對應 `Ctrl + 1` 五分頁對話框）、清除範圍、超連結、兩軸凍結與工作表保護。
  * **條件與驗證**：條件格式規則管理、資料驗證管理、8 類懸停數值提示商務圖表、多層排序、移除重複、資料剖析、名稱管理與群組大綱。
  * **樞紐與查詢**：建立樞紐分析表，並可執行唯讀 SQL 查詢後一鍵寫入新工作表。
  * **相容診斷**：切換經典或現代函數模式，檢視字型對應、編碼還原、舊檔內嵌附件安全預覽與提取，以及跨平台相容提醒。

---

## 三、 常用快捷鍵

| 快捷鍵 | 功能 |
| :--- | :--- |
| `F2` 或點兩下儲存格 | 編輯儲存格內容或公式 |
| `Enter` / `Tab` / 方向鍵 | 確認並移動選取格（自動捲動跟隨） |
| `PageUp` / `PageDown` | 上下翻頁（搭配 `Alt` 可左右翻頁） |
| `Home` / `Ctrl + Home` | 移到該列開頭 ／ 回到 `A1` |
| `Alt + =` | 自動套用 `SUM` 加總 |
| `Ctrl + Shift + L` | 開關自動篩選 |
| `Ctrl + 1` | 開啟 5 分頁「儲存格格式」對話框 |
| `Ctrl + B` / `I` / `U` | 粗體 ／ 斜體 ／ 底線 |
| `Ctrl + F` / `Ctrl + H` | 尋找 ／ 尋找與取代 |
| `Ctrl + Z` / `Ctrl + Y` | 復原 ／ 重做 |
| `Ctrl + N` / `Ctrl + O` / `Ctrl + S` | 新增活頁簿 ／ 開啟檔案 ／ 存檔 |
| `Ctrl + W` / `Ctrl + P` | 關閉目前檔案 ／ 列印與浮水印 PDF |
| `Ctrl + 滑鼠滾輪` | 25%–200% 獨立縮放網格 |

---

## 四、 用 AI 與無頭命令列自動化處理檔案

`GoSHEETSEDIT.exe` 內建零 Python 依賴的 **模型上下文協定（MCP）** 伺服器（`GoSHEETSEDIT.exe mcp`）與 **無頭命令列（Headless CLI）**。所有寫入指令一律強制指定獨立輸出路徑 `--output`，絕不覆寫原檔。完整參數請見 [`interfaces/AI_INTERFACE.zh-TW.md`](./interfaces/AI_INTERFACE.zh-TW.md) 與 [`interfaces/skills/gosheetsedit-operator/SKILL.md`](./interfaces/skills/gosheetsedit-operator/SKILL.md)。

```powershell
# 查詢版本、授權、支援格式與 MCP 指令
.\GoSHEETSEDIT.exe info --json --report .\info.json

# 唯讀盤點資料夾內所有試算表與 CSV 的相容性與編碼狀態
.\GoSHEETSEDIT.exe audit .\raw_sheets --json --report .\audit.json

# 批次還原 CSV 亂碼並轉存為標準 .xlsx 至獨立目錄（不修改原檔）
.\GoSHEETSEDIT.exe batch .\raw_sheets --output .\clean_xlsx --json --report .\batch.json

# 檢查輸出檔案的相容性與公式錯誤
.\GoSHEETSEDIT.exe check .\clean_xlsx --json --report .\check.json
```

---

## 五、 隱私與授權

* **完全離線**：程式不連線至任何伺服器，也不回傳使用紀錄；個人偏好僅存在本機 `%USERPROFILE%\.gosheetsedit\preferences.json`。
* **授權與商標**：本發行套組與公開 AI 介面依 **Apache License 2.0** 授權釋出，個人與企業皆可免費使用。版權、商標保留與第三方元件聲明請見 `LICENSE`、`NOTICE` 與 `THIRD_PARTY_NOTICES.txt`。

---

## English Quick Start Guide

> **Version**: `v2.1.0` | **License**: Apache License 2.0 (`LICENSE`, `NOTICE`) | [繁體中文指南](#gosheetsedit-快速上手指南)

### 1. Start Immediately (100% Offline)

1. **Run Directly**: Double-click `GoSHEETSEDIT.exe`. No installation, internet connection, or external runtime is needed.
2. **Explore the Sample Workbook**: First launch opens an interactive workbook showing Freeze Panes, color scales, data bars, dropdown validation, classic formulas, charts, and read-only SQL queries.
3. **Supported Formats**:
   * Default save: `.xlsx` (strict Excel and Google Sheets intersection compatibility).
   * Open and import: `.xlsx`, `.csv`, `.tsv`, `.ods`, `.json` (automatically recovers Big5, CP950, GBK, and UTF-8 CSV encodings).
   * Save As and export: `.xlsx`, `.csv`, `.tsv`, `.pdf`, `.html`, `.json`.
4. **Multi-Workbook Tabs**: Opening another file adds a tab in the same window. Press `Ctrl + W` to close the active tab.

### 2. Core Features

* **Fast Grid and Office Controls**: 4-quadrant Freeze Panes with draggable freeze bars, 5-tab Format Cells (`Ctrl + 1`), scroll/zoom-synced floating images (`Ctrl + V` screenshot paste and `.xlsx` round-trip), safe read-only extraction of legacy embedded OLE attachments, merged cells, borders, Format Painter, Smart Autofill, Paste Special, Cell Notes, smooth CJK IME input, OS-synced wheel scrolling, and 25%–200% independent zoom.
* **Excel and Google Sheets Intersection Engine**: 15 cross-platform safe fonts, 127 Classic functions (plus opt-in Modern Mode for `XLOOKUP`, `IFS`, `TEXTJOIN`, and dynamic arrays `FILTER`, `SORT`, `UNIQUE`, `SEQUENCE`, `LET`), Conditional Formatting, Data Validation, AutoFilter, Multi-Level Sort, Remove Duplicates, Text to Columns, Outlines, Pivot Tables, 8 interactive chart families with hover tooltips, Sheet Protection, and watermarked PDF printing.
* **Built-In MCP and Headless CLI**: Connect any MCP client to `GoSHEETSEDIT.exe mcp` with no Python installed, or call `info`, `audit`, `check`, `convert`, `batch`, and `query` from PowerShell or Python. All write commands enforce a separate `--output` path. See [`interfaces/AI_INTERFACE.md`](./interfaces/AI_INTERFACE.md) for full details.

### 3. Essential Shortcuts

| Shortcut | Action |
| :--- | :--- |
| `F2` or Double-Click | Edit active cell or formula |
| `Enter` / `Tab` / Arrow Keys | Confirm and move selection |
| `PageUp` / `PageDown` | Scroll vertically by page (add `Alt` for horizontal) |
| `Home` / `Ctrl + Home` | Jump to column A / jump to `A1` |
| `Alt + =` | Insert `SUM` formula |
| `Ctrl + Shift + L` | Toggle Auto-Filter |
| `Ctrl + 1` | Open 5-tab Format Cells dialog |
| `Ctrl + B` / `I` / `U` | Bold / Italic / Underline |
| `Ctrl + F` / `Ctrl + H` | Find / Find and Replace |
| `Ctrl + Z` / `Ctrl + Y` | Undo / Redo |
| `Ctrl + N` / `Ctrl + O` / `Ctrl + S` | New / Open / Save |
| `Ctrl + W` / `Ctrl + P` | Close active file / Print and export PDF |
| `Ctrl + Mouse Wheel` | Independent 25%–200% grid zoom |

### 4. Privacy and License

* **100% Offline**: No remote telemetry or cloud dependency. Preferences stay locally at `%USERPROFILE%\.gosheetsedit\preferences.json`.
* **License and Trademarks**: Distributed under the **Apache License 2.0** for free personal and enterprise use (`LICENSE`, `NOTICE`, `THIRD_PARTY_NOTICES.txt`).
