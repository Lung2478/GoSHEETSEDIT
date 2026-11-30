# GoSHEETSEDIT (`[XS]`) — Official Release & Public AI Operation Interface (`v1.3.0`)

> **Microsoft Excel & Google Sheets Intersection-Compatible Offline Desktop Spreadsheet**
> Part of the **GoXEDIT** Business Document Suite (`GoMDEDIT` | `GoSLIDEEDIT` | `GoDOCXEDIT` | `GoSHEETSEDIT`)
> Official Portal: [https://sheetsedit.goxedit.com](https://sheetsedit.goxedit.com) | [https://www.goxedit.com](https://www.goxedit.com)

---

## Status: `v1.3.0` Released (Full 9-Domain Cross-Platform Intersection Edition)

**GoSHEETSEDIT `v1.3.0`** is a 100% offline, single-file portable Windows desktop spreadsheet (`GoSHEETSEDIT.exe`, **`23.22 MB`**) powered by an embedded **SQLite hybrid engine**, **Formula DAG recalculation engine**, and **HTML5 Canvas 2D virtualized grid**.

This public repository serves as:
1. The official **GitHub Releases** distribution hub (`GoSHEETSEDIT.exe`, bilingual interactive `.xlsx` Quick Start Manuals, and `SHA256SUMS.txt`).
2. The official **Wishing Wall & Feature Feedback Hub** (bidirectionally synced with [goxedit.com](https://www.goxedit.com)).
3. The home of the **Official Public AI Operation Interface** (MIT Licensed):
   - Headless CLI Specification: [docs/AI_CLI_REFERENCE.md](./docs/AI_CLI_REFERENCE.md)
   - Agent Skill: [interfaces/skills/gosheetsedit-operator/SKILL.md](./interfaces/skills/gosheetsedit-operator/SKILL.md)
   - Zero-Dependency Python stdio MCP Server: [interfaces/mcp/gosheetsedit_mcp.py](./interfaces/mcp/gosheetsedit_mcp.py)
   - Bilingual Quick Start Manuals: [繁體中文手冊](./docs/Quick_Start_Manual_zh-TW.md) | [English Manual](./docs/Quick_Start_Manual_en.md)

---

## `v1.3.0` Key Capabilities (Microsoft Excel & Google Sheets Intersection)

- **High-Speed SQLite + Canvas 2D Virtual Grid**:
  - Sparse SQLite storage (`WITHOUT ROWID`) with automatic `%TEMP%` WAL spill above 50,000 cells, C-speed indexed pushdown, and non-intrusive read-only **SQL Data Accelerator** (100,000-row aggregation and AutoFilter in milliseconds).
  - HiDPI 2D Canvas grid with 4-quadrant Freeze Panes (`wish-xs-1`), merged cell spanning, borders (`thin`/`medium`/`double`/`dashed`/`dotted`), wrap text, vertical alignment, negative-red accounting formats, hyperlinks, Format Painter, Smart Autofill, Paste Special, and independent 25%–200% zoom.
- **Full Conditional Formatting & Data Validation (`wish-xs-1`)**:
  - Rule Manager with priority reordering covering numeric comparisons, text/blank/date rules, 2/3-color gradient scales, emerald data bars, custom formula rules, and cross-platform `COUNTIF` duplicate/unique highlighting.
  - Dropdown lists (fixed CSV or cell range), integer/decimal/date/text-length/custom-formula validation with **Stop** rejection modal or **Warning** corner badge.
- **Business Data Tools, SQLite Pivot Tables & Outline**:
  - Interactive AutoFilter Header Popup (100K-row SQLite `GROUP BY` unique values + condition filters), Multi-Level Custom Sort, Remove Duplicates (with Undo), Text to Columns wizard (delimiter / fixed width), and Row/Column Grouping & Outline.
  - **SQLite Dual-Layer OpenXML Pivot Tables**: Millisecond cross-tab aggregation (`sum`/`count`/`average`/`min`/`max`) with standard OpenXML pivot cache/table round-trip for Excel & Google Sheets.
- **Dual-Mode Formula Engine, Named Ranges & Autocomplete**:
  - **127 Classic Intersection Functions** (Excel 2016+ & Google Sheets zero `#NAME?` default) plus **Opt-In Modern Intersection Mode** (`XLOOKUP`, `XMATCH`, `IFS`, `SWITCH`, `TEXTJOIN`, `MAXIFS`, `MINIFS`, plus dynamic arrays `FILTER`, `SORT`, `UNIQUE`, `SORTBY`, `SEQUENCE`, `LET` with `#SPILL!` detection and automatic `_xlfn.` / dynamic-array metadata export).
  - Workbook & sheet-scoped **Named Ranges** (Name Manager + Name Box dropdown) and interactive **Formula Autocomplete** with bilingual syntax hints.
- **8-Type Live Cross-Platform Charts & GoXEDIT Suite Interoperability**:
  - Clustered Bar/Column, Stacked & 100% Stacked Bar/Column, Line, Area, Pie/Donut, XY Scatter, and Dual-Axis Combo charts with live auto-refresh, drag-to-resize, property editor, and 300 DPI PNG + `GoXEDIT_TRANSFER_V1` bidirectional copy/paste across `GoMDEDIT`, `GoDOCXEDIT`, and `GoSLIDEEDIT` (editable native vector charts).
- **Cell Notes, Sheet Protection, Legacy CSV Recovery & Advanced Print**:
  - Classic yellow sticky **Cell Notes** (OpenXML comments + VML), Sheet tab drag-reorder & right-click management (duplicate, hide/unhide, tab colors, gridlines toggle), and optional SHA-512 password **Sheet Protection** with cell-level lock/unlock.
  - Automatic **Legacy Big5/CP950 CSV Mojibake Recovery** (including 許功蓋 backslash-byte safety) with Non-Overwrite Protection (`wish-xs-2`).
  - Advanced Print & Watermark PDF Setup: Repeat Print Titles, Print Area, Manual Row/Col Page Breaks, Margins, Print Gridlines/Headings, and Header/Footer tokens (`&P`/`&N`/`&F`/`&D`).

---

## Download & SHA-256 Verification

1. Download `GoSHEETSEDIT.exe`, `Quick_Start_Manual_zh-TW.xlsx`, `Quick_Start_Manual_en.xlsx`, and `SHA256SUMS.txt` from the [GitHub Releases](https://github.com/Lung2478/GoSHEETSEDIT/releases/latest) page.
2. Verify file integrity in Windows PowerShell:
   ```powershell
   Get-FileHash .\GoSHEETSEDIT.exe -Algorithm SHA256
   ```
3. Compare the output against `SHA256SUMS.txt`. Double-click `GoSHEETSEDIT.exe` to launch directly — zero installation, zero internet access required.

---

## Licensing & Commercial Inquiry Notice

> 本免費授權涵蓋標準版之個人與企業內部使用。若貴公司需要 OEM 內嵌整合、專屬客製開發、企業級大量舊檔重製顧問、或專屬技術支援與 SLA，請聯繫 GoXEDIT 官方取得商業授權。
>
> This free license covers personal and internal enterprise use of the Standard Edition. If your organization requires OEM embedded integration, dedicated custom development, enterprise-scale legacy document rebuilding consulting, or dedicated technical support and SLA, please contact GoXEDIT Official for a Commercial License.

### Important Disclaimers
- **Provided "AS IS"**: Standard Edition binaries and Headless CLI tools are provided free of charge without warranty of any kind.
- **Backup Before Batch Processing**: Always maintain an independent backup of your original `.xlsx` / `.csv` files before running any batch conversion or AI automation, and verify outputs manually before formal delivery.
- **Independent Trademarks**: Microsoft Excel and Microsoft Office are trademarks of Microsoft Corporation. Google Sheets and Google Workspace are trademarks of Google LLC. GoXEDIT is independent and not affiliated with or endorsed by either company.

---

Copyright (c) 2026 GoXEDIT Project (Lung2478). All Rights Reserved.
