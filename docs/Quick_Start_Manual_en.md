# GoSHEETSEDIT Quick Start Manual (English Edition)

![GoSHEETSEDIT 5-Zone UI Overview](./images/ui_overview_en.png)

## 1. Welcome to GoSHEETSEDIT (`[XS]`)
**GoSHEETSEDIT** is the offline desktop spreadsheet member of the GoXEDIT business suite, engineered strictly on the **Microsoft Excel & Google Sheets Intersection** and powered by an embedded **SQLite Hybrid Engine + HTML5 Canvas 2D Virtualized Grid** for fast 100K-row reporting and legacy CSV encoding recovery in one portable executable.

## 2. Five-Zone Workspace Overview
1. **Top Toolbar**: File menu, Quick Save, Undo/Redo, 15 Cross-Platform Safe Fonts, Business Number Formats, Auto-Sum (`Alt + =`), Freeze Top Row, Auto-Filter (`Ctrl + Shift + L`), Sorting, Merge Cells, Find & Replace, Print/Watermark PDF, Light/Dark Theme, and `EN / 中` Language Toggle.
2. **Left Sidebar (Files / Sheets)**: Aligned horizontally (`38px`) with the workbook tab bar for workspace `.xlsx`/`.csv`/`.tsv`/`.ods`/`.json` browsing and sheet navigation.
3. **Formula Bar & Canvas 2D Grid**: Smooth 60fps virtualized grid supporting 4-quadrant Freeze Panes, gradient Color Scales, Emerald Data Bars, Dropdown Validation menus, native Business Charts, and `Ctrl + Wheel` 25%–200% independent zoom.
4. **Right Inspector**: Five tabs covering `Format`, `Rules`, `Charts`, `SQL Speed`, and `Compat`.
5. **Status Bar**: Live Classic/Modern formula badge, SQLite cell counter, selection `SUM / AVG / COUNT`, and zoom slider.

## 3. Core Business Highlights
- **Freeze Panes, Conditional Formatting & Dropdowns**: Configure Freeze Top Row / First Column, 3-color gradient scales, emerald data bars, and dropdown lists with 1:1 `.xlsx` round-trip parity across Excel and Google Sheets.
- **Legacy CSV Encoding Recovery**: Open Big5 / CP950 / UTF-8 (without BOM) `.csv` files with automatic text recovery and Non-Overwrite Protection, then click Save As `.xlsx` in one step.
- **Dual-Mode Formula Whitelist**: Defaults to ~75 universal Excel 2016+ & Google Sheets Classic functions (zero `#NAME?` errors on older enterprise PCs); opt-in Modern Mode unlocks `XLOOKUP`, `XMATCH`, `TEXTJOIN`, `IFS`, `SWITCH`, `MAXIFS`, and `MINIFS` with automatic `_xlfn.` serialization.
- **SQLite Power Data Accelerator**: Run read-only SQL `SELECT` queries across projected sheets (`sheet_1`, `sheet_2`...) for fast grouping, deduplication, and joins, then materialize results onto a new worksheet.
- **GoXEDIT Suite Transfer**: Right-click to copy ranges as Markdown tables (`GoMDEDIT`), styled GoXEDIT tables (`GoDOCXEDIT` / `GoSLIDEEDIT`), or editable vector + 300 DPI PNG charts.

## 4. Essential Shortcuts
| Shortcut | Action |
| :--- | :--- |
| `Ctrl + N` / `Ctrl + O` | New Workbook / Open File |
| `Ctrl + S` / `Ctrl + Shift + S` | Atomic Save / Save As |
| `F2` / `Enter` / `Tab` | Edit Active Cell / Commit Down / Commit Right |
| `Alt + =` | Smart Auto-Sum Above Numeric Range |
| `Ctrl + Shift + L` | Toggle Auto-Filter |
| `Ctrl + F` / `Ctrl + H` | Cross-Sheet Find & Replace |
| `Ctrl + Z` / `Ctrl + Y` | Undo / Redo |
| `Ctrl + Mouse Wheel` | 25% - 200% Independent Grid Zoom |
