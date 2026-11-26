# GoSHEETSEDIT Headless CLI Reference (`AI_CLI_REFERENCE.md`)

> Licensed under MIT (`LICENSE-INTERFACES`) for seamless integration with local AI agents, CI pipelines, and enterprise automation scripts.
> **Safety Reminder**: Always keep an independent backup of your source `.xlsx` / `.csv` files before running batch conversions.

---

## 1. Command Overview

`GoSHEETSEDIT.exe` automatically runs in **windowless Headless CLI mode** (without launching Edge WebView2) when invoked with any of the following subcommands:

| Subcommand | Purpose | Mutates Input? |
| :--- | :--- | :---: |
| `info` | Inspect sheets, dimensions, encoding, formula mode, and non-empty cell count | Read-Only |
| `audit` | Audit Excel & Google Sheets intersection compatibility (`--mode classic\|modern`) | Read-Only |
| `convert` | Non-destructively convert `.xlsx`/`.csv`/`.tsv`/`.ods`/`.json` to `.xlsx`/`.csv`/`.tsv`/`.html`/`.json` | Never (Exit 2 if same path) |
| `batch` | Batch-convert a folder to clean `.xlsx` with `--dry-run`, `--recursive`, and `--report` | Never (Exit 2 if same dir) |
| `query` | Run a read-only SQL `SELECT` query via embedded SQLite on projected sheets (`sheet_1`, `sheet_2`...) | Read-Only |

---

## 2. Subcommand Usage & Examples

```powershell
# 1. Inspect workbook structure & SQLite cell counts
GoSHEETSEDIT.exe info .\report.xlsx --json

# 2. Audit compatibility & save JSON report
GoSHEETSEDIT.exe audit .\external.xlsx --mode classic --json --report .\audit.json

# 3. Recover Big5 / CP950 Chinese CSV mojibake and save standard .xlsx
GoSHEETSEDIT.exe convert .\legacy_big5.csv --output .\clean.xlsx --encoding auto --json

# 4. Batch convert an entire folder safely (skips ~$* lock files)
GoSHEETSEDIT.exe batch .\raw_spreadsheets --output .\compatible_xlsx --recursive --json --report .\batch.json

# 5. Query 100K-row workbook at C-speed via SQLite Data Accelerator
GoSHEETSEDIT.exe query .\sales_100k.xlsx --sql "SELECT col_A, SUM(col_D) AS total FROM sheet_1 GROUP BY col_A" --json
```

---

## 3. Exit Codes
- `0`: Success.
- `1`: General execution, file-not-found, invalid SQL, or parsing error.
- `2`: `NON_OVERWRITE_VIOLATION` — `--output` resolved to the same path/directory as input (refused to protect source files).
