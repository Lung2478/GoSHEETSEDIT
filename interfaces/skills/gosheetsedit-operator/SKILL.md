---
name: gosheetsedit-operator
description: Operate GoSHEETSEDIT Headless CLI to inspect, audit, recover legacy Big5/UTF-8 CSVs, batch-convert spreadsheets to strict Microsoft Excel & Google Sheets intersection-compatible .xlsx files, and run fast read-only SQL queries via embedded SQLite.
---

# GoSHEETSEDIT Operator Skill (MIT License)

## When to Use
Use this skill whenever the user needs to:
- Audit `.xlsx` workbooks for Microsoft Excel & Google Sheets cross-platform compatibility (15 safe fonts, Classic vs. Modern `_xlfn.` formula whitelist, proprietary macros/formulas);
- Recover garbled Chinese `.csv` / `.tsv` files (Big5 / CP950 / GBK / UTF-8 without BOM) into clean `.xlsx`;
- Run fast read-only SQL aggregations, deduplication, or cross-sheet joins on large `.xlsx` / `.csv` files without loading 100K rows into LLM context;
- Batch-convert legacy spreadsheets safely into a new output directory.

## Mandatory Safety Rules
1. **Never overwrite source files**: Always point `--output` to a distinct path or folder (GoSHEETSEDIT returns Exit Code `2` if output equals input).
2. **Dry-run first for large folders**: Run `batch ... --dry-run --json` before committing large folder conversions.
3. **Read-only SQL only**: The `query` subcommand enforces a SQLite read-only authorizer; use `SELECT` queries against `sheet_1`, `sheet_2`, ... with columns `col_A`, `col_B`, ...

## Standard Commands
- Inspect: `GoSHEETSEDIT.exe info <file> --json`
- Audit: `GoSHEETSEDIT.exe audit <file> --mode classic --json --report <report.json>`
- Convert: `GoSHEETSEDIT.exe convert <input> --output <output.xlsx> --json`
- Batch: `GoSHEETSEDIT.exe batch <in_dir> --output <out_dir> --recursive --json --report <report.json>`
- SQL Query: `GoSHEETSEDIT.exe query <file> --sql "SELECT col_A, SUM(col_B) FROM sheet_1 GROUP BY col_A" --json`
