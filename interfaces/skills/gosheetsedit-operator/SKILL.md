---
name: gosheetsedit-operator
description: Operate GoSHEETSEDIT.exe via its built-in MCP server (GoSHEETSEDIT.exe mcp) or Headless CLI to safely audit, validate Excel & Google Sheets compatibility, recover legacy Big5/CP950/UTF-8 CSV encodings, batch-rebuild spreadsheet folders to clean .xlsx, and run fast read-only SQL queries without overwriting original source files.
---

# GoSHEETSEDIT AI Operator Skill

Use this skill whenever the user asks you to audit, check compatibility or formula errors, recover garbled Chinese CSV/TSV files, batch-rebuild spreadsheet folders into Excel & Google Sheets intersection-compatible `.xlsx` files, or run read-only SQL queries using **GoSHEETSEDIT.exe**.

## 1. Execution Channel Priority

1. **Built-in MCP (Preferred when configured)**: Call the 6 native in-process tools directly (`gosheetsedit_info`, `gosheetsedit_audit`, `gosheetsedit_check`, `gosheetsedit_convert`, `gosheetsedit_batch`, `gosheetsedit_query`).
   - Zero Python required on target PC: register `GoSHEETSEDIT.exe` with `"args": ["mcp"]` (see `interfaces/mcp/mcp_config_example.json`).
2. **Headless CLI Fallback (When running in a shell)**: Invoke `GoSHEETSEDIT.exe` directly with top-level subcommands (`info`, `audit`, `check`, `convert`, `batch`, `query`) and `--json --report <report.json>`.

## 2. Mandatory Safety Guardrails (NEVER VIOLATE)

1. **Never overwrite original source files**: `convert`, `batch`, and `query --output` strictly require a distinct `--output` path or separate output directory completely outside the source folder. Violating this guardrail returns exit code `2` (`NON_OVERWRITE_VIOLATION`).
2. **Always audit before large batch runs**: Run `audit` first on multi-file directories so the user sees sheet counts, CSV encoding recovery needs, and compatibility notices before rebuilding.
3. **Capture structured reports and verify exit codes**: On Windows shells, pass `--json --report <path.json>` and wait synchronously (`Start-Process -Wait -PassThru` in PowerShell, or `subprocess.run` in Python), then inspect exit codes:
   - `0`: Success (`status == "ok"`).
   - `1`: Compatibility or formula issues found (`check`), or partial file error (`items[]`).
   - `2`: Invalid arguments, missing path, unsupported format, or `NON_OVERWRITE_VIOLATION`.

## 3. Standard 4-Step Workflow

### Step 1: Verify Executable & Capabilities (`info`)
- MCP: call `gosheetsedit_info()` (or pass `input_path` to inspect a specific workbook).
- CLI:
  ```powershell
  Start-Process -FilePath $exe -ArgumentList 'info','--json','--report','.\info.json' -Wait -PassThru
  Get-Content -Encoding UTF8 .\info.json
  ```

### Step 2: Read-Only Audit (`audit`)
- MCP: call `gosheetsedit_audit(input_path="<target_dir>", mode="classic", recursive=true)`.
- CLI:
  ```powershell
  & $exe audit "<target_dir>" --mode classic --json --report ".\audit.json" | Out-Null
  ```
Summarize `summary.total`, `summary.needsAttention`, `summary.csvRecovered`, `summary.totalNotices`, and `summary.skipped`.

### Step 3: Safe Rebuild or Query (`batch` / `convert` / `query`)
- Optional preview first (`dry_run=true` / `--dry-run`).
- MCP all-in-one folder rebuild:
  `gosheetsedit_batch(input_dir="<source_dir>", output="<separate_output_dir>")`
- CLI all-in-one folder rebuild:
  ```powershell
  & $exe batch "<source_dir>" --output "<separate_output_dir>" --json --report ".\batch.json" | Out-Null
  ```
- Single-file conversion / CSV recovery: use `gosheetsedit_convert` / `convert` with a distinct `output` / `--output`.
- Fast read-only SQL aggregation on large tables (without loading 100K rows into context):
  `gosheetsedit_query(input_path="<file>", sql="SELECT col_A, SUM(col_D) FROM sheet_1 GROUP BY col_A")`

### Step 4: Final Compatibility & Formula Check (`check`)
- MCP: call `gosheetsedit_check(input_path="<separate_output_dir>", mode="classic")`.
- CLI:
  ```powershell
  & $exe check "<separate_output_dir>" --mode classic --json --report ".\check.json" | Out-Null
  ```
Report `summary.totalIssues`, `summary.formulaErrors`, and `summary.compatNotices`.

## 4. Reference & License
- Version: `v2.1.0` — Full CLI / MCP schemas and Excel & Google Sheets intersection rules: `interfaces/AI_INTERFACE.md`.
- Distributed under **Apache License 2.0** (`LICENSE`, `NOTICE`, `THIRD_PARTY_NOTICES.txt`).
