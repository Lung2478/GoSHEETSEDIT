# GoSHEETSEDIT AI Interface & Built-In MCP Specification

> **Version**: `2.1.0` | **License**: Apache License 2.0 (`LICENSE`, `NOTICE`, `THIRD_PARTY_NOTICES.txt`)  
> **Language**: English | [繁體中文版](./AI_INTERFACE.zh-TW.md)

**GoSHEETSEDIT.exe** is a single, 100% offline Windows executable that embeds both a **Headless CLI** and a zero-dependency **`stdio` MCP Server** (`GoSHEETSEDIT.exe mcp`). Target machines do not need Python or Node.js installed.

---

## 1. Three-Mode Entry Routing

| Invocation | Mode | Behavior |
| :--- | :--- | :--- |
| `GoSHEETSEDIT.exe mcp` | **Built-in MCP Server** | Starts an in-process `stdio` JSON-RPC 2.0 server (protocol `2024-11-05`). Writes only JSON-RPC messages to `stdout` and runs tools with no subprocess cold start. |
| `GoSHEETSEDIT.exe <subcommand> ...` or `--version` / `--help` | **Headless CLI** | Runs without a window, outputs UTF-8 JSON, supports atomic `--report <file.json>` output, and returns exit codes `0`, `1`, or `2`. |
| `GoSHEETSEDIT.exe` or `GoSHEETSEDIT.exe <file.xlsx>` | **Desktop GUI** | Launches the desktop window, or opens the file as a new tab in an existing window. |

---

## 2. Mandatory Safety Guardrails and Exit Codes

1. **Never overwrite source files**: `convert`, `batch`, and `query --output` require a separate `--output` path or folder. If a single-file output matches the source file, or a batch output directory equals or sits inside the source directory, GoSHEETSEDIT refuses to write and returns exit code `2` with `"code": "NON_OVERWRITE_VIOLATION"` (and `"isError": true` in MCP).
2. **Atomic writes**: Every output workbook, query export, and `--report` JSON file writes to a temporary file first and then swaps into place with `os.replace()`. Interrupted runs will not corrupt existing files.
3. **Automatic skip list**: Directory scans automatically skip Excel lock files (`~$*`), temporary files (`*.tmp`), hidden dot-files, and `.git`, `node_modules`, `.venv`, `dist`, `build`, and `__pycache__`.
4. **Exit code contract**:
   * `0`: Success (`status: "ok"`).
   * `1`: Compatibility notices or formula errors found by `check` (`status: "issues_found"`), or partial file failures in `batch` (`status: "partial_error"` or `"error"`).
   * `2`: Invalid arguments, missing path, unsupported format, or `NON_OVERWRITE_VIOLATION`.

---

## 3. Built-In MCP Server and 6 Native Tools

### Zero-Python MCP Configuration (`interfaces/mcp/mcp_config_example.json`)

```json
{
  "mcpServers": {
    "gosheetsedit": {
      "command": "C:\\path\\to\\GoSHEETSEDIT.exe",
      "args": ["mcp"]
    }
  }
}
```

Supported JSON-RPC 2.0 methods: `initialize`, `notifications/initialized`, `ping`, `tools/list`, `tools/call`.

### Tool Reference

| MCP Tool | CLI Subcommand | Purpose and Parameters |
| :--- | :--- | :--- |
| `gosheetsedit_info` | `info [input]` | Returns version, Apache-2.0 license, supported extensions, `nonOverwriteGuardrail: true`, and `mcpCommand`. Optional `input_path` inspects one workbook's sheets and cell counts. |
| `gosheetsedit_audit` | `audit <path>` | Read-only audit of a file or folder (`input_path`; optional `mode`: `classic` or `modern`, `recursive`, `extensions`). Returns `summary` and `items[]`. |
| `gosheetsedit_check` | `check <path>` | Read-only check for Excel and Google Sheets intersection compatibility, safe fonts, encoding notices, and formula errors (`#REF!`, `#NAME?`, `#DIV/0!`, `#VALUE!`, `#SPILL!`). Returns `0` when clean or `1` when issues exist. |
| `gosheetsedit_convert` | `convert <input> --output <out>` | Converts one file or recovers a garbled CSV (`input_path`, `output`; optional `encoding`, `dry_run`). Reads `.xlsx`, `.csv`, `.tsv`, `.ods`, `.json`; writes `.xlsx`, `.csv`, `.tsv`, `.html`, `.json`. |
| `gosheetsedit_batch` | `batch <input_dir> --output <out_dir>` | Recursively rebuilds a folder into clean intersection-compatible `.xlsx` files (`input_dir`, `output`; optional `recursive`, `extensions`, `dry_run`). Mirrors subfolders without modifying source files. |
| `gosheetsedit_query` | `query <input> --sql <SELECT...>` | Runs a read-only SQLite `SELECT` query against workbook sheets (`sheet_1`, `sheet_2`, ...; columns `col_A`, `col_B`, ...). Accepts `input_path`, `sql`, and optional separate `output` (`.json` or `.csv`). |

---

## 4. Headless CLI Examples (PowerShell)

```powershell
# 1. Inspect executable version and capabilities
Start-Process -FilePath .\GoSHEETSEDIT.exe -ArgumentList 'info','--json','--report','.\info.json' -Wait -PassThru
Get-Content -Encoding UTF8 .\info.json

# 2. Audit a folder without modifying any files
.\GoSHEETSEDIT.exe audit .\raw_reports --mode classic --json --report .\audit.json | Out-Null

# 3. Recover a Big5 CSV file and save as clean .xlsx
.\GoSHEETSEDIT.exe convert .\legacy_big5.csv --output .\clean\legacy_big5.xlsx --json --report .\conv.json | Out-Null

# 4. Batch-rebuild a folder into a separate output directory
.\GoSHEETSEDIT.exe batch .\raw_reports --output .\clean_reports --json --report .\batch.json | Out-Null

# 5. Validate compatibility and formula health (exit 0 = clean, exit 1 = issues found)
.\GoSHEETSEDIT.exe check .\clean_reports --mode classic --json --report .\check.json | Out-Null

# 6. Run a fast read-only SQL aggregation on a large workbook
.\GoSHEETSEDIT.exe query .\clean_reports\sales_100k.xlsx --sql "SELECT col_A, SUM(col_D) AS total FROM sheet_1 GROUP BY col_A" --json --report .\query.json | Out-Null
```

Full runnable scripts:
* PowerShell: [`interfaces/examples/batch_rebuild.ps1`](./examples/batch_rebuild.ps1)
* Python: [`interfaces/examples/batch_rebuild.py`](./examples/batch_rebuild.py)

---

## 5. Excel and Google Sheets Intersection Rules

1. **15 Safe Fonts**: `Microsoft JhengHei`, `PMingLiU`, `DFKai-SB`, `Calibri`, `Arial`, `Arial Black`, `Verdana`, `Tahoma`, `Trebuchet MS`, `Impact`, `Times New Roman`, `Georgia`, `Cambria`, `Garamond`, `Courier New`.
2. **Dual-Mode Formula Whitelist**:
   * `classic` (default): 127 business functions shared by Excel 2016+ and Google Sheets, avoiding `#NAME?` errors on older enterprise PCs.
   * `modern` (opt-in): Unlocks `XLOOKUP`, `XMATCH`, `TEXTJOIN`, `CONCAT`, `IFS`, `SWITCH`, `MAXIFS`, `MINIFS`, `FILTER`, `SORT`, `UNIQUE`, `SORTBY`, `SEQUENCE`, and `LET`, automatically writing standard compatibility prefixes on `.xlsx` export.
3. **Read-Only SQL Table Mapping**: Worksheets map to `sheet_1`, `sheet_2`, and so on; columns map to `col_A`, `col_B`, and so on. Write and DDL statements are blocked.
