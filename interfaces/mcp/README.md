# GoSHEETSEDIT Zero-Dependency MCP Server (`gosheetsedit_mcp.py`)

This MIT-licensed stdio MCP server requires **Python 3.10+ standard library only** (zero `pip install`) and exposes five tools wrapping `GoSHEETSEDIT.exe`:
- `sheets_info`
- `sheets_audit`
- `sheets_convert`
- `sheets_batch`
- `sheets_query` (embedded SQLite read-only SQL accelerator)

## Example MCP Client Configuration

```json
{
  "mcpServers": {
    "gosheetsedit": {
      "command": "python",
      "args": ["/path/to/dist/interfaces/mcp/gosheetsedit_mcp.py"],
      "env": {
        "GOSHEETSEDIT_EXE": "/path/to/GoSHEETSEDIT.exe"
      }
    }
  }
}
```
