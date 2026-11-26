#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# MIT License — Copyright (c) 2026 GoXEDIT Project (Lung2478)
"""
GoSHEETSEDIT Zero-Dependency Python stdio MCP Server (gosheetsedit_mcp.py).
Wraps GoSHEETSEDIT.exe Headless CLI for Antigravity, Claude Code, Cursor, and Codex.
Set GOSHEETSEDIT_EXE environment variable if GoSHEETSEDIT.exe is not in PATH or parent dir.
"""

from __future__ import annotations

import json
import os
import subprocess
import sys
from typing import Any, Dict, List

SERVER_INFO = {"name": "gosheetsedit-mcp", "version": "1.0.0"}

TOOLS = [
    {
        "name": "sheets_info",
        "description": "Inspect a spreadsheet (.xlsx/.csv/.tsv/.ods/.json) sheets, dimensions, encoding, and formula mode.",
        "inputSchema": {
            "type": "object",
            "properties": {"input": {"type": "string", "description": "Path to spreadsheet file"}},
            "required": ["input"],
        },
    },
    {
        "name": "sheets_audit",
        "description": "Audit a workbook against the Microsoft Excel & Google Sheets intersection compatibility rules.",
        "inputSchema": {
            "type": "object",
            "properties": {
                "input": {"type": "string"},
                "mode": {"type": "string", "enum": ["classic", "modern"], "default": "classic"},
            },
            "required": ["input"],
        },
    },
    {
        "name": "sheets_convert",
        "description": "Non-destructively convert or recover CSV/XLSX into a target format (never overwrites input).",
        "inputSchema": {
            "type": "object",
            "properties": {
                "input": {"type": "string"},
                "output": {"type": "string"},
                "encoding": {"type": "string", "default": "auto"},
            },
            "required": ["input", "output"],
        },
    },
    {
        "name": "sheets_batch",
        "description": "Batch-convert a folder of spreadsheets/CSVs to clean .xlsx in a separate output folder.",
        "inputSchema": {
            "type": "object",
            "properties": {
                "input_dir": {"type": "string"},
                "output_dir": {"type": "string"},
                "recursive": {"type": "boolean", "default": False},
                "dry_run": {"type": "boolean", "default": True},
            },
            "required": ["input_dir", "output_dir"],
        },
    },
    {
        "name": "sheets_query",
        "description": "Run a fast read-only SQL SELECT query via embedded SQLite on projected sheets (sheet_1, col_A...).",
        "inputSchema": {
            "type": "object",
            "properties": {
                "input": {"type": "string"},
                "sql": {"type": "string"},
            },
            "required": ["input", "sql"],
        },
    },
]


def _resolve_cli_cmd() -> List[str]:
    env_exe = os.environ.get("GOSHEETSEDIT_EXE")
    if env_exe and os.path.isfile(env_exe):
        return [env_exe]
    here = os.path.dirname(os.path.abspath(__file__))
    sibling_exe = os.path.abspath(os.path.join(here, "..", "..", "GoSHEETSEDIT.exe"))
    if os.path.isfile(sibling_exe):
        return [sibling_exe]
    return ["GoSHEETSEDIT.exe"]


def _invoke_cli(args: List[str]) -> Dict[str, Any]:
    cmd = _resolve_cli_cmd() + args
    proc = subprocess.run(cmd, capture_output=True, text=True, encoding="utf-8", errors="replace", timeout=120)
    return {
        "exitCode": proc.returncode,
        "stdout": proc.stdout.strip(),
        "stderr": proc.stderr.strip(),
    }


def _handle_tool_call(name: str, args: Dict[str, Any]) -> Dict[str, Any]:
    if name == "sheets_info":
        res = _invoke_cli(["info", args["input"], "--json"])
    elif name == "sheets_audit":
        res = _invoke_cli(["audit", args["input"], "--mode", args.get("mode", "classic"), "--json"])
    elif name == "sheets_convert":
        res = _invoke_cli([
            "convert", args["input"], "--output", args["output"],
            "--encoding", args.get("encoding", "auto"), "--json",
        ])
    elif name == "sheets_batch":
        cli_args = ["batch", args["input_dir"], "--output", args["output_dir"], "--json"]
        if args.get("recursive"):
            cli_args.append("--recursive")
        if args.get("dry_run"):
            cli_args.append("--dry-run")
        res = _invoke_cli(cli_args)
    elif name == "sheets_query":
        res = _invoke_cli(["query", args["input"], "--sql", args["sql"], "--json"])
    else:
        return {"isError": True, "content": [{"type": "text", "text": f"Unknown tool: {name}"}]}

    text = res["stdout"] or res["stderr"] or json.dumps(res)
    return {"isError": res["exitCode"] != 0, "content": [{"type": "text", "text": text}]}


def main() -> None:
    for raw_line in sys.stdin:
        line = raw_line.strip()
        if not line:
            continue
        try:
            req = json.loads(line)
        except json.JSONDecodeError:
            continue
        req_id = req.get("id")
        method = req.get("method", "")
        params = req.get("params") or {}

        if method == "initialize":
            resp = {
                "jsonrpc": "2.0",
                "id": req_id,
                "result": {
                    "protocolVersion": "2024-11-05",
                    "capabilities": {"tools": {}},
                    "serverInfo": SERVER_INFO,
                },
            }
        elif method == "tools/list":
            resp = {"jsonrpc": "2.0", "id": req_id, "result": {"tools": TOOLS}}
        elif method == "tools/call":
            result = _handle_tool_call(params.get("name", ""), params.get("arguments") or {})
            resp = {"jsonrpc": "2.0", "id": req_id, "result": result}
        elif method == "notifications/initialized":
            continue
        else:
            resp = {
                "jsonrpc": "2.0",
                "id": req_id,
                "error": {"code": -32601, "message": f"Method not found: {method}"},
            }
        sys.stdout.write(json.dumps(resp, ensure_ascii=False) + "\n")
        sys.stdout.flush()


if __name__ == "__main__":
    main()
