# -*- coding: utf-8 -*-
# Copyright 2026 GoXEDIT Project (Lung2478)
# Licensed under the Apache License, Version 2.0 (see LICENSE).
"""
GoSHEETSEDIT safe batch rebuild example (Python).
Runs info -> audit -> batch (to a separate output folder) -> check without modifying source files.
"""

from __future__ import annotations

import argparse
import json
import subprocess
import sys
import tempfile
from pathlib import Path
from typing import List


def run_step(exe: Path, cli_args: List[str], report_file: Path) -> tuple[int, dict]:
    cmd = [str(exe), *cli_args, "--json", "--report", str(report_file)]
    proc = subprocess.run(cmd, capture_output=True, text=True, encoding="utf-8", errors="replace")
    data = json.loads(report_file.read_text(encoding="utf-8")) if report_file.is_file() else {}
    return proc.returncode, data


def main() -> int:
    parser = argparse.ArgumentParser(description="GoSHEETSEDIT safe batch rebuild workflow")
    parser.add_argument("--exe", required=True, help="Path to GoSHEETSEDIT.exe")
    parser.add_argument("--source", required=True, help="Source folder containing spreadsheets/CSVs")
    parser.add_argument("--output", required=True, help="Separate output folder outside --source")
    parser.add_argument("--mode", choices=["classic", "modern"], default="classic")
    parser.add_argument("--extensions", default="", help="Optional comma-separated filter, e.g. '.xlsx,.csv'")
    args = parser.parse_args()

    exe = Path(args.exe).expanduser().resolve()
    if not exe.is_file():
        print(f"ERROR: GoSHEETSEDIT.exe not found: {exe}", file=sys.stderr)
        return 2

    with tempfile.TemporaryDirectory(prefix="gosheetsedit_reports_") as tmp:
        report_dir = Path(tmp)

        code, info_data = run_step(exe, ["info"], report_dir / "info.json")
        if code != 0:
            print("ERROR: info failed", info_data, file=sys.stderr)
            return code
        print(f"[1/4] {info_data.get('app')} v{info_data.get('version')} ({info_data.get('license')})")

        audit_args = ["audit", args.source, "--mode", args.mode]
        if args.extensions:
            audit_args.extend(["--extensions", args.extensions])
        code, audit_data = run_step(exe, audit_args, report_dir / "audit.json")
        if code != 0:
            print("ERROR: audit failed", audit_data, file=sys.stderr)
            return code
        s_aud = audit_data.get("summary", {})
        print(
            f"[2/4] Audited {s_aud.get('total', 0)} file(s): "
            f"needsAttention={s_aud.get('needsAttention', 0)}, csvRecovered={s_aud.get('csvRecovered', 0)}"
        )

        batch_args = ["batch", args.source, "--output", args.output]
        if args.extensions:
            batch_args.extend(["--extensions", args.extensions])
        code, batch_data = run_step(exe, batch_args, report_dir / "batch.json")
        if code != 0:
            print("ERROR: batch failed", batch_data, file=sys.stderr)
            return code
        s_bat = batch_data.get("summary", {})
        print(
            f"[3/4] Rebuilt {s_bat.get('written', 0)} file(s) to {args.output} "
            f"(skipped={s_bat.get('skipped', 0)}, errors={s_bat.get('errors', 0)})"
        )

        code, check_data = run_step(exe, ["check", args.output, "--mode", args.mode], report_dir / "check.json")
        s_chk = check_data.get("summary", {})
        print(
            f"[4/4] Validation exit={code}: clean={s_chk.get('clean', 0)}, "
            f"totalIssues={s_chk.get('totalIssues', 0)}, formulaErrors={s_chk.get('formulaErrors', 0)}"
        )
        return code


if __name__ == "__main__":
    sys.exit(main())
