# -*- coding: utf-8 -*-
# MIT License — Copyright (c) 2026 GoXEDIT Project (Lung2478)
"""Example: Invoke GoSHEETSEDIT Headless CLI from Python for batch conversion & SQL query."""

from __future__ import annotations

import json
import subprocess
import sys


def main() -> None:
    if len(sys.argv) < 4:
        print("Usage: python batch_convert_spreadsheets.py <GoSHEETSEDIT.exe> <input_dir> <output_dir>")
        sys.exit(1)
    exe, in_dir, out_dir = sys.argv[1], sys.argv[2], sys.argv[3]
    proc = subprocess.run(
        [exe, "batch", in_dir, "--output", out_dir, "--recursive", "--json"],
        capture_output=True,
        text=True,
        encoding="utf-8",
    )
    print(json.dumps({"exitCode": proc.returncode, "output": proc.stdout.strip()}, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
