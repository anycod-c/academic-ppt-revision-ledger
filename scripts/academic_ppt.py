#!/usr/bin/env python3
"""Single entry point for the academic-ppt-revision-ledger skill.

Run from any directory:  python scripts/academic_ppt.py doctor
No personal paths, credentials or network access are required.
"""
from __future__ import annotations

import os
import sys
from pathlib import Path

sys.dont_write_bytecode = True  # never drop __pycache__ into the text-only skill
os.environ.setdefault("PYTHONDONTWRITEBYTECODE", "1")

_HERE = Path(__file__).resolve().parent
if str(_HERE) not in sys.path:
    sys.path.insert(0, str(_HERE))

try:
    from ppt_skill.cli import main
except ModuleNotFoundError as exc:
    sys.stderr.write(
        "Missing required Python module: %s\n"
        "Install requirements (python-pptx, lxml required; Pillow, pypdf, python-docx, openpyxl optional):\n"
        "  python -m pip install python-pptx lxml Pillow pypdf\n"
        "Then rerun. No software installation is attempted by this script.\n" % exc.name
    )
    raise SystemExit(2)

if __name__ == "__main__":
    raise SystemExit(main())
