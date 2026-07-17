#!/usr/bin/env python3
from __future__ import annotations

import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
SRC = ROOT / "src"
if str(SRC) not in sys.path:
    sys.path.insert(0, str(SRC))

try:
    from excel_application_wiki.cli import main
except ModuleNotFoundError as exc:
    if exc.name == "defusedxml":
        sys.stderr.write(
            "Missing required dependency 'defusedxml'. From the skill directory, "
            "activate an isolated Python environment and run: python -m pip install .\n"
        )
        raise SystemExit(2) from exc
    raise

if __name__ == "__main__":
    raise SystemExit(main())
