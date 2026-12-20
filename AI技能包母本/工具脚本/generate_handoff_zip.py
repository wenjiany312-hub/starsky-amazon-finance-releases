# -*- coding: utf-8 -*-
"""Create a clean finance-outsourcing handoff ZIP from formal report files."""

from __future__ import annotations

import sys
from pathlib import Path

from quarter_close import build_quarter_close_status, create_handoff_zip, write_quarter_close_status


if sys.stdout.encoding and sys.stdout.encoding.lower() != "utf-8":
    sys.stdout.reconfigure(encoding="utf-8")


def main() -> None:
    root = Path.cwd()
    status = build_quarter_close_status(root)
    zip_path = create_handoff_zip(root, status)
    refreshed = write_quarter_close_status(root)
    print(f"[DONE] {zip_path}")
    print(f"[CHECK] status={refreshed['overall_status']}")


if __name__ == "__main__":
    main()
