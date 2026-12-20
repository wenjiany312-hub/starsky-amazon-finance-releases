# -*- coding: utf-8 -*-
"""Generate the quarter-close control page."""

from __future__ import annotations

import sys
from pathlib import Path

from quarter_close import report_dir, write_quarter_close_status


if sys.stdout.encoding and sys.stdout.encoding.lower() != "utf-8":
    sys.stdout.reconfigure(encoding="utf-8")


def main() -> None:
    root = Path.cwd()
    status = write_quarter_close_status(root)
    out = report_dir(root) / f"{status['period_label']}季度结账状态总控.html"
    print(
        f"[DONE] {out} "
        f"status={status['overall_status']}"
    )


if __name__ == "__main__":
    main()
