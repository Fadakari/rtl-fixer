"""CLI wrapper & backward-compatible entrypoint for RTL Fixer."""

from __future__ import annotations

import sys
from pathlib import Path

from rtl_fixer import FixOptions, FixReport, fix_file
from rtl_fixer.cli import main as cli_main


def fix_word_natively(file_path: str | Path) -> FixReport:
    """Fix RTL layout and BiDi issues for supported Office, ODF, and subtitle files cleanly."""
    report = fix_file(file_path, options=FixOptions())
    if report.success:
        print(f"موفق: {report.output_path}")
        print(report.summary_persian())
    else:
        print(f"خطا: {report.error}")
    return report


if __name__ == "__main__":
    if len(sys.argv) > 1:
        raise SystemExit(cli_main(sys.argv[1:]))
    for candidate in (Path("examples/نمونه فایل.docx"), Path("نمونه فایل.docx")):
        if candidate.exists():
            fix_word_natively(candidate)
            break
    else:
        raise SystemExit(cli_main(["--help"]))
