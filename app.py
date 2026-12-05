"""Main entry point for RTL Fixer (Cross-Platform Web UI + CLI)."""

from __future__ import annotations

import sys

from rtl_fixer.cli import main as cli_main
from rtl_fixer.web_ui import run_web_app


def main() -> int:
    args = sys.argv[1:]
    if "--cli" in args:
        cli_args = [a for a in args if a != "--cli"]
        return cli_main(cli_args)

    no_browser = "--no-browser" in args
    initial_paths = [a for a in args if not a.startswith("-")]
    return run_web_app(
        initial_paths=initial_paths or None,
        open_browser=not no_browser,
        idle_auto_exit=not no_browser,
    )


if __name__ == "__main__":
    raise SystemExit(main())
