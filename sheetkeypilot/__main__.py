"""SheetKeyPilot CLI entry point."""
from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path

from . import __version__
from .core import ProfileError
from .io import InputError, list_sheets
from .workflow import load_profile, run_reconciliation


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(
        prog="sheetkeypilot",
        description="Local, exact-key plan vs actual spreadsheet reconciliation.")
    parser.add_argument("--version", action="version", version=__version__)
    sub = parser.add_subparsers(dest="command", required=True)
    check = sub.add_parser("check", help="Create a new XLSX reconciliation report")
    check.add_argument("--plan", type=Path, required=True)
    check.add_argument("--actual", type=Path, required=True)
    check.add_argument("--profile", type=Path, required=True)
    check.add_argument("--output", type=Path, required=True)
    sheets = sub.add_parser("sheets", help="List worksheet names")
    sheets.add_argument("input", type=Path)
    gui = sub.add_parser("gui", help="Open the desktop interface")
    gui.add_argument("--plan", type=Path)
    gui.add_argument("--actual", type=Path)
    gui.add_argument("--profile", type=Path)
    args = parser.parse_args(argv)
    try:
        if args.command == "check":
            result = run_reconciliation(args.plan, args.actual, load_profile(args.profile), args.output)
            print(json.dumps(result.summary(), ensure_ascii=True, indent=2))
            print(f"New report: {args.output.name}")
        elif args.command == "sheets":
            print(json.dumps(list_sheets(args.input), ensure_ascii=True))
        else:
            try:
                import tkinter
                from .gui import launch_gui
            except ImportError:
                print("GUI needs Tkinter. Install your OS Tk package or use the CLI.", file=sys.stderr)
                return 2
            try:
                launch_gui(load_profile(args.profile) if args.profile else None, args.plan, args.actual)
            except tkinter.TclError:
                print("GUI could not open a graphical display. Use the CLI or start in a desktop session.", file=sys.stderr)
                return 2
        return 0
    except (InputError, ProfileError, OSError, ValueError, ImportError) as exc:
        print(f"Error: {exc}", file=sys.stderr)
        return 2


if __name__ == "__main__":
    raise SystemExit(main())

