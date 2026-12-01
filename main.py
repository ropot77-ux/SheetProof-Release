"""Launch the SheetProof local graphical interface or run a direct file check."""

from __future__ import annotations

import argparse
import sys
from pathlib import Path

from checker import inspect_file
from desktop_app import run_app


def _inspect_and_report(path: str | Path) -> int:
    try:
        result = inspect_file(path)
    except ValueError as error:
        print(f"\nSheetProof: {error}", file=sys.stderr, flush=True)
        return 1
    print(
        f"\nاكتمل فحص {result['source'].name}\n"
        f"عدد الأوراق: {len(result['sheets'])}\n"
        f"عدد الصفوف: {result['total_rows']}\n"
        f"عدد المشكلات: {result['total_issues']}\n"
        f"التقرير: {result['report']}",
        flush=True,
    )
    return 0


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="SheetProof spreadsheet inspection.")
    parser.add_argument("--file", type=Path, help="Inspect a file directly without opening the graphical interface.")
    parser.add_argument("--port", type=int, default=0, help="Local UI port (default: let Windows choose one).")
    parser.add_argument("--no-browser", action="store_true", help="Start the local UI server without opening a browser.")
    parser.add_argument("--data-dir", type=Path, help=argparse.SUPPRESS)
    args = parser.parse_args(argv)

    if args.file is not None:
        return _inspect_and_report(args.file)
    try:
        run_app(port=args.port, data_dir=args.data_dir, open_browser=not args.no_browser)
    except OSError as error:
        print(f"تعذر بدء واجهة SheetProof: {error}", file=sys.stderr, flush=True)
        return 1
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
