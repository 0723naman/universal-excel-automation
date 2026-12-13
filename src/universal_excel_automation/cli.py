"""Command-line interface: ``uxa``."""
from __future__ import annotations

import argparse
from pathlib import Path

from . import __version__
from .core import generate_report


def main(argv=None) -> int:
    p = argparse.ArgumentParser(
        prog="uxa",
        description="Generate a multi-sheet analytical report from any Excel file.",
    )
    p.add_argument("--input", "-i", help="Excel file to analyse (default: every .xlsx in ./data)")
    p.add_argument("--output", "-o", help="Output path (single input only)")
    p.add_argument("--output-dir", default="reports", help="Directory for reports (default: reports)")
    p.add_argument("--version", action="version", version=f"%(prog)s {__version__}")
    args = p.parse_args(argv)

    out_dir = Path(args.output_dir)
    out_dir.mkdir(parents=True, exist_ok=True)

    if args.input:
        inp = Path(args.input)
        out = Path(args.output) if args.output else out_dir / f"{inp.stem}_report.xlsx"
        print("Report generated:", generate_report(inp, out))
        return 0

    files = sorted(Path("data").glob("*.xlsx"))
    if not files:
        p.error("no --input given and no .xlsx files found in ./data")
    for fp in files:
        print("Report generated:", generate_report(fp, out_dir / f"{fp.stem}_report.xlsx"))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
