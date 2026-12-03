#!/usr/bin/env python3
"""Turn a folder of monthly branch exports into one formatted Excel report.

    python3 run_etl.py --input input --output output/bookings_report.xlsx

Steps: find each file's header row, map its column names to standard ones,
parse amounts and dates, validate rows, drop repeat exports, then write a
report with Summary, By month, By branch, By rep, Clean data and Data
quality sheets.
"""

from __future__ import annotations

import argparse
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))

from etl.clean import clean, read_export  # noqa: E402
from etl.report import write_report  # noqa: E402


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("--input", default="input", type=Path)
    parser.add_argument("--output", default="output/bookings_report.xlsx", type=Path)
    args = parser.parse_args()

    files = sorted(args.input.glob("*.xlsx"))
    if not files:
        sys.exit(f"no .xlsx files in {args.input}/ (run generate_samples.py first)")
    frames = [read_export(f) for f in files]
    rows_read = sum(len(f) for f in frames)
    df, rejected = clean(frames)
    write_report(args.output, df, rejected, len(files), rows_read)

    confirmed = df[df["status"] == "Confirmed"]
    print(f"files            {len(files):>8}")
    print(f"rows read        {rows_read:>8,}")
    print(f"rows rejected    {len(rejected):>8,}")
    print(f"repeats removed  {df.attrs['repeat_exports_removed']:>8,}")
    print(f"unique bookings  {len(df):>8,}")
    print(f"confirmed value  Rs {confirmed['amount_inr'].sum():>14,.0f}")
    print(f"report written   {args.output}")


if __name__ == "__main__":
    main()
