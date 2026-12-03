#!/usr/bin/env python3
"""Create fictional monthly Excel exports with the problems real exports have.

    python3 generate_samples.py --out input

Writes one workbook per branch per month (4 branches x 3 months). Every
customer, rep and booking is made up. Problems deliberately included:

  * title and blank rows above the header, a "Total" row at the bottom
  * different column names per branch for the same field
  * amounts as "Rs 1,20,000", "120000", "1.2 L" or "0.12 Cr"
  * dates as real Excel dates, "12/03/2026", "2026-03-12" or "12 Mar 2026"
  * status in mixed case with stray spaces
  * the same booking exported again in a later month (updated status)
  * a few rows with no booking ID, a zero amount or an unreadable date
"""

from __future__ import annotations

import argparse
import os
import random
from datetime import date, timedelta

from openpyxl import Workbook

BRANCHES = {
    # branch: column names used by that branch's export
    "North": ["Booking ID", "Booking Date", "Customer", "Product", "Amount (INR)", "Status", "Sales Rep"],
    "South": ["Ref No", "Date of Booking", "Client Name", "Plan", "Booking Value", "Booking Status", "Executive"],
    "East":  ["booking_id", "booking_dt", "customer_name", "product", "amt", "status", "rep"],
    "West":  ["Booking #", "Date", "Customer Name", "Product Type", "Value (Rs)", "Current Status", "Owner"],
}
PRODUCTS = {"Basic": (40_000, 90_000), "Standard": (90_000, 250_000), "Premium": (250_000, 900_000)}
MONTHS = [date(2026, 9, 1), date(2026, 10, 1), date(2026, 11, 1)]


def money(value: int, rng: random.Random) -> object:
    r = rng.random()
    if r < 0.35:
        return value
    if r < 0.6:
        return f"Rs {value:,}"
    if r < 0.8:
        return str(value)
    if r < 0.95:
        return f"{value / 100_000:.2f} L"
    return f"{value / 10_000_000:.3f} Cr"


def when(d: date, rng: random.Random) -> object:
    r = rng.random()
    if r < 0.4:
        return d  # a real Excel date cell
    if r < 0.65:
        return d.strftime("%d/%m/%Y")
    if r < 0.85:
        return d.isoformat()
    return d.strftime("%d %b %Y")


def status(rng: random.Random, final: bool) -> str:
    s = rng.choices(["Confirmed", "Cancelled", "Pending"],
                    weights=[0.75, 0.1, 0.15] if final else [0.5, 0.05, 0.45])[0]
    return rng.choice([s, s.upper(), s.lower(), f" {s} "])


def generate(out: str, seed: int = 5) -> list[str]:
    rng = random.Random(seed)
    os.makedirs(out, exist_ok=True)
    written = []
    next_id = 1000
    carried: dict[str, list] = {b: [] for b in BRANCHES}  # pending rows re-exported next month
    for month in MONTHS:
        for branch, headers in BRANCHES.items():
            reps = [f"{branch} Rep {i}" for i in range(1, 5)]
            rows = []
            for _ in range(rng.randint(70, 110)):
                next_id += 1
                product = rng.choice(list(PRODUCTS))
                value = int(round(rng.randint(*PRODUCTS[product]), -2))
                day = month + timedelta(days=rng.randint(0, 27))
                rows.append([f"BK-{next_id}", when(day, rng), f"Customer {next_id:05d}",
                             product, money(value, rng), status(rng, False), rng.choice(reps)])
            # last month's pending bookings show up again with a final status
            for old in carried[branch]:
                again = list(old)
                again[5] = status(rng, True)
                rows.append(again)
            carried[branch] = [r for r in rows if "pending" in str(r[5]).lower()]
            # a few broken rows
            rows[3][0] = None
            rows[7][4] = 0
            rows[11][1] = "TBC"
            rng.shuffle(rows)

            wb = Workbook()
            ws = wb.active
            ws.title = "Export"
            ws.append([f"{branch} branch - bookings export"])
            ws.append([f"Generated {month:%b %Y}"])
            ws.append([])
            ws.append(headers)
            for r in rows:
                ws.append(r)
            ws.append([])
            ws.append(["Total", None, None, None, None, None, None])
            path = os.path.join(out, f"{branch.lower()}_{month:%Y_%m}.xlsx")
            wb.save(path)
            written.append(path)
    return written


def main() -> None:
    parser = argparse.ArgumentParser(description="Create fictional messy monthly exports.")
    parser.add_argument("--out", default="input")
    parser.add_argument("--seed", type=int, default=5)
    args = parser.parse_args()
    files = generate(args.out, args.seed)
    print(f"wrote {len(files)} workbooks to {args.out}/")


if __name__ == "__main__":
    main()
