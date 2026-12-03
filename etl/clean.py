"""Read messy branch exports and turn them into one clean table."""

from __future__ import annotations

import re
from datetime import date, datetime
from pathlib import Path

import pandas as pd

# every spelling seen in the exports, mapped to one standard column name
COLUMN_ALIASES = {
    "booking_id": ["booking id", "ref no", "booking_id", "booking #"],
    "booking_date": ["booking date", "date of booking", "booking_dt", "date"],
    "customer": ["customer", "client name", "customer_name", "customer name"],
    "product": ["product", "plan", "product type"],
    "amount_inr": ["amount (inr)", "booking value", "amt", "value (rs)"],
    "status": ["status", "booking status", "current status"],
    "rep": ["sales rep", "executive", "rep", "owner"],
}
ALIAS_TO_COLUMN = {alias: col for col, aliases in COLUMN_ALIASES.items() for alias in aliases}
DATE_FORMATS = ("%d/%m/%Y", "%Y-%m-%d", "%d %b %Y")


def find_header_row(raw: pd.DataFrame, scan: int = 15) -> int:
    """Index of the first row that contains at least 5 known column names."""
    for i in range(min(scan, len(raw))):
        cells = {str(v).strip().lower() for v in raw.iloc[i] if pd.notna(v)}
        if len(cells & ALIAS_TO_COLUMN.keys()) >= 5:
            return i
    raise ValueError("no header row found")


def read_export(path: Path) -> pd.DataFrame:
    """Read one workbook, locate its header and rename columns to the standard names."""
    raw = pd.read_excel(path, header=None, dtype=object)
    h = find_header_row(raw)
    df = raw.iloc[h + 1:].copy()
    df.columns = [ALIAS_TO_COLUMN.get(str(c).strip().lower(), str(c)) for c in raw.iloc[h]]
    missing = set(COLUMN_ALIASES) - set(df.columns)
    if missing:
        raise ValueError(f"{path.name}: missing columns {sorted(missing)}")
    df = df[list(COLUMN_ALIASES)]
    df = df.dropna(how="all")
    # drop the "Total" footer
    df = df[~df["booking_id"].astype(str).str.strip().str.lower().eq("total")]
    df["source_file"] = path.name
    df["source_row"] = df.index + 1  # 1-based Excel row number
    df["branch"] = path.stem.split("_")[0].capitalize()
    return df.reset_index(drop=True)


def parse_amount(value) -> float | None:
    """'Rs 1,20,000', '120000', '1.2 L', '0.12 Cr' or a number -> rupees."""
    if value is None or (isinstance(value, float) and pd.isna(value)):
        return None
    if isinstance(value, (int, float)):
        return float(value)
    text = str(value).strip().lower().replace("rs", "").replace(",", "").strip()
    m = re.fullmatch(r"([0-9]*\.?[0-9]+)\s*(l|lakh|cr|crore)?", text)
    if not m:
        return None
    number = float(m.group(1))
    unit = m.group(2)
    if unit in ("l", "lakh"):
        number *= 100_000
    elif unit in ("cr", "crore"):
        number *= 10_000_000
    return round(number, 2)


def parse_booking_date(value) -> date | None:
    if value is None or (isinstance(value, float) and pd.isna(value)):
        return None
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    text = str(value).strip()
    for fmt in DATE_FORMATS:
        try:
            return datetime.strptime(text, fmt).date()
        except ValueError:
            continue
    return None


def clean(frames: list[pd.DataFrame]) -> tuple[pd.DataFrame, pd.DataFrame]:
    """Standardise values, validate rows and remove repeat exports.

    Returns (clean, rejected). Rejected rows keep their file, row and reason
    so they can be sent back to the branch to fix.
    """
    df = pd.concat(frames, ignore_index=True)
    df["booking_id"] = df["booking_id"].map(lambda v: str(v).strip() if pd.notna(v) else None)
    df["amount_inr"] = df["amount_inr"].map(parse_amount)
    df["booking_date"] = df["booking_date"].map(parse_booking_date)
    df["status"] = df["status"].map(lambda v: str(v).strip().capitalize() if pd.notna(v) else None)
    for col in ["customer", "product", "rep"]:
        df[col] = df[col].map(lambda v: " ".join(str(v).split()) if pd.notna(v) else None)

    reasons = pd.Series([None] * len(df), index=df.index, dtype=object)
    checks = [
        (df["booking_id"].isna(), "missing booking ID"),
        (df["booking_date"].isna(), "unreadable booking date"),
        (df["amount_inr"].isna(), "unreadable amount"),
        (df["amount_inr"].fillna(1) <= 0, "amount is zero or negative"),
        (~df["status"].isin(["Confirmed", "Cancelled", "Pending"]), "unknown status"),
    ]
    for mask, reason in checks:
        reasons = reasons.where(~(mask & reasons.isna()), reason)

    rejected = df[reasons.notna()].assign(reason=reasons[reasons.notna()])
    good = df[reasons.isna()].copy()

    # the same booking can appear in several monthly exports: keep the latest file
    good = good.sort_values(["source_file", "source_row"])
    good["export_month"] = good["source_file"].str.extract(r"(\d{4}_\d{2})", expand=False)
    good = good.sort_values(["export_month", "source_row"])
    repeats = int(good.duplicated("booking_id", keep="last").sum())
    good = good.drop_duplicates("booking_id", keep="last")

    good["booking_date"] = pd.to_datetime(good["booking_date"])
    good["month"] = good["booking_date"].dt.to_period("M").astype(str)
    good = good.sort_values(["booking_date", "booking_id"]).reset_index(drop=True)
    good.attrs["repeat_exports_removed"] = repeats
    cols = ["source_file", "source_row", "branch", "booking_id", "reason"]
    return good, rejected[cols].reset_index(drop=True)
