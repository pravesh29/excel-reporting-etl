"""Build the summary tables and write a formatted Excel report."""

from __future__ import annotations

from pathlib import Path

import pandas as pd
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

HEADER_FILL = PatternFill("solid", fgColor="1F3A5F")
HEADER_FONT = Font(bold=True, color="FFFFFF")
# Indian digit grouping: 1,23,45,678
MONEY_FORMAT = r"[>=10000000]##\,##\,##\,##0;[>=100000]##\,##\,##0;##,##0"
PCT_FORMAT = "0.0%"


def summaries(df: pd.DataFrame) -> dict[str, pd.DataFrame]:
    confirmed = df[df["status"] == "Confirmed"]

    by_month = (df.pivot_table(index="month", columns="status", values="booking_id",
                               aggfunc="count", fill_value=0)
                  .reindex(columns=["Confirmed", "Pending", "Cancelled"], fill_value=0))
    by_month["Confirmed value (INR)"] = confirmed.groupby("month")["amount_inr"].sum()
    by_month["Cancellation rate"] = by_month["Cancelled"] / by_month[["Confirmed", "Pending", "Cancelled"]].sum(axis=1)
    by_month = by_month.fillna(0).reset_index().rename(columns={"month": "Month"})

    by_branch = (confirmed.groupby(["branch", "product"])["amount_inr"].sum()
                          .unstack(fill_value=0)
                          .reindex(columns=["Basic", "Standard", "Premium"], fill_value=0))
    by_branch["Total (INR)"] = by_branch.sum(axis=1)
    by_branch["Share of total"] = by_branch["Total (INR)"] / by_branch["Total (INR)"].sum()
    by_branch = by_branch.sort_values("Total (INR)", ascending=False).reset_index().rename(columns={"branch": "Branch"})

    by_rep = (confirmed.groupby(["branch", "rep"])
                       .agg(bookings=("booking_id", "count"), value_inr=("amount_inr", "sum"),
                            average_inr=("amount_inr", "mean"))
                       .sort_values("value_inr", ascending=False)
                       .reset_index())
    by_rep.columns = ["Branch", "Rep", "Confirmed bookings", "Confirmed value (INR)", "Average booking (INR)"]
    return {"By month": by_month, "By branch": by_branch, "By rep": by_rep}


def kpis(df: pd.DataFrame, rejected: pd.DataFrame, files: int, rows_read: int) -> pd.DataFrame:
    confirmed = df[df["status"] == "Confirmed"]
    return pd.DataFrame([
        ("Files processed", files),
        ("Rows read", rows_read),
        ("Rows rejected (see Data quality)", len(rejected)),
        ("Repeat exports removed", df.attrs.get("repeat_exports_removed", 0)),
        ("Unique bookings", len(df)),
        ("Confirmed bookings", len(confirmed)),
        ("Confirmed value (INR)", round(confirmed["amount_inr"].sum())),
        ("Pending bookings", int((df["status"] == "Pending").sum())),
        ("Cancelled bookings", int((df["status"] == "Cancelled").sum())),
    ], columns=["Measure", "Value"])


def _format_sheet(ws, money_cols: set[str], pct_cols: set[str]) -> None:
    for cell in ws[1]:
        cell.fill, cell.font = HEADER_FILL, HEADER_FONT
    ws.freeze_panes = "A2"
    for i, col_cells in enumerate(ws.columns, start=1):
        header = str(col_cells[0].value)
        width = max(len(str(c.value)) if c.value is not None else 0 for c in col_cells)
        ws.column_dimensions[get_column_letter(i)].width = min(max(width + 2, 10), 45)
        fmt = MONEY_FORMAT if header in money_cols else PCT_FORMAT if header in pct_cols else None
        if fmt:
            for c in col_cells[1:]:
                c.number_format = fmt


def write_report(path: Path, df: pd.DataFrame, rejected: pd.DataFrame, files: int, rows_read: int) -> None:
    sheets = {"Summary": kpis(df, rejected, files, rows_read), **summaries(df)}
    clean_cols = ["booking_id", "booking_date", "month", "branch", "customer", "product",
                  "amount_inr", "status", "rep", "source_file"]
    sheets["Clean data"] = df[clean_cols]
    sheets["Data quality"] = rejected
    money = {"Value", "Confirmed value (INR)", "Basic", "Standard", "Premium", "Total (INR)",
             "Average booking (INR)", "amount_inr"}
    pct = {"Cancellation rate", "Share of total"}
    path.parent.mkdir(parents=True, exist_ok=True)
    with pd.ExcelWriter(path, engine="openpyxl", datetime_format="DD-MMM-YYYY") as writer:
        for name, table in sheets.items():
            table.to_excel(writer, sheet_name=name, index=False)
            _format_sheet(writer.sheets[name], money, pct)
