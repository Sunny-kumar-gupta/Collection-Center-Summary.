"""
core.summary_generator
======================
Pure-Python logic for turning a billing-style Excel file into a
formatted 'Collection Center Summary' workbook.

Public API:
    generate_summary(input_path, output_path) -> str
        Run end-to-end. Returns output_path on success.

    summarize_dataframe(df) -> pandas.DataFrame
        Lower-level helper. Useful for tests / previews.

The module is framework-agnostic - it does not know about Flask, CLI
arguments, or anything else.  It only does file -> file work.
"""

from __future__ import annotations

import os
from typing import Optional

import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter


# ---------------------------------------------------------------------------
# Constants
# ---------------------------------------------------------------------------
WALKIN_LABEL = "Walkin Collection"

NUMERIC_COLS = ["Amount", "Discount", "Paid", "Due", "Net Amount"]

EXPECTED_COLUMNS = [
    "Patient Info", "Tests/Pack", "Amount", "Discount", "Paid",
    "Due", "Net Amount", "Collection Center", "Payment Method",
]

PREFERRED_PAYMENT_ORDER = ["Cash", "UPI", "Card", "Bank Transfer"]

# ---- Styles ---------------------------------------------------------------
HEADER_FONT  = Font(bold=True, color="FFFFFF", size=11, name="Calibri")
HEADER_FILL  = PatternFill("solid", start_color="305496")
HEADER_ALIGN = Alignment(horizontal="center", vertical="center", wrap_text=True)

TITLE_FONT   = Font(bold=True, size=14, name="Calibri", color="1F3864")

GT_FONT = Font(bold=True, size=11, name="Calibri")
GT_FILL = PatternFill("solid", start_color="FCE4D6")

_THIN  = Side(style="thin", color="BFBFBF")
BORDER = Border(left=_THIN, right=_THIN, top=_THIN, bottom=_THIN)


# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------
def _norm(s: object) -> str:
    return str(s).strip().lower().replace(" ", "").replace("_", "")


def find_column(columns, target: str) -> Optional[str]:
    """Case- and whitespace-insensitive column lookup."""
    t = _norm(target)
    for c in columns:
        if _norm(c) == t:
            return c
    return None


def normalize_collection_center(value) -> str:
    """Blank / null / empty -> 'Walkin Collection'."""
    if pd.isna(value):
        return WALKIN_LABEL
    s = str(value).strip()
    if not s or s.lower() in {"nan", "none", "null", "n/a", "na", "-"}:
        return WALKIN_LABEL
    return s


def normalize_payment_method(value) -> str:
    """Standardize payment-method labels into common buckets."""
    if pd.isna(value):
        return "Unspecified"
    s = str(value).strip()
    if not s:
        return "Unspecified"
    low = s.lower()
    if "cash" in low:
        return "Cash"
    if any(k in low for k in ("upi", "gpay", "google pay", "phonepe", "paytm", "bhim")):
        return "UPI"
    if any(k in low for k in ("card", "credit", "debit", "visa", "master", "rupay")):
        return "Card"
    if any(k in low for k in ("bank", "neft", "rtgs", "imps", "transfer", "wire")):
        return "Bank Transfer"
    if any(k in low for k in ("cheque", "check")):
        return "Cheque"
    if "wallet" in low:
        return "Wallet"
    return s.title()


# ---------------------------------------------------------------------------
# Core data transform
# ---------------------------------------------------------------------------
def read_and_clean(input_path: str) -> pd.DataFrame:
    """Load an Excel file and normalize it into a clean DataFrame."""
    df = pd.read_excel(input_path, engine="openpyxl")

    # Drop fully empty rows
    df = df.dropna(how="all").reset_index(drop=True)
    if df.empty:
        raise ValueError("Input file has no data rows after removing empties.")

    # Rename detected columns to canonical names
    rename_map = {}
    for canonical in EXPECTED_COLUMNS:
        actual = find_column(df.columns, canonical)
        if actual and actual != canonical:
            rename_map[actual] = canonical
    if rename_map:
        df = df.rename(columns=rename_map)

    # Ensure numeric columns exist
    for c in NUMERIC_COLS:
        if c not in df.columns:
            df[c] = 0
        df[c] = pd.to_numeric(df[c], errors="coerce").fillna(0)

    # Ensure Collection Center column exists, then normalize
    if "Collection Center" not in df.columns:
        df["Collection Center"] = None
    df["Collection Center"] = df["Collection Center"].apply(normalize_collection_center)

    # Normalize payment method if present
    if "Payment Method" in df.columns:
        df["Payment Method"] = df["Payment Method"].apply(normalize_payment_method)

    return df


def summarize_dataframe(df: pd.DataFrame) -> pd.DataFrame:
    """Aggregate totals by collection center plus payment-method pivot."""
    summary = (
        df.groupby("Collection Center", dropna=False)[NUMERIC_COLS]
          .sum()
          .reset_index()
          .rename(columns={
              "Collection Center": "Collection Centre",
              "Amount":     "Total Amount",
              "Discount":   "Total Discount",
              "Paid":       "Total Paid",
              "Due":        "Total Due",
              "Net Amount": "Total Net Amount",
          })
    )

    if "Payment Method" in df.columns:
        source_col = "Paid" if "Paid" in df.columns else "Net Amount"
        pivot = (
            df.pivot_table(
                index="Collection Center",
                columns="Payment Method",
                values=source_col,
                aggfunc="sum",
                fill_value=0,
            )
            .reset_index()
            .rename(columns={"Collection Center": "Collection Centre"})
        )
        pm_cols = [c for c in pivot.columns if c != "Collection Centre"]
        ordered = [c for c in PREFERRED_PAYMENT_ORDER if c in pm_cols] + \
                  [c for c in pm_cols if c not in PREFERRED_PAYMENT_ORDER]
        pivot = pivot[["Collection Centre"] + ordered]
        summary = summary.merge(pivot, on="Collection Centre", how="left").fillna(0)

    # Sort: Walkin Collection always last; everything else alphabetical
    summary["_k"] = summary["Collection Centre"].apply(
        lambda x: (1 if x == WALKIN_LABEL else 0, str(x).lower())
    )
    summary = summary.sort_values("_k").drop(columns="_k").reset_index(drop=True)
    return summary


# ---------------------------------------------------------------------------
# Excel writer
# ---------------------------------------------------------------------------
def _write_summary_sheet(wb, summary_df: pd.DataFrame) -> None:
    if "Summary" in wb.sheetnames:
        del wb["Summary"]
    ws = wb.create_sheet("Summary", 0)
    cols = list(summary_df.columns)
    ncols = len(cols)

    # Title
    ws.cell(row=1, column=1, value="Collection Center Summary Report").font = TITLE_FONT
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=ncols)
    ws.cell(row=1, column=1).alignment = Alignment(horizontal="center")
    ws.row_dimensions[1].height = 24

    # Header row
    header_row = 3
    for c_idx, name in enumerate(cols, start=1):
        cell = ws.cell(row=header_row, column=c_idx, value=name)
        cell.font, cell.fill, cell.alignment, cell.border = HEADER_FONT, HEADER_FILL, HEADER_ALIGN, BORDER
    ws.row_dimensions[header_row].height = 28

    # Data rows
    first = header_row + 1
    for r_off, (_, row) in enumerate(summary_df.iterrows()):
        r = first + r_off
        for c_idx, name in enumerate(cols, start=1):
            cell = ws.cell(row=r, column=c_idx, value=row[name])
            cell.border = BORDER
            if c_idx == 1:
                cell.alignment = Alignment(horizontal="left", vertical="center")
                cell.font = Font(name="Calibri", size=11)
            else:
                cell.number_format = "#,##0.00"
                cell.alignment = Alignment(horizontal="right", vertical="center")

    # Grand total (live formulas)
    last = first + len(summary_df) - 1
    gt = last + 1
    gt_cell = ws.cell(row=gt, column=1, value="GRAND TOTAL")
    gt_cell.font, gt_cell.fill, gt_cell.border = GT_FONT, GT_FILL, BORDER
    gt_cell.alignment = Alignment(horizontal="left", vertical="center")
    for c_idx in range(2, ncols + 1):
        col = get_column_letter(c_idx)
        cell = ws.cell(row=gt, column=c_idx, value=f"=SUM({col}{first}:{col}{last})")
        cell.font, cell.fill, cell.border = GT_FONT, GT_FILL, BORDER
        cell.number_format = "#,##0.00"
        cell.alignment = Alignment(horizontal="right", vertical="center")

    # Auto column widths
    for c_idx, name in enumerate(cols, start=1):
        max_len = len(str(name))
        for r in range(first, gt + 1):
            v = ws.cell(row=r, column=c_idx).value
            if v is None or (isinstance(v, str) and v.startswith("=")):
                continue
            s = f"{v:,.2f}" if isinstance(v, (int, float)) else str(v)
            max_len = max(max_len, len(s))
        floor = 14 if c_idx > 1 else 22
        ws.column_dimensions[get_column_letter(c_idx)].width = max(max_len + 3, floor)

    ws.freeze_panes = "B4"


# ---------------------------------------------------------------------------
# Public entry point
# ---------------------------------------------------------------------------
def generate_summary(input_path: str, output_path: str) -> str:
    """Read the input file, build the summary, write it to output_path."""
    if not os.path.isfile(input_path):
        raise FileNotFoundError(f"Input file not found: {input_path}")

    df = read_and_clean(input_path)
    summary_df = summarize_dataframe(df)

    # Start the output from a copy of the original so original sheets stay intact
    wb = load_workbook(input_path)
    _write_summary_sheet(wb, summary_df)
    wb.save(output_path)
    return output_path
