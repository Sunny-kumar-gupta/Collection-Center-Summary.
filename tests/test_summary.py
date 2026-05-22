"""
Tests for core.summary_generator

Run with:
    pytest -v
"""

from __future__ import annotations

import os
import sys
from pathlib import Path

import pandas as pd
import pytest
from openpyxl import load_workbook

# Make the parent project importable when running pytest from the project root
ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))

from core import (  # noqa: E402
    WALKIN_LABEL,
    generate_summary,
    read_and_clean,
    summarize_dataframe,
)
from core.summary_generator import (  # noqa: E402
    find_column,
    normalize_collection_center,
    normalize_payment_method,
)


# ---------------------------------------------------------------------------
# Fixtures
# ---------------------------------------------------------------------------
@pytest.fixture
def messy_excel(tmp_path: Path) -> Path:
    """An Excel file with messy column names, blanks, nulls, an empty row."""
    rows = [
        ["A", "X", 1000, 100,  900,   0,  900, "Magarpatta",  "Cash"],
        ["B", "Y", 2000, 200, 1800,   0, 1800, "Magarpatta",  "UPI"],
        ["C", "Z",  500,   0,    0, 500,  500, "Hadapsar",    "Cheque"],
        ["D", "W",  600,   0,  600,   0,  600, None,          "Cash"],     # walkin
        ["E", "V",  400,   0,  400,   0,  400, "",            "UPI"],      # walkin
        ["F", "U",  300,   0,  300,   0,  300, "  ",          "GPay"],     # walkin + alias
        ["G", "T",  700,   0,  700,   0,  700, "NULL",        "Debit"],    # walkin + alias
        [None, None, None, None, None, None, None, None, None],            # empty row
    ]
    df = pd.DataFrame(rows, columns=[
        "Patient Info", "Tests/Pack", "amount", "Discount", "PAID",
        "Due", "net amount", "collection_center", "payment method",
    ])
    p = tmp_path / "messy.xlsx"
    df.to_excel(p, index=False)
    return p


# ---------------------------------------------------------------------------
# Helper unit tests
# ---------------------------------------------------------------------------
def test_find_column_is_tolerant():
    cols = ["Collection_Center", "AMOUNT", "Net amount"]
    assert find_column(cols, "Collection Center") == "Collection_Center"
    assert find_column(cols, "amount") == "AMOUNT"
    assert find_column(cols, "Net Amount") == "Net amount"
    assert find_column(cols, "Missing") is None


@pytest.mark.parametrize("v", [None, "", "  ", "nan", "NULL", "N/A", "-"])
def test_blank_centers_become_walkin(v):
    assert normalize_collection_center(v) == WALKIN_LABEL


def test_real_center_passes_through():
    assert normalize_collection_center("  Magarpatta ") == "Magarpatta"


@pytest.mark.parametrize("v,expected", [
    ("Cash", "Cash"),
    ("CASH PAYMENT", "Cash"),
    ("UPI", "UPI"),
    ("gpay", "UPI"),
    ("PhonePe", "UPI"),
    ("Debit Card", "Card"),
    ("Credit", "Card"),
    ("Bank Transfer", "Bank Transfer"),
    ("NEFT", "Bank Transfer"),
    ("Cheque", "Cheque"),
    ("Wallet", "Wallet"),
    ("Crypto", "Crypto"),    # unknown -> title-cased pass through
    (None, "Unspecified"),
    ("", "Unspecified"),
])
def test_payment_method_normalization(v, expected):
    assert normalize_payment_method(v) == expected


# ---------------------------------------------------------------------------
# read_and_clean
# ---------------------------------------------------------------------------
def test_read_and_clean_drops_empty_rows_and_renames(messy_excel: Path):
    df = read_and_clean(str(messy_excel))
    # Empty row dropped (8 input rows, 1 fully empty)
    assert len(df) == 7
    # Column names canonicalized
    for col in ["Amount", "Discount", "Paid", "Due", "Net Amount",
                "Collection Center", "Payment Method"]:
        assert col in df.columns
    # Walkin bucket populated
    walkins = df[df["Collection Center"] == WALKIN_LABEL]
    assert len(walkins) == 4
    # Payment methods normalized
    assert "UPI" in df["Payment Method"].values  # gpay -> UPI


def test_read_and_clean_raises_on_only_empty_rows(tmp_path: Path):
    pd.DataFrame([[None, None, None]], columns=["A", "B", "C"]).to_excel(
        tmp_path / "empty.xlsx", index=False
    )
    with pytest.raises(ValueError):
        read_and_clean(str(tmp_path / "empty.xlsx"))


# ---------------------------------------------------------------------------
# summarize_dataframe
# ---------------------------------------------------------------------------
def test_summary_totals_and_walkin_last(messy_excel: Path):
    df = read_and_clean(str(messy_excel))
    s = summarize_dataframe(df)

    assert s.iloc[-1]["Collection Centre"] == WALKIN_LABEL  # walkin sorted last
    assert set(s["Collection Centre"]) == {"Magarpatta", "Hadapsar", WALKIN_LABEL}

    mag = s[s["Collection Centre"] == "Magarpatta"].iloc[0]
    assert mag["Total Amount"]   == 3000   # 1000 + 2000
    assert mag["Total Paid"]     == 2700   # 900 + 1800
    assert mag["Cash"]           == 900    # only A paid by Cash
    assert mag["UPI"]            == 1800   # only B paid by UPI

    walk = s[s["Collection Centre"] == WALKIN_LABEL].iloc[0]
    assert walk["Total Amount"] == 600 + 400 + 300 + 700  # 2000


def test_summary_grand_total_reconciles(messy_excel: Path):
    df = read_and_clean(str(messy_excel))
    s = summarize_dataframe(df)
    # Sum of summary 'Total Amount' should equal the cleaned df Amount sum
    assert s["Total Amount"].sum() == df["Amount"].sum()
    assert s["Total Paid"].sum()   == df["Paid"].sum()


# ---------------------------------------------------------------------------
# End-to-end file generation
# ---------------------------------------------------------------------------
def test_generate_summary_creates_file_with_summary_sheet(messy_excel, tmp_path):
    out = tmp_path / "Collection_Center_Summary.xlsx"
    result_path = generate_summary(str(messy_excel), str(out))

    assert os.path.isfile(result_path)
    wb = load_workbook(result_path)
    assert "Summary" in wb.sheetnames
    assert wb.sheetnames.index("Summary") == 0  # at the front

    ws = wb["Summary"]
    # Title row
    assert "Collection Center Summary" in str(ws.cell(row=1, column=1).value)
    # Header row at row 3
    assert ws.cell(row=3, column=1).value == "Collection Centre"
    # A GRAND TOTAL row exists
    found_gt = any(
        ws.cell(row=r, column=1).value == "GRAND TOTAL"
        for r in range(4, ws.max_row + 1)
    )
    assert found_gt


def test_input_without_payment_method_skips_pivot(tmp_path: Path):
    pd.DataFrame({
        "Amount":     [100, 200],
        "Discount":   [10, 20],
        "Paid":       [90, 180],
        "Due":        [0, 0],
        "Net Amount": [90, 180],
        "Collection Center": ["A", "B"],
    }).to_excel(tmp_path / "no_pm.xlsx", index=False)

    out = tmp_path / "out.xlsx"
    generate_summary(str(tmp_path / "no_pm.xlsx"), str(out))
    wb = load_workbook(out)
    ws = wb["Summary"]
    # Only the 6 standard summary columns - no payment-method columns
    headers = [ws.cell(row=3, column=c).value for c in range(1, ws.max_column + 1)]
    assert headers == ["Collection Centre", "Total Amount", "Total Discount",
                       "Total Paid", "Total Due", "Total Net Amount"]
