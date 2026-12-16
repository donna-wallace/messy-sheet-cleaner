"""Tests for cleaner.py."""

from pathlib import Path

import pandas as pd
import pytest
from openpyxl import load_workbook
from pptx import Presentation

import cleaner
from cleaner import build_parser, clean, fix_acronyms, format_workbook

RAW_DIR = Path(__file__).resolve().parent.parent / "data" / "raw"


@pytest.mark.parametrize(
    "raw, expected",
    [
        ("  alice smith  ", "Alice Smith"),
        ("BOB JONES", "Bob Jones"),
    ],
)
def test_normalize_text_fixes_spaces_and_case(raw: str, expected: str) -> None:
    """Extra spaces are stripped and each word is Title Cased."""
    df = pd.DataFrame({"customer": [raw]})
    result = cleaner.normalize_text(df, ["customer"])
    assert result["customer"].iloc[0] == expected


@pytest.mark.parametrize(
    "raw, expected",
    [
        ("Ofice Supplies", "Office Supplies"),
        ("Electrinics", "Electronics"),
        ("Furniture", "Furniture"),
        ("Gadgets", "Gadgets"),
    ],
)
def test_fix_categories_fixes_known_typos_only(raw: str, expected: str) -> None:
    """Known misspellings are corrected; other values are left unchanged."""
    df = pd.DataFrame({"category": [raw]})
    result = cleaner.fix_categories(df)
    assert result["category"].iloc[0] == expected


@pytest.mark.parametrize(
    "raw",
    [
        "2026-03-05",
        "03/05/2026",
        "Mar 05, 2026",
        "05-Mar-26",
    ],
)
def test_parse_dates_reads_all_four_formats(raw: str) -> None:
    """Each supported text format becomes the same date, March 5, 2026."""
    df = pd.DataFrame({"order_date": [raw]})
    result = cleaner.parse_dates(df)
    assert result["order_date"].iloc[0] == pd.Timestamp("2026-03-05")


def test_parse_dates_raises_on_unmatched_text() -> None:
    """Text that matches no known format raises ValueError."""
    df = pd.DataFrame({"order_date": ["not a date"]})
    with pytest.raises(ValueError):
        cleaner.parse_dates(df)


@pytest.mark.parametrize(
    "raw, expected",
    [
        ("$1,234.50", 1234.5),
        ("99", 99.0),
        ("  $7.25 ", 7.25),
    ],
)
def test_parse_currency_converts_text_to_float(raw: str, expected: float) -> None:
    """Dollar signs, commas, and spaces are removed and the result is a float."""
    df = pd.DataFrame({"amount": [raw]})
    result = cleaner.parse_currency(df)
    assert result["amount"].iloc[0] == expected


def test_parse_currency_raises_on_non_number() -> None:
    """Text that is not a number raises ValueError."""
    df = pd.DataFrame({"amount": ["abc"]})
    with pytest.raises(ValueError):
        cleaner.parse_currency(df)


def test_parse_currency_whole_numbers_become_float64() -> None:
    """A column of whole-dollar amounts is still stored as float64."""
    df = pd.DataFrame({"amount": ["99", "$1,200"]})
    result = cleaner.parse_currency(df)
    assert result["amount"].dtype == "float64"


@pytest.mark.parametrize(
    "amounts, expected_count",
    [
        (["10.00", "10.00", "25.00"], 2),
        (["10.00", "11.00", "25.00"], 3),
    ],
)
def test_drop_duplicates_removes_only_exact_copies(
    amounts: list[str], expected_count: int
) -> None:
    """Only rows where every column matches are removed; the index restarts at 0."""
    df = pd.DataFrame(
        {
            "order_id": ["A1", "A1", "A2"],
            "amount": amounts,
        }
    )
    result = cleaner.drop_duplicates(df)
    assert len(result) == expected_count
    assert list(result.index) == list(range(expected_count))


@pytest.mark.parametrize(
    "filename, expected_rows",
    [
        ("orders_1.xlsx", 28),
        ("orders_2.xlsx", 25),
        ("orders_3.xlsx", 25),
    ],
)
def test_clean_runs_full_pipeline_on_sample_files(
    filename: str, expected_rows: int
) -> None:
    """clean() returns the expected rows and typed columns for each sample file."""
    result = cleaner.clean(str(RAW_DIR / filename))
    assert result.shape == (expected_rows, 5)
    assert str(result["order_date"].dtype).startswith("datetime64")
    assert result["amount"].dtype == "float64"


def test_monthly_totals_sums_amount_per_month() -> None:
    df = pd.DataFrame(
        {
            "order_date": pd.to_datetime(["2026-01-05", "2026-01-20", "2026-03-02"]),
            "amount": [100.0, 50.5, 20.0],
        }
    )
    result = cleaner.monthly_totals(df)
    assert result["month"].tolist() == ["2026-01", "2026-03"]
    assert result["total"].tolist() == [150.5, 20.0]


def test_key_totals_returns_revenue_count_and_top_category() -> None:
    """Totals, row count, and the category with the largest summed amount."""
    df = pd.DataFrame(
        {
            "order_id": ["A1", "A2", "A3"],
            "category": ["Furniture", "Software", "Furniture"],
            "amount": [100.0, 150.0, 75.0],
        }
    )
    result = cleaner.key_totals(df)
    assert result == {
        "total_revenue": 325.0,
        "order_count": 3,
        "top_category": "Furniture",
    }


def test_dataframe_to_rows_header_first_and_dates_as_text():
    df = pd.DataFrame(
        {
            "order_id": ["A1", "A2"],
            "order_date": pd.to_datetime(["2026-01-05", "2026-03-09"]),
            "amount": [50.0, 25.5],
        }
    )
    rows = cleaner.dataframe_to_rows(df)
    assert rows == [
        ["order_id", "order_date", "amount"],
        ["A1", "2026-01-05", 50.0],
        ["A2", "2026-03-09", 25.5],
    ]
    assert all(type(value) in (str, float) for row in rows[1:] for value in row)


def test_dataframe_to_rows_missing_values_become_empty_text():
    df = pd.DataFrame(
        {
            "order_date": pd.to_datetime(["2026-01-05", None]),
            "amount": [1.0, None],
        }
    )
    rows = cleaner.dataframe_to_rows(df)
    assert rows[2] == ["", ""]


def test_upload_to_sheet_missing_key_file_raises(tmp_path):
    missing = tmp_path / "no_such_key.json"
    with pytest.raises(FileNotFoundError):
        cleaner.upload_to_sheet([["a"]], "any-id", missing)


def test_build_parser_sheet_defaults():
    args = build_parser().parse_args(["data/raw/orders_1.xlsx"])
    assert args.sheet_id is None
    assert args.key == Path("credentials.json")


def test_build_parser_sheet_options():
    args = build_parser().parse_args(
        ["data/raw/orders_1.xlsx", "--sheet-id", "abc", "--key", "other.json"]
    )
    assert args.sheet_id == "abc"
    assert args.key == Path("other.json")


@pytest.mark.parametrize(
    "raw, expected",
    [
        ("Blue Ridge Llc", "Blue Ridge LLC"),
        ("Summit Llp", "Summit LLP"),
        ("Apollo Cafe", "Apollo Cafe"),
    ],
)
def test_fix_acronyms(raw, expected):
    assert fix_acronyms(pd.Series([raw])).iloc[0] == expected


def test_format_workbook_freezes_header_and_adds_filter(tmp_path):
    path = tmp_path / "sample.xlsx"
    clean(RAW_DIR / "orders_1.xlsx").to_excel(path, index=False)
    format_workbook(path)
    sheet = load_workbook(path).active
    assert sheet.freeze_panes == "A2"
    assert sheet.auto_filter.ref == sheet.dimensions

def test_make_chart_writes_png_file(tmp_path: Path) -> None:
    """make_chart saves a real PNG file."""
    totals = pd.DataFrame({
        "month":["2026-01", "2026-02", "2026-03"],
        "total":[100.0, 250.0, 175.0],
    })
    path=tmp_path/"chart.png"
    cleaner.make_chart(totals, path)
    assert path.exists()
    assert path.read_bytes().startswith(b"\x89PNG\r\n\x1a\n")

def test_read_raw_non_excel_file_raises_value_error(tmp_path: Path) -> None:
    """A text file named .xlsx raises ValueError."""
    bad = tmp_path / "bad.xlsx"
    bad.write_text("this is not an Excel file")
    with pytest.raises(ValueError, match="Excel file format"):
        cleaner.read_raw(bad)

def test_make_summary_slide_writes_one_slide_pptx(tmp_path: Path) -> None:
    """make_summary_slide saves a .pptx with exactly one slide."""
    chart_totals = pd.DataFrame({
        "month": ["2026-01", "2026-02", "2026-03"],
        "total": [100.0, 250.0, 175.0],
    })
    chart_path = tmp_path / "chart.png"
    cleaner.make_chart(chart_totals, chart_path)

    totals = {
        "total_revenue": 525.0,
        "order_count": 3,
        "top_category": "Office Supplies",
    }
    path = tmp_path / "summary.pptx"
    cleaner.make_summary_slide(totals, chart_path, "orders_test.xlsx", path)

    assert path.exists()
    prs = Presentation(path)
    assert len(prs.slides) == 1