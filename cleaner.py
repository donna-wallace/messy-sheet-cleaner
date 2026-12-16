"""Cleaning functions for messy sales-export spreadsheets."""

import argparse
import re
import sys
import zipfile
from pathlib import Path

import matplotlib

matplotlib.use("Agg")
import gspread
import matplotlib.pyplot as plt
import pandas as pd
from matplotlib.ticker import FuncFormatter
from openpyxl import load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt

EXPECTED_COLUMNS: list[str] = [
    "order_id",
    "order_date",
    "customer",
    "category",
    "amount",
]

CATEGORY_FIXES: dict[str, str] = {
    "Electonics": "Electronics",
    "Electrinics": "Electronics",
    "Furnature": "Furniture",
    "Ofice Supplies": "Office Supplies",
    "Softwear": "Software",
    "Furniure": "Furniture",
    "Office Suplies": "Office Supplies",
    "Sofware": "Software",
}

DATE_FORMATS: list[str] = [
    "%Y-%m-%d",
    "%m/%d/%Y",
    "%b %d, %Y",
    "%d-%b-%y",
]

HEADER_FILL = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
HEADER_FONT = Font(bold=True, color="FFFFFF")
NUMBER_FORMATS = {"order_date": "yyyy-mm-dd", "amount": "$#,##0.00"}
MAX_COLUMN_WIDTH = 40
SHEETS_SCOPES = ["https://www.googleapis.com/auth/spreadsheets"]
ACRONYM_FIXES = {"Llc": "LLC", "Llp": "LLP", "Lp": "LP"}
TICK_FONT_SIZE = 11
AXIS_LABEL_SIZE = 12


def read_raw(path: str | Path) -> pd.DataFrame:
    """Load a raw sales export and return a DataFrame of strings.

    Row 1 of each file is a merged title, so the real headers are on row 2
    (header=1). Every column is read as text (dtype=str) so pandas does not
    guess types; later functions convert dates and amounts themselves.
    Completely blank rows are dropped.

    Args:
        path: Path to the raw .xlsx file.

    Returns:
        DataFrame with the columns in EXPECTED_COLUMNS and a fresh 0..n-1 index.

    Raises:
        ValueError: If the columns do not match EXPECTED_COLUMNS.
    """
    df = pd.read_excel(path, header=1, dtype=str)
    if list(df.columns) != EXPECTED_COLUMNS:
        raise ValueError(
            f"Unexpected columns: {list(df.columns)}; expected {EXPECTED_COLUMNS}"
        )
    return df.dropna(how="all").reset_index(drop=True)


def normalize_text(df:pd.DataFrame,columns:list[str])->pd.DataFrame:
    """Return a copy of the DataFrame with specified text columns trimmed and title-cased.

    Parameters:
        df: Source DataFrame to process without mutating the original.
        columns: Column labels containing strings to standardize.

    Returns:
        A new DataFrame with updated formatting in the target columns.
    """
    updates={
        col:df[col].str.strip().str.title()
        for col in columns
    }
    return df.assign(**updates)


def fix_acronyms(values:pd.Series)->pd.Series: 
    """Convert title-cased business suffixes back into uppercase acronyms.

    Builds a whole-word regular expression dynamically from ACRONYM_FIXES so partial matches (such as 'Lpx') remain untouched.

    Args: 
        values: Series of text values to check for known acronyms.

    Returns:
        A new Series with whole-word acronyms restored to uppercase.
    """
    pattern=r"\b("+"|".join(re.escape(key) for key in ACRONYM_FIXES)+r")\b"
    return values.str.replace(pattern,lambda m:ACRONYM_FIXES[m.group(0)],regex=True)


def fix_categories(df: pd.DataFrame, column: str = "category") -> pd.DataFrame:
    """Replace misspelled categories using CATEGORY_FIXES on a copy of df.

    Uses the CATEGORY_FIXES lookup table. Values not in the table are left
    unchanged. Run normalize_text first so the spelling and case match the
    table keys exactly. Works on a copy.

    Args:
        df: DataFrame to clean.
        column: Name of the category column.

    Returns:
        A new DataFrame with misspelled categories corrected.
    """
    cleaned = df.copy()
    cleaned[column] = cleaned[column].replace(CATEGORY_FIXES)
    return cleaned


def parse_dates(df: pd.DataFrame, column: str = "order_date") -> pd.DataFrame:
    """Convert text dates in several formats into real datetime values.

    Tries each format in DATE_FORMATS in order and fills in only the dates
    that are still blank. Slash dates are read month-first (US style).

    Args:
        df: DataFrame to clean.
        column: Name of the date column.

    Returns:
        A new DataFrame where the column holds datetimes.

    Raises:
        ValueError: If any non-empty value matches none of the formats.
    """
    cleaned = df.copy()
    text = cleaned[column].str.strip()
    parsed = pd.to_datetime(text, format=DATE_FORMATS[0], errors="coerce")
    for date_format in DATE_FORMATS[1:]:
        parsed = parsed.fillna(
            pd.to_datetime(text, format=date_format, errors="coerce")
        )
    unmatched = text[parsed.isna() & text.notna()]
    if not unmatched.empty:
        raise ValueError(f"Unrecognized date values: {unmatched.unique().tolist()}")
    cleaned[column] = parsed
    return cleaned


def parse_currency(df: pd.DataFrame, column: str = "amount") -> pd.DataFrame:
    """Convert currency text like "$3,712.92" into numbers.

    Removes the dollar sign and thousands commas, then converts the text to
    a float. Works on a copy.

    Args:
        df: DataFrame to clean.
        column: Name of the amount column.

    Returns:
        A new DataFrame where the column holds floats.

    Raises:
        ValueError: If a value cannot be converted to a number.
    """
    cleaned = df.copy()
    text = cleaned[column].str.strip().str.replace(r"[$,]", "", regex=True)
    cleaned[column] = pd.to_numeric(text).astype(float)
    return cleaned


def drop_duplicates(df: pd.DataFrame) -> pd.DataFrame:
    """Remove rows that are exact copies of an earlier row.

    A row is a duplicate only if every column matches. The first copy is kept.

    Args:
        df: DataFrame to clean.

    Returns:
        A new DataFrame without duplicate rows and with a fresh 0..n-1 index.
    """
    return df.drop_duplicates().reset_index(drop=True)


def clean(path: str | Path) -> pd.DataFrame:
    """Load a raw sales export and run every cleaning step in order.

    Order: read_raw, normalize_text, fix_categories, parse_dates,
    parse_currency, drop_duplicates. Duplicates are dropped last so rows that
    only differed by spaces or capitalization are already identical.

    Args:
        path: Path to the raw .xlsx file.

    Returns:
        A cleaned DataFrame.
    """
    df = read_raw(path)
    df = normalize_text(df, ["customer", "category"])
    df["customer"] = fix_acronyms(df["customer"])
    df = fix_categories(df)
    df = parse_dates(df)
    df = parse_currency(df)
    return drop_duplicates(df)


def format_workbook(path: Path) -> None:
    """Style a cleaned workbook in place: header row, widths, number formats."""
    workbook = load_workbook(path)
    sheet = workbook.active
    for cell in sheet[1]:
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(horizontal="center")
    sheet.freeze_panes = "A2"
    for column in sheet.columns:
        header = column[0].value
        if header in NUMBER_FORMATS:
            for cell in column[1:]:
                cell.number_format = NUMBER_FORMATS[header]
        longest = max(
            len(str(cell.value)) if cell.value is not None else 0 for cell in column
        )
        sheet.column_dimensions[column[0].column_letter].width = min(
            longest + 2, MAX_COLUMN_WIDTH
        )
    sheet.auto_filter.ref = sheet.dimensions
    workbook.save(path)


def monthly_totals(df: pd.DataFrame) -> pd.DataFrame:
    """Sum amount per calendar month. Returns columns month (YYYY-MM) and total."""
    months = df["order_date"].dt.to_period("M").astype(str)
    totals = df.groupby(months)["amount"].sum()
    return totals.rename_axis("month").reset_index(name="total")


def key_totals(df: pd.DataFrame) -> dict[str, float | int | str]:
    """Return the headline numbers for the summary slide.

    Keys: total_revenue (float), order_count (int), and top_category (str),
    the category with the largest summed amount.
    """
    by_category = df.groupby("category")["amount"].sum()
    return {
        "total_revenue": float(df["amount"].sum()),
        "order_count": int(len(df)),
        "top_category": str(by_category.idxmax()),
    }


def dataframe_to_rows(df: pd.DataFrame) -> list[list]:
    """Turn a cleaned DataFrame into a header row plus data rows of plain values.

    Dates become YYYY-MM-DD text, missing values become empty text, and
    numbers stay plain Python numbers, so the result is safe to send as JSON.
    """
    out = df.copy()
    for column in out.columns:
        if pd.api.types.is_datetime64_any_dtype(out[column]):
            out[column] = out[column].dt.strftime("%Y-%m-%d")
    out = out.astype(object).where(out.notna(), "")
    return [list(out.columns)] + out.values.tolist()


def upload_to_sheet(rows: list[list], sheet_id: str, key_path: Path) -> None:
    """Clear the first tab of a Google Sheet, then write rows starting at A1.

    Raises FileNotFoundError if the key file is missing and ValueError if
    Google rejects the request (wrong Sheet ID, or Sheet not shared with the
    service account).
    """
    if not key_path.is_file():
        raise FileNotFoundError(f"key file not found: {key_path}")
    try:
        client = gspread.service_account(
            filename=str(key_path), scopes=SHEETS_SCOPES
        )
        worksheet = client.open_by_key(sheet_id).sheet1
        worksheet.clear()
        worksheet.update(rows, "A1")
    except gspread.exceptions.SpreadsheetNotFound as error:
        raise ValueError(
            "Google could not find that Sheet (HTTP 404). Check the Sheet ID and "
            "that the Sheet is shared with the service account as Editor."
        ) from error
    except gspread.exceptions.APIError as error:
        status = error.response.status_code
        raise ValueError(
            f"Google rejected the request (HTTP {status}). Check the Sheet ID "
            "and that the Sheet is shared with the service account as Editor."
        ) from error


def make_chart(totals: pd.DataFrame, path: Path) -> None:
    """Save a bar chart of monthly totals as a PNG."""
    fig, ax = plt.subplots(figsize=(10, 3.5))
    ax.bar(totals["month"], totals["total"], color="#1F4E79", width=0.65)
    ax.set_title("Monthly order totals", loc="left", fontsize=11, color="#444441")
    ax.set_xlabel("Month", fontsize=AXIS_LABEL_SIZE, color="#444441")
    ax.set_ylabel("Total ($)", fontsize=AXIS_LABEL_SIZE, color="#444441")
    ax.yaxis.set_major_formatter(FuncFormatter(lambda value, _: f"${value:,.0f}"))
    ax.tick_params(axis="both", labelsize=TICK_FONT_SIZE, colors="#666666")
    plt.setp(ax.get_xticklabels(), rotation=45, ha="right")
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.set_axisbelow(True)
    ax.yaxis.grid(True, color="#E7E7E7")
    fig.tight_layout()
    fig.savefig(path, dpi=200)
    plt.close(fig)


def make_summary_slide(
    totals: dict[str, float | int | str],
    chart_path: Path,
    source_name: str,
    path: Path,
) -> None:
    """Save a one-slide .pptx with a title, source line, three totals, and the chart.

    totals is the dictionary returned by key_totals. chart_path is the monthly
    chart PNG. source_name is the input file name shown under the title.
    """
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    blue = RGBColor(0x1F, 0x4E, 0x79)

    def add_run(par, text, size, bold, color):
        run = par.add_run()
        run.text = text
        run.font.name = "Calibri"
        run.font.size = Pt(size)
        run.font.bold = bold
        run.font.color.rgb = color

    strip = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, prs.slide_width, Inches(0.12))
    strip.fill.solid()
    strip.fill.fore_color.rgb = blue
    strip.line.fill.background()
    strip.shadow.inherit = False

    title_box = slide.shapes.add_textbox(Inches(0.6), Inches(0.35), Inches(8), Inches(0.7))
    title_box.text_frame.word_wrap = True
    par = title_box.text_frame.paragraphs[0]
    par.alignment = PP_ALIGN.LEFT
    add_run(par, "Monthly Orders", 26, True, blue)

    cards = [
        (f"${totals['total_revenue']:,.2f}", "Total revenue"),
        (str(totals["order_count"]), "Orders"),
        (str(totals["top_category"]), "Top category"),
    ]
    gap = (12.133 - 3 * 3.8) / 2
    for i, (value, label) in enumerate(cards):
        left = Inches(0.6 + i * (3.8 + gap))
        card = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, left, Inches(1.2), Inches(3.8), Inches(0.8))
        card.adjustments[0] = 0.08
        card.fill.solid()
        card.fill.fore_color.rgb = RGBColor(0xF1, 0xF4, 0xF8)
        card.line.fill.background()
        card.shadow.inherit = False
        card.text_frame.vertical_anchor = MSO_ANCHOR.MIDDLE
        card.text_frame.margin_left = Inches(0.2)
        card.text_frame.word_wrap = True
        par1 = card.text_frame.paragraphs[0]
        par1.alignment = PP_ALIGN.LEFT
        add_run(par1, value, 20, True, blue)
        par2 = card.text_frame.add_paragraph()
        par2.alignment = PP_ALIGN.LEFT
        add_run(par2, label, 11, False, RGBColor(0x66, 0x66, 0x66))

    slide.shapes.add_picture(str(chart_path), Inches(0.6), Inches(2.35), width=Inches(12.1))

    note_box = slide.shapes.add_textbox(Inches(0.6), Inches(6.95), Inches(6), Inches(0.35))
    note_box.text_frame.word_wrap = True
    par3 = note_box.text_frame.paragraphs[0]
    par3.alignment = PP_ALIGN.LEFT
    add_run(par3, f"Source: {source_name}", 10, False, RGBColor(0x88, 0x87, 0x80))

    prs.save(str(path))


def build_parser() -> argparse.ArgumentParser:
    """Create the command-line argument parser."""
    parser = argparse.ArgumentParser(
        description="Clean a messy orders spreadsheet and write a cleaned .xlsx file."
    )
    parser.add_argument("input", type=Path, help="path to the raw .xlsx file")
    parser.add_argument(
        "--out",
        type=Path,
        default=Path("output"),
        help="folder for the cleaned file (default: output)",
    )
    parser.add_argument(
        "--sheet-id",
        default=None,
        help="Google Sheet ID to upload the cleaned rows to (overwrites the first tab)",
    )
    parser.add_argument(
        "--key",
        type=Path,
        default=Path("credentials.json"),
        help="Path to the service-account key file",
    )
    return parser


def main() -> None:
    """Run the cleaner from the command line."""
    args = build_parser().parse_args()
    if not args.input.is_file():
        sys.exit(f"Error: file not found: {args.input}")
    try:
        rows_in = len(read_raw(args.input))
        cleaned = clean(args.input)
    except (ValueError, zipfile.BadZipFile) as error:
        sys.exit(f"Error: could not clean {args.input}: {error}")
    args.out.mkdir(parents=True, exist_ok=True)
    out_path = args.out / f"{args.input.stem}_clean.xlsx"
    try:
        cleaned.to_excel(out_path, index=False)
        format_workbook(out_path)
        chart_path = args.out / f"{args.input.stem}_monthly.png"
        make_chart(monthly_totals(cleaned), chart_path)
        totals = key_totals(cleaned)
        summary_path = args.out / f"{args.input.stem}_summary.pptx"
        make_summary_slide(totals, chart_path, args.input.name, summary_path)
    except PermissionError as error:
        sys.exit(
            f"Error: could not write {error.filename}. "
            "Close it if it is open in Excel or PowerPoint, then run again."
        )
    print(f"Summary slide -> {summary_path}")
    print(f"{rows_in} rows in, {len(cleaned)} rows out -> {out_path}")
    if args.sheet_id:
        rows = dataframe_to_rows(cleaned)
        try:
            upload_to_sheet(rows, args.sheet_id, args.key)
        except (FileNotFoundError, ValueError) as error:
            sys.exit(f"Error: could not upload to Google Sheets: {error}")
        print(f"Uploaded {len(rows) - 1} rows -> Google Sheet")


if __name__ == "__main__":
    main()
