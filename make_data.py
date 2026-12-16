"""Generate synthetic messy sales spreadsheets for testing the cleaner."""
from __future__ import annotations

import random
from datetime import date, timedelta
from pathlib import Path

import pandas as pd
from openpyxl import Workbook

SEED = 42
RAW_DIR = Path("data/raw")

CATEGORIES = ["Office Supplies", "Electronics", "Furniture", "Software"]
CUSTOMERS = ["Acme Corp", "Blue Ridge LLC", "Cedar Works", "Delta Foods", "Evergreen Co"]


def make_clean_orders(n_rows: int, rng: random.Random) -> pd.DataFrame:
    """Return a clean table of fake orders (no defects yet)."""
    start = date(2026, 1, 1)
    rows = []
    for i in range(n_rows):
        rows.append({
            "order_id": 1000 + i,
            "order_date": start + timedelta(days=rng.randrange(0, 330)),
            "customer": rng.choice(CUSTOMERS),
            "category": rng.choice(CATEGORIES),
            "amount": round(rng.uniform(20, 5000), 2),
        })
    return pd.DataFrame(rows)


DATE_FORMATS = ["%Y-%m-%d", "%m/%d/%Y", "%b %d, %Y", "%d-%b-%y"]


def mess_up_dates(df: pd.DataFrame, rng: random.Random) -> pd.DataFrame:
    """Turn order_date into text using a random mix of date formats."""
    out = df.copy()
    out["order_date"] = [
        d.strftime(rng.choice(DATE_FORMATS)) for d in out["order_date"]
    ]
    return out


def mess_up_currency(df: pd.DataFrame) -> pd.DataFrame:
    """Turn amount into text like '$1,200.50'."""
    out = df.copy()
    out["amount"] = out["amount"].map(lambda x: f"${x:,.2f}")
    return out


def add_trailing_spaces(
    df: pd.DataFrame, rng: random.Random, fraction: float = 0.3
) -> pd.DataFrame:
    """Add trailing spaces to some customer and category values."""
    out = df.copy()
    for col in ("customer", "category"):
        out[col] = [f"{v}  " if rng.random() < fraction else v for v in out[col]]
    return out


def vary_capitalization(df: pd.DataFrame, rng: random.Random) -> pd.DataFrame:
    """Give each customer name a random capitalization style."""
    out = df.copy()
    styles = [str.upper, str.lower, str.title]
    out["customer"] = [rng.choice(styles)(v) for v in out["customer"]]
    return out


def add_duplicates(df: pd.DataFrame, rng: random.Random, n: int = 2) -> pd.DataFrame:
    """Append n exact copies of randomly chosen existing rows."""
    out = df.copy()
    extra = out.sample(n=n, random_state=rng.randrange(1_000_000))
    return pd.concat([out, extra], ignore_index=True)


MISSPELLINGS = {
    "Office Supplies": ["Ofice Supplies", "Office Suplies"],
    "Electronics": ["Electonics", "Electrinics"],
    "Furniture": ["Furnature", "Furniure"],
    "Software": ["Sofware", "Softwear"],
}


def misspell_categories(
    df: pd.DataFrame, rng: random.Random, fraction: float = 0.25
) -> pd.DataFrame:
    """Replace some category names with a misspelled version."""
    out = df.copy()
    out["category"] = [
        rng.choice(MISSPELLINGS[v]) if rng.random() < fraction else v
        for v in out["category"]
    ]
    return out


def build_messy_orders(n_rows: int, rng: random.Random) -> pd.DataFrame:
    """Build a clean table, then apply every text/value defect in order."""
    df = make_clean_orders(n_rows, rng)
    df = misspell_categories(df, rng)
    df = mess_up_dates(df, rng)
    df = mess_up_currency(df)
    df = add_trailing_spaces(df, rng)
    df = vary_capitalization(df, rng)
    return add_duplicates(df, rng)


def write_messy_workbook(
    df: pd.DataFrame, path: Path, title: str, rng: random.Random
) -> None:
    """Write df to .xlsx with a merged title row and random blank rows."""
    wb = Workbook()
    ws = wb.active
    ws.append([title])
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(df.columns))
    ws.append(list(df.columns))
    for row in df.itertuples(index=False):
        if rng.random() < 0.15:
            ws.append([])
        ws.append(list(row))
    path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(path)


def main() -> None:
    rng = random.Random(SEED)
    titles = ["Sales Export - North", "Sales Export - South", "Sales Export - West"]
    for i, title in enumerate(titles, start=1):
        df = build_messy_orders(rng.randrange(25, 41), rng)
        path = RAW_DIR / f"orders_{i}.xlsx"
        write_messy_workbook(df, path, title, rng)
        print(f"Wrote {path} ({len(df)} data rows)")


if __name__ == "__main__":
    main()
