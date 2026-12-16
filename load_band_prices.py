"""
Load Band Prices 2027.xlsx into PricingDB.dbo.[Band Prices 2027].

Source columns (as-is):
  Art Num | Product Group | Description | A | B | C | D | E | F | G | H
"""

from __future__ import annotations

from pathlib import Path

import openpyxl
import pyodbc

ROOT = Path(__file__).resolve().parent
BAND_FILE = ROOT / "data" / "Band" / "Band Prices 2027.xlsx"

CONN_STR = (
    "DRIVER={ODBC Driver 17 for SQL Server};"
    "SERVER=10.23.102.101;"
    "DATABASE=PricingDB;"
    "UID=python;"
    "PWD=pysql02!"
)

TABLE = "Band Prices 2027"
BANDS = ("A", "B", "C", "D", "E", "F", "G", "H")


def _to_float(value) -> float | None:
    if value is None:
        return None
    try:
        return float(value)
    except (TypeError, ValueError):
        return None


def read_band_prices(path: Path) -> list[tuple]:
    """Return rows: (Art Num, Product Group, Description, A..H)."""
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    ws = wb.active
    rows: list[tuple] = []
    first = True
    for row in ws.iter_rows(min_col=1, max_col=11, values_only=True):
        if first:
            first = False
            continue
        art = row[0]
        if art is None:
            continue
        art_s = str(art).strip()
        if not art_s:
            continue
        group = str(row[1]).strip() if row[1] else None
        desc = str(row[2]).strip() if row[2] else None
        prices = tuple(_to_float(row[i]) for i in range(3, 11))
        rows.append((art_s, group, desc, *prices))
    wb.close()
    return rows


def ensure_table(cur) -> None:
    cur.execute(
        f"""
        IF OBJECT_ID('dbo.[{TABLE}]', 'U') IS NULL
        BEGIN
            CREATE TABLE dbo.[{TABLE}] (
                [Art Num] nvarchar(50) NOT NULL,
                [Product Group] nvarchar(255) NULL,
                Description nvarchar(255) NULL,
                A float NULL,
                B float NULL,
                C float NULL,
                D float NULL,
                E float NULL,
                F float NULL,
                G float NULL,
                H float NULL
            );
        END
        """
    )


def main() -> None:
    if not BAND_FILE.exists():
        raise FileNotFoundError(f"Missing source file: {BAND_FILE}")

    print(f"Reading {BAND_FILE.name} ...")
    prepared = read_band_prices(BAND_FILE)
    print(f"Rows to insert: {len(prepared):,}")

    conn = pyodbc.connect(CONN_STR)
    conn.autocommit = False
    cur = conn.cursor()
    ensure_table(cur)

    print(f"Truncating dbo.[{TABLE}] ...")
    cur.execute(f"DELETE FROM dbo.[{TABLE}]")

    print("Inserting ...")
    cur.fast_executemany = True
    cur.executemany(
        f"""
        INSERT INTO dbo.[{TABLE}]
            ([Art Num], [Product Group], Description, A, B, C, D, E, F, G, H)
        VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
        """,
        prepared,
    )
    conn.commit()

    cur.execute(f"SELECT COUNT(*) FROM dbo.[{TABLE}]")
    count = cur.fetchone()[0]
    print(f"Inserted rows: {count:,}")

    print("Non-null prices by band:")
    for band in BANDS:
        cur.execute(
            f"""
            SELECT COUNT(*)
            FROM dbo.[{TABLE}]
            WHERE [{band}] IS NOT NULL
            """
        )
        print(f"  {band}: {cur.fetchone()[0]:,}")

    cur.execute(
        f"""
        SELECT TOP 3 [Art Num], [Product Group], Description, A, B, C
        FROM dbo.[{TABLE}]
        ORDER BY [Art Num]
        """
    )
    print("Sample:")
    for row in cur.fetchall():
        print(f"  {row}")

    conn.close()
    print("Done.")


if __name__ == "__main__":
    main()
