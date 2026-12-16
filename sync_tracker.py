#!/usr/bin/env python3
"""Sync Export sheet from IT Exchequer tracker into PricingDB."""

from pathlib import Path

import pandas as pd
from sqlalchemy import create_engine, text

TRACKER_PATH = Path(
    "/Volumes/Shared/Product Management/Pricing/Price Increase/2027/Analysis/"
    "Tracker - IT for Exchequer Changes.xlsx"
)
SHEET_NAME = "Export"
TABLE_NAME = "price_increase_tracker_export"

# Excel has two columns both headed "Band" — flag then letter.
# pandas renames the second to Band.1.
COLUMN_MAP = {
    "Account": "Account",
    "Tier": "Tier",
    "Price File": "PriceFile",
    "No of Accounts": "NoOfAccounts",
    "Customer": "Customer",
    "Batch": "Batch",
    "Ready from Tim": "ReadyFromTim",
    "Tom Check": "TomCheck",
    "Specials": "Specials",
    "Band": "BandFlag",
    "Pricing Update?": "PricingUpdate",
    "Band.1": "Band",
    "TW Comments": "TWComments",
    "SP Comments": "SPComments",
    "TS Comments": "TSComments",
}

# Drop/recreate so schema stays aligned when the Export sheet changes.
CREATE_SQL = f"""
IF OBJECT_ID('dbo.{TABLE_NAME}', 'U') IS NOT NULL
    DROP TABLE dbo.{TABLE_NAME};

CREATE TABLE dbo.{TABLE_NAME} (
    Account        NVARCHAR(50)  NULL,
    Tier           NVARCHAR(20)  NULL,
    PriceFile      NVARCHAR(100) NULL,
    NoOfAccounts   FLOAT         NULL,
    Customer       NVARCHAR(255) NULL,
    Batch          FLOAT         NULL,
    ReadyFromTim   BIT           NULL,
    TomCheck       BIT           NULL,
    Specials       BIT           NULL,
    BandFlag       BIT           NULL,
    PricingUpdate  BIT           NULL,
    Band           NVARCHAR(10)  NULL,
    TWComments     NVARCHAR(MAX) NULL,
    SPComments     NVARCHAR(MAX) NULL,
    TSComments     NVARCHAR(MAX) NULL
);
"""

sql_engine = create_engine(
    "mssql+pyodbc://python:pysql02!@10.23.102.101/PricingDB"
    "?driver=ODBC+Driver+17+for+SQL+Server"
)


def _as_bit(value):
    if value is None or (isinstance(value, float) and pd.isna(value)):
        return None
    if isinstance(value, bool):
        return value
    s = str(value).strip().lower()
    if s in ("true", "1", "y", "yes"):
        return True
    if s in ("false", "0", "n", "no", ""):
        return False
    return bool(value)


def _as_float(value):
    if value is None or (isinstance(value, float) and pd.isna(value)):
        return None
    try:
        return float(value)
    except (TypeError, ValueError):
        return None


def load_export() -> pd.DataFrame:
    df = pd.read_excel(TRACKER_PATH, sheet_name=SHEET_NAME, engine="openpyxl")
    df = df.rename(columns=COLUMN_MAP)
    expected = list(COLUMN_MAP.values())
    missing = [c for c in expected if c not in df.columns]
    if missing:
        raise SystemExit(f"Missing columns after rename: {missing}\nGot: {list(df.columns)}")
    df = df[expected]
    df = df.dropna(how="all")
    df = df[df["Account"].notna()]
    df = df[df["Account"].astype(str).str.strip().ne("")]

    for col in ("ReadyFromTim", "TomCheck", "Specials", "BandFlag", "PricingUpdate"):
        df[col] = df[col].map(_as_bit)

    for col in ("NoOfAccounts", "Batch"):
        df[col] = df[col].map(_as_float)

    for col in ("Account", "Tier", "PriceFile", "Customer", "Band", "TWComments", "SPComments", "TSComments"):
        df[col] = df[col].where(df[col].notna(), None)
        df[col] = df[col].map(lambda v: None if v is None else str(v).strip() or None)
    return df


def main() -> None:
    df = load_export()
    print(f"Read {len(df)} rows from {TRACKER_PATH.name} / {SHEET_NAME}")

    with sql_engine.begin() as conn:
        conn.execute(text(CREATE_SQL))
        df.to_sql(
            TABLE_NAME,
            con=conn,
            schema="dbo",
            if_exists="append",
            index=False,
            method="multi",
            chunksize=100,
        )
        count = conn.execute(text(f"SELECT COUNT(*) FROM dbo.{TABLE_NAME}")).scalar()

    print(f"Loaded {count} rows into dbo.{TABLE_NAME}")


if __name__ == "__main__":
    main()
