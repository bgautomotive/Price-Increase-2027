"""
Load Export price files into PricingDB.dbo.[Increase Prices Export 2027].

Only contacts with Price File + Ready=Y + Date Sent are loaded.

Source:
  - Accounts / Customer / Price File from Export Contact List sheet
  - Product rows from data/Export/{Account} January 2027.xlsx
    (group Price Files are copied to per-account files first)
  - New source files may live in data/new/ and are staged into Export/group/
  - Currency (1=GBP, 2=EUR, 7=USD) from SalesDB.dbo.[Accounts with Status]
"""

from __future__ import annotations

import argparse
import shutil
from pathlib import Path

import openpyxl
import pyodbc

ROOT = Path(__file__).resolve().parent
TRACKER = ROOT / "data" / "2027 Pricing Tracker- Python.xlsx"
EXPORT_DIR = ROOT / "data" / "Export"
GROUP_DIR = EXPORT_DIR / "group"
NEW_DIR = ROOT / "data" / "new"

CONN_STR = (
    "DRIVER={ODBC Driver 17 for SQL Server};"
    "SERVER=10.23.102.101;"
    "DATABASE=PricingDB;"
    "UID=python;"
    "PWD=pysql02!"
)

TABLE = "Increase Prices Export 2027"

# Tracker Price File value -> export key (filename without ' January 2027.xlsx',
# or full stem for oddly named files)
PRICE_FILE_ALIASES = {
    "ACC": "ACC003",
    "ADP": "ADP001",
    "APE": "APE006",
    "GPI": "GPI Price File",
    "MS": "MS001",
    "PHA": "PHA001",
    "Trend": "Trend Auto Janauary 2027",
    "VPS": "VPS001",
    # New folder sources (staged into Export/group as {key} January 2027.xlsx)
    "Shate-M": "Shate-M",
    "Monlibon": "Monlibon",
    "Armtek": "Armtek",
    "Profit Liga": "Profit Liga",
    "Record Auto": "Record Auto",
    "Dias Auto": "Dias Auto",
    "Auto Soyuz": "Auto Soyuz",
    "Autorus": "Autorus",
    "Besterek": "Besterek",
}

# data/new filename stem -> group key used in aliases / Export/group
NEW_FILE_TO_GROUP_KEY = {
    "Shate-M Price File 010127": "Shate-M",
    "Monlibon Price File 010127": "Monlibon",
    "Armtek Price File 010127": "Armtek",
    "Profit Liga Price File 010127": "Profit Liga",
    "Record Auto Price File 010127": "Record Auto",
    "Dias Auto Price File 010127": "Dias Auto",
    "Auto Soyuz Price File 010127": "Auto Soyuz",
    "Autorus Price File 010127": "Autorus",
    "Besterek Auto Price File 010127": "Besterek",
    "ECR001 January 2027": "ECR001",
}


def stage_new_files() -> list[str]:
    """Copy data/new sources into Export/group with standard names."""
    GROUP_DIR.mkdir(parents=True, exist_ok=True)
    staged: list[str] = []
    if not NEW_DIR.exists():
        return staged
    for path in NEW_DIR.glob("*.xlsx"):
        stem = path.stem
        if stem in NEW_FILE_TO_GROUP_KEY:
            key = NEW_FILE_TO_GROUP_KEY[stem]
            dest = GROUP_DIR / f"{key} January 2027.xlsx"
        elif stem.endswith(" January 2027"):
            dest = GROUP_DIR / path.name
            key = stem[: -len(" January 2027")]
        else:
            print(f"  Skipping unrecognized new file: {path.name}")
            continue
        shutil.copy2(path, dest)
        staged.append(f"{path.name} -> group/{dest.name}")
    return staged


def _index_folder(folder: Path, index: dict[str, Path]) -> None:
    if not folder.exists():
        return
    for path in folder.glob("*.xlsx"):
        name = path.name
        if name.endswith(" January 2027.xlsx"):
            key = name[: -len(" January 2027.xlsx")]
        else:
            key = path.stem
        index[key] = path
        index[path.stem] = path


def build_export_index() -> dict[str, Path]:
    index: dict[str, Path] = {}
    _index_folder(GROUP_DIR, index)
    _index_folder(EXPORT_DIR, index)
    return index


def resolve_export_path(price_file: str, index: dict[str, Path]) -> Path | None:
    key = PRICE_FILE_ALIASES.get(price_file, price_file)
    if key in index:
        return index[key]
    for folder in (EXPORT_DIR, GROUP_DIR):
        candidate = folder / f"{key} January 2027.xlsx"
        if candidate.exists():
            return candidate
        odd = folder / f"{key}.xlsx"
        if odd.exists():
            return odd
    return None


def account_export_path(account: str) -> Path:
    return EXPORT_DIR / f"{account} January 2027.xlsx"


def _has_sent_date(value) -> bool:
    if value is None:
        return False
    if isinstance(value, str) and not value.strip():
        return False
    return True


def read_contact_list(*, require_ready_and_sent: bool = True) -> list[dict]:
    wb = openpyxl.load_workbook(TRACKER, read_only=True, data_only=True)
    ws = wb["Export Contact List"]
    rows: list[dict] = []
    for row in ws.iter_rows(min_row=3, max_col=14, values_only=True):
        account = row[0]
        customer = row[1]
        price_file = row[10]
        ready = row[11]
        date_sent = row[13]
        if not account or not price_file:
            continue
        account = str(account).strip()
        customer = str(customer).strip() if customer else ""
        price_file = str(price_file).strip()
        if not account or not price_file:
            continue
        if require_ready_and_sent:
            ready_ok = str(ready).strip().upper() == "Y" if ready is not None else False
            if not ready_ok or not _has_sent_date(date_sent):
                continue
        rows.append(
            {
                "Account": account,
                "Customer": customer,
                "Price File": price_file,
            }
        )
    wb.close()
    return rows


def materialize_account_files(contacts: list[dict], index: dict[str, Path]) -> dict:
    copied = 0
    already_own = 0
    missing_source: list[tuple[str, str]] = []

    for contact in contacts:
        account = contact["Account"]
        price_file = contact["Price File"]
        source = resolve_export_path(price_file, index)
        if source is None:
            missing_source.append((account, price_file))
            continue

        dest = account_export_path(account)
        if source.resolve() == dest.resolve():
            already_own += 1
            continue

        shutil.copy2(source, dest)
        copied += 1
        index[account] = dest

    return {
        "copied": copied,
        "already_own": already_own,
        "missing_source": missing_source,
    }


def resolve_load_path(account: str, price_file: str, index: dict[str, Path]) -> Path | None:
    dest = account_export_path(account)
    if dest.exists():
        return dest
    return resolve_export_path(price_file, index)


def _find_header_row(rows: list[tuple]) -> int | None:
    """Return index of the row whose col A is 'BGA Ref', else None."""
    for i, row in enumerate(rows[:10]):
        if not row or row[0] is None:
            continue
        if str(row[0]).strip().lower() == "bga ref":
            return i
    return None


def read_price_file(path: Path) -> list[tuple[str, str, float]]:
    """Return list of (Art Num, Product Group, New Price).

    New Price is always column D (index 3), including the Curr/New layout
    used by the data/new files (header may sit on row 3).
    """
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    ws = wb.active
    raw = list(ws.iter_rows(min_col=1, max_col=4, values_only=True))
    wb.close()

    header_idx = _find_header_row(raw)
    start = header_idx + 1 if header_idx is not None else 1

    products: list[tuple[str, str, float]] = []
    for row in raw[start:]:
        if not row or row[0] is None:
            continue
        art = str(row[0]).strip()
        if not art or art.lower() == "bga ref":
            continue
        if len(row) < 4 or row[3] is None:
            continue
        try:
            price_f = float(row[3])
        except (TypeError, ValueError):
            continue
        group_s = str(row[1]).strip() if len(row) > 1 and row[1] else ""
        products.append((art, group_s, price_f))
    return products


def ensure_table(cur) -> None:
    cur.execute(
        f"""
        IF OBJECT_ID('dbo.[{TABLE}]', 'U') IS NULL
        BEGIN
            CREATE TABLE dbo.[{TABLE}] (
                Account nvarchar(50) NOT NULL,
                Customer nvarchar(255) NULL,
                [Art Num] nvarchar(50) NOT NULL,
                [Product Group] nvarchar(255) NULL,
                [New Price] float NULL,
                Currency int NULL
            );
        END
        """
    )


def load_currencies(cur, accounts: list[str]) -> dict[str, int]:
    if not accounts:
        return {}
    result: dict[str, int] = {}
    chunk_size = 500
    for i in range(0, len(accounts), chunk_size):
        chunk = accounts[i : i + chunk_size]
        placeholders = ",".join("?" for _ in chunk)
        cur.execute(
            f"""
            SELECT LTRIM(RTRIM(Account)), Currency
            FROM SalesDB.dbo.[Accounts with Status]
            WHERE LTRIM(RTRIM(Account)) IN ({placeholders})
            """,
            chunk,
        )
        for account, currency in cur.fetchall():
            if currency is None:
                continue
            try:
                result[str(account).strip()] = int(currency)
            except (TypeError, ValueError):
                continue
    return result


def build_rows(contacts: list[dict], index: dict[str, Path], currencies: dict[str, int]):
    missing_files: list[tuple[str, str, str]] = []
    products_cache: dict[Path, list[tuple[str, str, float]]] = {}
    prepared: list[tuple] = []
    files_used: set[str] = set()

    for contact in contacts:
        account = contact["Account"]
        customer = contact["Customer"]
        price_file = contact["Price File"]
        path = resolve_load_path(account, price_file, index)
        if path is None:
            missing_files.append((account, customer, price_file))
            continue
        files_used.add(path.name)
        if path not in products_cache:
            products_cache[path] = read_price_file(path)
        currency = currencies.get(account)
        for art, group, price in products_cache[path]:
            prepared.append((account, customer, art, group, price, currency))

    return prepared, files_used, missing_files


def main() -> None:
    parser = argparse.ArgumentParser()
    parser.add_argument(
        "--append-accounts",
        nargs="*",
        help="If set, only (re)load these accounts and leave the rest of the table intact. "
        "With no values, auto-detect accounts whose Price File maps to data/new.",
    )
    parser.add_argument(
        "--full-reload",
        action="store_true",
        help="Truncate table and reload all Ready=Y + Date Sent contacts.",
    )
    args = parser.parse_args()

    print("Staging data/new into Export/group ...")
    staged = stage_new_files()
    for line in staged:
        print(f"  {line}")
    print(f"  Staged: {len(staged)}")

    index = build_export_index()
    all_ready = read_contact_list(require_ready_and_sent=True)
    print(f"Contacts with Price File + Ready=Y + Date Sent: {len(all_ready)}")

    new_keys = set(NEW_FILE_TO_GROUP_KEY.values()) | set(NEW_FILE_TO_GROUP_KEY.keys())
    new_aliases = {k for k, v in PRICE_FILE_ALIASES.items() if v in new_keys or k in new_keys}

    if args.full_reload:
        contacts = all_ready
        mode = "full"
    elif args.append_accounts is not None:
        if args.append_accounts:
            wanted = {a.strip().upper() for a in args.append_accounts}
            contacts = [c for c in all_ready if c["Account"].upper() in wanted]
        else:
            # Auto: Ready contacts whose Price File is one of the new sources
            contacts = [
                c
                for c in all_ready
                if c["Price File"] in new_aliases
                or PRICE_FILE_ALIASES.get(c["Price File"], c["Price File"]) in new_keys
                or c["Price File"] == "ECR001"
            ]
        mode = "append"
    else:
        # Default for this run: append new-folder accounts only
        contacts = [
            c
            for c in all_ready
            if c["Price File"] in new_aliases
            or PRICE_FILE_ALIASES.get(c["Price File"], c["Price File"]) in new_keys
            or c["Price File"] == "ECR001"
        ]
        mode = "append"

    print(f"Mode={mode}; accounts to load: {len(contacts)}")
    for c in contacts:
        print(f"  {c['Account']} <- {c['Price File']}")

    if not contacts:
        print("Nothing to load.")
        return

    print("Materializing per-account files ...")
    mat = materialize_account_files(contacts, index)
    print(f"  Copied group -> account file: {mat['copied']}")
    print(f"  Already own-account file: {mat['already_own']}")
    if mat["missing_source"]:
        print(f"  Missing source ({len(mat['missing_source'])}):")
        for account, pf in mat["missing_source"]:
            print(f"    {account} / {pf}")

    index = build_export_index()
    accounts = [c["Account"] for c in contacts]

    conn = pyodbc.connect(CONN_STR)
    conn.autocommit = False
    cur = conn.cursor()
    ensure_table(cur)

    currencies = load_currencies(cur, accounts)
    missing_currency = sorted({a for a in accounts if a not in currencies})
    print(f"Currencies found: {len(currencies)}; missing: {len(missing_currency)}")
    if missing_currency:
        print("  Missing currency accounts:", ", ".join(missing_currency))

    prepared, files_used, missing_files = build_rows(contacts, index, currencies)
    print(f"Rows to insert: {len(prepared):,}")
    print(f"Unique export files used: {len(files_used)}")
    if missing_files:
        print("Unresolved:")
        for account, customer, pf in missing_files:
            print(f"  {account} / {pf}")

    if mode == "full":
        print(f"Truncating dbo.[{TABLE}] ...")
        cur.execute(f"DELETE FROM dbo.[{TABLE}]")
    else:
        placeholders = ",".join("?" for _ in accounts)
        print(f"Deleting existing rows for {len(accounts)} account(s) ...")
        cur.execute(
            f"DELETE FROM dbo.[{TABLE}] WHERE LTRIM(RTRIM(Account)) IN ({placeholders})",
            accounts,
        )
        print(f"  Deleted: {cur.rowcount}")

    print("Inserting ...")
    cur.fast_executemany = True
    cur.executemany(
        f"""
        INSERT INTO dbo.[{TABLE}]
            (Account, Customer, [Art Num], [Product Group], [New Price], Currency)
        VALUES (?, ?, ?, ?, ?, ?)
        """,
        prepared,
    )
    conn.commit()

    cur.execute(f"SELECT COUNT(*) FROM dbo.[{TABLE}]")
    print(f"Table total rows: {cur.fetchone()[0]:,}")
    cur.execute(f"SELECT COUNT(DISTINCT Account) FROM dbo.[{TABLE}]")
    print(f"Table distinct accounts: {cur.fetchone()[0]}")

    placeholders = ",".join("?" for _ in accounts)
    cur.execute(
        f"""
        SELECT LTRIM(RTRIM(Account)), COUNT(*)
        FROM dbo.[{TABLE}]
        WHERE LTRIM(RTRIM(Account)) IN ({placeholders})
        GROUP BY LTRIM(RTRIM(Account))
        ORDER BY 1
        """,
        accounts,
    )
    print("Rows added/updated per account:")
    for account, n in cur.fetchall():
        print(f"  {account}: {n:,}")

    conn.close()
    print("Done.")


if __name__ == "__main__":
    main()
