#!/usr/bin/env python3
"""
Send UK January 2027 price files, stamp Date Sent, and write "python script" in Comments.

A row is picked up when Ready is Y and Date Sent is blank.
The matching workbook is the file in Ready to send whose name contains
that account code (for example "DIN002 January 2027.xlsx").

After the email is sent, that workbook is moved to the UK Sent folder.
A workbook shared by more than one Ready account stays until each of
those accounts has been sent.

Group price files: when the Price File column holds a group name such as
"D Band" (not blank or "Unique"), the workbook "{Price File} January 2027.xlsx"
is attached to every account in that group as "{account} January 2027.xlsx".
It stays in Ready to send until every account in the group has a Date Sent.

The message is sent with Microsoft Graph from EMAIL_FROM to the addresses
in the Email column. Several addresses in one cell are allowed, separated
by commas or semicolons.

If the tracker is open in Excel, Date Sent and Comments are left alone.
The email is still sent and the file is still moved.

Needs: Python 3 and openpyxl (`pip install openpyxl`).
"""

import base64
import html
import io
import json
import logging
import os
import re
import shutil
import urllib.error
import urllib.parse
import urllib.request
from datetime import date
from pathlib import Path

import openpyxl

# --- edit these -----------------------------------------------------------

TRACKER_PATH = Path(
    "/Volumes/Shared/Product Management/Pricing/Price Increase/2027/2027 Pricing Tracker- Python.xlsx"
)
# Date Sent and Comments are written here. On this sheet Email, Price File,
# Ready and Date Sent are formulas that mirror SOURCE_PATH. A value typed over
# one of those formulas (for example a blank Ready) wins. A cell that is still
# a formula takes the value from SOURCE_PATH, which is only ever read.
SOURCE_PATH = Path(
    "/Volumes/Shared/Product Management/Pricing/Price Increase/2027/2027 Pricing Tracker.xlsx"
)
MIRRORED_COLUMNS = ("Email", "Price File", "Ready", "Date Sent")
SHEET_NAME = "UK Contact List"
READY_FOLDER = Path(
    "/Volumes/Shared/Product Management/Pricing/Price Increase/2027/UK/Ready to send"
)
SENT_FOLDER = Path(
    "/Volumes/Shared/Product Management/Pricing/Price Increase/2027/UK/Sent"
)

# Header row on UK Contact List. Customer rows start on the next row.
HEADER_ROW = 2

# Account codes to send this run. Empty sends nothing.
# Set to None to send every Ready row with a blank Date Sent.
ONLY_ACCOUNTS = []

# The price column must be the 4th column and titled this on the attached copy.
PRICE_COLUMN = 4
PRICE_HEADER = "2027 Price"

# No workbook of their own. Send the other account's file, renamed to
# "{account} January 2027.xlsx". The shared file stays in Ready to send
# until every account that uses it has been sent.
SAME_FILE_AS = {
    "VCP003": "VCP002",
    "VCP004": "VCP002",
    "TET002": "MWR001",
}

# Group price files. When the Price File column holds a group name such as
# "D Band" (anything except blank or "Unique"), every account with that name
# is sent the one workbook "{Price File} January 2027.xlsx" from Ready to
# send, attached as "{account} January 2027.xlsx". The workbook stays in
# Ready to send until every account with that Price File name has a Date Sent.
PRICE_FILE_HEADER = "Price File"
NO_GROUP_FILE = {"", "unique"}

EMAIL_RE = re.compile(r"^[^@\s,;<>]+@[^@\s,;<>]+\.[^@\s,;<>]+$")

EMAIL_SUBJECT = "BGA Price File 2027"
EMAIL_BODY = """Good Afternoon,

I trust this email finds you well.

Please see your 2027 price file attached. Kindly note that the effective date for these prices is January 1st, 2027.
"""

# --------------------------------------------------------------------------

ENV_PATH = Path(__file__).resolve().with_name(".env")
LOG_PATH = Path(__file__).resolve().with_name("send_price_file_uk.log")
SIGNATURE_PATH = Path(__file__).resolve().with_name("signature.xml")

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s  %(levelname)-7s  %(message)s",
    datefmt="%H:%M:%S",
    handlers=[
        logging.StreamHandler(),
        logging.FileHandler(LOG_PATH),
    ],
)
log = logging.getLogger("send_price_file_uk")


def load_env():
    """Read KEY=value lines from .env into the environment."""
    if not ENV_PATH.exists():
        raise SystemExit(f"Missing {ENV_PATH}. Copy .env.example to .env and fill it in.")

    for line in ENV_PATH.read_text().splitlines():
        line = line.strip()
        if not line or line.startswith("#") or "=" not in line:
            continue
        key, value = line.split("=", 1)
        key = key.strip()
        value = value.strip().strip('"').strip("'")
        if key and key not in os.environ:
            os.environ[key] = value


def require_settings():
    """Stop early if .env or the shared-drive paths are not usable."""
    missing = [
        name
        for name in (
            "GRAPH_TENANT_ID",
            "GRAPH_CLIENT_ID",
            "GRAPH_CLIENT_SECRET",
            "EMAIL_FROM",
        )
        if not os.environ.get(name, "").strip()
    ]
    if missing:
        raise SystemExit("Missing values in .env: " + ", ".join(missing))

    if not TRACKER_PATH.exists():
        raise SystemExit(f"Tracker not found: {TRACKER_PATH}")
    if not SOURCE_PATH.exists():
        raise SystemExit(f"Source tracker not found: {SOURCE_PATH}")
    if not READY_FOLDER.is_dir():
        raise SystemExit(f"Ready folder not found: {READY_FOLDER}")
    if not SENT_FOLDER.is_dir():
        if not SENT_FOLDER.parent.is_dir():
            raise SystemExit(f"Sent folder not found: {SENT_FOLDER}")
        SENT_FOLDER.mkdir()

def tracker_is_open():
    """True when Excel has the tracker open. The lock file is ~$ plus the workbook name."""
    return TRACKER_PATH.with_name("~$" + TRACKER_PATH.name).exists()


def header_columns(sheet):
    """Map header text to a column number. Header cells are stripped."""
    columns = {}
    for cell in sheet[HEADER_ROW]:
        if cell.value is None:
            continue
        columns[str(cell.value).strip()] = cell.column

    needed = ("Account", "Customer Name", "Email", "Ready", "Date Sent", "Comments")
    missing = [name for name in needed if name not in columns]
    if missing:
        raise SystemExit("Missing columns on the sheet: " + ", ".join(missing))
    return columns


class _Value:
    def __init__(self, value):
        self.value = value


class MergedSheet:
    """Read-only view of the tracker sheet with mirrored formulas resolved.

    Same row and column numbers as the real sheet. A mirrored cell that still
    holds a formula returns the value from the source tracker for that
    account. Anything typed over the formula is returned as typed.
    """

    def __init__(self, sheet, columns, source_rows):
        self._sheet = sheet
        self._account_column = columns["Account"]
        self._mirrored = {columns[name]: name for name in MIRRORED_COLUMNS}
        self._source_rows = source_rows
        self.max_row = sheet.max_row

    def cell(self, row, column):
        raw = self._sheet.cell(row, column).value
        name = self._mirrored.get(column)
        if name and isinstance(raw, str) and raw.startswith("="):
            account = self._sheet.cell(row, self._account_column).value
            account = str(account).strip() if account is not None else ""
            return _Value(self._source_rows.get(account, {}).get(name))
        return _Value(raw)


def read_source_rows():
    """Account -> {header: value} from the source tracker. First row per account wins."""
    sheet = openpyxl.load_workbook(SOURCE_PATH, data_only=True)[SHEET_NAME]
    names = {}
    for cell in sheet[HEADER_ROW]:
        if cell.value is not None:
            names[cell.column] = str(cell.value).strip()
    rows = {}
    for row_number in range(HEADER_ROW + 1, sheet.max_row + 1):
        record = {}
        for column, name in names.items():
            record[name] = sheet.cell(row_number, column).value
        account = record.get("Account")
        account = str(account).strip() if account is not None else ""
        if account and account not in rows:
            rows[account] = record
    return rows


def cell_text(sheet, row_number, column):
    value = sheet.cell(row_number, column).value
    if value is None:
        return ""
    return str(value).strip()


def recipient_addresses(raw):
    """Split an Email cell on commas, semicolons, and spaces. Returns (good, bad)."""
    good = []
    bad = []
    for part in re.split(r"[;,\s]+", raw.replace("\n", " ")):
        address = part.strip().strip("<>")
        if not address:
            continue
        if EMAIL_RE.fullmatch(address):
            good.append(address)
        else:
            bad.append(address)
    return good, bad


def rows_ready_to_send(sheet, columns):
    """Rows where Ready is Y and Date Sent is still empty."""
    pending = []
    for row_number in range(HEADER_ROW + 1, sheet.max_row + 1):
        ready = cell_text(sheet, row_number, columns["Ready"]).upper()
        sent_on = sheet.cell(row_number, columns["Date Sent"]).value
        if ready != "Y" or sent_on not in (None, ""):
            continue

        account = cell_text(sheet, row_number, columns["Account"])
        if not account:
            log.warning("Row %s is Ready but has no account code. Skipped.", row_number)
            continue

        pending.append(
            {
                "number": row_number,
                "account": account,
                "customer": cell_text(sheet, row_number, columns["Customer Name"]),
                "price_file_label": price_file_label(sheet, columns, row_number),
            }
        )
    return pending


def price_file_label(sheet, columns, row_number):
    """The Price File cell for a row, or "" when the sheet has no such column."""
    column = columns.get(PRICE_FILE_HEADER)
    if column is None:
        return ""
    return cell_text(sheet, row_number, column)


_ready_files_cache = None


def ready_files():
    """Workbooks in Ready to send. Listed once, then reused until a file is moved."""
    global _ready_files_cache
    if _ready_files_cache is None:
        _ready_files_cache = sorted(
            (
                path
                for path in READY_FOLDER.iterdir()
                if path.is_file()
                and not path.name.startswith("~$")
                and path.suffix.lower() == ".xlsx"
            ),
            key=lambda path: path.name,
        )
    return _ready_files_cache


def find_price_files(account):
    """Workbooks in Ready to send that name this account code."""
    account_code = account.upper()
    return [
        path
        for path in ready_files()
        if account_code in [part.upper() for part in path.stem.split()]
    ]


def find_group_files(label):
    """Workbooks in Ready to send named "{label} January 2027.xlsx" (case ignored)."""
    if label.strip().casefold() in NO_GROUP_FILE:
        return []
    wanted = f"{label.strip()} January 2027".casefold()
    return [path for path in ready_files() if path.stem.casefold() == wanted]


def workbook_for(account, label=""):
    """Return (workbook, attachment name, problem).

    A Price File group name (for example "D Band") uses the group workbook
    under the account's own name. Otherwise an account with its own file
    keeps that file's name, and an account in SAME_FILE_AS uses the other
    account's workbook under its own name.
    """
    group = find_group_files(label)
    if len(group) == 1:
        return group[0], f"{account} January 2027.xlsx", None
    if len(group) > 1:
        names = ", ".join(path.name for path in group)
        return None, None, f"more than one file for Price File {label!r} ({names})"

    own = find_price_files(account)
    if len(own) == 1:
        path = own[0]
        # A shared workbook such as "LUL001 BUT001 January 2027" is attached
        # under this account's own name.
        codes = [
            part
            for part in path.stem.upper().split()
            if re.fullmatch(r"[A-Z]+\d+", part)
        ]
        if len(codes) > 1:
            return path, f"{account} January 2027.xlsx", None
        return path, path.name, None
    if len(own) > 1:
        names = ", ".join(path.name for path in own)
        return None, None, f"more than one file ({names})"

    source = SAME_FILE_AS.get(account.upper())
    if not source:
        return None, None, "no file in Ready to send"
    shared = find_price_files(source)
    if len(shared) == 1:
        return shared[0], f"{account} January 2027.xlsx", None
    if len(shared) > 1:
        names = ", ".join(path.name for path in shared)
        return None, None, f"more than one file for {source} ({names})"
    return None, None, f"no file for {source} in Ready to send"


def graph_token():
    """Application token for Microsoft Graph (client credentials)."""
    url = (
        "https://login.microsoftonline.com/"
        f"{os.environ['GRAPH_TENANT_ID']}/oauth2/v2.0/token"
    )
    form = urllib.parse.urlencode(
        {
            "client_id": os.environ["GRAPH_CLIENT_ID"],
            "client_secret": os.environ["GRAPH_CLIENT_SECRET"],
            "scope": "https://graph.microsoft.com/.default",
            "grant_type": "client_credentials",
        }
    ).encode()
    request = urllib.request.Request(url, data=form)
    try:
        with urllib.request.urlopen(request, timeout=60) as response:
            payload = json.load(response)
    except urllib.error.HTTPError as error:
        detail = error.read().decode(errors="replace")
        raise RuntimeError(f"Could not get a Graph token ({error.code}): {detail}") from error
    return payload["access_token"]


_attachment_cache = {}


def attachment_bytes(price_file):
    """
    Bytes of the copy to attach. Column 4 is the price column, titled PRICE_HEADER.
    The file on the shared drive is not changed. A group workbook is read once
    and the same bytes are reused for every account that gets it.
    """
    if price_file in _attachment_cache:
        return _attachment_cache[price_file]
    data = _build_attachment(price_file)
    _attachment_cache.clear()
    _attachment_cache[price_file] = data
    return data


def _build_attachment(price_file):
    workbook = openpyxl.load_workbook(price_file)
    sheet = workbook.worksheets[0]
    price = sheet.cell(2, PRICE_COLUMN).value
    if not isinstance(price, (int, float)):
        # A short file (for example Ref + 2027 Price) already carries the right
        # header on a numeric price column. Send it as it is.
        for cell in sheet[1]:
            if (
                str(cell.value or "").strip() == PRICE_HEADER
                and isinstance(sheet.cell(2, cell.column).value, (int, float))
            ):
                buffer = io.BytesIO()
                workbook.save(buffer)
                return buffer.getvalue()
        raise ValueError(
            f"{price_file.name}: column {PRICE_COLUMN} has no price in row 2. "
            "Not sent. Check the layout."
        )
    sheet.cell(1, PRICE_COLUMN).value = PRICE_HEADER
    buffer = io.BytesIO()
    workbook.save(buffer)
    return buffer.getvalue()


def message_html(text):
    """The message, then the Outlook signature in signature.xml."""
    if not SIGNATURE_PATH.exists():
        raise SystemExit(f"Missing signature file: {SIGNATURE_PATH}")

    signature = SIGNATURE_PATH.read_text(encoding="utf-8")
    marker = "<p class=MsoNormal>Kind Regards,"
    if marker not in signature:
        raise SystemExit(f"{SIGNATURE_PATH.name} has no 'Kind Regards' line to place the message above.")

    paragraphs = []
    for line in text.splitlines():
        if line.strip():
            paragraphs.append(f"<p class=MsoNormal>{html.escape(line)}</p>")
        else:
            paragraphs.append("<p class=MsoNormal>&nbsp;</p>")
    blank_line = "<p class=MsoNormal>&nbsp;</p>"
    return signature.replace(
        marker, "\n".join(paragraphs) + "\n" + blank_line + "\n" + marker, 1
    )


def send_price_file(token, price_file, row, attachment_name=None):
    """Attach the price file and send it from EMAIL_FROM to the row's Email addresses."""
    customer = row["customer"] or row["account"]
    subject = EMAIL_SUBJECT.format(account=row["account"], customer=customer)
    body = EMAIL_BODY.format(account=row["account"], customer=customer)
    recipients = row["emails"]

    message = {
        "message": {
            "subject": subject,
            "body": {"contentType": "HTML", "content": message_html(body)},
            "toRecipients": [
                {"emailAddress": {"address": address}} for address in recipients
            ],
            "attachments": [
                {
                    "@odata.type": "#microsoft.graph.fileAttachment",
                    "name": attachment_name or price_file.name,
                    "contentType": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    "contentBytes": base64.b64encode(attachment_bytes(price_file)).decode(),
                }
            ],
        },
        "saveToSentItems": True,
    }

    sender = urllib.parse.quote(os.environ["EMAIL_FROM"])
    url = f"https://graph.microsoft.com/v1.0/users/{sender}/sendMail"
    request = urllib.request.Request(
        url,
        data=json.dumps(message).encode(),
        headers={
            "Authorization": f"Bearer {token}",
            "Content-Type": "application/json",
        },
        method="POST",
    )
    try:
        with urllib.request.urlopen(request, timeout=120) as response:
            if response.status not in (200, 202):
                raise RuntimeError(f"Graph returned status {response.status}")
    except urllib.error.HTTPError as error:
        detail = error.read().decode(errors="replace")
        raise RuntimeError(f"Graph send failed ({error.code}): {detail}") from error


def stamp_sent(sheet, columns, row):
    """Write today's date and keep any comment already on the row."""
    sent_on = date.today()
    date_cell = sheet.cell(row["number"], columns["Date Sent"])
    date_cell.value = sent_on
    date_cell.number_format = "mm-dd-yy"
    existing = cell_text(sheet, row["number"], columns["Comments"])
    if not existing:
        sheet.cell(row["number"], columns["Comments"]).value = "python script"
    elif "python script" not in existing.lower():
        sheet.cell(row["number"], columns["Comments"]).value = f"{existing}; python script"
    return sent_on


def accounts_still_needing(sheet, columns, price_file, sent_rows):
    """Accounts with no Date Sent that use this same workbook.

    Ready accounts count when they use the file. For a group workbook such as
    "D Band", every account with that Price File name counts, Ready or not,
    so the file stays until the whole group has been sent.
    """
    waiting = []
    for row_number in range(HEADER_ROW + 1, sheet.max_row + 1):
        if row_number in sent_rows:
            continue
        if sheet.cell(row_number, columns["Date Sent"]).value not in (None, ""):
            continue
        account = cell_text(sheet, row_number, columns["Account"])
        if not account:
            continue
        label = price_file_label(sheet, columns, row_number)
        in_group = find_group_files(label) == [price_file]
        if not in_group and cell_text(sheet, row_number, columns["Ready"]).upper() != "Y":
            continue
        path, _attachment, problem = workbook_for(account, label)
        if problem is None and path == price_file:
            waiting.append(account)
    return waiting


def move_to_sent(price_file):
    """Move a sent workbook out of Ready to send. Leaves it if Sent already has that name."""
    destination = SENT_FOLDER / price_file.name
    if destination.exists():
        log.warning(
            "%s is already in Sent. Left %s in Ready to send.",
            price_file.name,
            price_file.name,
        )
        return False
    shutil.move(str(price_file), str(destination))
    global _ready_files_cache
    _ready_files_cache = None
    log.info("Moved %s to %s", price_file.name, SENT_FOLDER)
    return True


def main():
    load_env()
    require_settings()

    workbook = openpyxl.load_workbook(TRACKER_PATH)
    sheet = workbook[SHEET_NAME]  # written to: Date Sent and Comments
    columns = header_columns(sheet)
    # Everything is read through this view. Mirrored formulas take their value
    # from SOURCE_PATH unless something was typed over them on this sheet.
    view = MergedSheet(sheet, columns, read_source_rows())
    pending = rows_ready_to_send(view, columns)

    if not pending:
        log.info("Nothing to send. No rows with Ready = Y and a blank Date Sent.")
        return

    log.info("Found %s row(s) with Ready = Y and no Date Sent.", len(pending))
    if ONLY_ACCOUNTS is not None:
        wanted = [code.strip().upper() for code in ONLY_ACCOUNTS if code.strip()]
        if not wanted:
            log.info("ONLY_ACCOUNTS is empty, so nothing was sent.")
            return
        by_account = {row["account"].upper(): row for row in pending}
        chosen = []
        for code in wanted:
            row = by_account.get(code)
            if row is None:
                log.warning("%s is not Ready with a blank Date Sent. Skipped.", code)
                continue
            chosen.append(row)
        pending = chosen
        if not pending:
            log.info("None of the named accounts can be sent.")
            return

    tracker_open = tracker_is_open()
    if tracker_open:
        log.warning(
            "The tracker is open in Excel. Date Sent and Comments will not be written. "
            "Emails will still be sent and files will still be moved."
        )

    token = graph_token()
    log.info("Sending from %s.", os.environ["EMAIL_FROM"])

    sent = 0
    stamped = 0
    sent_rows = set()
    for row in pending:
        price_file, attachment_name, problem = workbook_for(
            row["account"], row["price_file_label"]
        )
        if problem:
            log.warning(
                "Row %s %s: %s. Left the date blank.",
                row["number"],
                row["account"],
                problem,
            )
            continue
        addresses, rejected = recipient_addresses(
            cell_text(view, row["number"], columns["Email"])
        )
        if rejected or not addresses:
            log.warning(
                "Row %s %s: Email column is not usable (%s). Not sent.",
                row["number"],
                row["account"],
                cell_text(view, row["number"], columns["Email"]) or "blank",
            )
            continue
        row["emails"] = addresses
        log.info(
            "Row %s %s (%s): sending %s as %s to %s",
            row["number"],
            row["account"],
            row["customer"],
            price_file.name,
            attachment_name,
            ", ".join(addresses),
        )
        try:
            send_price_file(token, price_file, row, attachment_name)
        except Exception:
            log.exception(
                "Row %s %s: email failed. Date Sent left blank and the file was not moved.",
                row["number"],
                row["account"],
            )
            continue

        sent += 1
        sent_rows.add(row["number"])
        if tracker_is_open():
            tracker_open = True
        if tracker_open:
            log.warning(
                "Row %s %s: sent. Tracker left unchanged because it is open in Excel.",
                row["number"],
                row["account"],
            )
        else:
            sent_on = stamp_sent(sheet, columns, row)
            try:
                workbook.save(TRACKER_PATH)
            except Exception:
                tracker_open = True
                log.exception(
                    "Row %s %s: the email was sent, but the tracker could not be saved. "
                    "Later rows will not be stamped either.",
                    row["number"],
                    row["account"],
                )
            else:
                stamped += 1
                log.info(
                    "Row %s %s: Date Sent set to %s.",
                    row["number"],
                    row["account"],
                    sent_on.strftime("%d/%m/%Y"),
                )

        waiting = accounts_still_needing(view, columns, price_file, sent_rows)
        if waiting:
            log.info(
                "%s is still needed by %s. Left it in Ready to send.",
                price_file.name,
                ", ".join(waiting),
            )
            continue
        try:
            move_to_sent(price_file)
        except Exception:
            log.exception(
                "Row %s %s: the email was sent, but %s could not be moved to Sent.",
                row["number"],
                row["account"],
                price_file.name,
            )

    log.info("Finished. Sent %s email(s). Tracker rows stamped: %s.", sent, stamped)


if __name__ == "__main__":
    main()
