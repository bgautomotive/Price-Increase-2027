#!/usr/bin/env python3
"""
Send Export January 2027 price files, stamp Date Sent, and write "python script" in Comments.

A row is picked up when Ready is Y and Date Sent is blank.
Price files are per group. The Price File column is the workbook name to
look for in Ready to send (for example "Iberia T3" matches
"Iberia T3 January 2027.xlsx").

The same workbook is attached once per account. The attachment name is
"{Account} January 2027.xlsx". Column 4 on that copy is titled "2027 Price".
The file on disk keeps its group name and its original column title.

After each account is sent, a renamed copy "{Account} January 2027.xlsx" is
saved to the Export Sent folder (the child file).

The group workbook is moved to the Export Sent folder only after every
account that uses it has a Date Sent. Accounts still waiting keep the file
in Ready to send.

The message is sent with Microsoft Graph from EMAIL_FROM to the addresses
in the Email column. Several addresses in one cell are allowed, separated
by commas or semicolons.

If the tracker is open in Excel, Date Sent and Comments are left alone.
The email is still sent, the child copy is still saved, and a group file
is still moved once every account on it has been sent.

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
SHEET_NAME = "Export Contact List"
READY_FOLDER = Path(
    "/Volumes/Shared/Product Management/Pricing/Price Increase/2027/Export/Ready to send"
)
SENT_FOLDER = Path(
    "/Volumes/Shared/Product Management/Pricing/Price Increase/2027/Export/Sent"
)

# Header row on Export Contact List. Customer rows start on the next row.
HEADER_ROW = 2

# Account codes to send this run. Empty sends nothing.
# Set to None to send every Ready row with a blank Date Sent.
ONLY_ACCOUNTS = []

# The price column must be the 4th column and titled this on the attached copy.
PRICE_COLUMN = 4
PRICE_HEADER = "2027 Price"

EMAIL_RE = re.compile(r"^[^@\s,;<>]+@[^@\s,;<>]+\.[^@\s,;<>]+$")

EMAIL_SUBJECT = "BGA Price File 2027"
EMAIL_BODY = """Good morning,

I trust this email finds you well.

Please see your 2027 price file attached. Kindly note that the effective date for these prices is January 1st, 2027.
"""

# --------------------------------------------------------------------------

ENV_PATH = Path(__file__).resolve().with_name(".env")
LOG_PATH = Path(__file__).resolve().with_name("send_price_file_export.log")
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
log = logging.getLogger("send_price_file_export")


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

    needed = ("Account", "Customer Name", "Email", "Price File", "Ready", "Date Sent", "Comments")
    missing = [name for name in needed if name not in columns]
    if missing:
        raise SystemExit("Missing columns on the sheet: " + ", ".join(missing))
    return columns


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

        price_file_name = cell_text(sheet, row_number, columns["Price File"])
        if not price_file_name:
            log.warning(
                "Row %s %s is Ready but has no Price File. Skipped.",
                row_number,
                account,
            )
            continue

        pending.append(
            {
                "number": row_number,
                "account": account,
                "customer": cell_text(sheet, row_number, columns["Customer Name"]),
                "price_file_name": price_file_name,
            }
        )
    return pending


def find_price_files(price_file_name):
    """Workbooks in Ready to send named by the Price File column.

    "Iberia T3" matches "Iberia T3 January 2027.xlsx".
    "GPI" matches "GPI Price File January 2027.xlsx".
    "ACC" matches "ACC003 January 2027.xlsx".
    "NE T1" does not match "NE T2" or "NE T10".
    """
    label = price_file_name.strip().casefold()
    matches = []
    for path in READY_FOLDER.iterdir():
        if not path.is_file():
            continue
        if path.name.startswith("~$") or path.suffix.lower() != ".xlsx":
            continue
        if file_matches_label(path, label):
            matches.append(path)
    return sorted(matches, key=lambda path: path.name)


def file_matches_label(path, label):
    """True when this workbook is the one named by the Price File column."""
    stem = path.stem.casefold()
    file_name = path.name.casefold()
    if file_name == label or stem == label:
        return True
    if not stem.startswith(label):
        return False
    rest = stem[len(label) :]
    if rest.startswith(" "):
        return True
    # "ACC" matches "ACC003 January 2027". "NE T1" does not match "NE T10".
    return bool(rest) and rest[0].isdigit() and not label[-1].isdigit()


def attachment_bytes(price_file):
    """
    Bytes of the copy to attach. Column 4 is the price column, titled PRICE_HEADER.
    The file on the shared drive is not changed.
    """
    workbook = openpyxl.load_workbook(price_file)
    sheet = workbook.worksheets[0]
    price = sheet.cell(2, PRICE_COLUMN).value
    if not isinstance(price, (int, float)):
        raise ValueError(
            f"{price_file.name}: column {PRICE_COLUMN} has no price in row 2. "
            "Not sent. Check the layout."
        )
    sheet.cell(1, PRICE_COLUMN).value = PRICE_HEADER
    buffer = io.BytesIO()
    workbook.save(buffer)
    return buffer.getvalue()


def save_child_copy(price_file, attachment_name):
    """Save the renamed copy that was attached to this account's email into Sent."""
    destination = SENT_FOLDER / attachment_name
    if destination.exists():
        log.warning("%s is already in Sent. Child copy not saved.", attachment_name)
        return False
    destination.write_bytes(attachment_bytes(price_file))
    log.info("Saved child copy %s to %s", attachment_name, SENT_FOLDER)
    return True


def accounts_still_waiting(sheet, columns, price_file, sent_rows):
    """Accounts whose Price File is this workbook and whose Date Sent is blank.

    Ready does not matter. A group file stays put until every account on it
    has been sent, including accounts that are not Ready yet.
    """
    waiting = []
    for row_number in range(HEADER_ROW + 1, sheet.max_row + 1):
        if row_number in sent_rows:
            continue
        label = cell_text(sheet, row_number, columns["Price File"])
        account = cell_text(sheet, row_number, columns["Account"])
        if not label or not account:
            continue
        matches = find_price_files(label)
        if len(matches) != 1 or matches[0] != price_file:
            continue
        sent_on = sheet.cell(row_number, columns["Date Sent"]).value
        if sent_on in (None, ""):
            waiting.append(account)
    return waiting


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


def send_price_file(token, price_file, row, attachment_name):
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
                    "name": attachment_name,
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


def move_to_sent(price_file):
    """Move a sent workbook out of Ready to send. Leaves it if Sent already has that name."""
    destination = SENT_FOLDER / price_file.name
    if destination.exists():
        log.warning(
            "%s is already in Sent. Left the copy in Ready to send.",
            price_file.name,
        )
        return False
    shutil.move(str(price_file), str(destination))
    log.info("Moved %s to %s", price_file.name, SENT_FOLDER)
    return True


def main():
    load_env()
    require_settings()

    workbook = openpyxl.load_workbook(TRACKER_PATH)
    sheet = workbook[SHEET_NAME]
    columns = header_columns(sheet)
    pending = rows_ready_to_send(sheet, columns)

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
            "Emails will still be sent and files will still be copied or moved."
        )

    token = graph_token()
    log.info("Sending from %s.", os.environ["EMAIL_FROM"])

    sent = 0
    stamped = 0
    sent_rows = set()
    for row in pending:
        files = find_price_files(row["price_file_name"])
        if len(files) == 0:
            log.warning(
                "Row %s %s: no file for Price File %r in Ready to send. Left the date blank.",
                row["number"],
                row["account"],
                row["price_file_name"],
            )
            continue
        if len(files) > 1:
            names = ", ".join(path.name for path in files)
            log.warning(
                "Row %s %s: more than one file for Price File %r (%s). Left the date blank.",
                row["number"],
                row["account"],
                row["price_file_name"],
                names,
            )
            continue

        price_file = files[0]
        attachment_name = f"{row['account']} January 2027.xlsx"
        addresses, rejected = recipient_addresses(
            cell_text(sheet, row["number"], columns["Email"])
        )
        if rejected or not addresses:
            log.warning(
                "Row %s %s: Email column is not usable (%s). Not sent.",
                row["number"],
                row["account"],
                cell_text(sheet, row["number"], columns["Email"]) or "blank",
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
                "Row %s %s: email failed. Date Sent left blank.",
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
            sent_on = date.today()
            date_cell = sheet.cell(row["number"], columns["Date Sent"])
            date_cell.value = sent_on
            date_cell.number_format = "mm-dd-yy"
            existing = cell_text(sheet, row["number"], columns["Comments"])
            if not existing:
                sheet.cell(row["number"], columns["Comments"]).value = "python script"
            elif "python script" not in existing.lower():
                sheet.cell(row["number"], columns["Comments"]).value = f"{existing}; python script"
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

        # Individual files are already named "{Account} January 2027.xlsx", so
        # saving a child copy would collide with the move into Sent. Only make a
        # child copy when the attachment name differs from the source workbook.
        if price_file.name != attachment_name:
            try:
                save_child_copy(price_file, attachment_name)
            except Exception:
                log.exception(
                    "Row %s %s: the email was sent, but the child copy %s could not be saved to Sent.",
                    row["number"],
                    row["account"],
                    attachment_name,
                )

        waiting = accounts_still_waiting(sheet, columns, price_file, sent_rows)
        if waiting:
            log.info(
                "%s is still used by %s account(s) with no Date Sent (%s). Left it in Ready to send.",
                price_file.name,
                len(waiting),
                ", ".join(waiting),
            )
            continue

        try:
            move_to_sent(price_file)
        except Exception:
            log.exception(
                "Every account for %r is sent, but %s could not be moved to Sent.",
                row["price_file_name"],
                price_file.name,
            )

    log.info("Finished. Sent %s email(s). Tracker rows stamped: %s.", sent, stamped)


if __name__ == "__main__":
    main()
