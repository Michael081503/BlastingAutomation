"""Summarize uploaded Email and Viber delivery events in one worksheet."""

from __future__ import annotations

import csv
from collections import defaultdict
from contextlib import closing
from dataclasses import dataclass, field
from io import BytesIO, StringIO
from itertools import islice
from pathlib import Path
from xml.etree.ElementTree import ParseError
from zipfile import BadZipFile

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.utils.exceptions import InvalidFileException

from inbound_email import header_key
from inbound_reply import inbound_csv_delimiter, normalized_phone


BOUNCE_SUMMARY_VERSION = 2
BOUNCE_STATUSES = {"bounce", "bounced"}
SENT_STATUSES = {"sent", "delivered", "deliveredread", "read", "open", "opened", "click", "clicked"}
BLAST_STATUSES = {"processed"} | BOUNCE_STATUSES | SENT_STATUSES
ACCOUNT_HEADERS = ("accountno", "accountnumber", "accountid", "account", "indexoneuid", "primarykey")


class BounceSummaryError(ValueError):
    """An upload problem that the Dashboard can explain."""


@dataclass(slots=True)
class BlastMessage:
    contact: str
    account_ids: set[str] | None = None
    bounced: bool = False
    sent: bool = False


@dataclass
class DeliveryEvents:
    messages: dict[tuple[str, ...], BlastMessage] = field(default_factory=dict)
    accounts_by_contact: dict[str, set[str]] = field(default_factory=lambda: defaultdict(set))


@dataclass
class AccountCounts:
    blasts: int = 0
    bounced: int = 0
    sent: int = 0


def _find_header(rows):
    for row in islice(rows, 50):
        keys = [header_key(cell) for cell in row]
        columns = set(keys)
        phone_columns = {"phone", "phonenumber"}.intersection(columns)
        if "email" in columns and ("eventtype" in columns or ("status" in columns and not phone_columns)):
            channel, contact = "Email", ("email",)
            event = "eventtype" if "eventtype" in columns else "status"
            identifiers = ("sgmessageid", "messageid", "id")
        elif "status" in columns and phone_columns:
            channel, contact, event = "Viber", ("phone", "phonenumber"), "status"
            identifiers = ("id", "messageid")
        else:
            continue
        identifier = next((keys.index(key) for key in identifiers if key in keys), None)
        if identifier is not None:
            contact_column = next(keys.index(key) for key in contact if key in keys)
            account_column = next((keys.index(key) for key in ACCOUNT_HEADERS if key in keys), None)
            type_column = keys.index("messagetype") if channel == "Viber" and "messagetype" in columns else None
            return channel, identifier, contact_column, keys.index(event), account_column, type_column
    return None


def _read_messages(rows, header, events: DeliveryEvents) -> None:
    channel, identifier, contact_column, event_column, account_column, type_column = header
    email = channel == "Email"
    last_required = max(identifier, contact_column, event_column)
    for row in rows:
        if last_required >= len(row):
            continue
        if type_column is not None and type_column < len(row):
            if header_key(row[type_column]) in {"agentreply", "inboundreply"}:
                continue
        message_id = str(row[identifier] or "").strip()
        raw_contact = str(row[contact_column] or "").strip()
        status = header_key(row[event_column])
        if not message_id or status not in BLAST_STATUSES or (email and not raw_contact):
            continue
        contact = raw_contact.casefold() if email else normalized_phone(raw_contact)
        account = (str(row[account_column] or "").strip()
                   if account_column is not None and account_column < len(row) else "")
        key = (message_id, contact) if email else (message_id,)
        message = events.messages.get(key)
        if message is None:
            message = events.messages[key] = BlastMessage(contact)
        message.contact = message.contact or contact
        if account:
            if message.account_ids is None:
                message.account_ids = set()
            message.account_ids.add(account)
            if contact:
                events.accounts_by_contact[contact].add(account)
        message.bounced |= status in BOUNCE_STATUSES
        message.sent |= status in SENT_STATUSES


def _read_sources(filename: str, data: bytes):
    kind = Path(filename).suffix.casefold()
    if kind == ".csv":
        encodings = ("utf-16",) if data.startswith((b"\xff\xfe", b"\xfe\xff")) else ("utf-8-sig", "cp1252")
        for encoding in encodings:
            try:
                text = data.decode(encoding)
                break
            except UnicodeDecodeError:
                continue
        else:
            raise BounceSummaryError("Save the file as CSV UTF-8 and upload it again.")
        delimiter = inbound_csv_delimiter(text[:16_384])
        yield csv.reader(StringIO(text, newline=""), delimiter=delimiter, strict=True)
    elif kind == ".xlsx":
        workbook = load_workbook(BytesIO(data), read_only=True, data_only=True)
        try:
            for sheet in workbook:
                sheet.reset_dimensions()
                yield sheet.values
        finally:
            workbook.close()
    else:
        raise BounceSummaryError("Upload an Email or Viber delivery export as CSV or Excel (.xlsx).")


def _collect_events(sources):
    channels = defaultdict(DeliveryEvents)
    for filename, data in sources:
        found = False
        try:
            with closing(_read_sources(filename, data)) as tables:
                for rows in tables:
                    header = _find_header(rows)
                    if header is None:
                        continue
                    found = True
                    _read_messages(rows, header, channels[header[0]])
            if not found:
                raise BounceSummaryError("Expected an Email event table or a Viber log with message IDs and statuses.")
        except BounceSummaryError as error:
            raise BounceSummaryError(f"{filename}: {error}") from error
        except (csv.Error, BadZipFile, InvalidFileException, ParseError, ValueError, OSError) as error:
            raise BounceSummaryError(f"{filename}: Could not read the delivery export.") from error
    return channels


def _count_accounts(events: DeliveryEvents):
    accounts = defaultdict(AccountCounts)
    has_sent_data = False
    for message in events.messages.values():
        account_ids = message.account_ids or events.accounts_by_contact.get(message.contact, ())
        if len(account_ids) == 1:
            key = ("id", next(iter(account_ids)))
        elif account_ids and message.contact:
            key = ("unknown", f"Unassigned ({message.contact})")
        elif message.contact:
            key = ("contact", message.contact)
        else:
            key = ("unknown", "Unidentified account")
        counts = accounts[key]
        counts.blasts += 1
        counts.bounced += message.bounced
        counts.sent += message.sent and not message.bounced
        has_sent_data |= message.sent
    return accounts, has_sent_data


def _write_section(sheet, heading, headers, rows):
    sheet.append([heading])
    sheet.append(headers)
    for cell in sheet[sheet.max_row]:
        cell.fill = PatternFill("solid", fgColor="E2EAFB")
        cell.font = Font(bold=True, color="142B4A")
    for row_number, row in enumerate(rows, start=sheet.max_row + 1):
        for column, value in enumerate(row, 1):
            cell = sheet.cell(row_number, column, value)
            if isinstance(value, str):
                cell.data_type = "s"
            elif isinstance(value, int):
                cell.number_format = "#,##0"
    sheet.append([])


def build_bounce_summary(sources: list[tuple[str, bytes]]) -> bytes:
    channels = _collect_events(sources)
    overview = []
    details = []
    for channel in ("Email", "Viber"):
        if channel not in channels:
            continue
        accounts, has_sent_data = _count_accounts(channels[channel])
        overview.append((channel, sum(kind != "unknown" for kind, _ in accounts),
                         sum(row.blasts for row in accounts.values()), sum(row.bounced for row in accounts.values()),
                         sum(row.sent for row in accounts.values()) if has_sent_data else None))
        for (_, account), row in sorted(accounts.items()):
            details.append((channel, account, row.blasts, row.bounced, row.sent if has_sent_data else None))

    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Summary"
    sheet.append(["Email and Viber blast summary"])
    sheet["A1"].font = Font(bold=True, size=16, color="142B4A")
    sheet.merge_cells("A1:E1")
    sheet.append(["Counts reflect uploaded logs. Each message counts once as a blast attempt.\n"
                  "Accounts use IDs when available, then Email addresses or Viber phone numbers.\n"
                  "Sent uses send, delivery, or engagement evidence. Bounce takes precedence.\n"
                  "Blank Sent counts mean the uploaded logs have no send evidence for that channel.\n"
                  "Unassigned messages contribute to message counts while unique accounts count identifiable rows."])
    sheet.merge_cells("A2:E2")
    sheet["A2"].alignment = Alignment(wrap_text=True, vertical="center")
    sheet.row_dimensions[2].height = 76
    sheet.append([])
    _write_section(sheet, "Channel totals", ("Channel", "Unique accounts", "Blast attempts", "Bounced", "Sent"), overview)
    if sheet.max_row + len(details) + 3 > 1_048_576:
        raise BounceSummaryError("The account summary exceeds Excel's single-sheet row limit. Upload a shorter period.")
    _write_section(sheet, "Account totals", ("Channel", "Account", "Blast attempts", "Bounced", "Sent"), details)
    last_row = sheet.max_row
    sheet.auto_filter.ref = f"A{last_row - len(details)}:E{last_row}"
    for index, width in enumerate((14, 42, 18, 16, 16), 1):
        sheet.column_dimensions[get_column_letter(index)].width = width
    sheet.sheet_view.showGridLines = False
    output = BytesIO()
    workbook.save(output)
    workbook.close()
    return output.getvalue()
