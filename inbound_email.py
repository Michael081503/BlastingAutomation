"""Read Email account and agent-history exports for inbound reply matching."""

from __future__ import annotations

import csv
from collections import Counter, defaultdict
from dataclasses import dataclass, replace
from datetime import date, datetime
from io import BytesIO, StringIO
from itertools import chain, islice
from pathlib import Path
from xml.etree.ElementTree import ParseError
from zipfile import BadZipFile
from zlib import error as ZlibError

from email_validation import validated_email
from inbound_reply import (
    CAMPAIGN_HEADER_ALIASES, SBLEGAL_CAMPAIGN, CampaignReplyCounts, InboundReplyError, build_reply_workbook, combine_reply_rows,
    excluded_inbound_campaign, in_report_month, inbound_campaign_label, inbound_csv_delimiter, matches_reply_time, normalized_campaign,
    normalized_name,
    reply_date_column, reply_day, reply_timestamp, reply_xlsx_rows,
)


EMAIL_REPLY_VERSION = 21
EMAIL_REPLY_WINDOW_DAYS = 2
EMAIL_CAMPAIGN_LOOKUP_VERSION = 1
SBC_INSURANCE_EMAIL_CAMPAIGN = "SBC Insurance"


def normalized_email(value: object) -> str:
    address = validated_email(value)
    return address.casefold() if address else ""


def header_key(value: object) -> str:
    return "".join(char for char in str(value or "").casefold() if char.isalnum())


@dataclass(frozen=True)
class EmailRecord:
    email: str
    campaign: str
    sent: bool
    agent: str
    source_values: tuple[object, ...]
    reply_time: date | datetime | None = None
    undated_source: bool = False

    @property
    def reply_day(self) -> date | None:
        return self.reply_time.date() if isinstance(self.reply_time, datetime) else self.reply_time


@dataclass(frozen=True)
class EmailSource:
    filename: str
    headers: tuple[str, ...]
    records: tuple[EmailRecord, ...]
    excluded_rows: int
    sheet: str
    lookup_applied: bool = False
    unmatched_records: tuple[EmailRecord, ...] = ()
    workbook_placements: bool = False
    has_reply_dates: bool = False
    sbf_rows_excluded: int = 0
    corrected_dc_columns: bool = False

    @property
    def unmatched_addresses(self) -> int:
        return len(self.unmatched_records)


@dataclass(frozen=True)
class EmailReplyReport:
    dc: EmailSource
    history: EmailSource | None
    accounts: tuple[EmailRecord, ...]
    replied_accounts: frozenset[tuple[str, str]]
    campaigns: tuple[CampaignReplyCounts, ...]

    @property
    def totals(self) -> CampaignReplyCounts:
        addresses = {row.email for row in self.accounts}
        history_emails = {row.email for row in self.history.records} if self.history is not None else None
        replied_emails = {email for _, email in self.replied_accounts}
        return _reply_counts("All campaigns", addresses, replied_emails, history_emails)

    def is_replied(self, record: EmailRecord) -> bool:
        return (normalized_campaign(record.campaign), record.email) in self.replied_accounts

    @property
    def worked_by_campaign(self) -> Counter[str] | None:
        if self.history is None:
            return None
        sent_addresses = {row.email for row in self.history.records if row.sent}
        return Counter(normalized_campaign(row.campaign) for row in self.accounts if row.email in sent_addresses)

    @property
    def history_only_addresses(self) -> int | None:
        if self.history is None:
            return None
        return len({row.email for row in self.history.records} - {row.email for row in self.accounts})


def _positions(row, kind: str, *, require_campaign: bool = True) -> dict[str, int] | None:
    keys = [header_key(value) for value in row]
    # The DC Checking "Email" column is a workflow label, not the sender's address.
    aliases = ({"email": {"sender", "from", "senderemail"}, "campaign": CAMPAIGN_HEADER_ALIASES}
               if kind == "dc" else {"email": {"email", "emailaddress"}, "sent": {"sent"}})
    if kind == "dc" and not require_campaign:
        aliases.pop("campaign")
    result = {}
    for field, names in aliases.items():
        matches = [index for index, key in enumerate(keys) if key in names]
        if len(matches) != 1:
            return None
        result[field] = matches[0]
    for field, names in {"agent": {"person", "agentlark"}, "campaign": CAMPAIGN_HEADER_ALIASES}.items():
        matches = [index for index, key in enumerate(keys) if key in names]
        if len(matches) == 1:
            result[field] = matches[0]
    date_column = (reply_date_column(keys, "receiveddatetime", "receivedat", "receiveddate", "datecreated")
                   if kind == "dc" else reply_date_column(keys, "sentdatetime", "sentat", "sentdate"))
    if date_column is not None:
        result["reply_date"] = date_column
    return result


def _dc_checking_columns(headers, rows, positions):
    """Recognize the Lark export where Label and Status hold customer data."""
    keys = tuple(header_key(value) for value in headers)
    if (keys[:5] != ("id", "label", "sender", "receipient", "cc")
            or keys[9:11] != ("date", "status")
            or keys[18:21] != ("hour", "date", "assignagent")
            or keys.count("date") != 2 or keys.count("status") != 1):
        return rows, positions
    email_column = keys.index("label")
    date_column = keys.index("status")
    original_date = positions["reply_date"]
    # The second Date heading contains campaign labels in this layout.
    campaign_column = max(index for index, key in enumerate(keys) if key == "date")
    last_column = max(original_date, campaign_column, date_column)
    sample = tuple(islice(rows, 32))
    rows = chain(sample, rows)
    usable = [row for row in sample if len(row) > last_column
              and (row[email_column] or row[date_column])]
    senders = {normalized_email(row[positions["email"]]) for row in usable}
    if len(senders) != 1 or "" in senders or any(reply_day(row[original_date]) for row in usable):
        return rows, positions
    if not all((email := normalized_email(row[email_column])) and email not in senders and reply_day(row[date_column])
               for row in usable):
        return rows, positions
    return rows, {**positions, "email": email_column, "reply_date": date_column, "campaign": campaign_column}


def _read_rows(rows, filename: str, kind: str, sheet: str, *, require_campaign: bool,
               retain_duplicate_details: bool, report_month: date | None) -> EmailSource:
    rows = iter(rows)
    positions = None
    for _ in range(50):
        row = next(rows, None)
        if row is None:
            break
        positions = _positions(row, kind, require_campaign=require_campaign)
        if positions is not None:
            break
    if positions is None:
        expected = ("sender and Campaign" if require_campaign else "sender") if kind == "dc" else "email and sent"
        raise InboundReplyError(f"{filename}: expected {expected} columns for this Email upload.")
    headers = tuple(str(value) if value is not None else "" for value in row)
    original_email = positions["email"]
    if kind == "dc":
        rows, positions = _dc_checking_columns(headers, rows, positions)
    has_reply_dates = "reply_date" in positions
    placement_columns = {index for index, header in enumerate(headers)
                         if header_key(header) in {"reportingcampaign", "lookupstatus"}}
    detail_keys = set()
    records = []
    excluded = 0
    sbf_rows_excluded = 0
    for row in rows:
        if not any(value is not None and str(value).strip() for value in row):
            continue
        values = {field: row[index] if index < len(row) else None for field, index in positions.items()}
        timestamp = reply_timestamp(values.get("reply_date"))
        if report_month is not None and not in_report_month(timestamp, report_month):
            continue
        campaign = str(values.get("campaign") or "").strip() or SBLEGAL_CAMPAIGN
        if excluded_inbound_campaign(campaign):
            sbf_rows_excluded += 1
            continue
        email = normalized_email(values["email"])
        if not email:
            excluded += 1
            continue
        campaign = inbound_campaign_label(campaign)
        if kind == "dc" and " sbc insurance " in f" {normalized_name(campaign)} ":
            campaign = SBC_INSURANCE_EMAIL_CAMPAIGN
        source_values = tuple(row)
        if kind == "dc" and not retain_duplicate_details:
            # Exports use the first row per sender and campaign. Later rows can
            # still determine the reply day or contribute embedded placements.
            key = (email, normalized_campaign(campaign))
            if key in detail_keys:
                source_values = ()
                if placement_columns:
                    source_values = tuple(value if index in placement_columns else None
                                          for index, value in enumerate(row))
            else:
                detail_keys.add(key)
        records.append(EmailRecord(
            email, campaign,
            bool(str(values.get("sent") or "").strip()), str(values.get("agent") or "").strip(), source_values,
            timestamp, undated_source=not has_reply_dates,
        ))
    return EmailSource(filename, headers, tuple(records), excluded, sheet, has_reply_dates=has_reply_dates,
                       sbf_rows_excluded=sbf_rows_excluded, corrected_dc_columns=positions["email"] != original_email)


def read_email_source(filename: str, data: bytes, *, kind: str, require_campaign: bool = True,
                      retain_duplicate_details: bool = True, report_month: date | None = None) -> EmailSource:
    if kind not in {"dc", "history"}:
        raise InboundReplyError("Choose DC Checking or Email History for this upload.")
    extension = Path(filename).suffix.casefold()
    if extension == ".csv":
        encodings = ("utf-16",) if data.startswith((b"\xff\xfe", b"\xfe\xff")) else ("utf-8-sig", "cp1252")
        text = None
        for encoding in encodings:
            try:
                text = data.decode(encoding)
                break
            except UnicodeError:
                continue
        if text is None:
            raise InboundReplyError(f"{filename}: save the file as CSV UTF-8 and upload it again.")
        try:
            delimiter = inbound_csv_delimiter(text)
            return _read_rows(csv.reader(StringIO(text, newline=""), delimiter=delimiter, strict=True), filename, kind, "CSV",
                              require_campaign=require_campaign, retain_duplicate_details=retain_duplicate_details,
                              report_month=report_month)
        except csv.Error as error:
            raise InboundReplyError(f"{filename}: the CSV contains an incomplete quoted field.") from error
    if extension != ".xlsx":
        raise InboundReplyError(f"{filename}: upload a .xlsx or .csv file.")
    from openpyxl import load_workbook
    try:
        workbook = load_workbook(BytesIO(data), read_only=True, data_only=True)
    except MemoryError as error:
        raise InboundReplyError(f"{filename}: the Excel workbook is too large to read with the available memory.") from error
    except Exception as error:
        raise InboundReplyError(f"{filename}: the Excel workbook could not be opened.") from error
    try:
        candidates, with_campaign = [], []
        for sheet in workbook:
            sheet.reset_dimensions()
            for row in sheet.iter_rows(min_row=1, max_row=50, values_only=True):
                positions = _positions(row, kind, require_campaign=require_campaign)
                if positions is not None:
                    candidates.append(sheet)
                    if "campaign" in positions:
                        with_campaign.append(sheet)
                    break
        # Sender-only review sheets can accompany a complete DC Checking table.
        if kind == "dc" and not require_campaign and with_campaign:
            candidates = with_campaign
        if len(candidates) != 1:
                expected = "sender" if kind == "dc" else "email and sent"
                if kind == "dc" and require_campaign:
                    expected += " and Campaign"
                raise InboundReplyError(
                    f"{filename}: expected one matching data worksheet with {expected} columns for this Email upload."
                )
        sheet = candidates[0]
        return _read_rows(reply_xlsx_rows(sheet), filename, kind, sheet.title,
                          require_campaign=require_campaign, retain_duplicate_details=retain_duplicate_details,
                          report_month=report_month)
    except InboundReplyError:
        raise
    except MemoryError as error:
        raise InboundReplyError(f"{filename}: the Excel workbook is too large to read with the available memory.") from error
    except (BadZipFile, EOFError, IndexError, OSError, ParseError, ValueError, ZlibError) as error:
        raise InboundReplyError(
            f"{filename}: the Excel worksheet could not be read. Save a new copy and upload it again."
        ) from error
    finally:
        workbook.close()


def merge_email_sources(sources: list[EmailSource]) -> EmailSource:
    if len(sources) == 1:
        return sources[0]
    headers, records, unmatched = combine_reply_rows(sources)
    unmatched_by_email = {}
    for row in unmatched:
        unmatched_by_email.setdefault(row.email, row)
    return replace(
        sources[0], filename=", ".join(source.filename for source in sources), headers=headers, records=records,
        excluded_rows=sum(source.excluded_rows for source in sources),
        lookup_applied=any(source.lookup_applied for source in sources),
        unmatched_records=tuple(unmatched_by_email.values()),
        workbook_placements=any(source.workbook_placements for source in sources),
        has_reply_dates=any(source.has_reply_dates for source in sources),
        sbf_rows_excluded=sum(source.sbf_rows_excluded for source in sources),
        corrected_dc_columns=any(source.corrected_dc_columns for source in sources),
    )


def _reply_counts(label: str, addresses: set[str], replied_emails: set[str],
                  history_emails: set[str] | None) -> CampaignReplyCounts:
    if history_emails is None:
        return CampaignReplyCounts(label, len(addresses), None, None, None)
    replied = len(addresses & replied_emails)
    return CampaignReplyCounts(label, len(addresses), replied, len(addresses) - replied,
                               len(addresses & history_emails))


def match_email_sources(dc: EmailSource, history: EmailSource | None) -> EmailReplyReport:
    """DC contains incoming customer emails; sent history entries identify agent responses."""
    history_rows = history.records if history is not None else ()
    history_emails = {row.email for row in history_rows} if history is not None else None
    match_dates = history is not None and dc.has_reply_dates and history.has_reply_dates
    sent = defaultdict(set)
    for row in history_rows:
        if row.sent:
            times = sent[row.email]
            if row.undated_source or not match_dates:
                times.add(None)
            elif row.reply_time is not None:
                times.add(row.reply_time)
    accounts = {}
    labels = {}
    addresses = defaultdict(set)
    replied = defaultdict(set)
    customer_times = defaultdict(set)
    for row in dc.records:
        key = normalized_campaign(row.campaign)
        labels.setdefault(key, row.campaign)
        accounts.setdefault((key, row.email), row)
        addresses[key].add(row.email)
        if row.email not in sent:
            continue
        if row.undated_source or None in sent[row.email]:
            replied[key].add(row.email)
        elif row.reply_time is not None:
            customer_times[key, row.email].add(row.reply_time)
    for (key, email), times in customer_times.items():
        if matches_reply_time(times, sent[email], window_days=EMAIL_REPLY_WINDOW_DAYS):
            replied[key].add(email)
    campaigns = tuple(_reply_counts(label, addresses[key], replied[key], history_emails)
                      for key, label in sorted(labels.items(), key=lambda item: item[1].casefold()))
    replied_accounts = frozenset((campaign, email) for campaign, emails in replied.items() for email in emails)
    return EmailReplyReport(dc, history, tuple(accounts.values()), replied_accounts, campaigns)


def build_email_unreplied_workbook(report: EmailReplyReport) -> bytes:
    """Retain every source DC field for each unreplied address within a campaign."""
    if report.history is None:
        raise InboundReplyError("Upload Email History to prepare the Email unreplied report.")
    details = []
    headers = report.dc.headers
    for row in sorted(report.accounts, key=lambda row: (normalized_campaign(row.campaign), row.email)):
        if report.is_replied(row):
            continue
        values = row.source_values[:len(headers)] + (None,) * max(0, len(headers) - len(row.source_values))
        details.append((*values, row.email, "Not replied"))
    return build_reply_workbook(report.campaigns, headers, details, matched_header="Matched Email")
