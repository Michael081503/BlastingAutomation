"""The shared 18-column campaign report for the page and Excel output."""

from __future__ import annotations

from collections import Counter
from copy import copy
from datetime import date, datetime
from io import BytesIO
from itertools import groupby
from shutil import copyfileobj
from xml.etree import ElementTree
from zipfile import BadZipFile, ZipFile

from inbound_email import EmailSource
from inbound_reply import (
    INBOUND_MESSAGE_COLUMN_WIDTH, MINDANAO_CAMPAIGN, PL_RECOVERY_CAMPAIGN, R3_CAMPAIGN, SBLEGAL_CAMPAIGN,
    MONTHLY_AGENT_ALIASES,
    InboundReplyError, ReplySource, append_report_detail_rows, fit_report_text,
    inbound_campaign_label, normalized_campaign, normalized_name, normalized_phone, sbc_bucket_campaign,
    replied_records, sbc_level_campaign, unreplied_records,
)


INBOUND_SUMMARY_VERSION = 20
BLAST_PERCENTAGE_FORMULAS_VERSION = 1
OVERALL_BLAST_COVERAGE_VERSION = 2
OVERALL_BLAST_LABEL = "TOTAL — ALL CAMPAIGNS"
CUSTOMER_EMAIL_REPLY_LABELS_VERSION = 1
ALL_CHANNEL_REPLY_LABELS_VERSION = 1
CHANNEL_UNREPLIED_SHEETS_VERSION = 1
AGENT_REPLIED_SHEET_VERSION = 1
SOURCE_CAMPAIGN_LABELS_VERSION = 1
MONTHLY_REPORT_PREFIX = "MONTHLY ACTIVITY — AS OF "
PERCENT_COLUMNS = frozenset({3, 5, 7, 13, 15, 17})
UNREPLIED_SHEET_ZOOM = 70
UNREPLIED_HEADER_ROW_HEIGHT = 33
UNREPLIED_ACCOUNT_ROW_HEIGHT = 21


def campaign_groups(viber_report=None, email_report=None, sms_report=None, *, source_campaigns=()) -> list[dict]:
    campaigns = {}
    for channel, report in (("viber", viber_report), ("email", email_report), ("sms", sms_report)):
        if report is not None:
            for counts in report.campaigns:
                group = campaigns.setdefault(normalized_campaign(counts.campaign), {"label": counts.campaign})
                group[channel] = counts
    for label in source_campaigns:
        label = inbound_campaign_label(label.strip())
        if label:
            campaigns.setdefault(normalized_campaign(label), {"label": label})
    return sorted(campaigns.values(), key=lambda group: group["label"].casefold())


def campaign_totals_key(report_date: date, campaign: str) -> str:
    label = inbound_campaign_label(campaign)
    return f"{report_date.isoformat()}|{normalized_campaign(label)}"


def nonnegative_count(value) -> int | None:
    return value if isinstance(value, int) and not isinstance(value, bool) and value >= 0 else None


def report_heading(report_date: date, *, monthly_activity: bool = False) -> str:
    day = f"{report_date.strftime('%B').upper()} {report_date.day}, {report_date.year}"
    return f"{MONTHLY_REPORT_PREFIX}{day}" if monthly_activity else f"{day} DATA"


def read_summary_totals(data: bytes) -> tuple[date, dict[str, dict[str, int]]]:
    """Read the report date and entered counts from an Inbound Reply workbook."""
    from openpyxl import load_workbook
    from openpyxl.utils.exceptions import InvalidFileException

    fields = ((1, "active_ticket"), (2, "dc_email"), (4, "dc_sms"), (6, "dc_viber"))
    try:
        workbook = load_workbook(BytesIO(data), read_only=True, data_only=True)
        try:
            rows = workbook["Summary"].iter_rows(max_col=7, values_only=True)
            title, groups, channels = next(rows), next(rows), next(rows)
            if (groups[:3] != ("CAMPAIGN", "ACTIVE TICKET", "DC WORKED") or
                    tuple(channels[i] for i in (2, 4, 6)) != ("EMAIL", "SMS", "VIBER")):
                raise ValueError
            heading = next(value for value in title if isinstance(value, str)
                           and (value.endswith(" DATA") or value.startswith(MONTHLY_REPORT_PREFIX)))
            date_label = heading.removeprefix(MONTHLY_REPORT_PREFIX).removesuffix(" DATA")
            report_date = datetime.strptime(date_label, "%B %d, %Y").date()
            totals = {}
            for row in rows:
                if not isinstance(row[0], str) or not row[0].strip():
                    continue
                raw_label = row[0].strip()
                canonical = sbc_level_campaign(raw_label) or sbc_bucket_campaign(raw_label)
                label = canonical or inbound_campaign_label(raw_label)
                if normalized_name(label) == normalized_name(OVERALL_BLAST_LABEL):
                    break
                counts = {field: count for column, field in fields
                          if (count := nonnegative_count(row[column])) is not None}
                if counts:
                    if canonical is not None or label in (MINDANAO_CAMPAIGN, R3_CAMPAIGN):
                        previous = totals.get(label, {})
                        if normalized_campaign(raw_label) == normalized_campaign(label):
                            counts = previous | counts
                        else:
                            counts = counts | previous
                    totals[label] = counts
        finally:
            workbook.close()
    except (BadZipFile, ElementTree.ParseError, InvalidFileException, KeyError, OSError, StopIteration, ValueError) as error:
        raise InboundReplyError("Upload an Inbound Reply Excel report with a dated Summary sheet.") from error
    if not totals:
        raise InboundReplyError("Enter Active Ticket or DC Worked counts on the Summary sheet before uploading it.")
    return report_date, totals


def merge_campaign_totals(report_date: date, campaign_totals: dict | None) -> dict:
    """Resolve legacy campaign aliases for this report date."""
    totals = dict(campaign_totals or {})
    prefix = f"{report_date.isoformat()}|"
    for key in tuple(totals):
        if key.startswith(prefix):
            canonical_key = campaign_totals_key(report_date, key[len(prefix):])
            if canonical_key != key:
                totals[canonical_key] = totals.pop(key) | totals.get(canonical_key, {})
    return totals


def summary_rows(campaign: str, report_date: date, sent_to_ops: str, viber_report=None,
                  email_report=None, campaign_totals: dict | None = None, sms_report=None,
                  *, source_campaigns=(), monthly_activity: bool = False) -> list[list]:
    campaign_totals = merge_campaign_totals(report_date, campaign_totals)
    email_worked = getattr(email_report, "worked_by_campaign", None) if monthly_activity else None
    sms_touches = None if sms_report is None or sms_report.client_touches is None else Counter(
        normalized_campaign(record.campaign) for record, touched in sms_report.client_touches if touched
    )
    has_email_replies = email_report is not None and bool(email_report.campaigns)
    rows = []
    for group in campaign_groups(viber_report, email_report, sms_report, source_campaigns=source_campaigns) or [None]:
        label = group["label"] if group is not None else (campaign.strip() or "—")
        totals = campaign_totals.get(campaign_totals_key(report_date, label), {})
        cells = [label, *([None] * 10), sent_to_ops, *([None] * 6)]
        if group is not None:
            for channel, report, indexes in (("email", email_report, (8, 12, 13)),
                                             ("sms", sms_report, (9, 14, 15)),
                                             ("viber", viber_report, (10, 16, 17))):
                counts = group.get(channel)
                reply_index, agent_index, percent_index = indexes
                if counts is None:
                    if totals and channel != "email" and report is not None:
                        cells[reply_index] = 0
                        if channel != "viber" or getattr(report, "agent_activity_available", True):
                            cells[agent_index] = cells[percent_index] = 0
                    continue
                cells[reply_index] = counts.unique_people
                if channel == "email" and email_worked is not None:
                    worked = email_worked[normalized_campaign(counts.campaign)]
                elif channel == "sms" and sms_touches is not None:
                    worked = sms_touches[normalized_campaign(counts.campaign)]
                elif channel == "email" or (channel == "viber" and getattr(report, "match_mode", "phone") == "phone"):
                    worked = counts.agent_replied
                else:
                    worked = counts.matched_both_files
                cells[agent_index] = worked
                if worked is not None and counts.unique_people:
                    cells[percent_index] = worked / counts.unique_people
                elif totals and channel != "email" and worked == counts.unique_people == 0:
                    cells[percent_index] = 0
        if totals and not has_email_replies and (sms_report is not None or viber_report is not None):
            cells[12] = "N/A"
        active = nonnegative_count(totals.get("active_ticket"))
        cells[1] = active
        for channel, index in (("email", 2), ("sms", 4), ("viber", 6)):
            worked = nonnegative_count(totals.get(f"dc_{channel}"))
            cells[index] = worked
            cells[index + 1] = worked / active if worked is not None and active else None
        rows.append(cells)
    return rows


def display_cell(value, column: int) -> str:
    if value is None:
        return "—"
    if column in PERCENT_COLUMNS:
        return f"{value:.2%}"
    return f"{value:,}" if isinstance(value, int) else str(value)


def _counts_toward_campaign_total(label: str) -> bool:
    return inbound_campaign_label(label) != SBLEGAL_CAMPAIGN


def overall_blast_row(rows: list[list]) -> list:
    """Sum the assigned campaigns and calculate percentages from the totals."""
    totals = [OVERALL_BLAST_LABEL, *([None] * 17)]
    included = [row for row in rows if _counts_toward_campaign_total(row[0])]
    counts = {column: [nonnegative_count(row[column]) for row in included]
              for column in (1, 2, 4, 6, 8, 9, 10, 12, 14, 16)}
    for column, values in counts.items():
        known = [value for value in values if value is not None]
        totals[column] = sum(known) if known else None
    if all(value is not None for value in counts[1]) and totals[1]:
        for column in (2, 4, 6):
            if all(value is not None for value in counts[column]):
                totals[column + 1] = totals[column] / totals[1]
    for reply, worked in ((8, 12), (9, 14), (10, 16)):
        if totals[reply] and totals[worked] is not None:
            totals[worked + 1] = totals[worked] / totals[reply]
    return totals


def overall_blast_formula(row_ranges: list[tuple[int, int]], blast_column: str) -> str:
    active_ranges = [f"$B${first}:$B${last}" for first, last in row_ranges]
    blast_ranges = [f"{blast_column}${first}:{blast_column}${last}" for first, last in row_ranges]
    active, blasted = ",".join(active_ranges), ",".join(blast_ranges)
    active_rows = "+".join(f"ROWS({reference})" for reference in active_ranges)
    blast_rows = "+".join(f"ROWS({reference})" for reference in blast_ranges)
    return (f'=IF(AND(COUNT({active})={active_rows},MIN({active})>=0,SUM({active})>0,'
            f'COUNT({blasted})={blast_rows},MIN({blasted})>=0),SUM({blasted})/SUM({active}),"")')


def percentage_formula(numerator: str, denominator: str) -> str:
    return (f'=IF(AND(ISNUMBER({denominator}),{denominator}>0,ISNUMBER({numerator}),{numerator}>=0),'
            f'{numerator}/{denominator},"")')


def _cache_summary_formulas(workbook: BytesIO, values: dict[str, int | float]) -> bytes:
    """Keep calculated values visible in workbook previews before Excel recalculates."""
    if not values:
        return workbook.getvalue()
    output = BytesIO()
    with ZipFile(workbook) as original, ZipFile(output, "w") as updated:
        for member in original.infolist():
            if member.filename == "xl/worksheets/sheet1.xml":
                summary = ElementTree.fromstring(original.read(member))
                for cell in summary.iterfind("{*}sheetData/{*}row/{*}c"):
                    value = values.get(cell.get("r"))
                    if value is not None:
                        cell.find("{*}v").text = str(value)
                updated.writestr(member, ElementTree.tostring(summary, encoding="utf-8"))
            else:
                with original.open(member) as source, updated.open(copy(member), "w") as destination:
                    copyfileobj(source, destination)
    return output.getvalue()


def _channel_details(channel: str, report):
    """Keep a channel's original account fields and validate its unreplied total."""
    fields = []
    records = []
    source_headers = ()
    if report is not None and channel == "EMAIL":
        source_headers = report.dc.headers
        for record in report.accounts:
            if not report.is_replied(record):
                records.append(("EMAIL", record.campaign, "", "", record.email,
                                source_headers, record.source_values))
    elif report is not None:
        source = (report.message_logs if report.agent_replied_source == "campaign_replies"
                  else report.campaign_replies)
        source_headers = source.headers
        for record in unreplied_records(report):
            records.append((channel, record.campaign, record.name, normalized_phone(record.phone), "",
                            source.headers, record.source_values))
    for index, header in enumerate(source_headers):
        # Column position distinguishes repeated headers in an original workbook.
        fields.append((header or f"Column {index + 1}", sum(item == header for item in source_headers[:index])))
    rows = []
    for channel, campaign, name, phone, email, headers, values in sorted(
            records, key=lambda row: (normalized_campaign(row[1]), row[0], row[3] or row[4])):
        source_values = {}
        for index, header in enumerate(headers):
            field = (header or f"Column {index + 1}", sum(item == header for item in headers[:index]))
            source_values[field] = values[index] if index < len(values) else None
        rows.append([channel, campaign, name, phone, email, "Not replied",
                     *(source_values.get(field) for field in fields)])
    expected = sum(campaign.awaiting_reply for campaign in report.campaigns) if report is not None else 0
    if len(rows) != expected:
        raise InboundReplyError("Unreplied account details do not match the campaign counts. Upload the source files again.")
    headers = ["Channel", "Campaign", "Name", "Phone", "Email", "Reply Status",
               *(f"Source: {header}" + (f" ({occurrence + 1})" if occurrence else "") for header, occurrence in fields)]
    return headers, rows


def _agent_replied_rows(sms_report, viber_report, email_report) -> list[tuple]:
    """Keep the same account and campaign identity used for matching each channel."""
    rows = []
    if email_report is not None:
        rows.extend(("EMAIL", record.campaign, None, None, None, record.email)
                    for record in email_report.accounts if email_report.is_replied(record))
    for channel, report in (("SMS", sms_report), ("VIBER", viber_report)):
        if report is not None:
            rows.extend((channel, record.campaign, record.account, record.name, normalized_phone(record.phone), None)
                        for record in replied_records(report))
    return sorted(rows, key=lambda row: (normalized_campaign(row[1]), row[0], row[2] or row[4] or row[5]))


def build_client_accounts_workbook(report) -> bytes:
    """Export the full unique Client list and its agent touch status."""
    from openpyxl import Workbook

    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Client Accounts"
    headers = ("Reported Campaign", "Agent Touch", *report.message_logs.headers, "Placement Source",
               "Matched Database Phone", "Reply Status")
    sheet.append(headers)
    rows = []
    for (row, touched), person in zip(report.client_touches, report.people):
        placement_source = "Client file (unverified)"
        if row.campaign == PL_RECOVERY_CAMPAIGN:
            placement_source = PL_RECOVERY_CAMPAIGN
        elif row.placement_phone:
            placement_source = "Database phone"
        elif row.placement_issue:
            placement_source = row.placement_issue
        values = (row.source_values + (None,) * len(report.message_logs.headers))[:len(report.message_logs.headers)]
        replied = person.is_replied(report.agent_replied_source, normalized_campaign(row.campaign))
        rows.append((row.campaign, "Touched" if touched else "No touch", *values, placement_source,
                     row.placement_phone, "Replied" if replied else "Not replied"))
    full_text = append_report_detail_rows(sheet, rows)
    _format_detail_sheet(sheet, headers, header_row=1)
    fit_report_text(workbook, {sheet.title: full_text}, separate_text=True)
    output = BytesIO()
    workbook.save(output)
    workbook.close()
    return output.getvalue()


def _format_detail_sheet(sheet, headers, *, header_row: int) -> None:
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    for row in sheet:
        for cell in row:
            if isinstance(cell.value, str):
                cell.data_type = "s"
                cell.number_format = "@"
            cell.alignment = Alignment(vertical="top", wrap_text=True)
            if cell.row == header_row:
                cell.font = Font(bold=True)
                cell.fill = PatternFill("solid", fgColor="E2EAFB")
    for index, header in enumerate(headers, 1):
        key = header.casefold()
        sheet.column_dimensions[get_column_letter(index)].width = (
            INBOUND_MESSAGE_COLUMN_WIDTH if "body" in key or "content" in key else 26)
    sheet.freeze_panes = f"A{header_row + 1}"
    sheet.auto_filter.ref = f"A{header_row}:{get_column_letter(len(headers))}{sheet.max_row}"


def build_unmatched_workbook(sources: dict[str, EmailSource | ReplySource]) -> bytes:
    """Export the first original row per customer contact without a lookup match."""
    from openpyxl import Workbook

    workbook = Workbook()
    default = workbook.active
    detail_text = {}
    for channel, title in (("SMS", "SMS Unmatched"), ("VIBER", "Viber Unmatched"), ("EMAIL", "Email Unmatched")):
        source = sources.get(channel)
        if source is None or not source.unmatched_records:
            continue
        original_headers = source.headers[:-1]  # The final header was added by the lookup.
        if isinstance(source, EmailSource):
            contact_header = "Normalized Email"
            contacts = (row.email for row in source.unmatched_records)
        else:
            contact_header = "Normalized Phone"
            contacts = (normalized_phone(row.phone) for row in source.unmatched_records)
        sheet = workbook.create_sheet(title)
        headers = (contact_header, *original_headers)
        client_records = isinstance(source, ReplySource) and source.layout == "client"
        if client_records:
            headers += ("Phones Checked", "Placement Issue")
        sheet.append(headers)
        rows = []
        for contact, row in zip(contacts, source.unmatched_records):
            values = (row.source_values + (None,) * len(original_headers))[:len(original_headers)]
            output_row = (contact, *values)
            if client_records:
                output_row += (", ".join(row.lookup_phones), row.placement_issue)
            rows.append(output_row)
        detail_text[title] = append_report_detail_rows(sheet, rows)
        _format_detail_sheet(sheet, headers, header_row=1)
    if len(workbook.worksheets) > 1:
        workbook.remove(default)
    else:
        default.title = "Unmatched accounts"
        default.append(("No unmatched accounts",))
    fit_report_text(workbook, detail_text)
    output = BytesIO()
    workbook.save(output)
    workbook.close()
    return output.getvalue()


def build_summary_workbook(campaign: str, report_date: date, sent_to_ops: str,
                           viber_report=None, email_report=None, campaign_totals: dict | None = None,
                           sms_report=None, channel_statuses: dict | None = None, *, source_campaigns=(),
                           monthly_activity: bool = False) -> bytes:
    from openpyxl import Workbook
    from openpyxl.comments import Comment
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.workbook.properties import CalcProperties
    from openpyxl.utils import get_column_letter

    workbook = Workbook()
    workbook.calculation = CalcProperties(calcMode="auto", fullCalcOnLoad=True, forceFullCalc=True)
    sheet = workbook.active
    sheet.title = "Summary"
    for cell_range in ("A1:K1", "L1:L3", "M1:R2", "A2:A3", "B2:B3", "C2:H2", "I2:K2"):
        sheet.merge_cells(cell_range)
    labels = {
        "A1": report_heading(report_date, monthly_activity=monthly_activity),
        "L1": "SENT TO OPS", "M1": "AGENT WORKED", "A2": "CAMPAIGN", "B2": "ACTIVE TICKET",
        "C2": "DC WORKED", "I2": "UNIQUE RESULT",
        "C3": "EMAIL", "D3": "%", "E3": "SMS", "F3": "%", "G3": "VIBER", "H3": "%",
        "I3": "EMAIL REPLY", "J3": "SMS REPLY", "K3": "VIBER REPLY",
        "M3": "EMAIL", "N3": "%", "O3": "SMS", "P3": "%", "Q3": "VIBER", "R3": "%",
    }
    for address, value in labels.items():
        sheet[address] = value
    sheet["I3"].comment = Comment(
        "Unique customer accounts that replied by email, regardless of receiving mailbox or assigned agent. "
        "Repeated replies count once per customer email address within each campaign from DC Checking. "
        "Customer replies remain counted after an agent responds.",
        "INBOUND REPLY")
    month_agents = " or ".join(MONTHLY_AGENT_ALIASES)
    for reply_column, channel in (("J", "SMS"), ("K", "Viber")):
        creator_scope = (f" Monthly Viber includes rows with {month_agents} in Created By."
                         if channel == "Viber" and monthly_activity else "")
        sheet[f"{reply_column}3"].comment = Comment(
            f"Unique customer accounts that replied through {channel}, regardless of receiving inbox or assigned agent. "
            "Repeated replies count once per phone number within each campaign. "
            "Contacts found only in the agent-replies file are excluded." + creator_scope, "INBOUND REPLY")
    worked_definitions = (
        "Unique customers with a confirmed sent Email reply within the report's reply window.",
        "Unique customers in the agent-reply upload, or clients with a logged call in Agent Touch files.",
        "Unique customers with a confirmed Viber reply in the same campaign within the report's reply window.",
    ) if not monthly_activity else (
        f"Customers who emailed and had at least one sent Email History entry by {month_agents} in the report month.",
        f"Customers who replied and had at least one logged call or SMS reply by {month_agents} in the report month.",
        "Customers who replied and had at least one agent touch in the same campaign and report month. "
        f"Both rows must list {month_agents} in Created By.",
    )
    for (channel, count_column, percent_column), definition in zip(
        (("EMAIL", "M", "N"), ("SMS", "O", "P"), ("VIBER", "Q", "R")), worked_definitions,
    ):
        sheet[f"{count_column}3"].comment = Comment(definition, "INBOUND REPLY")
        sheet[f"{percent_column}3"].comment = Comment(
            f"{channel} AGENT WORKED divided by {channel} REPLY × 100.", "INBOUND REPLY")
    campaign_rows = summary_rows(campaign, report_date, sent_to_ops, viber_report, email_report, campaign_totals, sms_report,
                                 source_campaigns=source_campaigns, monthly_activity=monthly_activity)
    for row in campaign_rows:
        sheet.append(row)
    last_campaign_row = sheet.max_row
    overall = overall_blast_row(campaign_rows)
    sheet.append(overall)
    total_row = sheet.max_row
    edge = Side(style="thin", color="303744")
    for row in sheet:
        for cell in row:
            cell.border = Border(left=edge, right=edge, top=edge, bottom=edge)
            cell.font = Font(name="Arial", size=9, bold=cell.row <= 3 or cell.row == total_row, color="242831")
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            cell.fill = PatternFill("solid", fgColor="E2EAFB" if cell.row <= 3 else
                                    "E8F2EC" if cell.row == total_row else "FFFFFF")
            if isinstance(cell.value, str):
                cell.data_type = "s"
            if cell.row >= 4:
                cell.number_format = "0.00%" if cell.column - 1 in PERCENT_COLUMNS else "#,##0"
    sheet["B2"].comment = Comment(
        "GEO and RECO active accounts are counted from their OVERALL worksheets. Enter active totals for the remaining campaigns.",
        "INBOUND REPLY")
    total_ranges = []
    numbered_rows = enumerate(campaign_rows, start=4)
    for included, rows in groupby(numbered_rows, key=lambda item: _counts_toward_campaign_total(item[1][0])):
        if included:
            row_numbers = [number for number, _ in rows]
            total_ranges.append((row_numbers[0], row_numbers[-1]))
    total_columns = ("B", "C", "E", "G", "I", "J", "K", "M", "O", "Q")
    if total_ranges:
        for column in total_columns:
            values = ",".join(f"{column}{first}:{column}{last}" for first, last in total_ranges)
            sheet[f"{column}{total_row}"] = f'=IF(COUNT({values})=0,"",SUM({values}))'
    sheet[f"A{total_row}"].comment = Comment(
        "The totals exclude sblegal. Overall blast coverage uses total DC WORKED divided by total ACTIVE TICKET. "
        "Each channel's percentage stays blank until every included campaign has ACTIVE TICKET and that channel's blast count. "
        "Enter zero when a campaign has no blasts for that channel.", "INBOUND REPLY")
    for blast_column, percent_column, channel in (("C", "D", "Email"), ("E", "F", "SMS"), ("G", "H", "Viber")):
        sheet[f"{blast_column}3"].comment = Comment(f"Accounts blasted through {channel}.", "INBOUND REPLY")
        sheet[f"{percent_column}3"].comment = Comment(
            "Accounts blasted divided by ACTIVE TICKET × 100. Recalculates when the counts change. "
            "Stays blank when ACTIVE TICKET is blank or zero, or the blast count is blank.", "INBOUND REPLY")
        for row in range(4, last_campaign_row + 1):
            sheet[f"{percent_column}{row}"] = percentage_formula(f"{blast_column}{row}", f"$B{row}")
        if total_ranges:
            sheet[f"{percent_column}{total_row}"] = overall_blast_formula(total_ranges, blast_column)
    for reply_column, agent_column, percent_column in (("I", "M", "N"), ("J", "O", "P"), ("K", "Q", "R")):
        for row in range(4, last_campaign_row + 1):
            cell = sheet[f"{percent_column}{row}"]
            agent, replies = f"{agent_column}{row}", f"{reply_column}{row}"
            formula = percentage_formula(agent, replies)
            if cell.value == 0 and sheet[replies].value == 0:
                formula = f'=IF(AND(COUNT({agent},{replies})=2,{agent}=0,{replies}=0),0,{formula[1:]})'
            cell.value = formula
        sheet[f"{percent_column}{total_row}"] = percentage_formula(f"{agent_column}{total_row}", f"{reply_column}{total_row}")
    for column in range(1, 19):
        sheet.column_dimensions[get_column_letter(column)].width = 36 if column == 1 else 18 if column == 12 else 12
    for row in range(1, sheet.max_row + 1):
        sheet.row_dimensions[row].height = 20 if row <= 3 else 18
    sheet.freeze_panes = "C4"
    sheet.sheet_view.showGridLines = False
    sheet.sheet_properties.pageSetUpPr.fitToPage = True
    sheet.page_setup.orientation = "landscape"
    sheet.page_setup.fitToWidth = 1
    sheet.page_setup.fitToHeight = 0
    sheet.print_title_rows = "1:3"
    sheet.print_area = f"A1:R{sheet.max_row}"

    detail_text = {}
    for channel, title, report in (("SMS", "SMS Unreplied", sms_report),
                                    ("VIBER", "Viber Unreplied", viber_report),
                                    ("EMAIL", "Email Unreplied", email_report)):
        details = workbook.create_sheet(title)
        status = "Processed" if report is not None else (channel_statuses or {}).get(channel, "Not uploaded")
        if channel == "VIBER" and report is not None and not report.agent_activity_available:
            status = "Incomplete: upload Viber agent activity in Viber file 1"
            report = None
        if channel == "EMAIL" and report is not None:
            if not report.campaigns:
                status = "No eligible Email replies"
                if report.dc.sbf_rows_excluded:
                    status += f" ({report.dc.sbf_rows_excluded:,} SBF rows excluded)"
            elif report.history is None:
                status = "Incomplete: upload Email History in EMAIL file 1"
                report = None
        headers, rows = _channel_details(channel, report)
        details.append(["Source status", status])
        details.append(["Unreplied accounts", len(rows) if report is not None else None])
        details.append(headers)
        detail_text[title] = append_report_detail_rows(details, rows)
        _format_detail_sheet(details, headers, header_row=3)
        details["A1"].font = details["A2"].font = Font(bold=True)
        details.sheet_view.zoomScale = UNREPLIED_SHEET_ZOOM
        details.row_dimensions[3].height = UNREPLIED_HEADER_ROW_HEIGHT
    replied = workbook.create_sheet("Agent Replied")
    reply_headers = ("Channel", "Campaign", "Account No.", "Client Name", "Phone", "Email")
    replied.append(reply_headers)
    detail_text[replied.title] = append_report_detail_rows(
        replied, _agent_replied_rows(sms_report, viber_report, email_report),
    )
    _format_detail_sheet(replied, reply_headers, header_row=1)
    fit_report_text(workbook, detail_text, account_row_height=UNREPLIED_ACCOUNT_ROW_HEIGHT)
    output = BytesIO()
    workbook.save(output)
    workbook.close()
    formula_values = {}
    for row_number, values in enumerate((*campaign_rows, overall), start=4):
        for column in PERCENT_COLUMNS:
            if values[column] is not None:
                address = f"{get_column_letter(column + 1)}{row_number}"
                if sheet[address].data_type == "f":
                    formula_values[address] = values[column]
    for column in total_columns:
        cell = sheet[f"{column}{total_row}"]
        if overall[cell.column - 1] is not None:
            formula_values[cell.coordinate] = overall[cell.column - 1]
    return _cache_summary_formulas(output, formula_values)
