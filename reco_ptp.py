"""Prepare Email and Viber campaign files from selected PTP workbook sheets."""

from __future__ import annotations

from collections import Counter, defaultdict
from dataclasses import dataclass, field
from datetime import date, datetime, timedelta
from io import BytesIO
import re
from typing import Any

from openpyxl.utils import get_column_letter
from openpyxl.worksheet.cell_range import CellRange
from openpyxl.worksheet.table import TableColumn

from agent_availability import available_agents
from agent_cycle import cycle_agents, load_cycle
from automation import (
    PTP_DATE_HEADER, AutomationError, _identifier, _is_blank, _load, create_default_csv_template,
    normalize_header, normalize_product, source_column_positions,
)
from autostat import _account_precision_risk, account_number_text
from email_validation import validated_email
from export_config import GEO_AGENTS, NEW_ENDO_AGENT_CODES
from exports import (
    ExportFile, _level, _source_agent_code, build_sheet_exports, export_filename, new_endo_cms_assignment,
    source_account_counts,
    validate_source_exports,
)
from folder_output import MANILA_TIMEZONE
from inbound_reply import reply_day
from phone_validation import first_valid_phone


LOOKUP_HEADERS = ("Lookup Placement", "Lookup Database", "Lookup Area", "Lookup Status")
LOOKUP_STATUSES = (
    "Matched", "Not found", "Multiple placements", "Conflicting identifiers", "No usable identifier", "Missing placement",
)
IDENTIFIER_FIELDS = {"primary_key", "cardnumber"}
PTP_DATE_HEADERS = {"ptpdate", "promisedate", "promisedpaymentdate", "promisetopaydate"}
PTP_OUTPUT_VERSION = 14
PTP_PAST_DUE = "BP"
PTP_FOLLOW_UP = "FFUP"
MISSING_PTP_DATE = "Missing or invalid PTP Date"
UNASSIGNED_DESTINATION = "No designated output"
AFTER_PTP_WEEK = "PTP Date after this week"
CONFLICTING_WORKBOOK_AGENT_CODES = "Conflicting workbook agent codes"
EXCLUDED_PTP_STATUS = "Excluded RPS or REPTP"
PTP_STATUS_EXCLUSIONS = re.compile(r"(?<![a-z0-9])(?:RPS|REPTP)(?![a-z0-9])", re.IGNORECASE)
PTP_DESTINATIONS = ("PL Recovery", "L1", "L6", "R3", "MINDANAO")
AREA_DESTINATIONS = {"r3": "R3", "region3": "R3", "mindanao": "MINDANAO"}
LEVEL_DESTINATIONS = {**{f"level{number}": "L1" for number in range(1, 6)}, "level6": "L6"}
PTP_AGENT_CODE_OVERRIDES = {"spmadrid": "FRBALBIRAN"}
PTP_AGENT_NAMES = {
    **{code.casefold(): name for name, code in (*GEO_AGENTS, *NEW_ENDO_AGENT_CODES.items()) if code},
    "jjerguiza": "ERGUIZA, JOHN JOSHUA JIMENEZ",
}


@dataclass(frozen=True, order=True)
class Placement:
    database: str
    level: str
    area: str


@dataclass(frozen=True)
class DatabaseAccount:
    account: str
    card: str
    placement: Placement
    order: int
    fields: dict[str, Any] = field(compare=False)


@dataclass
class PTPResult:
    files: list[ExportFile]
    summary: list[dict[str, str | int]]
    placement_workbook: bytes


def ptp_week_end(today: date) -> date:
    """Return the inclusive Sunday cutoff for the current Manila week."""
    return today + timedelta(days=6 - today.weekday())


def ptp_agent_orders(today: date) -> dict[str, tuple[tuple[str, str], ...]]:
    geo = available_agents("geo_reco", today, GEO_AGENTS)
    available_codes = {code for _, code in geo}
    reco = tuple(agent for agent in cycle_agents(load_cycle(), today) if agent[1] in available_codes)
    return {"GEO": geo, "RECO": reco}


def _find_columns(sheet, *, database: bool) -> tuple[int, dict[str, int]] | None:
    for number, row in enumerate(sheet.iter_rows(max_row=50, values_only=True), 1):
        columns = source_column_positions(row)
        if not IDENTIFIER_FIELDS.intersection(columns):
            continue
        if database:
            if {"AREA", "level", "product"}.intersection(columns):
                if "cms_tagging" not in columns:
                    tag_columns = [index for index, value in enumerate(row) if normalize_header(value) == "chcode"]
                    if len(tag_columns) == 1:
                        columns["cms_tagging"] = tag_columns[0]
                return number, columns
        else:
            return number, {field: position for field, position in columns.items()
                            if field in IDENTIFIER_FIELDS or field in {"product", "FullName"}}
    return None


def _placement_sheets(workbook):
    overall = [sheet for sheet in workbook.worksheets if normalize_header(sheet.title) == "overall"]
    for sheets in (overall, [sheet for sheet in workbook.worksheets if sheet not in overall]):
        eligible = [(sheet, *header) for sheet in sheets if (header := _find_columns(sheet, database=True))]
        if eligible:
            return eligible
    return []


def placement_database_sheets(data: bytes) -> dict[str, tuple[str, ...]]:
    """Identify usable GEO and RECO lookup worksheets in a shared upload."""
    workbook = _load(data, data_only=True)
    try:
        groups: dict[str, list[str]] = defaultdict(list)
        for sheet, header_row, columns in _placement_sheets(workbook):
            area_column = columns.get("AREA")
            geo = area_column is not None and any(
                not _is_blank(area) for (area,) in sheet.iter_rows(
                    min_row=header_row + 1, min_col=area_column + 1, max_col=area_column + 1, values_only=True,
                )
            )
            groups["GEO" if geo else "RECO"].append(sheet.title)
        return {label: tuple(sheets) for label, sheets in groups.items()}
    finally:
        workbook.close()


def _identifier_text(cell) -> str:
    if cell.data_type in {"e", "f"} or isinstance(cell.value, bool) or _account_precision_risk(cell.value):
        return ""
    value = account_number_text(_identifier(cell.value, cell.number_format))
    if not value or value.casefold() in {"-", "n/a", "#n/a", "none", "null", "nan"}:
        return ""
    return value


def _source_identifiers(row, columns: dict[str, int]) -> dict[str, str]:
    return {field: _identifier_text(row[columns[field]]) for field in IDENTIFIER_FIELDS if field in columns}


def _cell_text(row, columns: dict[str, int], field: str) -> str:
    if field not in columns:
        return ""
    cell = row[columns[field]]
    return str(cell.value).strip() if cell.value is not None and cell.data_type != "e" else ""


def _workbook_agent_codes(row, review_columns: set[int], customer_name_column: int | None) -> set[str]:
    """Match complete cell values, preferring agent codes over agent names."""
    codes, name_codes = set(), set()
    for index, cell in enumerate(row):
        if index in review_columns or cell.data_type == "e" or not isinstance(cell.value, str):
            continue
        value = cell.value.strip()
        code = _source_agent_code(value)
        if not code:
            continue
        code = PTP_AGENT_CODE_OVERRIDES.get(normalize_header(code), code.upper())
        if code.casefold() not in PTP_AGENT_NAMES:
            continue
        value_key = normalize_header(value)
        if value_key == normalize_header(code) or value_key in PTP_AGENT_CODE_OVERRIDES:
            codes.add(code)
        elif index != customer_name_column:
            name_codes.add(code)
    return codes or name_codes


def _database_accounts(data: bytes, label: str, sheet_names: tuple[str, ...] | None = None):
    try:
        workbook = _load(data, data_only=True)
    except AutomationError as error:
        raise AutomationError(f"{label} database: {error}") from error
    try:
        order = 0
        eligible = [
            (sheet, header_row, columns)
            for sheet, header_row, columns in _placement_sheets(workbook)
            if sheet_names is None or sheet.title in sheet_names
        ]
        if not eligible:
            raise AutomationError(
                f"{label} database needs an account or card number column and an Area, Placement, Level, or Product column."
            )
        for sheet, header_row, columns in eligible:
            for row in sheet.iter_rows(min_row=header_row + 1, max_col=max(columns.values()) + 1):
                identifiers = _source_identifiers(row, columns)
                account = identifiers.get("primary_key", "").casefold()
                card = identifiers.get("cardnumber", "").casefold()
                if account or card:
                    fields = {
                        field: row[column].value for field, column in columns.items() if row[column].data_type != "e"
                    }
                    fields.update(identifiers)
                    if "indexoneuid" in columns:
                        fields["indexoneuid"] = _identifier_text(row[columns["indexoneuid"]])
                    yield DatabaseAccount(account, card, Placement(
                        label, _cell_text(row, columns, "level"), _cell_text(row, columns, "AREA"),
                    ), order, fields)
                    order += 1
    finally:
        workbook.close()


def _lookup(account: str, card: str, by_account, by_card) -> tuple[list[DatabaseAccount], str]:
    if not (account or card):
        return [], "No usable identifier"
    candidates = by_account.get(account, set()) | by_card.get(card, set())
    if not candidates:
        return [], "Not found"

    exact = {record for record in candidates if (record.account, record.card) == (account, card)} if account and card else set()
    compatible = {
        record for record in candidates
        if (not account or not record.account or record.account == account)
        and (not card or not record.card or record.card == card)
    }
    if not exact and compatible != candidates:
        return [], "Conflicting identifiers"

    records = exact or compatible
    if len({record.account for record in records if record.account}) > 1 or len({record.card for record in records if record.card}) > 1:
        return [], "Conflicting identifiers"
    with_placement = sorted((
        record for record in records
        if record.placement.level or record.placement.area or not _is_blank(record.fields.get("product"))
    ), key=lambda record: record.order)
    if not with_placement:
        return sorted(records, key=lambda record: record.order), "Missing placement"
    return with_placement, "Matched" if len({record.placement for record in with_placement}) == 1 else "Multiple placements"


def _output_destination(placement: Placement, product: Any) -> str | None:
    area = normalize_header(placement.area)
    if area:
        return AREA_DESTINATIONS.get(area)
    product_key = normalize_header(normalize_product(product))
    if product_key and product_key != "cards":
        return "PL Recovery"
    return LEVEL_DESTINATIONS.get(_level(placement.level))


def _matched_product(match: DatabaseAccount, source_product: Any) -> Any:
    product = match.fields.get("product")
    return source_product if _is_blank(product) else product


def _campaign_record(
    matches: list[DatabaseAccount], source_ids: dict[str, str], source_product: Any, source_tag: str,
) -> dict[str, Any]:
    record = dict(matches[0].fields)
    record["product"] = _matched_product(matches[0], source_product)
    record.pop("cms_tagging", None)
    if _is_blank(record.get("cms")):
        record.pop("cms", None)
    tag = source_tag or next(
        (str(value).strip() for match in matches if not _is_blank(value := match.fields.get("cms_tagging"))), "",
    )
    code = _source_agent_code(tag)
    reassigned_code = PTP_AGENT_CODE_OVERRIDES.get(normalize_header(code))
    if "cms" in record and not (source_tag or reassigned_code):
        _, cms_code = new_endo_cms_assignment(record["cms"])
        cms_code = cms_code or _source_agent_code(record["cms"])
        reassigned_code = PTP_AGENT_CODE_OVERRIDES.get(normalize_header(cms_code))
    if tag or reassigned_code:
        record["cms_tagging"] = reassigned_code or tag
        if source_tag or reassigned_code:
            record.pop("cms", None)
            record["cms_agent_name"] = PTP_AGENT_NAMES.get((reassigned_code or code or "").casefold())
    for field in IDENTIFIER_FIELDS:
        record[field] = source_ids.get(field) or next((match.fields[field] for match in matches if match.fields.get(field)), None)
    for field, validate in (("email", validated_email), ("phone", first_valid_phone)):
        record[field] = next((contact for match in matches if (contact := validate(match.fields.get(field)))), None)
    return record


def _extend_filter(auto_filter, header_row: int, old_width: int, new_width: int) -> None:
    if auto_filter is None or not auto_filter.ref:
        return
    area = CellRange(auto_filter.ref)
    if area.min_row == header_row and area.max_col == old_width:
        area.max_col = new_width
        auto_filter.ref = area.coord


def _extend_table(sheet, header_row: int, account_column: int, old_width: int, output_columns: list[int]) -> int | None:
    new_width = max(old_width, *output_columns)
    _extend_filter(sheet.auto_filter, header_row, old_width, new_width)
    for table in sheet.tables.values():
        area = CellRange(table.ref)
        if area.min_row != header_row or area.max_col != old_width or not area.min_col <= account_column <= old_width:
            continue
        new_headers = [label for label, column in zip(LOOKUP_HEADERS, output_columns) if column > old_width]
        next_id = max(column.id for column in table.tableColumns) + 1
        table.tableColumns.extend(TableColumn(id=number, name=label) for number, label in enumerate(new_headers, next_id))
        area.max_col = new_width
        table.ref = area.coord
        _extend_filter(table.autoFilter, header_row, old_width, new_width)
        return area.max_row if table.totalsRowCount or table.totalsRowShown else None
    return None


def _write_sheet(sheet, saved_values, by_account, by_card, today: date, *, include_ptp_date: bool) -> tuple[
    dict[str, str | int], dict[tuple[str, str], list[dict[str, Any]]],
]:
    header = _find_columns(sheet, database=False)
    if header is None:
        raise AutomationError(f'The selected sheet "{sheet.title}" needs an account or card number column.')
    header_row, columns = header
    status_columns = [cell.column - 1 for cell in sheet[header_row] if normalize_header(cell.value) == "statuscode"]
    promise_columns = [
        cell.column - 1 for cell in sheet[header_row] if normalize_header(cell.value) in PTP_DATE_HEADERS
    ] if include_ptp_date else []
    if len(promise_columns) > 1:
        raise AutomationError(f'The selected sheet "{sheet.title}" has more than one PTP date column.')
    promise_column = promise_columns[0] if promise_columns else None
    row_count = sheet.max_row
    column_count = sheet.max_column
    existing = {cell.value: cell.column for cell in sheet[header_row] if cell.value in LOOKUP_HEADERS}
    output_columns = []
    for label in LOOKUP_HEADERS:
        if label in existing:
            column = existing[label]
        else:
            column = sheet.max_column + 1
            sheet.cell(header_row, column, label)
            sheet.column_dimensions[get_column_letter(column)].width = 23
        output_columns.append(column)

    first_identifier = min(columns[field] for field in IDENTIFIER_FIELDS if field in columns)
    totals_row = _extend_table(sheet, header_row, first_identifier + 1, column_count, output_columns)
    review_columns = {column - 1 for column in output_columns}
    counts = Counter(dict.fromkeys(
        (*LOOKUP_STATUSES, MISSING_PTP_DATE, UNASSIGNED_DESTINATION, AFTER_PTP_WEEK, CONFLICTING_WORKBOOK_AGENT_CODES,
         EXCLUDED_PTP_STATUS), 0,
    ))
    week_end = ptp_week_end(today)
    groups: dict[tuple[str, str], list[dict[str, Any]]] = {
        (date_group, destination): [] for date_group in ("", PTP_PAST_DUE, PTP_FOLLOW_UP) for destination in PTP_DESTINATIONS
    }
    source_rows = sheet.iter_rows(min_row=header_row + 1, max_row=row_count, max_col=column_count)
    saved_rows = saved_values.iter_rows(min_row=header_row + 1, max_row=row_count, max_col=column_count)
    for row_number, (source_row, saved_row) in enumerate(zip(source_rows, saved_rows), header_row + 1):
        if row_number == totals_row or all(_is_blank(cell.value) for cell in source_row if cell.column not in output_columns):
            continue
        if any(PTP_STATUS_EXCLUSIONS.search(str(saved_row[column].value or "")) for column in status_columns):
            counts[EXCLUDED_PTP_STATUS] += 1
            for column in output_columns[:-1]:
                sheet.cell(row_number, column).value = None
            sheet.cell(row_number, output_columns[-1], EXCLUDED_PTP_STATUS)
            continue
        source_ids = _source_identifiers(saved_row, columns)
        account = source_ids.get("primary_key", "").casefold()
        card = source_ids.get("cardnumber", "").casefold()
        matches, status = _lookup(account, card, by_account, by_card)
        product_cell = saved_row[columns["product"]] if "product" in columns else None
        source_product = product_cell.value if product_cell is not None and product_cell.data_type != "e" else None
        destination = None
        if status == "Matched":
            destinations = {_output_destination(match.placement, _matched_product(match, source_product)) for match in matches}
            if len(destinations) == 1:
                destination = destinations.pop()
            else:
                status = "Multiple placements"
        counts[status] += 1
        if status == "Matched":
            promise_date = reply_day(saved_row[promise_column].value, day_first=True) if promise_column is not None else None
            if promise_date is None and include_ptp_date:
                counts[MISSING_PTP_DATE] += 1
                status = MISSING_PTP_DATE
            elif destination is None:
                counts[UNASSIGNED_DESTINATION] += 1
                status = UNASSIGNED_DESTINATION
            elif promise_date is not None and promise_date > week_end:
                counts[AFTER_PTP_WEEK] += 1
                status = AFTER_PTP_WEEK
            else:
                source_codes = _workbook_agent_codes(saved_row, review_columns, columns.get("FullName"))
                if len(source_codes) > 1:
                    counts[CONFLICTING_WORKBOOK_AGENT_CODES] += 1
                source_tag = next(iter(source_codes)) if len(source_codes) == 1 else ""
                record = _campaign_record(matches, source_ids, source_product, source_tag)
                date_group = ""
                if promise_date is not None:
                    record[PTP_DATE_HEADER] = promise_date
                    date_group = PTP_PAST_DUE if promise_date < today else PTP_FOLLOW_UP
                groups[date_group, destination].append(record)
        placements = sorted({match.placement for match in matches})
        levels = [match.level for match in placements] if len(placements) == 1 else [
            f"{match.database}: {match.level}" for match in placements if match.level
        ]
        values = (
            " | ".join(dict.fromkeys(levels)),
            " | ".join(dict.fromkeys(match.database for match in placements)),
            " | ".join(dict.fromkeys(match.area for match in placements if match.area)),
            status,
        )
        for column, value in zip(output_columns, values):
            cell = sheet.cell(row_number, column)
            cell.value = value or None
            if value:
                cell.data_type = "s"
    return {
        "Worksheet": sheet.title, **counts,
        f"{PTP_PAST_DUE} matched": sum(len(groups[PTP_PAST_DUE, destination]) for destination in PTP_DESTINATIONS),
        f"{PTP_FOLLOW_UP} matched": sum(len(groups[PTP_FOLLOW_UP, destination]) for destination in PTP_DESTINATIONS),
    }, groups


def prepare_ptp_outputs(
    source: bytes, selected_sheets: tuple[str, ...], geo: bytes, reco: bytes,
    *, database_sheets: dict[str, tuple[str, ...]] | None = None, today: date | None = None,
    agent_orders: dict[str, tuple[tuple[str, str], ...]] | None = None,
) -> PTPResult:
    """Build campaigns by worksheet, promise date group, and matched destination."""
    today = today if today is not None else datetime.now(MANILA_TIMEZONE).date()
    if agent_orders is None:
        agent_orders = ptp_agent_orders(today)
    by_account: dict[str, set[DatabaseAccount]] = defaultdict(set)
    by_card: dict[str, set[DatabaseAccount]] = defaultdict(set)
    for label, data in (("GEO", geo), ("RECO", reco)):
        sheet_names = database_sheets[label] if database_sheets is not None else None
        for record in _database_accounts(data, label, sheet_names):
            if record.account:
                by_account[record.account].add(record)
            if record.card:
                by_card[record.card].add(record)

    workbook = _load(source, read_only=False)
    try:
        saved_values = _load(source, data_only=True)
        files, summary, used_names = [], [], set()
        template = create_default_csv_template()
        try:
            for index, name in enumerate(selected_sheets, 1):
                include_ptp_date = normalize_header(name) != "paid"
                counts, groups = _write_sheet(
                    workbook[name], saved_values[name], by_account, by_card, today, include_ptp_date=include_ptp_date,
                )
                clean_name = re.sub(r"[^\w .-]+", "_", name).strip(" .") or "Sheet"
                channel_counts = Counter()
                no_contact = 0
                for (date_group, destination), records in groups.items():
                    if not records:
                        continue
                    output_name = " - ".join(part for part in (clean_name, date_group, destination) if part)
                    base_name = export_filename(f"RECO PTP - {output_name}", ".csv")
                    if base_name.casefold() in used_names:
                        base_name = f"{base_name[:-4]} ({index}).csv"
                    used_names.add(base_name.casefold())
                    campaign = build_sheet_exports(
                        template, records, "", 1, base_name=base_name, label=output_name,
                        template_extension=".csv", encoding="utf-8-sig",
                        agents=agent_orders["GEO" if destination in AREA_DESTINATIONS.values() else "RECO"],
                    )
                    validate_source_exports(campaign.files, source_account_counts(records), source_sheet=name)
                    channel_counts.update({file.channel: file.count for file in campaign.files})
                    no_contact += campaign.no_contact_rows_skipped
                    files.extend(campaign.files)
                summary.append({
                    **counts, "Email rows": channel_counts["email"], "Viber rows": channel_counts["viber"],
                    "Matched without a valid contact": no_contact,
                })
        finally:
            saved_values.close()
        output = BytesIO()
        workbook.save(output)
        return PTPResult(files, summary, output.getvalue())
    finally:
        workbook.close()
