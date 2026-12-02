"""Prepare Email and Viber campaign files from selected PTP workbook sheets."""

from __future__ import annotations

from collections import Counter, defaultdict
from dataclasses import dataclass, field
from io import BytesIO
import re
from typing import Any

from openpyxl.utils import get_column_letter
from openpyxl.worksheet.cell_range import CellRange
from openpyxl.worksheet.table import TableColumn

from automation import (
    AutomationError, _identifier, _is_blank, _load, create_default_csv_template, normalize_header, source_column_positions,
)
from autostat import _account_precision_risk, account_number_text
from email_validation import validated_email
from exports import ExportFile, build_sheet_exports, export_filename, source_account_counts, validate_source_exports
from phone_validation import first_valid_phone


LOOKUP_HEADERS = ("Lookup Placement", "Lookup Database", "Lookup Area", "Lookup Status")
LOOKUP_STATUSES = (
    "Matched", "Not found", "Multiple placements", "Conflicting identifiers", "No usable identifier", "Missing placement",
)
IDENTIFIER_FIELDS = {"primary_key", "cardnumber"}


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


def _find_columns(sheet, *, database: bool) -> tuple[int, dict[str, int]] | None:
    for number, row in enumerate(sheet.iter_rows(max_row=50, values_only=True), 1):
        columns = source_column_positions(row)
        if IDENTIFIER_FIELDS.intersection(columns) and (not database or "level" in columns):
            return number, columns if database else {field: columns[field] for field in IDENTIFIER_FIELDS if field in columns}
    return None


def _identifier_text(cell) -> str:
    if cell.data_type in {"e", "f"} or isinstance(cell.value, bool) or _account_precision_risk(cell.value):
        return ""
    value = account_number_text(_identifier(cell.value, cell.number_format))
    if not value or value.casefold() in {"-", "n/a", "#n/a", "none", "null", "nan"}:
        return ""
    return value


def _source_identifiers(row, columns: dict[str, int]) -> dict[str, str]:
    return {field: _identifier_text(row[column]) for field, column in columns.items()}


def _placement_text(row, columns: dict[str, int], field: str) -> str:
    if field not in columns:
        return ""
    cell = row[columns[field]]
    return str(cell.value).strip() if cell.value is not None and cell.data_type != "e" else ""


def _database_accounts(data: bytes, label: str):
    try:
        workbook = _load(data, data_only=True)
    except AutomationError as error:
        raise AutomationError(f"{label} database: {error}") from error
    try:
        order = 0
        overall = [sheet for sheet in workbook.worksheets if normalize_header(sheet.title) == "overall"]
        other_sheets = [sheet for sheet in workbook.worksheets if sheet not in overall]
        for sheets in (overall, other_sheets):
            found_headers = False
            for sheet in sheets:
                header = _find_columns(sheet, database=True)
                if header is None:
                    continue
                found_headers = True
                header_row, columns = header
                id_columns = {field: columns[field] for field in IDENTIFIER_FIELDS if field in columns}
                for row in sheet.iter_rows(min_row=header_row + 1, max_col=max(columns.values()) + 1):
                    identifiers = _source_identifiers(row, id_columns)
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
                            label, _placement_text(row, columns, "level"), _placement_text(row, columns, "AREA"),
                        ), order, fields)
                        order += 1
            if found_headers:
                return
    finally:
        workbook.close()
    raise AutomationError(f"{label} database needs an account or card number column and a Placement or LEVEL column.")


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
    with_level = sorted((record for record in records if record.placement.level), key=lambda record: record.order)
    if not with_level:
        return sorted(records, key=lambda record: record.order), "Missing placement"
    return with_level, "Matched" if len({record.placement for record in with_level}) == 1 else "Multiple placements"


def _campaign_record(matches: list[DatabaseAccount], source_ids: dict[str, str]) -> dict[str, Any]:
    record = dict(matches[0].fields)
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


def _write_sheet(sheet, saved_values, by_account, by_card) -> tuple[dict[str, str | int], list[dict[str, Any]]]:
    header = _find_columns(sheet, database=False)
    if header is None:
        raise AutomationError(f'The selected sheet "{sheet.title}" needs an account or card number column.')
    header_row, columns = header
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

    totals_row = _extend_table(sheet, header_row, min(columns.values()) + 1, column_count, output_columns)
    counts = Counter(dict.fromkeys(LOOKUP_STATUSES, 0))
    records = []
    source_rows = sheet.iter_rows(min_row=header_row + 1, max_row=row_count, max_col=column_count)
    id_rows = saved_values.iter_rows(min_row=header_row + 1, max_row=row_count, max_col=max(columns.values()) + 1)
    for row_number, (source_row, ids) in enumerate(zip(source_rows, id_rows), header_row + 1):
        if row_number == totals_row or all(_is_blank(cell.value) for cell in source_row if cell.column not in output_columns):
            continue
        source_ids = _source_identifiers(ids, columns)
        account = source_ids.get("primary_key", "").casefold()
        card = source_ids.get("cardnumber", "").casefold()
        matches, status = _lookup(account, card, by_account, by_card)
        counts[status] += 1
        if status == "Matched":
            records.append(_campaign_record(matches, source_ids))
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
    return {"Worksheet": sheet.title, **counts}, records


def prepare_ptp_outputs(
    source: bytes, selected_sheets: tuple[str, ...], geo: bytes, reco: bytes,
) -> PTPResult:
    """Build separate campaigns per selected sheet and retain the lookup workbook for review."""
    by_account: dict[str, set[DatabaseAccount]] = defaultdict(set)
    by_card: dict[str, set[DatabaseAccount]] = defaultdict(set)
    for label, data in (("GEO", geo), ("RECO", reco)):
        for record in _database_accounts(data, label):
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
                counts, records = _write_sheet(workbook[name], saved_values[name], by_account, by_card)
                clean_name = re.sub(r"[^\w .-]+", "_", name).strip(" .") or "Sheet"
                base_name = export_filename(f"RECO PTP - {clean_name}", ".csv")
                if base_name.casefold() in used_names:
                    base_name = f"{base_name[:-4]} ({index}).csv"
                used_names.add(base_name.casefold())
                campaign = build_sheet_exports(
                    template, records, "", 1, base_name=base_name, label=name, template_extension=".csv", encoding="utf-8-sig",
                )
                validate_source_exports(campaign.files, source_account_counts(records), source_sheet=name)
                channel_counts = {file.channel: file.count for file in campaign.files}
                summary.append({
                    **counts, "Email rows": channel_counts.get("email", 0), "Viber rows": channel_counts.get("viber", 0),
                    "Matched without a valid contact": campaign.no_contact_rows_skipped,
                })
                files.extend(campaign.files)
        finally:
            saved_values.close()
        output = BytesIO()
        workbook.save(output)
        return PTPResult(files, summary, output.getvalue())
    finally:
        workbook.close()
