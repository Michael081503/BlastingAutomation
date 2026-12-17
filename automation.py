"""Read a selected source sheet and fill a fresh copy of a spreadsheet template."""

from __future__ import annotations

import csv
import re
import unicodedata
from copy import copy
from dataclasses import dataclass
from datetime import date, datetime
from decimal import Decimal, InvalidOperation
from io import BytesIO, StringIO
from pathlib import Path
from typing import Any
from zipfile import BadZipFile

from openpyxl import Workbook, load_workbook
from openpyxl.cell import WriteOnlyCell
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.utils.cell import range_boundaries
from openpyxl.utils.exceptions import InvalidFileException

from email_validation import validated_email
from phone_validation import PHONE_NORMALIZATION_VERSION, first_valid_phone


FIELD_MAPPING = {
    "debtor_email": "email",
    "OLD I.C": "indexoneuid",
    "Account no.": "primary_key",
    "financing/Card no.": "cardnumber",
    "Name": "FullName",
    "endo date": "endodate",
    "level": "level",
    "product": "product",
    "OB (Masterlist)": "OB",
    "phone_1": "phone",
    "Christmas Amnesty": "ChristmasAmnesty",
}
OPTIONAL_FIELD_MAPPING = {"Area": "AREA", "CMS": "cms", "CMS TAGGING": "cms_tagging"}
CMS_TAGGINGS_HEADER = "CMS Taggings"
CAMPAIGN_SOURCE_UID_HEADER = "index_one_uid"
SOURCE_ID_HEADERS = (CAMPAIGN_SOURCE_UID_HEADER, "index_one_id", "indexonuid")
SOURCE_ALIASES = {
    "debtor_email": ("email", "email address", "e-mail address", "email 1", "debtor email address", "email id", "EMAIL ADD"),
    "OLD I.C": SOURCE_ID_HEADERS,
    "Account no.": ("account", "account number", "acct no", "acct number", "Account Code", "ACCOUNT NUMBER / LONG PN #"),
    "financing/Card no.": ("card_no", "cardbnumber", "Card Number/ Short PN"),
    "Name": ("Customer Name",),
    "endo date": ("assign_date", "Assignment Date"),
    "level": ("placement", "Assignment Scheme"),
    "product": ("Product Type", "Promo"),
    "OB (Masterlist)": ("OB",),
    "phone_1": ("phone number", "phone no", "mobile", "mobile number", "mobile no", "contact number", "contact no", "cellphone", "cellphone number"),
    "Area": ("Region",),
    "CMS TAGGING": ("TAGGING", "TAG TO"),
}
MAPPING_VERSION = 15
ASSIGNMENT_SCHEME_VERSION = 1
NEW_ENDO_SOURCE_VERSION = 1
TAG_TO_CHCODE_VERSION = 1
PRODUCT_NORMALIZATION_VERSION = 1
WORKBOOK_READER_VERSION = 3
SOURCE_SHEET_SELECTION_VERSION = 1
OB_SORT_VERSION = 1
RECO_DOCLASS_WRITER_VERSION = 1
AUTOSTAT_COLUMN_FORMAT_VERSION = 1
ACTIVITY_TEXT_COLUMNS_VERSION = 1
TARGET_HEADERS = tuple(FIELD_MAPPING.values())
DERIVED_TEMPLATE_HEADERS = ("doclass",)
ASSIGNMENT_TEMPLATE_HEADERS = ("Monthly", "Terms")
PTP_DATE_HEADER = "PTPDate"
PTP_OB_EXCEL_FORMAT = "[$-409]mmmm d, yyyy"
GEO_DOCLASS_BY_AREA = {
    "mindanao": "SBC GEO Mindanao",
    "r3": "SBC GEO R3",
    "region3": "SBC GEO R3",
}
# Keep the full campaign layout separate from the fields required for mapping.
DEFAULT_TEMPLATE_HEADERS = (
    "email", "primary_key", "indexoneuid", "Terms", "FullName", "phone", "OB",
    "Monthly", "CHCode", "doclass", "Level", "Promo", "EndoDate", "AREA",
    "ChristmasAmnesty", "NewEndo",
)
CSV_OUTPUT_ENCODINGS = {
    "CSV (Comma delimited)": "cp1252",
    "CSV UTF-8 (Comma delimited)": "utf-8-sig",
}
IDENTIFIER_FIELDS = frozenset({"indexoneuid", "primary_key", "cardnumber", "phone"})
XLSX_MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"


class AutomationError(ValueError):
    """An actionable input problem that can be displayed in the app."""


@dataclass(frozen=True)
class SheetInfo:
    name: str
    header_row: int
    matched_fields: int
    has_area: bool = False
    available_fields: tuple[str, ...] = ()
    headers: tuple[str, ...] = ()


@dataclass
class MappedData:
    records: list[dict[str, Any]]
    source_rows: list[int]
    blank_rows_skipped: int = 0
    no_contact_rows_skipped: int = 0
    invalid_email_rows: int = 0
    valid_email_rows: int = 0
    missing_email_rows: int = 0


def normalize_header(value: Any) -> str:
    """Match headers despite capitalization, extra whitespace, and punctuation."""
    text = unicodedata.normalize("NFKC", str(value or "")).casefold()
    return "".join(character for character in text if character.isalnum())


def uses_campaign_headers(headers: list[Any] | tuple[str, ...]) -> bool:
    """Distinguish the renamed account Terms column from legacy agent Terms."""
    return any(normalize_header(header) in {"chcode", "promo"} for header in headers)


def campaign_output_headers(headers: list[Any] | tuple[str, ...]) -> list[Any]:
    """Rename campaign labels once, retaining their positions and data mappings."""
    renamed = uses_campaign_headers(headers)
    replacements = {"cardnumber": "Terms", "cardbnumber": "Terms", "product": "Promo"}
    if not renamed:
        replacements["terms"] = "CHCode"
    return [replacements.get(normalize_header(header), header) for header in headers]


def _template_aliases(target: str, *, renamed: bool) -> set[str]:
    if target == "cardnumber":
        return {"cardnumber", "cardbnumber", "terms"} if renamed else {"cardnumber", "cardbnumber"}
    if target == "Terms":
        return {"chcode"} if renamed else {"terms"}
    if target == "product":
        return {"product", "promo"}
    if target == "indexoneuid":
        return {normalize_header(label) for label in SOURCE_ID_HEADERS}
    return {normalize_header(target)}


def normalize_product(value: Any) -> Any:
    """Convert the MC product code to CARDS before campaign routing."""
    return "CARDS" if isinstance(value, str) and value.strip().casefold() == "mc" else value


def assignment_scheme_level(value: Any) -> Any:
    """Extract an unambiguous level from labels such as Recovery (L1 Unsecured)."""
    if not isinstance(value, str):
        return value
    levels = {int(level) for level in re.findall(r"\b(?:level|l)\s*(\d+)(?![\w.])", value, re.IGNORECASE)}
    return f"Level {next(iter(levels))}" if len(levels) == 1 else value


def ob_sort_key(value: Any) -> tuple[bool, Decimal]:
    """Compare OB amounts numerically; reverse sorting puts missing amounts last."""
    if value is not None and not isinstance(value, bool):
        text = re.sub(r"^(?:PHP|₱)\s*", "", str(value).strip(), flags=re.IGNORECASE)
        if text.startswith("(") and text.endswith(")"):
            text = "-" + text[1:-1].strip()
        try:
            amount = Decimal(text.replace(",", ""))
            if amount.is_finite():
                return True, amount
        except InvalidOperation:
            pass
    return False, Decimal(0)


def geo_doclass(area: Any) -> str | None:
    """Derive the GEO campaign class from the account's source Area."""
    return GEO_DOCLASS_BY_AREA.get(normalize_header(area))


def _source_aliases(source: str, normalized_headers: list[str] | tuple[str, ...] = ()) -> set[str]:
    if source == "CMS" and (taggings_header := normalize_header(CMS_TAGGINGS_HEADER)) in normalized_headers:
        return {taggings_header}
    if source == "CMS TAGGING" and "tagto" in normalized_headers:
        return {"tagto"}
    target = {**FIELD_MAPPING, **OPTIONAL_FIELD_MAPPING}.get(source, source)
    return {normalize_header(label) for label in (source, target, *SOURCE_ALIASES.get(source, ()))}


def source_column_positions(headers: list[Any] | tuple[str, ...]) -> dict[str, int]:
    """Find unambiguous defaults for the source-column mapping controls."""
    labels = [normalize_header(value) for value in headers]
    renamed = uses_campaign_headers(headers)
    positions = {}
    for source, target in {**FIELD_MAPPING, **OPTIONAL_FIELD_MAPPING}.items():
        aliases = _source_aliases(source, labels)
        if renamed and target == "cardnumber":
            aliases.add("terms")
        matches = [index for index, label in enumerate(labels) if label in aliases]
        if len(matches) == 1:
            positions[target] = matches[0]
    return positions


def _load(data: bytes, *, read_only: bool = True, data_only: bool = False):
    if not data:
        raise AutomationError("The workbook is empty. Upload an .xlsx file.")
    try:
        workbook = load_workbook(BytesIO(data), read_only=read_only, data_only=data_only)
        if read_only:
            for sheet in workbook.worksheets:
                sheet.reset_dimensions()
        return workbook
    except (BadZipFile, InvalidFileException, KeyError, OSError, ValueError) as exc:
        raise AutomationError(
            "This file could not be read as an Excel workbook. "
            "Open it in Excel and save an unencrypted .xlsx copy."
        ) from exc


def _check_header_row(row: int) -> None:
    if not isinstance(row, int) or row < 1 or row >= 1_048_576:
        raise AutomationError("The header row must be between 1 and 1,048,575.")


def _header_groups(template: bool) -> list[set[str]]:
    if template:
        return [_template_aliases(header, renamed=False) | _template_aliases(header, renamed=True)
                for header in TARGET_HEADERS]
    return [_source_aliases(source) for source in FIELD_MAPPING]


def _detect_header(sheet, *, template: bool = False) -> tuple[int, int]:
    groups = _header_groups(template)
    best_row, best_score = 1, 0
    for row_number, row in enumerate(
        sheet.iter_rows(max_row=min(sheet.max_row or 50, 50), values_only=True), 1
    ):
        labels = {normalize_header(value) for value in row if value is not None}
        score = sum(bool(labels & group) for group in groups)
        if score > best_score:
            best_row, best_score = row_number, score
        if score == len(groups):
            break
    return best_row, best_score


def _sheet_info(sheet, *, template: bool = False, header_row: int | None = None) -> SheetInfo:
    if header_row is None:
        header_row, matched_fields = _detect_header(sheet, template=template)
    else:
        labels = {normalize_header(value) for value in _headers(sheet, header_row)}
        matched_fields = sum(bool(labels & group) for group in _header_groups(template))
    headers = tuple("" if value is None else str(value) for value in _headers(sheet, header_row))
    available = tuple(source_column_positions(headers))
    return SheetInfo(sheet.title, header_row, matched_fields, "AREA" in available, available, headers)


def inspect_source_sheet(data: bytes, sheet_name: str, header_row: int) -> SheetInfo:
    """Check the available source fields after a manual header-row change."""
    workbook = _load(data)
    try:
        return _sheet_info(_worksheet(workbook, sheet_name), header_row=header_row)
    finally:
        workbook.close()


def preview_source_rows(data: bytes, sheet_name: str, header_row: int) -> list[tuple[Any, ...]]:
    """Show a few saved source values before mapping or validating contacts."""
    _check_header_row(header_row)
    workbook = _load(data, data_only=True)
    try:
        return list(_worksheet(workbook, sheet_name).iter_rows(
            min_row=header_row + 1, max_row=min(header_row + 5, 1_048_576), values_only=True,
        ))
    finally:
        workbook.close()


def inspect_workbook(data: bytes, *, template: bool = False) -> list[SheetInfo]:
    """Find likely header rows without loading all the worksheet data into memory."""
    workbook = _load(data)
    try:
        return [_sheet_info(sheet, template=template) for sheet in workbook.worksheets]
    finally:
        workbook.close()


def default_source_sheet(sheets: list[SheetInfo]) -> str:
    if not sheets:
        raise AutomationError("The source workbook has no worksheets.")
    usable = [sheet for sheet in sheets
              if {"email", "phone"}.intersection(sheet.available_fields)
              and {"primary_key", "cardnumber"}.intersection(sheet.available_fields)]
    candidates = usable or sheets
    return next(
        (sheet.name for sheet in candidates if normalize_header(sheet.name) == "negative"),
        max(candidates, key=lambda sheet: sheet.matched_fields).name,
    )


def _worksheet(workbook, name: str):
    if name not in workbook.sheetnames:
        raise AutomationError(f'The worksheet "{name}" was not found.')
    return workbook[name]


def _headers(sheet, row: int) -> list[Any]:
    _check_header_row(row)
    return list(next(sheet.iter_rows(min_row=row, max_row=row, values_only=True), ()))


def _column_lookup(
    headers: list[Any], *, template: bool = False, allow_missing: bool = False,
    source_columns: dict[str, int | None] | None = None,
) -> dict[str, int]:
    """Resolve required fields by column position; reject ambiguous headers."""
    normalized = [normalize_header(value) for value in headers]
    renamed = uses_campaign_headers(headers)
    positions = {}
    missing = []
    fields = {**FIELD_MAPPING, **OPTIONAL_FIELD_MAPPING}
    if template:
        fields.update((header, header) for header in (*DERIVED_TEMPLATE_HEADERS, *ASSIGNMENT_TEMPLATE_HEADERS, PTP_DATE_HEADER))
    elif source_columns is not None and set(source_columns) - set(fields.values()):
        raise AutomationError("The source-column mapping contains an unknown template field.")
    for source, target in fields.items():
        if not template and target == "cms_tagging" and "cms" in positions:
            continue
        if not template and source_columns is not None and target in source_columns:
            column = source_columns[target]
            if column is None:
                if source in FIELD_MAPPING:
                    missing.append(source)
                continue
            if type(column) is not int or not 0 <= column < len(headers):
                raise AutomationError(f'Choose an existing source column for "{target}".')
            positions[target] = column
            continue
        aliases = _template_aliases(target, renamed=renamed) if template else _source_aliases(source, normalized)
        if not template and target == "cardnumber" and renamed:
            aliases.add("terms")
        matches = [index for index, value in enumerate(normalized) if value in aliases]
        label = target if template else source
        if not matches and source in FIELD_MAPPING:
            missing.append(label)
        elif len(matches) > 1:
            raise AutomationError(
                f'Duplicate or ambiguous header "{label}". '
                "Give that column a unique header before processing."
            )
        elif matches:
            positions[target] = matches[0]
    if missing and (template or not allow_missing):
        kind = "Template" if template else "Source"
        raise AutomationError(
            f"{kind} headers are missing: {', '.join(missing)}. "
            "Check the selected sheet and header row."
        )
    return positions


def template_column_positions(headers: list[str]) -> dict[str, int]:
    """Resolve both legacy and renamed campaign layouts to internal record fields."""
    return _column_lookup(headers, template=True)


def _is_blank(value: Any) -> bool:
    return value is None or (isinstance(value, str) and not value.strip())


def has_contact_value(value: Any) -> bool:
    return not _is_blank(value)


def has_contact_details(record: dict[str, Any]) -> bool:
    """Keep accounts with a valid email address or a usable ten-digit mobile."""
    return validated_email(record.get("email")) is not None or first_valid_phone(record.get("phone")) is not None


def _identifier(value: Any, number_format: str) -> str | None:
    if _is_blank(value):
        return None
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        text = str(int(value)) if float(value).is_integer() else str(value)
        # Excel may store 123 with a display mask of 000000. Retain 000123.
        mask = number_format.split(";")[0].strip()
        if re.fullmatch(r"0+", mask) and float(value).is_integer() and value >= 0:
            text = text.zfill(len(mask))
        return text
    return str(value).strip()


def _formula_has_no_saved_value(formula_cell, cached_cell) -> bool:
    # openpyxl reads Excel's empty string result as None with the raw type 'str'.
    return formula_cell.data_type == "f" and cached_cell.value is None and cached_cell.data_type != "str"


def read_overall_account_uids(data: bytes) -> tuple[list[dict[str, Any]], bool, int] | None:
    """Read account IDs and placement fields from a database's OVERALL sheet."""
    workbook = _load(data, data_only=True)
    try:
        sheet = next((item for item in workbook.worksheets if normalize_header(item.title) == "overall"), None)
        if sheet is None:
            return None
        header_row, _ = _detect_header(sheet)
        positions = source_column_positions(_headers(sheet, header_row))
        if "indexoneuid" not in positions:
            return None
        uid_column = positions["indexoneuid"]
        account_columns = [positions[field] for field in ("primary_key", "cardnumber") if field in positions]
        placement_columns = {field: positions[field] for field in ("product", "level", "AREA", "ChristmasAmnesty")
                             if field in positions}
        max_column = max([uid_column, *account_columns, *placement_columns.values()]) + 1
        records, missing_ids = [], 0
        for row_number, row in enumerate(sheet.iter_rows(min_row=header_row + 1, max_col=max_column), header_row + 1):
            cell = row[uid_column]
            uid = None if cell.data_type == "e" else _identifier(cell.value, cell.number_format)
            if uid is None:
                missing_ids += cell.data_type == "e" or any(not _is_blank(row[column].value) for column in account_columns)
                continue
            record = {"indexoneuid": uid}
            for field, column in placement_columns.items():
                cell = row[column]
                if cell.data_type == "e":
                    raise AutomationError(f"{sheet.title}, row {row_number}, {field}: fix Excel error {cell.value}.")
                record[field] = cell.value
            records.append(record)
        return records, "AREA" in positions, missing_ids
    finally:
        workbook.close()


def read_source(
    data: bytes, sheet_name: str, header_row: int, *, allow_missing: bool = False,
    source_columns: dict[str, int | None] | None = None,
) -> MappedData:
    """Read all mapped values, including hidden/filtered rows, in source order."""
    _check_header_row(header_row)
    formulas = _load(data)
    cached = None
    try:
        source = _worksheet(formulas, sheet_name)
        headers = _headers(source, header_row)
        positions = _column_lookup(headers, allow_missing=allow_missing, source_columns=source_columns)
        level_column = positions.get("level")
        assignment_scheme = level_column is not None and normalize_header(headers[level_column]) == "assignmentscheme"
        contact_columns = {positions[target] for target in ("email", "phone") if target in positions}
        account_columns = {positions[target] for target in ("primary_key", "cardnumber", "indexoneuid") if target in positions}
        if contact_columns & account_columns:
            raise AutomationError("Choose separate source columns for account identifiers and contact details.")
        if allow_missing:
            if not {"email", "phone"}.intersection(positions):
                raise AutomationError("No email or phone column was found. Check the source sheet and header row.")
            if not {"primary_key", "cardnumber"}.intersection(positions):
                raise AutomationError("No account-number column was found. Use Account no., primary_key, or cardnumber as its header.")
        cached = _load(data, data_only=True)
        values = _worksheet(cached, sheet_name)
        result = MappedData([], [])
        max_column = max(positions.values()) + 1
        source_iterator = source.iter_rows(min_row=header_row + 1, max_col=max_column)
        value_iterator = values.iter_rows(min_row=header_row + 1, max_col=max_column)
        for row_number, (source_row, value_row) in enumerate(
            zip(source_iterator, value_iterator), header_row + 1
        ):
            record = dict.fromkeys(TARGET_HEADERS)
            invalid_email = False
            for target, column in positions.items():
                original, cell = source_row[column], value_row[column]
                value = cell.value
                if _formula_has_no_saved_value(original, cell):
                    raise AutomationError(
                        f'{sheet_name}, row {row_number}, {target}: a formula has no saved value. '
                        "Open the source in Excel, recalculate and save it, then upload it again."
                    )
                if cell.data_type == "e":
                    raise AutomationError(
                        f'{sheet_name}, row {row_number}, {target}: Excel error {value}. '
                        "Fix that source cell before processing."
                    )
                if target == "phone":
                    value = first_valid_phone(value)
                elif target in IDENTIFIER_FIELDS or target == "cms":
                    value = _identifier(value, cell.number_format)
                elif target == "email":
                    email = validated_email(value)
                    if not _is_blank(value) and email is None:
                        invalid_email = True
                        result.invalid_email_rows += 1
                    value = email
                elif _is_blank(value):
                    value = None
                if target == "product":
                    value = normalize_product(value)
                if target == "level" and assignment_scheme:
                    value = assignment_scheme_level(value)
                if target == "ChristmasAmnesty":
                    value = "QUALIFIED" if normalize_header(value) == "qualified" else None
                record[target] = value
            if not invalid_email and all(_is_blank(value) for value in record.values()):
                result.blank_rows_skipped += 1
                continue
            if record.get("email") is not None:
                result.valid_email_rows += 1
            elif not invalid_email:
                result.missing_email_rows += 1
            if not has_contact_details(record):
                result.no_contact_rows_skipped += 1
                continue
            result.records.append(record)
            result.source_rows.append(row_number)
        return result
    finally:
        formulas.close()
        if cached is not None:
            cached.close()


def create_default_template() -> bytes:
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Template"
    sheet.append(DEFAULT_TEMPLATE_HEADERS)
    sheet.freeze_panes = "A2"
    for cell in sheet[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="167D78")
        sheet.column_dimensions[cell.column_letter].width = 21
    output = BytesIO()
    workbook.save(output)
    workbook.close()
    return output.getvalue()


def _write_excel_value(cell, value: Any, target: str | None = None) -> None:
    cell.value = value
    # Values supplied by the source are data, even when they begin with '='.
    if isinstance(value, str):
        cell.data_type = "s"
    if target in IDENTIFIER_FIELDS:
        cell.number_format = "@"
    elif isinstance(value, (date, datetime)) and cell.number_format == "General":
        cell.number_format = "yyyy-mm-dd"


def fill_excel_template(
    template: bytes,
    records: list[dict[str, Any]],
    sheet_name: str,
    header_row: int,
) -> bytes:
    """Rename campaign headers, retaining column order, styles, and other sheets.

    The chosen sheet's data area is replaced. Non-mapped template columns are
    left blank; this prevents old example data from leaking into a fresh output.
    """
    _check_header_row(header_row)
    if header_row + len(records) > 1_048_576:
        raise AutomationError("The output exceeds Excel's worksheet row limit.")
    workbook = _load(template, read_only=False)
    try:
        sheet = _worksheet(workbook, sheet_name)
        headers = _headers(sheet, header_row)
        positions = _column_lookup(headers, template=True)
        output_headers = campaign_output_headers(headers)
        for column, header in enumerate(output_headers, 1):
            sheet.cell(header_row, column, header)
        if any(area.max_row > header_row for area in sheet.merged_cells.ranges):
            raise AutomationError(
                "The template has merged cells in its data area. "
                "Unmerge them before filling the template."
            )
        first_data_row = header_row + 1
        styles = [copy(sheet.cell(first_data_row, column)._style)
                  for column in range(1, len(headers) + 1)]
        row_height = sheet.row_dimensions[first_data_row].height
        for row in sheet.iter_rows(min_row=first_data_row):
            for cell in row:
                cell.value = None
                cell.hyperlink = None
                cell.comment = None
        for offset, record in enumerate(records):
            row_number = first_data_row + offset
            if row_height is not None:
                sheet.row_dimensions[row_number].height = row_height
            # Imported records should remain visible even if the template was filtered.
            sheet.row_dimensions[row_number].hidden = False
            for column, style in enumerate(styles, 1):
                sheet.cell(row_number, column)._style = copy(style)
            for target, column in positions.items():
                value = geo_doclass(record.get("AREA")) if target == "doclass" else record.get(target)
                _write_excel_value(sheet.cell(row_number, column + 1), value, target)
        last_row = max(header_row + len(records), first_data_row)
        if sheet.auto_filter.ref:
            sheet.auto_filter.ref = f"A{header_row}:{get_column_letter(len(headers))}{last_row}"
            sheet.auto_filter.filterColumn = []
            sheet.auto_filter.sortState = None
        for table in sheet.tables.values():
            min_column, min_row, max_column, _ = range_boundaries(table.ref)
            if min_row != header_row or table.totalsRowCount:
                raise AutomationError(
                    "The template contains a table outside its header/data area or a totals row. "
                    "Use a template with a single header row and no totals row."
                )
            table.ref = (
                f"{get_column_letter(min_column)}{min_row}:"
                f"{get_column_letter(max_column)}{last_row}"
            )
            if table.autoFilter is not None:
                table.autoFilter.ref = table.ref
                table.autoFilter.filterColumn = []
                table.autoFilter.sortState = None
            for column in table.tableColumns:
                column.calculatedColumnFormula = None
            for index, column in enumerate(table.tableColumns, min_column - 1):
                column.name = str(output_headers[index])
        output = BytesIO()
        workbook.save(output)
        return output.getvalue()
    finally:
        workbook.close()


def _csv_contents(data: bytes) -> tuple[list[str], str]:
    try:
        text = data.decode("utf-8-sig")
    except UnicodeDecodeError:
        text = data.decode("cp1252")
    try:
        delimiter = csv.Sniffer().sniff(text[:8192], delimiters=",;\t|").delimiter
    except csv.Error:
        delimiter = ","
    try:
        headers = next(csv.reader(StringIO(text), delimiter=delimiter), [])
    except csv.Error as exc:
        raise AutomationError("The CSV template could not be read.") from exc
    _column_lookup(headers, template=True)
    return headers, delimiter


def csv_template_headers(data: bytes) -> list[str]:
    return _csv_contents(data)[0]


def _encode_csv(text: str, encoding: str) -> bytes:
    if encoding not in CSV_OUTPUT_ENCODINGS.values():
        raise AutomationError("Choose a supported CSV file type.")
    try:
        return text.encode(encoding)
    except UnicodeEncodeError as exc:
        raise AutomationError(
            "Some characters cannot be saved in CSV (Comma delimited). "
            "Select CSV UTF-8 (Comma delimited) to keep the original text."
        ) from exc


def write_text_csv_sheet(workbook: Workbook, data: bytes, title: str, *, text_headers: tuple[str, ...] = ()):
    """Keep CSV values literal, with Text identifiers, phones and requested columns."""
    sheet = workbook.create_sheet(title)
    sheet.freeze_panes = "A2"
    encoding = "utf-8-sig" if data.startswith(b"\xef\xbb\xbf") else "cp1252"
    identifier_headers = {alias for source, target in FIELD_MAPPING.items() if target in IDENTIFIER_FIELDS
                          for alias in _source_aliases(source)}
    identifier_headers.add(normalize_header("Dialed Number"))
    requested_text_headers = {normalize_header(header) for header in text_headers}
    requested_text_columns = set()
    text_columns = set()
    for row_index, row in enumerate(csv.reader(StringIO(data.decode(encoding), newline=""))):
        if row_index == 0:
            requested_text_columns = {column for column, header in enumerate(row, 1)
                                      if normalize_header(header) in requested_text_headers}
            text_columns = {column for column, header in enumerate(row, 1) if normalize_header(header) in identifier_headers}
            text_columns.update(requested_text_columns)
            text_columns.update(index + 1 for target, index in source_column_positions(row).items()
                                if target in IDENTIFIER_FIELDS)
        cells = []
        for column, value in enumerate(row, 1):
            if row_index == 0:
                sheet.column_dimensions[get_column_letter(column)].width = 24
                if column in requested_text_columns:
                    sheet.column_dimensions[get_column_letter(column)].number_format = "@"
            cell = WriteOnlyCell(sheet, value=value)
            cell.data_type = "s"
            if column in requested_text_columns or (row_index > 0 and column in text_columns):
                cell.number_format = "@"
            cells.append(cell)
        sheet.append(cells)
    return sheet


def write_typed_template_sheet(
    workbook: Workbook, records: list[dict[str, Any]], headers: list[str], title: str,
    *, doclass: str | None = None,
):
    """Keep source cell types and apply Text format only to identifiers and phones."""
    positions = _column_lookup(headers, template=True)
    sheet = workbook.create_sheet(title)
    sheet.freeze_panes = "A2"
    header_cells = []
    for column, header in enumerate(campaign_output_headers(headers), 1):
        sheet.column_dimensions[get_column_letter(column)].width = 24
        cell = WriteOnlyCell(sheet)
        _write_excel_value(cell, header)
        header_cells.append(cell)
    sheet.append(header_cells)
    for record in records:
        cells = [WriteOnlyCell(sheet) for _ in headers]
        for target, position in positions.items():
            value = (doclass if doclass is not None else geo_doclass(record.get("AREA"))) if target == "doclass" else record.get(target)
            if target in IDENTIFIER_FIELDS:
                value = _identifier(value, "General")
            cell = cells[position]
            _write_excel_value(cell, value, target)
            if target == "OB" and isinstance(value, date) and PTP_DATE_HEADER in record:
                cell.number_format = PTP_OB_EXCEL_FORMAT
            elif isinstance(value, datetime):
                cell.number_format = "yyyy-mm-dd hh:mm:ss"
        sheet.append(cells)
    return sheet


def _csv_header(headers: list[Any] | tuple[str, ...], encoding: str = "utf-8-sig") -> bytes:
    output = StringIO(newline="")
    csv.writer(output).writerow(headers)
    return _encode_csv(output.getvalue(), encoding)


def create_default_csv_template(*, encoding: str = "cp1252") -> bytes:
    return _csv_header(DEFAULT_TEMPLATE_HEADERS, encoding)


def excel_template_to_csv(template: bytes, sheet_name: str, header_row: int) -> bytes:
    """Use only the selected Excel header row as the CSV column layout."""
    workbook = _load(template)
    try:
        headers = _headers(_worksheet(workbook, sheet_name), header_row)
        _column_lookup(headers, template=True)
        return _csv_header(campaign_output_headers(headers))
    finally:
        workbook.close()


def format_ptp_date(value: date) -> str:
    return f"{value:%B} {value.day}, {value.year}"


def fill_csv_template(
    template: bytes, records: list[dict[str, Any]], *, encoding: str = "cp1252",
    doclass: str | None = None,
) -> bytes:
    """Always write comma-delimited CSV, regardless of the template delimiter."""
    headers, _ = _csv_contents(template)
    positions = _column_lookup(headers, template=True)
    output = StringIO(newline="")
    writer = csv.writer(output, delimiter=",", lineterminator="\r\n")
    writer.writerow(campaign_output_headers(headers))
    for record in records:
        row = [""] * len(headers)
        for target, position in positions.items():
            value = (doclass if doclass is not None else geo_doclass(record.get("AREA"))) if target == "doclass" else record.get(target)
            if target == "OB" and isinstance(value, date) and PTP_DATE_HEADER in record:
                value = format_ptp_date(value)
            elif isinstance(value, (date, datetime)):
                value = value.isoformat(sep=" ") if isinstance(value, datetime) else value.isoformat()
            row[position] = "" if value is None else value
        writer.writerow(row)
    return _encode_csv(output.getvalue(), encoding)


def output_filename(source_name: str, sheet_name: str, extension: str = ".csv") -> str:
    safe_sheet = re.sub(r'[^\w .-]+', "_", sheet_name).strip(" .") or "sheet"
    safe_source = re.sub(r'[^\w .-]+', "_", Path(source_name).stem).strip(" .") or "source"
    return f"{safe_source}_{safe_sheet}_filled{extension}"
