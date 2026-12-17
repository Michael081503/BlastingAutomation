"""Run with: python -m streamlit run app.py"""

from __future__ import annotations

import hashlib
import importlib
from dataclasses import replace
from functools import partial
from pathlib import Path

import pandas as pd
import streamlit as st
from openpyxl.utils import get_column_letter

import app_startup

if getattr(app_startup, "STARTUP_INTERFACE_VERSION", None) != 27:
    app_startup = importlib.reload(app_startup)
app_startup.refresh_application_modules()

from branding import BANK_ICON, workspace_page
from export_config import (
    CHANNEL_SUFFIXES, GEO_AGENTS, GEO_OUTPUT_FILENAMES, GEO_ZIP_FILENAME,
    NEW_ENDO_AGENT_CODES, NEW_ENDO_CMS_AGENT_NAMES, NEW_ENDO_OUTPUT_FILENAMES,
    OUTPUT_FILENAMES, RECO_DOCLASS_BY_FILENAME, ZIP_FILENAME,
)
from exports import (
    GEO_FILENAME_CONFIG_VERSION, GEO_GROUP_LABELS, GEO_REVIEW_GROUP_KEYS, GROUP_LABELS, REVIEW_GROUP_KEYS,
    GROUPED_SHEET_EXPORT_VERSION,
    EXCEL_EXPORT_VERSION, CAMPAIGN_OUTPUT_FORMAT_VERSION, CSV_CAMPAIGN_DEFAULT_VERSION,
    EXCEL_SAFE_CSV_VERSION, build_export_csv, build_csv_zip,
    RECO_DOCLASS_VERSION, GEO_FIXED_AGENTS_VERSION, GEO_AGENT_AVAILABILITY_VERSION,
    SOURCE_CMS_TAGGING_VERSION, SOURCE_MEMBERSHIP_VERSION, new_endo_cms_assignment,
    source_account_counts, validate_source_exports,
    build_account_uid_zip,
    NEW_ENDO_COMBINED_OUTPUT_VERSION, NEW_ENDO_GROUP_LABELS, build_new_endo_exports, split_new_endo_areas,
    build_excel_zip, build_export_excel,
    build_geo_exports, build_negative_exports, build_sheet_exports,
)
from email_validation import EMAIL_VALIDATION_VERSION
from geo_autostat import render_geo_autostat
from upload_state import ACCOUNT_UID_ARCHIVE_KEY, GEO_RECO_SHEET_LAYOUTS_KEY, GEO_RECO_WORKBOOKS_KEY, upload_widget_key
from workbook_password import needs_workbook_password, unlock_workbook
from agent_cycle_page import manila_today, render_agent_cycle
from agent_availability import AGENT_AVAILABILITY_VERSION
from agent_availability_page import render_agent_availability
from pages.DASHBOARD import render_blast_dashboard
from pages.RECO_PTP import render_reco_ptp

from automation import (
    CSV_OUTPUT_ENCODINGS,
    DEFAULT_TEMPLATE_HEADERS,
    CMS_TAGGINGS_HEADER,
    FIELD_MAPPING,
    CAMPAIGN_SOURCE_UID_HEADER,
    MAPPING_VERSION,
    OB_SORT_VERSION,
    WORKBOOK_READER_VERSION,
    SOURCE_SHEET_SELECTION_VERSION,
    OPTIONAL_FIELD_MAPPING,
    TARGET_HEADERS,
    XLSX_MIME,
    AutomationError,
    create_default_csv_template,
    campaign_output_headers,
    csv_template_headers,
    default_source_sheet,
    inspect_workbook,
    inspect_source_sheet,
    preview_source_rows,
    source_column_positions,
    template_column_positions,
    normalize_header,
    output_filename,
    read_source,
)


def workbook_info(data: bytes, *, template: bool = False):
    """Cache only workbook metadata, scoped to this browser session."""
    slot = "template_info" if template else "source_info"
    digest = hashlib.sha256(data).hexdigest()
    signature = (digest, MAPPING_VERSION, WORKBOOK_READER_VERSION)
    previous = st.session_state.get(slot)
    if previous is None or len(previous) != 4 or previous[:3] != signature:
        previous = (*signature, inspect_workbook(data, template=template))
        st.session_state[slot] = previous
    return previous[3]


def show_preview(records: list[dict], count: int, headers: list[str]) -> None:
    targets = {column: target for target, column in template_column_positions(headers).items()}
    columns = [targets.get(column) for column in range(len(headers))]
    preview = pd.DataFrame(
        [[record.get(target) for target in columns] for record in records],
        columns=headers,
        dtype=object,
    )
    st.dataframe(
        preview.map(lambda value: "" if value is None else str(value)),
        hide_index=True,
        width="stretch",
    )
    st.caption(f"{min(count, 100):,} / {count:,} rows")


def render_shared_workbooks(*, source_page: bool = False) -> None:
    uploaded = st.file_uploader(
        "Source workbook" if source_page else "GEO & RECO databases",
        type=["xlsx"], accept_multiple_files=True, key=upload_widget_key("source_upload"),
        help=None if source_page else "Add both workbooks here. They are available on GEO & RECO and RECO PTP.",
    )
    uploads = uploaded if isinstance(uploaded, list) else [uploaded] if uploaded is not None else []
    workbooks = []
    unlocked = {}
    for upload in uploads:
        data = upload.getvalue()
        if needs_workbook_password(data):
            digest = hashlib.sha256(data).hexdigest()
            if digest not in unlocked:
                password = st.text_input(
                    "Workbook password" if len(uploads) == 1 else f"Workbook password for {upload.name}",
                    type="password", key=f"source_password_{digest}",
                )
                unlocked[digest] = None
                if password:
                    try:
                        unlocked[digest] = unlock_workbook(data, password)
                    except AutomationError as exc:
                        st.error(str(exc))
                else:
                    st.info("Enter the workbook password to prepare the files.")
            data = unlocked[digest]
        workbooks.append((upload.name, data))
    if workbooks:
        st.session_state[GEO_RECO_WORKBOOKS_KEY] = workbooks
    else:
        st.session_state.pop(GEO_RECO_WORKBOOKS_KEY, None)


def render_account_uid_download(
    workbooks: list[tuple[str, bytes | None]], *, excel_output: bool, encoding: str,
) -> None:
    """Offer the OVERALL account ZIP independently of the campaign worksheet."""
    unlocked = [(name, data) for name, data in workbooks if data is not None]
    if not unlocked or len(unlocked) != len(workbooks):
        st.session_state.pop(ACCOUNT_UID_ARCHIVE_KEY, None)
        return
    signature = (
        tuple((name, hashlib.sha256(data).digest()) for name, data in unlocked),
        excel_output, encoding, tuple(GEO_OUTPUT_FILENAMES.items()), tuple(OUTPUT_FILENAMES.items()),
    )
    cached = st.session_state.get(ACCOUNT_UID_ARCHIVE_KEY)
    if cached is None or cached["signature"] != signature:
        cached = {"signature": signature}
        try:
            cached["archive"] = build_account_uid_zip(unlocked, excel=excel_output, encoding=encoding)
        except AutomationError as exc:
            cached["error"] = str(exc)
        st.session_state[ACCOUNT_UID_ARCHIVE_KEY] = cached
    if "error" in cached:
        st.warning(cached["error"])
        return
    archive = cached["archive"]
    if archive.count:
        st.download_button(
            "Download index_one_uid ZIP", archive.data, "index_one_uid.zip",
            mime="application/zip", key="account_uid_zip", on_click="ignore",
            help=f"{archive.count:,} accounts from OVERALL, split into the GEO and RECO campaign groups.",
        )
    if archive.missing_ids:
        missing = archive.missing_ids
        st.warning(f"Missing or invalid index_one_uid for {missing:,} account{'s' if missing != 1 else ''} in OVERALL.")


def render_workbook_page() -> None:
    if st.session_state.get("campaign_csv_default_version") != CSV_CAMPAIGN_DEFAULT_VERSION:
        st.session_state["campaign_output_format"] = "CSV (.csv)"
        st.session_state["campaign_csv_default_version"] = CSV_CAMPAIGN_DEFAULT_VERSION
    with st.sidebar:
        campaign_format = st.selectbox(
            "Output files", ("CSV (.csv)", "Excel (.xlsx)"), key="campaign_output_format",
            help="CSV is the default for GEO and RECO uploads. Excel copies remain optional.",
        )
        csv_format = st.selectbox(
            "CSV file type", list(CSV_OUTPUT_ENCODINGS), key="csv_file_type",
            help="Use CSV UTF-8 for names or other text that the standard CSV format cannot represent.",
        )
    encoding = CSV_OUTPUT_ENCODINGS[csv_format]
    excel_output = campaign_format == "Excel (.xlsx)"
    if st.session_state.get("blank_template_headers") != (DEFAULT_TEMPLATE_HEADERS, encoding):
        st.session_state["blank_template"] = create_default_csv_template(encoding=encoding)
        st.session_state["blank_template_headers"] = (DEFAULT_TEMPLATE_HEADERS, encoding)
    blank_template = st.session_state["blank_template"]

    with st.sidebar.expander("Field mapping"):
        agent_fields = {
            "cms": (f"{CMS_TAGGINGS_HEADER} / CMS", "Monthly / CHCode"),
            "cms_tagging": ("TAG TO / CMS TAGGING / TAGGING", "CHCode"),
        }
        st.dataframe(
            pd.DataFrame(
                [agent_fields.get(target, (source, campaign_output_headers([target])[0]))
                 for source, target in {**FIELD_MAPPING, **OPTIONAL_FIELD_MAPPING}.items()],
                columns=["Source header", "Template header"],
            ),
            hide_index=True,
            width="stretch",
        )
    with st.sidebar:
        st.download_button(
            "Download blank template",
            data=blank_template,
            file_name="blank_template.csv",
            mime="text/csv",
            on_click="ignore",
        )

    source_panel = st.container()
    assignment_panel = st.container(key="agent_assignment_section")
    download_area = st.container()
    account_uid_area = st.container()
    autostat_panel = st.container(key="geo_autostat_section")
    settings = st.container(key="optional_settings_section")
    workbooks = st.session_state.get(GEO_RECO_WORKBOOKS_KEY, [])
    with account_uid_area:
        render_account_uid_download(workbooks, excel_output=excel_output, encoding=encoding)
    if workbooks:
        workbook_index = 0
        if len(workbooks) > 1:
            workbook_index = source_panel.selectbox(
                "Workbook to process", range(len(workbooks)), key="geo_reco_source_workbook",
                format_func=lambda index: workbooks[index][0],
            )
        source_name, source_bytes = workbooks[workbook_index]
        try:
            if source_bytes is None:
                st.session_state.pop("result", None)
                st.session_state.pop("geo_autostat_result", None)
                st.session_state.pop("new_endo_source_cache", None)
                return
            source_sheets = workbook_info(source_bytes)
        except AutomationError as exc:
            st.session_state.pop("result", None)
            st.session_state.pop("geo_autostat_result", None)
            st.session_state.pop("new_endo_source_cache", None)
            source_panel.error(str(exc))
            return
    with settings:
        template_file = st.file_uploader(
            "Template (optional)",
            type=["xlsx", "csv"],
            key=upload_widget_key("template_upload"),
            help="Upload your template, or use the built-in template with all 16 campaign headers.",
        )

    if not workbooks:
        st.session_state.pop("new_endo_source_cache", None)
        st.session_state.pop("result", None)
        st.session_state.pop("geo_autostat_result", None)
        with assignment_panel:
            render_agent_cycle()
        return

    template_bytes = template_file.getvalue() if template_file is not None else blank_template
    template_extension = Path(template_file.name).suffix.lower() if template_file is not None else ".csv"
    source_digest = hashlib.sha256(source_bytes).hexdigest()
    template_digest = hashlib.sha256(template_bytes).hexdigest()
    try:
        default_sheet = default_source_sheet(source_sheets)
        template_sheets = (
            workbook_info(template_bytes, template=True) if template_extension == ".xlsx" else []
        )
        if template_extension == ".csv":
            csv_template_headers(template_bytes)
    except AutomationError as exc:
        st.session_state.pop("result", None)
        st.session_state.pop("geo_autostat_result", None)
        st.error(str(exc))
        return

    source_names = [sheet.name for sheet in source_sheets]
    with source_panel:
        source_sheet = st.selectbox(
            "Source sheet", source_names, index=source_names.index(default_sheet),
            key=f"source_sheet_{source_digest}_{SOURCE_SHEET_SELECTION_VERSION}",
            help="Only accounts from this worksheet are used for campaign files and automatic AUTOSTAT logs. Changing sheets rebuilds the outputs.",
        )
    source_info = next(sheet for sheet in source_sheets if sheet.name == source_sheet)
    with settings:
        if template_sheets:
            best_template = max(template_sheets, key=lambda sheet: sheet.matched_fields)
            template_names = [sheet.name for sheet in template_sheets]
            template_sheet = st.selectbox(
                "Template sheet",
                template_names,
                index=template_names.index(best_template.name),
                key=f"template_sheet_{template_digest}",
            )
            template_info = next(sheet for sheet in template_sheets if sheet.name == template_sheet)
        else:
            template_sheet = ""
            template_info = None

        with st.sidebar.expander("Header rows", expanded=False):
            header_left, header_right = st.columns(2)
            with header_left:
                source_header = int(st.number_input(
                    "Source header row",
                    min_value=1,
                    max_value=1_048_575,
                    value=source_info.header_row,
                    step=1,
                    key=f"source_header_{source_digest}_{source_sheet}",
                ))
            with header_right:
                template_header = int(st.number_input(
                    "Template header row",
                    min_value=1,
                    max_value=1_048_575,
                    value=template_info.header_row if template_info is not None else 1,
                    step=1,
                    disabled=template_extension == ".csv",
                    key=f"template_header_{template_digest}_{template_sheet}",
                ))
        if source_header != source_info.header_row:
            try:
                source_info = inspect_source_sheet(source_bytes, source_sheet, source_header)
            except AutomationError as exc:
                st.session_state.pop("result", None)
                st.error(str(exc))
                return

        defaults = source_column_positions(source_info.headers)
        missing_contact = not {"email", "phone"}.intersection(defaults)
        missing_account = not {"primary_key", "cardnumber"}.intersection(defaults)
        source_columns = None
        with st.sidebar.expander("Source columns", expanded=missing_contact or missing_account):
            preview_key = (source_digest, source_sheet, source_header, MAPPING_VERSION)
            previews = st.session_state.setdefault("source_previews", {})
            if preview_key not in previews:
                previews[preview_key] = preview_source_rows(source_bytes, source_sheet, source_header)
            labels = [f"{get_column_letter(index + 1)}: {header or '(blank header)'}"
                      for index, header in enumerate(source_info.headers)]
            sample_rows = [list(row[:len(labels)]) + [None] * max(0, len(labels) - len(row)) for row in previews[preview_key]]
            sample = pd.DataFrame(sample_rows, columns=labels, dtype=object)
            st.dataframe(sample.map(lambda value: "" if value is None else str(value)), hide_index=True, width="stretch")
            manual = st.checkbox(
                "Map source columns manually", value=missing_contact or missing_account,
                key=f"manual_mapping_{source_digest}_{source_sheet}_{source_header}_{MAPPING_VERSION}",
            )
            if manual:
                source_columns = {}
                options = [None, *range(len(source_info.headers))]
                fields = st.columns(3)

                def column_label(index, choices=labels):
                    return "Not available" if index is None else choices[index]

                for number, target in enumerate((*TARGET_HEADERS, *OPTIONAL_FIELD_MAPPING.values())):
                    with fields[number % 3]:
                        source_columns[target] = st.selectbox(
                            "Source column for CHCode (TAG TO / CMS tagging)" if target == "cms_tagging" else f"Source column for {target}",
                            options, index=options.index(defaults.get(target)),
                            format_func=column_label,
                            key=f"source_mapping_{source_digest}_{source_sheet}_{source_header}_{MAPPING_VERSION}_{target}",
                        )
                available = tuple(target for target, column in source_columns.items() if column is not None)
                source_info = replace(source_info, available_fields=available, has_area="AREA" in available)

        can_prepare = bool({"email", "phone"}.intersection(source_info.available_fields)
                           and {"primary_key", "cardnumber"}.intersection(source_info.available_fields))
        sheet_layouts = st.session_state.setdefault(GEO_RECO_SHEET_LAYOUTS_KEY, {})
        sheet_layouts[source_digest, source_sheet] = (source_header, source_columns)
        if not can_prepare:
            st.info("Select an email or phone column and an account-number column under Source columns in the sidebar to prepare the template.")
            st.session_state.pop("result", None)
        missing_fields = [target for target in TARGET_HEADERS if target not in source_info.available_fields]
        if missing_fields:
            st.info("Available values will be copied. These fields are missing from the source and will stay blank: " + ", ".join(missing_fields))
        geo = source_info.has_area
        cms_tagged = "cms" in source_info.available_fields
        source_tagged = cms_tagged or "cms_tagging" in source_info.available_fields
        tagged_mapped = None
        new_endo = False
        placement_records, regional_records = [], []
        if source_tagged and can_prepare:
            mapped_signature = (source_digest, source_sheet, source_header, MAPPING_VERSION,
                                tuple(source_columns.items()) if source_columns is not None else None)
            cached_mapping = st.session_state.get("new_endo_source_cache")
            if cached_mapping is None or cached_mapping["signature"] != mapped_signature:
                try:
                    cached_mapping = {"signature": mapped_signature, "mapped": read_source(
                        source_bytes, source_sheet, source_header, allow_missing=True, source_columns=source_columns)}
                    st.session_state["new_endo_source_cache"] = cached_mapping
                except AutomationError as exc:
                    st.session_state.pop("result", None)
                    st.session_state.pop("geo_autostat_result", None)
                    st.session_state.pop("new_endo_source_cache", None)
                    st.error(str(exc))
                    return
            tagged_mapped = cached_mapping["mapped"]
            placement_records, regional_records = split_new_endo_areas(tagged_mapped.records)
            new_endo = bool(placement_records) or not regional_records
            geo = bool(regional_records)
        else:
            st.session_state.pop("new_endo_source_cache", None)
        assignment_date, agents = None, None
        if cms_tagged:
            assignment_panel.caption(
                "CMS Taggings, or CMS if that column is absent, fills Monthly with the full agent name "
                "and CHCode with the agent code from the roster."
            )
            if tagged_mapped is not None:
                unresolved = sum(
                    record["cms"] is not None and new_endo_cms_assignment(record["cms"])[1] is None
                    for record in tagged_mapped.records
                )
                if unresolved:
                    assignment_panel.warning(
                        f"Monthly and CHCode are blank for {unresolved:,} rows with an unknown or shared CMS value."
                    )
        elif source_tagged:
            assignment_panel.caption(
                "CHCode uses TAG TO first, then CMS TAGGING or TAGGING when TAG TO is absent. "
                "Saved agent names are converted to their CMS codes."
            )
        elif geo:
            availability_date = manila_today()
            with assignment_panel:
                st.subheader("GEO agent assignment")
                agents = render_agent_availability("geo_reco", availability_date, GEO_AGENTS, key_prefix="geo")
            if agents is None:
                st.session_state.pop("result", None)
                st.session_state.pop("geo_autostat_result", None)
                download_area.error("Select at least one available GEO agent in GEO agent assignment before preparing files.")
                return
        else:
            with assignment_panel:
                agent_plan = render_agent_cycle()
            if agent_plan is None:
                st.session_state.pop("result", None)
                st.session_state.pop("geo_autostat_result", None)
                download_area.error("Check the RECO agent cycle before files can be prepared.")
                return
            assignment_date, agents = agent_plan
        level_column = (source_columns if source_columns is not None else defaults).get("level")
        assignment_scheme = level_column is not None and normalize_header(source_info.headers[level_column]) == "assignmentscheme"
        grouped_label = ("Separate Mindanao and R3 groups" if geo and source_tagged else
                         "Separate Area and Christmas Amnesty groups" if geo else
                         "Separate RECO placement groups" if assignment_scheme or source_tagged else "Separate Christmas Amnesty groups")
        if new_endo:
            grouped_label = "Separate NEW ENDO and GEO groups" if geo else "Separate NEW ENDO placement groups"
            assignment_panel.caption("NEW ENDO keeps email and phone together in one file per placement, such as NEW ENDO L6.csv.")
        grouping_fields = {"ChristmasAmnesty": "Christmas Amnesty", "product": "product"}
        if assignment_scheme or source_tagged:
            # Fresh endorsements have placements but no Christmas Amnesty column.
            # Their absent status stays blank while the usual product/level rules apply.
            grouping_fields.pop("ChristmasAmnesty")
        if not geo:
            grouping_fields["level"] = "level"
        missing_grouping = [label for field, label in grouping_fields.items() if field not in source_info.available_fields]
        output_modes = ([grouped_label] if new_endo else ["All accounts in one group"] if missing_grouping
                        else [grouped_label, "All accounts in one group"])
        saved_modes = st.session_state.setdefault("sheet_output_modes", {})
        mode_key = (source_digest, source_sheet, source_header, MAPPING_VERSION)
        previous_mode = saved_modes.get(mode_key, output_modes[0])
        output_mode = st.radio(
            "Output files",
            output_modes,
            index=output_modes.index(previous_mode) if previous_mode in output_modes else 0,
            key=f"output_mode_{source_digest}_{source_sheet}_{source_header}_{MAPPING_VERSION}",
            label_visibility="collapsed",
        )
        saved_modes[mode_key] = output_mode
        grouped = output_mode == grouped_label

    signature = (
        source_digest, source_name, template_digest, source_sheet, source_header,
        template_sheet, template_header, template_extension,
        TARGET_HEADERS, DEFAULT_TEMPLATE_HEADERS, CAMPAIGN_SOURCE_UID_HEADER, grouped, tuple(OUTPUT_FILENAMES.items()), ZIP_FILENAME,
        tuple(CHANNEL_SUFFIXES.items()), EMAIL_VALIDATION_VERSION, ".csv", encoding, MAPPING_VERSION, geo,
        tuple(GEO_OUTPUT_FILENAMES.items()), GEO_ZIP_FILENAME,
        "automatic-preparation-v2-selected-sheet", SOURCE_SHEET_SELECTION_VERSION, SOURCE_MEMBERSHIP_VERSION,
        GEO_FILENAME_CONFIG_VERSION, GROUPED_SHEET_EXPORT_VERSION, OB_SORT_VERSION,
        EXCEL_EXPORT_VERSION,
        CAMPAIGN_OUTPUT_FORMAT_VERSION, campaign_format, EXCEL_SAFE_CSV_VERSION,
        assignment_date.isoformat() if assignment_date is not None else None, agents,
        GEO_FIXED_AGENTS_VERSION,
        GEO_AGENT_AVAILABILITY_VERSION, AGENT_AVAILABILITY_VERSION,
        (RECO_DOCLASS_VERSION, tuple(RECO_DOCLASS_BY_FILENAME.items())) if not geo else None,
        tuple(source_columns.items()) if source_columns is not None else None,
        NEW_ENDO_COMBINED_OUTPUT_VERSION, new_endo, tuple(NEW_ENDO_OUTPUT_FILENAMES.items()),
        (SOURCE_CMS_TAGGING_VERSION, tuple((NEW_ENDO_CMS_AGENT_NAMES if cms_tagged else NEW_ENDO_AGENT_CODES).items()))
        if source_tagged else None,
    )
    previous_result = st.session_state.get("result")
    if previous_result is not None and previous_result.get("signature") != signature:
        st.session_state.pop("result", None)

    if not can_prepare:
        st.session_state.pop("geo_autostat_result", None)
        st.warning("Open Source columns in the sidebar and select a contact column and an account-number column.")
        return

    if st.session_state.get("result") is None:
        st.session_state.pop("result", None)
        try:
            with st.spinner(f"Reading {source_sheet} and filling the template…"):
                mapped = tagged_mapped if tagged_mapped is not None else read_source(
                    source_bytes, source_sheet, source_header, allow_missing=True, source_columns=source_columns,
                )
                source_accounts = source_account_counts(mapped.records)
                export_result = {}
                if mapped.records:
                    if new_endo:
                        bundle = build_new_endo_exports(
                            template_bytes, placement_records, template_sheet, template_header, template_extension,
                            encoding=encoding, regional_records=regional_records, source_sheet=source_sheet,
                        )
                    elif grouped:
                        builder = build_geo_exports if geo else build_negative_exports
                        bundle = builder(
                            template_bytes, mapped.records, template_sheet,
                            template_header, template_extension, encoding=encoding, source_sheet=source_sheet, agents=agents,
                            **({"available_agent_codes": tuple(code for _, code in agents)} if geo and agents is not None else {}),
                        )
                    else:
                        bundle = build_sheet_exports(
                            template_bytes, mapped.records, template_sheet, template_header,
                            base_name=output_filename(source_name, source_sheet),
                            label=source_sheet, template_extension=template_extension, encoding=encoding,
                            agents=agents, reco=not geo,
                        )
                    export_result = {
                        "files": bundle.files,
                        "group_counts": bundle.counts,
                        "zip_data": bundle.zip_data,
                        "zip_filename": bundle.zip_filename,
                    }
                    validate_source_exports(bundle.files, source_accounts, source_sheet=source_sheet)
                st.session_state["result"] = {
                    "signature": signature,
                    "source_sha256": source_digest,
                    "source_sheet": source_sheet,
                    "source_accounts": source_accounts,
                    "grouped": grouped,
                    "geo": geo,
                    "new_endo": new_endo,
                    "excel_output": excel_output,
                    "protect_csv_identifiers": not excel_output,
                    "count": len(mapped.records),
                    "blank_rows": mapped.blank_rows_skipped,
                    "no_contact_rows": mapped.no_contact_rows_skipped,
                    "invalid_emails": mapped.invalid_email_rows,
                    "valid_emails": mapped.valid_email_rows,
                    "missing_email_rows": mapped.missing_email_rows,
                    "emails_checked": mapped.valid_email_rows + mapped.invalid_email_rows + mapped.missing_email_rows,
                    "missing_emails": sum(not record["email"] for record in mapped.records),
                    **export_result,
                }
        except AutomationError as exc:
            st.session_state["result"] = {"signature": signature, "error": str(exc)}
        except Exception:
            st.session_state["result"] = {
                "signature": signature,
                "error": "The workbook could not be processed. Check for unsupported Excel features "
                         "or damaged cells, and try saving a fresh .xlsx copy in Excel.",
            }

    result = st.session_state.get("result")
    if result is None:
        return
    if result.get("error"):
        st.session_state.pop("geo_autostat_result", None)
        download_area.error(result["error"])
        return
    try:
        if result.get("source_sha256") != source_digest or result.get("source_sheet") != source_sheet:
            raise AutomationError("Downloads blocked: the prepared files do not match the current upload and selected worksheet. Upload the source again.")
        validate_source_exports(result.get("files", []), result["source_accounts"], source_sheet=source_sheet)
    except AutomationError as exc:
        st.session_state["result"] = {"signature": signature, "error": str(exc)}
        st.session_state.pop("geo_autostat_result", None)
        download_area.error(str(exc))
        return
    if result["count"]:
        download_area.success(f"Ready: {result['count']:,} accounts from {source_sheet}, in {len(result['files'])} files.")
    else:
        st.warning("No accounts remain to export. Check the source rows and excluded-account count below.")
    if result["count"]:
        files = result["files"]
        zip_format = "Excel" if excel_output else "CSV"
        zip_contents = ".xlsx workbooks" if excel_output else ".csv files"
        zip_stem = Path(result["zip_filename"]).stem
        workflow = "NEW ENDO" if result["new_endo"] else "GEO" if result["geo"] else "RECO"
        with download_area:
            st.download_button(
                f"Download {workflow} {zip_format} ZIP ({zip_contents})",
                partial(build_excel_zip, files) if excel_output else partial(build_csv_zip, files, protect_identifiers=result["protect_csv_identifiers"]),
                f"{zip_stem}_{zip_format}.zip",
                mime="application/zip", type="primary", on_click="ignore", key="excel_zip" if excel_output else "csv_zip",
            )
            if not excel_output:
                st.download_button(
                    "Download Excel ZIP for XLOOKUP", partial(build_excel_zip, files), f"{zip_stem}_Excel.zip",
                    mime="application/zip", on_click="ignore", key="excel_zip",
                    help="Keeps account and card numbers as exact text for lookup formulas.",
                )

    with autostat_panel:
        render_geo_autostat(
            source_name, source_bytes, source_sheet, source_header, len(source_info.headers),
            source_columns if source_columns is not None else defaults, encoding=encoding,
        )

    with st.container(key="campaign_preview_section"):
        st.subheader("Results")
        count_col, blank_col, excluded_col, email_col = st.columns(4)
        count_col.metric("Accounts included", f"{result['count']:,}")
        blank_col.metric("Empty rows skipped", f"{result['blank_rows']:,}")
        excluded_col.metric("Removed: no valid email or phone", f"{result['no_contact_rows']:,}")
        email_col.metric("Phone-only accounts", f"{result['missing_emails']:,}")
        checked_col, valid_col, invalid_col, missing_col = st.columns(4)
        checked_col.metric("Accounts checked for email", f"{result['emails_checked']:,}")
        valid_col.metric("Valid email formats", f"{result['valid_emails']:,}")
        invalid_col.metric("Invalid emails removed", f"{result['invalid_emails']:,}")
        missing_col.metric("Missing emails", f"{result['missing_email_rows']:,}")
        if not result["count"]:
            return
        files = result["files"]
        counts = result["group_counts"]
        labels = GEO_GROUP_LABELS if result["geo"] else GROUP_LABELS
        review_keys = GEO_REVIEW_GROUP_KEYS if result["geo"] else REVIEW_GROUP_KEYS
        if result["new_endo"]:
            labels = {**NEW_ENDO_GROUP_LABELS, **GEO_GROUP_LABELS} if result["geo"] else NEW_ENDO_GROUP_LABELS
            review_keys = {"cards_review", *(GEO_REVIEW_GROUP_KEYS if result["geo"] else ())}
        if not result["grouped"]:
            labels = {"all": source_sheet}
        by_channel = {(file.group_key, file.channel): file for file in files}
        combined = {file.group_key: file for file in files if file.channel == "combined"}
        st.dataframe(pd.DataFrame([
            {
                "Group": label,
                "Accounts": counts[key],
                "Email rows": (sum(bool(record.get("email")) for record in combined[key].records) if key in combined else
                               by_channel[(key, "email")].count if (key, "email") in by_channel else 0),
                "Viber rows": (sum(bool(record.get("phone")) for record in combined[key].records) if key in combined else
                               by_channel[(key, "viber")].count if (key, "viber") in by_channel else 0),
            }
            for key, label in labels.items()
            if key not in review_keys or counts[key]
        ]), hide_index=True, width="stretch")
        if result["grouped"]:
            for key in labels:
                if key in review_keys and counts[key]:
                    st.warning(
                        f"{counts[key]:,} rows need review ({labels[key]}). "
                        "They are included in a separate review file."
                    )
        selected_file = st.selectbox(
            "File to preview", [file.filename for file in files],
            format_func=(lambda name: Path(name).with_suffix(".xlsx").name) if excel_output else str,
            key=f"preview_file_{hash(signature)}",
        )
        file = next(file for file in files if file.filename == selected_file)
        filename = Path(file.filename).with_suffix(".xlsx").name if excel_output else file.filename
        st.download_button(
            f"Download {filename}", partial(build_export_excel, file) if excel_output else partial(build_export_csv, file, protect_identifiers=result["protect_csv_identifiers"]),
            filename, mime=XLSX_MIME if excel_output else "text/csv",
            key=f"excel_download_{file.key}" if excel_output else f"download_{file.key}",
            on_click="ignore", type="primary",
            help="Excel files retain account IDs as exact text, with balances and dates in their source types." if excel_output else
            "CSV account numbers include a leading tab to retain all digits in Excel; phone keeps its ten-digit value." if not file.protect_csv_phone else
            "CSV account numbers and phones include a leading tab to retain all digits in Excel. Source IDs have no added prefix.",
        )
        show_preview(file.preview, file.count, file.headers)


def main() -> None:
    st.set_page_config(page_title="Security Bank | Blasting Automation", page_icon=str(BANK_ICON), layout="wide")
    ptp_inputs = None

    def render_ptp_page() -> None:
        render_reco_ptp(ptp_inputs)

    page = st.navigation([
        st.Page(render_blast_dashboard, title="DASHBOARD", icon=":material/dashboard:", url_path="DASHBOARD"),
        st.Page(render_workbook_page, title="GEO & RECO", icon=":material/folder_copy:", default=True),
        st.Page(render_ptp_page, title="RECO PTP", icon=":material/assignment:", url_path="RECO_PTP"),
        st.Page("pages/NEGATIVE_B2.py", title="NEGATIVE B2 & B4", icon=":material/compare_arrows:", url_path="NEGATIVE_B2"),
        st.Page("pages/AUTOSTAT.py", title="AUTOSTAT", icon=":material/mark_email_read:", url_path="AUTOSTAT"),
        st.Page("pages/SBC_INSURANCE.py", title="SBC INSURANCE", icon=":material/health_and_safety:", url_path="SBC_INSURANCE"),
        st.Page("pages/INBOUND_REPLY.py", title="INBOUND REPLY", icon=":material/inbox:", url_path="INBOUND_REPLY"),
        st.Page("pages/SCHEDULE.py", title="SCHEDULE", icon=":material/calendar_month:", url_path="SCHEDULE"),
    ])
    with workspace_page(page.url_path):
        # Keep the shared uploader in the entry point so its files follow page navigation.
        if page.url_path in ("", "DASHBOARD"):
            st.title(page.title)
            render_shared_workbooks(source_page=True)
        elif page.url_path == "RECO_PTP":
            ptp_inputs = st.container()
            render_shared_workbooks()
        else:
            with st.sidebar.expander("GEO & RECO workbooks"):
                render_shared_workbooks()
        page.run()


if __name__ == "__main__":
    main()
