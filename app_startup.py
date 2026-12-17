"""Refresh cached application modules after a Streamlit code update."""

from __future__ import annotations

import importlib
from pathlib import Path
import sys
from threading import RLock
from time import sleep


# Retain the same lock if this helper is explicitly reloaded during development.
if "_REFRESH_LOCK" not in globals():
    _REFRESH_LOCK = RLock()
STARTUP_RECOVERY_VERSION = 1
STARTUP_INTERFACE_VERSION = 27
_MAX_REFRESH_ATTEMPTS = 3


def _evicted_application_module(error: KeyError | ImportError) -> str | None:
    """Recognize import machinery losing an application module, not application errors."""
    traceback = error.__traceback__
    while traceback is not None and traceback.tb_next is not None:
        traceback = traceback.tb_next
    if traceback is None:
        return None
    frame = traceback.tb_frame
    origin = frame.f_globals.get("__name__")
    if isinstance(error, KeyError):
        if (origin not in {"importlib._bootstrap", "_frozen_importlib"}
                or frame.f_code.co_name not in {"_load_unlocked", "_find_and_load", "_find_and_load_unlocked", "_exec"}
                or len(error.args) != 1):
            return None
        name = error.args[0]
    else:
        if origin not in {"importlib", "importlib._bootstrap", "_frozen_importlib"}:
            return None
        name = error.name
    if (not isinstance(name, str) or not name.isidentifier() or name in sys.modules
            or not (Path(__file__).resolve().parent / f"{name}.py").is_file()):
        return None
    return name


def _has_required_name(module: object, name: str) -> bool:
    value = module
    try:
        for part in name.split("."):
            value = value[part] if isinstance(value, dict) else getattr(value, part)
    except (AttributeError, KeyError):
        return False
    return True


def refresh_application_modules() -> set[str]:
    """Serialize refreshes across sessions and recover a bounded import-cache race."""
    with _REFRESH_LOCK:
        refreshed = set()
        for attempt in range(_MAX_REFRESH_ATTEMPTS):
            try:
                return _refresh_application_modules(refreshed)
            except (KeyError, ImportError) as error:
                evicted = _evicted_application_module(error)
                if evicted is None or attempt == _MAX_REFRESH_ATTEMPTS - 1:
                    raise
                # Replay the dependency pass so cached consumers receive the new module.
                refreshed.add(evicted)
                importlib.invalidate_caches()
                sleep(0.05)
    raise RuntimeError("Application startup did not complete.")


def _refresh_application_modules(refreshed: set[str]) -> set[str]:
    """Reload missing interfaces and their dependents in dependency order.

    A running cloud process can retain modules from before a deployment. Only
    refresh modules when required names are missing, so routine reruns keep
    exception and dataclass identities stable.
    """
    modules = (
        ("upload_state", ("CLEAR_UPLOADS_VERSION", "WORKSPACE_ACTIONS_VERSION", "B4_UPLOADS_VERSION", "B4_AUTOSTAT_UPLOADS_VERSION", "CAMPAIGN_FORMAT_SETTINGS_VERSION", "EXCEL_SAFE_CSV_SETTINGS_VERSION", "SBC_INSURANCE_UPLOADS_VERSION", "SBC_INSURANCE_MASTERLIST_UPLOADS_VERSION", "SBC_INSURANCE_AUTOMATIC_STATUS_SETTINGS_VERSION", "INBOUND_REPLY_UPLOADS_VERSION", "VIBER_REPLY_UPLOADS_VERSION", "EMAIL_REPLY_UPLOADS_VERSION", "INBOUND_MANUAL_TOTALS_VERSION", "SMS_REPLY_UPLOADS_VERSION", "SOURCE_CAMPAIGN_UPLOADS_VERSION", "EMAIL_CAMPAIGN_LOOKUP_UPLOADS_VERSION", "INBOUND_LOOKUP_FALLBACK_CACHE_KEY", "INBOUND_TOTALS_UPLOAD_KEY", "ENCRYPTED_SOURCE_UPLOADS_VERSION", "NEW_ENDO_OUTPUT_UPLOADS_VERSION", "GEO_RECO_WORKBOOKS_KEY", "GEO_RECO_SHEET_LAYOUTS_KEY", "ACCOUNT_UID_ARCHIVE_KEY", "upload_widget_key", "clear_all_files", "render_clear_all_files"), ()),
        ("branding", (
            "render_bank_branding", "BANK_ICON", "CHRISTMAS_THEME_VERSION", "SNOWFALL_VERSION", "CHRISTMAS_SPIDERMAN_VERSION",
            "render_clear_all_files", "workspace_page",
        ), ("upload_state",)),
        ("email_validation", ("EMAIL_VALIDATION_VERSION", "validated_email"), ()),
        ("phone_validation", ("PHONE_NORMALIZATION_VERSION", "validated_phone", "first_valid_phone"), ()),
        ("export_config", (
            "CHANNEL_SUFFIXES", "OUTPUT_FILENAMES", "OUTPUT_FOLDER", "ZIP_FILENAME",
            "GEO_OUTPUT_FILENAMES", "GEO_ZIP_FILENAME", "AUTOSTAT_BEL_FILENAMES",
            "GEO_LOANS_FILENAMES_VERSION",
            "AUTOSTAT_B2_FILENAMES", "AUTOSTAT_B4_FILENAMES", "COLLECTION_AGENTS",
            "GEO_RECO_AGENTS", "GEO_RECO_CYCLE_START",
            "GEO_AGENTS", "GEO_AGENT_ROSTER_VERSION",
            "RECO_DOCLASS_BY_FILENAME",
            "NEW_ENDO_OUTPUT_FILENAMES", "NEW_ENDO_AGENT_CODES", "NEW_ENDO_CMS_AGENT_NAMES",
            "GEO_OUTPUT_FILENAMES.mindanao_qualified_cards", "GEO_OUTPUT_FILENAMES.r3_qualified_cards",
        ), ()),
        ("automation", (
            "MAPPING_VERSION", "OPTIONAL_FIELD_MAPPING", "OPTIONAL_FIELD_MAPPING.CMS", "CMS_TAGGINGS_HEADER",
            "CSV_OUTPUT_ENCODINGS",
            "CAMPAIGN_SOURCE_UID_HEADER", "SOURCE_ID_HEADERS",
            "ASSIGNMENT_SCHEME_VERSION", "assignment_scheme_level",
            "NEW_ENDO_SOURCE_VERSION",
            "TAG_TO_CHCODE_VERSION",
            "PHONE_NORMALIZATION_VERSION", "first_valid_phone",
            "PRODUCT_NORMALIZATION_VERSION", "normalize_product",
            "create_default_csv_template",
            "DERIVED_TEMPLATE_HEADERS", "geo_doclass",
            "ASSIGNMENT_TEMPLATE_HEADERS", "PTP_DATE_HEADER",
            "campaign_output_headers", "template_column_positions",
            "SheetInfo.available_fields", "inspect_source_sheet",
            "SheetInfo.headers", "source_column_positions", "preview_source_rows",
            "WORKBOOK_READER_VERSION",
            "read_overall_account_uids",
            "SOURCE_SHEET_SELECTION_VERSION", "default_source_sheet",
            "OB_SORT_VERSION", "ob_sort_key",
            "RECO_DOCLASS_WRITER_VERSION",
            "AUTOSTAT_COLUMN_FORMAT_VERSION",
            "ACTIVITY_TEXT_COLUMNS_VERSION",
            "write_text_csv_sheet",
            "write_typed_template_sheet",
            "MappedData.valid_email_rows", "MappedData.missing_email_rows",
        ), ("email_validation", "phone_validation")),
        ("workbook_password", ("ENCRYPTED_WORKBOOK_VERSION", "needs_workbook_password", "unlock_workbook"), ("automation",)),
        ("agent_cycle", (
            "AGENT_CYCLE_VERSION", "AgentCycle", "load_cycle", "save_cycle", "cycle_agents", "assign_agents_to_accounts", "reorder_cycle",
        ), ("automation", "export_config")),
        ("agent_availability", (
            "AGENT_AVAILABILITY_VERSION", "agent_roster", "available_agents", "save_available_agents",
        ), ("automation", "export_config")),
        ("agent_availability_page", (
            "AGENT_AVAILABILITY_PAGE_VERSION", "AGENT_ABSENCE_CHECKBOX_VERSION", "render_agent_availability",
        ), ("agent_availability", "automation")),
        ("exports", (
            "GEO_GROUP_LABELS", "GEO_PRODUCT_GROUP_LABELS", "GEO_REVIEW_GROUP_KEYS", "build_geo_exports",
            "GEO_FILENAME_CONFIG_VERSION",
            "GEO_LOANS_VERSION", "GEO_LOAN_PRODUCTS",
            "GROUPED_SHEET_EXPORT_VERSION",
            "EXCEL_EXPORT_VERSION", "build_export_excel", "build_excel_zip",
            "TYPED_EXCEL_EXPORT_VERSION", "ExportFile.__dataclass_fields__.records",
            "CAMPAIGN_OUTPUT_FORMAT_VERSION", "CSV_CAMPAIGN_DEFAULT_VERSION", "campaign_output_files",
            "EXCEL_SAFE_CSV_VERSION", "build_export_csv", "build_csv_zip",
            "CSV_PROTECTED_IDENTIFIER_FIELDS",
            "ACTIVITY_CSV_IDENTIFIERS_VERSION",
            "REQUIRED_CSV_PROTECTION_VERSION",
            "AGENT_ASSIGNMENT_EXPORT_VERSION",
            "RECO_ONLY_AGENTS_VERSION",
            "GEO_FIXED_AGENTS_VERSION",
            "GEO_AGENT_AVAILABILITY_VERSION",
            "RECO_DOCLASS_VERSION", "reco_doclass", "ExportFile.__dataclass_fields__.doclass",
            "SOURCE_MEMBERSHIP_VERSION", "source_account_counts", "validate_source_exports",
            "SOURCE_CMS_TAGGING_VERSION", "new_endo_cms_assignment",
            "build_account_uid_zip",
            "NEW_ENDO_COMBINED_OUTPUT_VERSION", "NEW_ENDO_GROUP_LABELS", "build_new_endo_exports", "split_new_endo_areas",
            "ExportFile.__dataclass_fields__.protect_csv_phone",
        ), ("email_validation", "export_config", "automation", "agent_cycle")),
        ("folder_output", ("save_files_to_folder", "FOLDER_OUTPUT_VERSION"), ("automation", "exports")),
        ("agent_order", ("AGENT_ORDER_VERSION", "AGENT_ORDER_CALLBACK_VERSION", "AGENT_NATIVE_ROWS_VERSION", "render_agent_order"), ("agent_availability_page",)),
        ("agent_cycle_page", ("AGENT_CYCLE_PAGE_VERSION", "AGENT_DRAG_ORDER_VERSION", "AGENT_STABLE_ORDER_VERSION", "RECO_AGENT_AVAILABILITY_VERSION", "RECO_AGENT_VISIBLE_SECTION_VERSION", "RECO_AGENT_IMMEDIATE_PANEL_VERSION", "render_agent_cycle"), ("agent_cycle", "agent_order", "folder_output", "agent_availability_page")),
        ("autostat", (
            "AUTOSTAT_VERSION", "AUTOSTAT_REMARK_BY", "PREFERRED_ACCOUNT_HEADER", "EMAIL_HEADERS", "VIBER_HEADERS", "build_autostat_exports",
            "AUTOSTAT_24_HOUR_TIME_VERSION", "AUTOSTAT_SLASH_DATE_VERSION", "AUTOSTAT_VIBER_STATUS_VERSION",
            "AUTOSTAT_MONTH_FIRST_AM_PM_VERSION",
            "AUTOSTAT_TIME_TEXT_VERSION",
            "build_bel_exports", "has_bel_primary_keys",
            "ACCOUNT_DEDUP_VERSION", "ACCOUNT_IDENTITY_VERSION", "unique_account_contacts", "_source_id_column",
            "COMPILED_OUTPUT_VERSION", "BLANK_TIMESTAMP_VERSION",
            "AUTOSTAT_EXCLUSIONS_VERSION", "autostat_source_excluded",
            "CONTACT_VALIDATION_VERSION", "_validated_candidates",
            "PHONE_NORMALIZATION_VERSION", "validated_phone",
            "ACCOUNT_TEXT_EXPORT_VERSION", "build_autostat_excel",
            "ACCOUNT_NUMBER_NORMALIZATION_VERSION", "account_number_text",
            "ACCOUNT_INTEGRITY_VERSION", "EXCEL_CHANNEL_OUTPUT_VERSION",
            "SOURCE_ROW_SKIP_VERSION", "ContactRows.__dataclass_fields__.source_error_rows",
            "build_autostat_channel_excel", "build_autostat_excel_zip",
            "ContactRows.__dataclass_fields__.email_ob_values", "ContactRows.__dataclass_fields__.phone_ob_values",
        ), ("automation", "email_validation", "export_config", "exports")),
        ("autostat_downloads", ("AUTOSTAT_DOWNLOADS_VERSION", "ZIP_FORMAT_VERSION", "render_autostat_downloads"), ("autostat", "automation", "exports")),
        ("geo_autostat", (
            "GEO_AUTOSTAT_VERSION", "GEO_FINANCING_ACCOUNT_VERSION", "mapped_contact_source", "render_geo_autostat",
            "GEO_AUTOSTAT_CHANNEL_DOWNLOADS_VERSION",
            "GEO_AUTOSTAT_SHARED_DOWNLOADS_VERSION", "render_autostat_downloads",
            "AUTOSTAT_VISIBLE_DOWNLOADS_VERSION",
        ), ("autostat", "autostat_downloads", "automation", "email_validation", "folder_output")),
        ("b2_matching", (
            "B2_MATCHING_VERSION", "build_b2_exports", "DATAGRID_ROUTING_VERSION", "is_datagrid_sheet",
            "B2_TEMPLATE_VERSION", "B2_TEMPLATE_HEADERS",
            "B2_CONTACT_PRIORITY_VERSION",
            "B2_B4_CONTACT_HEADERS_VERSION",
            "B2_BUCKET_DIAGNOSTICS_VERSION",
            "B2_UPLOAD_ROLES_VERSION", "is_sbc_database_sheet", "validate_b2_source",
            "B4_MATCHING_VERSION", "build_b4_exports", "B2_B4_AGENTS_VERSION",
            "B2_B4_OB_SORT_VERSION",
            "B2_B4_AVAILABILITY_VERSION",
            "SPM_ENDORSEMENT_VERSION",
        ), ("autostat", "automation", "export_config")),
        ("b2_page", ("render_b2_page", "BROWSER_DOWNLOADS_ONLY_VERSION", "B4_PAGE_VERSION", "B2_COMPACT_DOWNLOADS_VERSION", "ZIP_FORMAT_VERSION", "B2_B4_CSV_PROTECTION_VERSION", "upload_widget_key", "render_agent_availability"), ("b2_matching", "autostat", "automation", "exports", "folder_output", "export_config", "upload_state", "agent_availability_page")),
        ("b2_autostat", (
            "B2_AUTOSTAT_VERSION", "B2_EMAIL_HEADERS", "B2_PHONE_HEADERS", "BUCKET_AUTOSTAT_WORKBOOK", "B2ActivitySource",
            "TEN_DIGIT_PHONE_VERSION",
            "b2_metadata_columns", "build_b2_autostat_exports", "B2_PRIMARY_KEY_VERSION", "b2_account_sheet",
            "B2_COLLECTOR_TERMS_VERSION",
            "B2_B4_REMARK_DATE_VERSION",
            "B4_AUTOSTAT_VERSION", "build_b4_autostat_exports",
        ), ("autostat", "automation")),
        ("sbc_insurance", ("SBC_INSURANCE_VERSION", "SBC_INSURANCE_MASTERLIST_VERSION", "SBC_INSURANCE_AUTOMATIC_STATUS_VERSION", "SBC_INSURANCE_INCLUDED_STATUSES", "read_insurance_source", "prepare_insurance", "build_filtered_datagrid", "inspect_insurance_masterlist", "read_insurance_masterlist"), ("automation", "exports", "autostat", "email_validation")),
        ("sbc_insurance_page", ("SBC_INSURANCE_PAGE_VERSION", "render_sbc_insurance"), ("sbc_insurance", "automation", "exports", "upload_state")),
        ("blast_schedule", ("MIN_PLANNED_CHANNELS", "BlastDay", "build_schedule", "load_overrides", "save_override"), ()),
        ("inbound_reply", ("VIBER_REPLY_VERSION", "VIBER_REPLY_WINDOW_DAYS", "VIBER_AGENT_TOUCH_VERSION", "MONTHLY_VIBER_CUSTOMER_CREATORS", "filter_monthly_viber_customers", "SMS_CLIENT_TOUCH_VERSION", "SMS_AGENT_WORKED_VERSION", "CUSTOMER_REPLY_POPULATION_VERSION", "CAMPAIGN_COLUMN_ALIASES_VERSION", "BANK_CAMPAIGN_HEADERS", "INBOUND_CSV_DELIMITER_VERSION", "SBF_CAMPAIGN_EXCLUSION_VERSION", "VIBER_CAMPAIGN_REPLIED_VERSION", "VIBER_AGENT_REPLIED_SOURCE", "VIBER_PHONE_MATCHING_VERSION", "VIBER_MATCH_MODE", "VIBER_UNREPLIED_WORKBOOK_VERSION", "match_viber_sources", "match_client_touches.__kwdefaults__.monthly_activity", "read_reply_source", "combine_reply_rows", "reply_day", "reply_timestamp", "in_report_month", "matches_reply_time", "build_unreplied_workbook", "replied_records", "build_reply_workbook", "normalized_campaign", "inbound_campaign_label", "ReplySource.unmatched_records", "ReplyRecord.lookup_phones", "ReplyRecord.placement_phone", "ViberReplyReport.__dataclass_fields__.agent_activity_available", "PL_RECOVERY_CAMPAIGN", "SBLEGAL_CAMPAIGN", "R3_CAMPAIGN", "append_report_detail_rows", "fit_report_text", "INBOUND_MESSAGE_COLUMN_WIDTH", "EXCEL_MAX_ROW_HEIGHT"), ()),
        ("reco_ptp", ("placement_database_sheets", "prepare_ptp_outputs", "PTP_FOLLOW_UP", "MISSING_PTP_DATE", "EXCLUDED_PTP_STATUS",
                      "PTP_DESTINATIONS", "UNASSIGNED_DESTINATION", "AFTER_PTP_WEEK", "CONFLICTING_WORKBOOK_AGENT_CODES", "ptp_week_end"),
         ("automation", "autostat", "exports", "email_validation", "phone_validation", "folder_output", "inbound_reply")),
        ("pages.RECO_PTP", ("render_reco_ptp",), ("automation", "branding", "exports", "reco_ptp", "upload_state")),
        ("inbound_email", ("EMAIL_REPLY_VERSION", "EMAIL_REPLY_WINDOW_DAYS", "EMAIL_CAMPAIGN_LOOKUP_VERSION", "SBC_INSURANCE_EMAIL_CAMPAIGN", "read_email_source", "match_email_sources", "merge_email_sources", "build_email_unreplied_workbook", "EmailSource.unmatched_records", "EmailSource.workbook_placements", "EmailSource.sbf_rows_excluded", "EmailReplyReport.worked_by_campaign"), ("email_validation", "inbound_reply")),
        ("inbound_campaign_lookup", ("EMAIL_CAMPAIGN_LOOKUP_VERSION", "PHONE_CAMPAIGN_LOOKUP_VERSION", "BUCKET_CAMPAIGN_LOOKUP_VERSION", "B4_PRIMARY_EMAIL_LOOKUP_VERSION", "LOOKUP_CAMPAIGN_LABELS_VERSION", "REGULAR_LEVEL_GROUPING_VERSION", "PL_RECOVERY_PRODUCT_LOOKUP_VERSION", "EmailCampaignLookup.with_fallback", "EmailCampaignLookup.area_phones", "EmailCampaignLookup.active_ticket_counts", "EmailCampaignLookup.bucket_active_ticket_counts", "read_email_campaign_source", "build_email_campaign_lookup", "apply_email_campaign_lookup", "apply_phone_campaign_lookup", "read_saved_campaign_lookup_files", "save_campaign_lookup_files"), ("inbound_email", "inbound_reply")),
        ("inbound_summary", ("INBOUND_SUMMARY_VERSION", "BLAST_PERCENTAGE_FORMULAS_VERSION", "OVERALL_BLAST_COVERAGE_VERSION", "overall_blast_row", "overall_blast_formula", "CUSTOMER_EMAIL_REPLY_LABELS_VERSION", "ALL_CHANNEL_REPLY_LABELS_VERSION", "CHANNEL_UNREPLIED_SHEETS_VERSION", "AGENT_REPLIED_SHEET_VERSION", "SOURCE_CAMPAIGN_LABELS_VERSION", "read_summary_totals", "report_heading", "summary_rows", "build_summary_workbook", "build_client_accounts_workbook", "build_unmatched_workbook", "fit_report_text", "percentage_formula"), ("inbound_reply", "inbound_email")),
        ("inbound_reply_page", ("INBOUND_REPLY_PAGE_VERSION", "VIBER_MATCHING_PAGE_VERSION", "EMAIL_MATCHING_PAGE_VERSION", "GROUPED_SUMMARY_OUTPUT_VERSION", "VISIBLE_WORKSPACE_SECTIONS_VERSION", "SMS_MATCHING_PAGE_VERSION", "AGENT_FIRST_UPLOADS_VERSION", "READABLE_SUMMARY_HEADERS_VERSION", "REPORT_SETTINGS_REMOVED_VERSION", "PL_RECOVERY_LOOKUP_VERSION", "EMAIL_CAMPAIGN_LOOKUP_VERSION", "PHONE_CAMPAIGN_LOOKUP_VERSION", "read_viber_uploads", "prepare_campaign_inputs", "render_campaign_lookup", "render_inbound_reply"), ("upload_state", "inbound_reply", "inbound_email", "inbound_campaign_lookup", "inbound_summary")),
        ("autostat_page", (
            "render_autostat", "AUTOSTAT_PAGE_VERSION", "COMPACT_SUMMARY_VERSION", "GROUPED_SOURCE_SETTINGS_VERSION",
            "B2_UPLOAD_VERSION", "DEDICATED_BUCKET_UPLOADS_VERSION", "BUCKET_UPLOAD_TYPE", "upload_widget_key",
            "AUTOSTAT_AUTOMATIC_UPLOADS_VERSION", "BROWSER_DOWNLOADS_ONLY_VERSION",
            "AUTOSTAT_VISIBLE_SETTINGS_VERSION",
        ), ("autostat", "autostat_downloads", "b2_autostat", "automation", "folder_output", "export_config", "upload_state")),
    )
    for name, required, dependencies in modules:
        module = importlib.import_module(name)
        if any(not _has_required_name(module, attribute) for attribute in required) or refreshed.intersection(dependencies):
            module = importlib.reload(module)
            refreshed.add(name)
        missing = [attribute for attribute in required if not _has_required_name(module, attribute)]
        if missing:
            raise ImportError(
                f"{name} is missing required names: {', '.join(missing)}. "
                "Deploy all files from the latest GitHub commit and reboot the Streamlit app."
            )
    return refreshed
