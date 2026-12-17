"""Clear uploaded files and their prepared outputs across all application pages."""

from __future__ import annotations

import re

import streamlit as st


CLEAR_UPLOADS_VERSION = 1
WORKSPACE_ACTIONS_VERSION = 1
B4_UPLOADS_VERSION = 1
B4_AUTOSTAT_UPLOADS_VERSION = 1
CAMPAIGN_FORMAT_SETTINGS_VERSION = 1
EXCEL_SAFE_CSV_SETTINGS_VERSION = 1
SBC_INSURANCE_UPLOADS_VERSION = 1
SBC_INSURANCE_MASTERLIST_UPLOADS_VERSION = 1
SBC_INSURANCE_AUTOMATIC_STATUS_SETTINGS_VERSION = 1
INBOUND_REPLY_UPLOADS_VERSION = 1
VIBER_REPLY_UPLOADS_VERSION = 1
EMAIL_REPLY_UPLOADS_VERSION = 1
INBOUND_MANUAL_TOTALS_VERSION = 1
SMS_REPLY_UPLOADS_VERSION = 1
SOURCE_CAMPAIGN_UPLOADS_VERSION = 1
EMAIL_CAMPAIGN_LOOKUP_UPLOADS_VERSION = 1
ENCRYPTED_SOURCE_UPLOADS_VERSION = 1
NEW_ENDO_OUTPUT_UPLOADS_VERSION = 1
UPLOAD_GENERATION_KEY = "_upload_generation"
INBOUND_LOOKUP_FALLBACK_CACHE_KEY = "inbound_reply_lookup_fallback"
INBOUND_TOTALS_UPLOAD_KEY = "inbound_reply_totals_upload"
GEO_RECO_WORKBOOKS_KEY = "geo_reco_workbooks"
ACCOUNT_UID_ARCHIVE_KEY = "geo_reco_account_uid_archive"
GEO_RECO_SHEET_LAYOUTS_KEY = "geo_reco_sheet_layouts"
UPLOAD_KEYS = (
    "source_upload", "template_upload", "geo_b2_autostat_uploads", "dashboard_bounce_upload",
    "reco_ptp_upload", "reco_ptp_geo_upload", "reco_ptp_reco_upload",
    "autostat_uploads", "autostat_b2_uploads", "b2_database_upload", "b2_grid_upload",
    "b4_database_upload", "b4_grid_upload",
    "autostat_b4_uploads", "b4_autostat_uploads",
    "sbc_insurance_upload", "sbc_insurance_masterlist_upload",
    "inbound_reply_sms_1_upload", "inbound_reply_sms_2_upload",
    "inbound_reply_email_1_upload", "inbound_reply_email_2_upload",
    "inbound_reply_viber_1_upload", "inbound_reply_viber_2_upload",
    "inbound_reply_email_lookup_uploads", INBOUND_TOTALS_UPLOAD_KEY,
)
FILE_STATE_KEYS = {
    ACCOUNT_UID_ARCHIVE_KEY,
    "result", "source_info", "template_info", "source_previews", "sheet_output_modes",
    GEO_RECO_WORKBOOKS_KEY, GEO_RECO_SHEET_LAYOUTS_KEY, "blast_dashboard_counts", "dashboard_bounce_summary",
    "reco_ptp_result", "reco_ptp_database_catalog",
    "geo_autostat_result", "geo_b2_autostat_result", "geo_b2_autostat_source_info",
    "autostat_result", "autostat_source_info", "autostat_b2_result", "autostat_b2_source_info",
    "b2_result", "b2_source_info", "b4_result", "b4_source_info",
    "autostat_b4_result", "autostat_b4_source_info", "b4_autostat_result", "b4_autostat_source_info",
    "sbc_insurance_result", "sbc_insurance_source_info",
    "inbound_reply_viber_result",
    "inbound_reply_email_result",
    "inbound_reply_sms_result",
    "inbound_reply_campaign_labels",
    "inbound_reply_email_lookup",
    INBOUND_LOOKUP_FALLBACK_CACHE_KEY,
}
FILE_STATE_PREFIXES = (
    "new_endo_source_",
    "source_password_",
    "reco_ptp_sheets_", "reco_ptp_database_",
    "source_sheet_", "template_sheet_", "source_header_", "template_header_", "dashboard_source_",
    "manual_mapping_", "source_mapping_", "output_mode_", "preview_file_",
    "download_", "excel_download_", "b2_sheet_", "b2_header_", "b2_preview_",
    "autostat_preview_", "autostat_b2_preview_", "geo_b2_autostat_preview_",
    "b4_sheet_", "b4_header_", "b4_preview_",
    "autostat_b4_preview_", "b4_autostat_preview_",
    "sbc_insurance_sheet_", "sbc_insurance_header_",
    "sbc_insurance_master_sheet_", "sbc_insurance_master_header_",
)
SETTINGS_KEYS = {"campaign_output_format", "campaign_csv_protect_ids", "csv_file_type", "output_folder", "autostat_upload_type", "b2_csv_type", "b2_output_folder", "b4_csv_type", "b4_output_folder", "b4_use_database_accounts",
                 "reco_ptp_output_format",
                 "sbc_insurance_output_format", "sbc_insurance_csv_type",
                 "inbound_reply_campaign", "inbound_reply_date", "inbound_reply_sent_to_ops",
                 "inbound_reply_campaign_totals"} | {
    prefix + suffix
    for prefix in ("autostat_", "autostat_b2_", "autostat_b4_", "b4_autostat_", "geo_b2_autostat_", "geo_autostat_")
    for suffix in ("output_format", "csv_file_type", "remark_by", "collector", "blank_time",
                   "current_time", "date", "time", "default_time", "output_folder")
}


def upload_widget_key(name: str) -> str:
    """Replace uploader widgets after clearing so old browser selections cannot return."""
    generation = st.session_state.get(UPLOAD_GENERATION_KEY, 0)
    return f"{name}_clear_{generation}" if generation else name


def clear_all_files() -> None:
    """Remove only file-related session state; keep the user's page and settings."""
    generation = st.session_state.get(UPLOAD_GENERATION_KEY, 0) + 1
    settings = dict(st.session_state.get("_retained_upload_settings", {}))
    settings.update({key: st.session_state[key] for key in SETTINGS_KEYS if key in st.session_state})
    st.session_state["_retained_upload_settings"] = settings
    for key in list(st.session_state):
        if (
            key in FILE_STATE_KEYS or key in UPLOAD_KEYS
            or key.startswith(FILE_STATE_PREFIXES)
            or any(key.startswith(name + "_clear_") for name in UPLOAD_KEYS)
            or re.match(r"(?:autostat|autostat_b2|autostat_b4|b4_autostat|geo_b2_autostat)_\d+_", key)
        ):
            del st.session_state[key]
    st.session_state[UPLOAD_GENERATION_KEY] = generation


def render_clear_all_files() -> None:
    # Conditional log controls disappear with their uploads. Keep those settings
    # independently of Streamlit's cleanup of widgets that are no longer shown.
    settings = st.session_state.get("_retained_upload_settings", {})
    for key in settings:
        if key in st.session_state:
            settings[key] = st.session_state[key]
        else:
            st.session_state[key] = settings[key]
    st.button(
        "Clear all files", key="clear_all_files", on_click=clear_all_files,
        help="Clears uploaded files and prepared downloads on every page. Your settings are kept.",
    )
