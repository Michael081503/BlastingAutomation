"""RECO PTP page entry point."""

from dataclasses import dataclass
from functools import partial
from hashlib import sha256
from pathlib import Path

import streamlit as st

import agent_cycle_page
from automation import PTP_DATE_HEADER, XLSX_MIME, AutomationError, inspect_workbook
from branding import render_bank_branding
from exports import SOURCE_CMS_TAGGING_VERSION, build_csv_zip, build_excel_zip, build_export_csv, build_export_excel
from reco_ptp import (
    AFTER_PTP_WEEK, CONFLICTING_WORKBOOK_AGENT_CODES, EXCLUDED_PTP_STATUS, MISSING_PTP_DATE, PTP_DESTINATIONS,
    PTP_FOLLOW_UP, PTP_OUTPUT_VERSION, PTP_PAST_DUE, UNASSIGNED_DESTINATION,
    placement_database_sheets, prepare_ptp_outputs, ptp_agent_orders, ptp_week_end,
)
from upload_state import GEO_RECO_WORKBOOKS_KEY, upload_widget_key


@dataclass(frozen=True)
class LookupDatabase:
    name: str
    data: bytes
    digest: str
    sheets: tuple[str, ...]


def render_lookup_databases() -> dict[str, LookupDatabase]:
    previous = st.session_state.pop("reco_ptp_database_catalog", {})
    catalog = {}
    candidates: dict[str, list[LookupDatabase]] = {"GEO": [], "RECO": []}
    for name, data in st.session_state.get(GEO_RECO_WORKBOOKS_KEY, ()):
        if data is None:
            continue
        digest = sha256(data).hexdigest()
        if digest in catalog:
            continue
        try:
            groups = previous[digest] if digest in previous else placement_database_sheets(data)
        except AutomationError as exc:
            st.warning(f"Could not use {name} for placement lookup. {exc}")
            continue
        catalog[digest] = groups
        for label, sheets in groups.items():
            candidates[label].append(LookupDatabase(name, data, digest, sheets))
    if catalog:
        st.session_state["reco_ptp_database_catalog"] = catalog

    databases = {}
    for label, workbooks in candidates.items():
        if len(workbooks) == 1:
            databases[label] = workbooks[0]
            st.caption(f"{label} database from shared uploads · {workbooks[0].name}")
        elif workbooks:
            index = st.selectbox(
                f"{label} database from shared uploads", range(len(workbooks)),
                format_func=lambda index, choices=workbooks: choices[index].name,
                key=f"reco_ptp_database_{label.lower()}",
            )
            databases[label] = workbooks[index]
    if missing := [label for label in candidates if label not in databases]:
        st.info(f"Add {' and '.join(missing)} under **GEO & RECO databases** to look up placements.")
    return databases


def render_reco_ptp(inputs=None) -> None:
    render_bank_branding()
    if inputs is None:
        inputs = st.container()
    with inputs:
        st.title("RECO PTP")
        source = st.file_uploader("PTP & PAID workbook", type=["xlsx"], key=upload_widget_key("reco_ptp_upload"))
    databases = render_lookup_databases()

    previous = st.session_state.pop("reco_ptp_result", None)
    if source is None:
        return

    data = source.getvalue()
    try:
        sheets = inspect_workbook(data)
    except AutomationError as exc:
        st.error(str(exc))
        return

    if not sheets:
        st.error("The workbook has no worksheets.")
        return

    source_digest = sha256(data).hexdigest()
    selected = inputs.multiselect(
        "Sheets to automate",
        [sheet.name for sheet in sheets],
        key=upload_widget_key(f"reco_ptp_sheets_{source_digest}"),
        placeholder="Choose one or more sheets",
    )
    if not selected or len(databases) != 2:
        return

    selected_sheets = tuple(sheet.name for sheet in sheets if sheet.name in selected)
    geo, reco = databases["GEO"], databases["RECO"]
    today = agent_cycle_page.manila_today()
    week_end = ptp_week_end(today)
    try:
        agent_orders = ptp_agent_orders(today)
    except AutomationError as exc:
        st.error(str(exc))
        return
    signature = (PTP_OUTPUT_VERSION, PTP_DESTINATIONS, PTP_PAST_DUE, PTP_FOLLOW_UP, PTP_DATE_HEADER,
                 today, week_end, source_digest, selected_sheets, geo.digest, geo.sheets, reco.digest, reco.sheets,
                 SOURCE_CMS_TAGGING_VERSION, tuple(agent_orders.items()))
    if previous is not None and previous[0] == signature:
        result = previous[1]
    else:
        try:
            with st.spinner("Looking up placements and preparing campaign files…"):
                result = prepare_ptp_outputs(
                    data, selected_sheets, geo.data, reco.data, database_sheets={"GEO": geo.sheets, "RECO": reco.sheets},
                    today=today, agent_orders=agent_orders,
                )
        except AutomationError as exc:
            st.error(str(exc))
            return
    st.session_state["reco_ptp_result"] = (signature, result)
    excluded = sum(row[EXCLUDED_PTP_STATUS] for row in result.summary)
    if excluded:
        st.info(f"Excluded {excluded:,} rows with RPS or REPTP in Status Code.")
    missing_dates = sum(row[MISSING_PTP_DATE] for row in result.summary)
    if missing_dates:
        st.warning(f"{missing_dates:,} matched rows need a valid PTP Date before export. See Placement lookup details.")
    unassigned = sum(row[UNASSIGNED_DESTINATION] for row in result.summary)
    if unassigned:
        st.warning(f"{unassigned:,} matched rows need a destination before export. See Placement lookup details.")
    deferred = sum(row[AFTER_PTP_WEEK] for row in result.summary)
    if deferred:
        st.info(f"Holding {deferred:,} matched rows with PTP dates after Sunday, {week_end:%d %b %Y}.")
    conflicting_codes = sum(row[CONFLICTING_WORKBOOK_AGENT_CODES] for row in result.summary)
    if conflicting_codes:
        st.warning(f"{conflicting_codes:,} rows have conflicting workbook agent codes and use lookup or roster assignments.")
    if result.files:
        st.caption(
            "PL Recovery includes BEL and other loans. L1 covers card levels 1 through 5, "
            "L6 covers card level 6. Area exports are split into R3 and Mindanao."
        )
        st.caption(
            f"The Manila cutoff is Sunday, {week_end:%d %b %Y}. "
            f"{PTP_FOLLOW_UP} covers today through the cutoff. {PTP_PAST_DUE} covers dates before today. "
            "Both put the source PTP date in OB and the product in Promo."
        )
        st.caption(
            "RECO PTP recognizes agent codes from the workbook values and fills CHCode and Monthly. "
            "Rows without a single recognized workbook agent use the lookup database or agent roster."
        )
        output_format = st.selectbox("Output files", ("CSV (.csv)", "Excel (.xlsx)"), key="reco_ptp_output_format")
        excel = output_format == "Excel (.xlsx)"
        build_archive = build_excel_zip if excel else build_csv_zip
        st.download_button(
            "Download Email and Viber ZIP", partial(build_archive, result.files),
            file_name="RECO PTP - Campaign files.zip", mime="application/zip", on_click="ignore", type="primary",
        )
        for file in result.files:
            filename = Path(file.filename).with_suffix(".xlsx").name if excel else file.filename
            build_file = build_export_excel if excel else build_export_csv
            st.download_button(
                f"Download {filename}", partial(build_file, file), file_name=filename,
                mime=XLSX_MIME if excel else "text/csv", on_click="ignore", key=f"reco_ptp_download_{file.filename}",
            )
    elif not (missing_dates or unassigned or deferred):
        st.info("No matched accounts with valid Email or Viber contacts were found on the selected sheets.")

    with st.expander("Placement lookup details"):
        st.dataframe(result.summary, hide_index=True)
        st.download_button(
            "Download placement review (.xlsx)", result.placement_workbook,
            file_name=f"{Path(source.name).stem} - Placements.xlsx", mime=XLSX_MIME, on_click="ignore",
        )


if __name__ == "__main__":
    from streamlit.runtime.scriptrunner import get_script_run_ctx

    context = get_script_run_ctx(suppress_warning=True)
    if context and Path(context.main_script_path).resolve() != Path(__file__).resolve():
        # A direct link can reach this script before the app registers navigation.
        from app import main

        main()
    else:
        render_reco_ptp()
