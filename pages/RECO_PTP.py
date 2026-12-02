"""RECO PTP page entry point."""

from functools import partial
from hashlib import sha256
from pathlib import Path

import streamlit as st

from automation import XLSX_MIME, AutomationError, inspect_workbook
from branding import render_bank_branding
from exports import build_csv_zip, build_excel_zip, build_export_csv, build_export_excel
from reco_ptp import prepare_ptp_outputs
from upload_state import upload_widget_key


def render_reco_ptp() -> None:
    render_bank_branding()
    st.title("RECO PTP")

    source = st.file_uploader("PTP & PAID workbook", type=["xlsx"], key=upload_widget_key("reco_ptp_upload"))
    sheet_picker = st.container()
    geo_column, reco_column = st.columns(2)
    with geo_column:
        geo = st.file_uploader("GEO database", type=["xlsx"], key=upload_widget_key("reco_ptp_geo_upload"))
    with reco_column:
        reco = st.file_uploader("RECO database", type=["xlsx"], key=upload_widget_key("reco_ptp_reco_upload"))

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
    selected = sheet_picker.multiselect(
        "Sheets to automate",
        [sheet.name for sheet in sheets],
        key=upload_widget_key(f"reco_ptp_sheets_{source_digest}"),
        placeholder="Choose one or more sheets",
    )
    if not selected:
        return
    if geo is None or reco is None:
        st.info("Upload both databases to look up placements.")
        return

    selected_sheets = tuple(sheet.name for sheet in sheets if sheet.name in selected)
    geo_data, reco_data = geo.getvalue(), reco.getvalue()
    signature = ("campaign", source_digest, selected_sheets, sha256(geo_data).hexdigest(), sha256(reco_data).hexdigest())
    if previous is not None and previous[0] == signature:
        result = previous[1]
    else:
        try:
            with st.spinner("Looking up placements and preparing campaign files…"):
                result = prepare_ptp_outputs(data, selected_sheets, geo_data, reco_data)
        except AutomationError as exc:
            st.error(str(exc))
            return
    st.session_state["reco_ptp_result"] = (signature, result)
    if result.files:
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
    else:
        st.info("No matched accounts with valid Email or Viber contacts were found on the selected sheets.")

    with st.expander("Placement lookup details"):
        st.dataframe(result.summary, hide_index=True)
        st.download_button(
            "Download placement review (.xlsx)", result.placement_workbook,
            file_name=f"{Path(source.name).stem} - Placements.xlsx", mime=XLSX_MIME, on_click="ignore",
        )


if __name__ == "__main__":
    render_reco_ptp()
