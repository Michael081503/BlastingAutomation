"""Show Email and Viber account counts for an uploaded GEO or RECO worksheet."""

from __future__ import annotations

import re
from hashlib import sha256
from pathlib import Path

import streamlit as st

from automation import (
    MAPPING_VERSION, WORKBOOK_READER_VERSION, AutomationError, assignment_scheme_level,
    default_source_sheet, inspect_workbook, normalize_header, read_source,
)
from upload_state import GEO_RECO_SHEET_LAYOUTS_KEY, GEO_RECO_WORKBOOKS_KEY


def placement_counts(records: list[dict]) -> list[dict]:
    """Count the mapped source rows eligible for each channel in each placement and area."""
    groups = {}
    for record in records:
        area = " ".join(str(record.get("AREA") or "").split())
        area = {"r3": "Region 3", "region3": "Region 3", "mindanao": "Mindanao"}.get(normalize_header(area), area)
        level = record.get("level")
        placement = " ".join(str(assignment_scheme_level(level) if level is not None else "").split())
        number = re.fullmatch(r"(\d+)(?:\.0+)?", placement)
        if number:
            placement = f"Level {int(number[1])}"
        group = groups.setdefault(
            (area.casefold(), placement.casefold()),
            {"Area": area, "Placement": placement, "Email": 0, "Viber": 0},
        )
        group["Email"] += record["email"] is not None
        group["Viber"] += record["phone"] is not None
    return [groups[key] for key in sorted(groups)]


def render_blast_dashboard() -> None:
    workbooks = st.session_state.get(GEO_RECO_WORKBOOKS_KEY, [])
    if not workbooks:
        st.session_state.pop("blast_dashboard_counts", None)
        st.info("Upload a GEO or RECO workbook to see its blast counts.")
        return

    prepared = st.session_state.get("result") or {}
    prepared_digest = prepared.get("source_sha256")
    workbook_index = 0
    if len(workbooks) > 1:
        default_workbook = next(
            (index for index, (_, data) in enumerate(workbooks)
             if prepared_digest and data is not None and sha256(data).hexdigest() == prepared_digest),
            0,
        )
        workbook_index = st.selectbox(
            "Workbook to summarize", range(len(workbooks)), index=default_workbook,
            format_func=lambda index: workbooks[index][0], key="dashboard_source_workbook",
        )
    filename, data = workbooks[workbook_index]
    if data is None:
        return  # The shared uploader prompts for the workbook password.

    digest = sha256(data).hexdigest()
    try:
        sheets = inspect_workbook(data)
        sheets_by_name = {sheet.name: sheet for sheet in sheets}
        sheet_names = list(sheets_by_name)
        prepared_sheet = prepared.get("source_sheet") if digest == prepared_digest else None
        default = prepared_sheet if prepared_sheet in sheets_by_name else default_source_sheet(sheets)
        sheet_name = st.selectbox(
            "Source sheet", sheet_names, index=sheet_names.index(default),
            key=f"dashboard_source_sheet_{digest}",
        )
        layouts = st.session_state.get(GEO_RECO_SHEET_LAYOUTS_KEY, {})
        header, source_columns = layouts.get((digest, sheet_name), (sheets_by_name[sheet_name].header_row, None))
        signature = (digest, sheet_name, header, tuple(source_columns.items()) if source_columns is not None else None,
                     MAPPING_VERSION, WORKBOOK_READER_VERSION)
        cached = st.session_state.get("blast_dashboard_counts")
        if cached is None or cached[0] != signature:
            with st.spinner(f"Counting accounts in {sheet_name}…"):
                mapped = read_source(data, sheet_name, header, allow_missing=True, source_columns=source_columns)
                cached = (signature, placement_counts(mapped.records))
            st.session_state["blast_dashboard_counts"] = cached
    except AutomationError as error:
        st.session_state.pop("blast_dashboard_counts", None)
        st.error(f"{filename}: {error}")
        return

    counts = cached[1]
    email, viber = st.columns(2)
    email.metric("Email accounts", f"{sum(row['Email'] for row in counts):,}")
    viber.metric("Viber accounts", f"{sum(row['Viber'] for row in counts):,}")
    if not counts:
        st.info("This worksheet has no accounts with a valid email address or mobile number.")
        return

    st.caption("An account with a valid email address and mobile number counts in both channels.")
    fields = [field for field in ("Area", "Placement") if any(row[field] for row in counts)] or ["Placement"]
    st.dataframe(
        [{**{field: row[field] or "Unspecified" for field in fields}, "Email": row["Email"], "Viber": row["Viber"]}
         for row in counts],
        hide_index=True,
        width="stretch",
    )


if __name__ == "__main__":
    from streamlit.runtime.scriptrunner import get_script_run_ctx

    context = get_script_run_ctx(suppress_warning=True)
    if context and Path(context.main_script_path).resolve() != Path(__file__).resolve():
        # A direct link can reach this script before the app registers the shared uploader.
        from app import main

        main()
    else:
        render_blast_dashboard()
