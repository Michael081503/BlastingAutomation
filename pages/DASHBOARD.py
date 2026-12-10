"""Show Email and Viber account counts for GEO and RECO files."""

from __future__ import annotations

import csv
import re
from collections.abc import Iterable, Iterator
from hashlib import sha256
from io import StringIO
from itertools import islice
from pathlib import Path

import altair as alt
import streamlit as st

from automation import (
    MAPPING_VERSION, WORKBOOK_READER_VERSION, AutomationError, assignment_scheme_level,
    default_source_sheet, inspect_workbook, normalize_header, read_source, source_column_positions,
)
from autostat import _contact_kind
from email_validation import validated_email
from inbound_reply import inbound_csv_delimiter
from phone_validation import first_valid_phone
from upload_state import GEO_RECO_SHEET_LAYOUTS_KEY, GEO_RECO_WORKBOOKS_KEY, upload_widget_key


CHANNELS = ("Email", "Viber")
CHANNEL_COLORS = ("#62D8B5", "#BCA7FA")


def read_blast_csv(data: bytes) -> Iterator[dict]:
    """Read the contacts and placements from a blast CSV using the workbook column names."""
    encodings = ("utf-16",) if data.startswith((b"\xff\xfe", b"\xfe\xff")) else ("utf-8-sig", "cp1252")
    for encoding in encodings:
        try:
            text = data.decode(encoding)
            break
        except UnicodeError:
            continue
    else:
        raise AutomationError("Save the file as CSV UTF-8 and upload it again.")

    rows = csv.reader(StringIO(text, newline=""), delimiter=inbound_csv_delimiter(text), strict=True)
    try:
        for header in islice(rows, 50):
            positions = source_column_positions(header)
            contact_kinds = [_contact_kind(label) for label in header]
            emails = ((positions["email"],) if "email" in positions else
                      tuple(index for index, (email, _) in enumerate(contact_kinds) if email))
            phones = ((positions["phone"],) if "phone" in positions else
                      tuple(index for index, (_, phone) in enumerate(contact_kinds) if phone))
            if emails or phones:
                break
        else:
            raise AutomationError("No Email or Phone column was found in the CSV.")

        fields = {key: positions[key] for key in ("AREA", "level") if key in positions}
        for row in rows:
            values = {key: row[index] for key, index in fields.items() if index < len(row)}
            email = next((address for index in emails if index < len(row) and (address := validated_email(row[index]))), None)
            phone = next((number for index in phones if index < len(row) and (number := first_valid_phone(row[index]))), None)
            if email or phone:
                yield {**values, "email": email, "phone": phone}
    except csv.Error as error:
        raise AutomationError("The CSV contains an incomplete or invalid quoted field.") from error


def placement_counts(records: Iterable[dict]) -> list[dict]:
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


def render_contact_charts(counts: list[dict], fields: list[str]) -> None:
    totals = {channel: sum(row[channel] for row in counts) for channel in CHANNELS}
    total_contacts = sum(totals.values())
    mix = [
        {"Channel": channel, "Accounts": total, "Share": total / total_contacts, "Legend": f"{channel}  {total:,}"}
        for channel, total in totals.items()
    ]
    donut = alt.Chart(alt.Data(values=mix)).mark_arc(innerRadius=53, outerRadius=84, padAngle=0.04).encode(
        theta=alt.Theta("Accounts:Q"),
        color=alt.Color(
            "Legend:N",
            scale=alt.Scale(domain=[row["Legend"] for row in mix], range=list(CHANNEL_COLORS)),
            legend=alt.Legend(title=None, orient="bottom", columns=2, symbolType="circle", labelLimit=140),
        ),
        tooltip=["Channel:N", alt.Tooltip("Accounts:Q", format=",d"), alt.Tooltip("Share:Q", format=".1%")],
    ).properties(height=252)

    panels = st.columns([1, 2], gap="medium") if fields else [st.container()]
    panels[0].subheader("Channel mix")
    panels[0].altair_chart(donut, width="stretch")
    if not fields:
        return

    values = [{"Group": " · ".join(row[field] for field in fields), **row} for row in counts]
    largest_group_count = max(row[channel] for row in counts for channel in CHANNELS)
    count_axis = alt.Axis(
        format=",d", tickCount=6,
        values=list(range(largest_group_count + 1)) if largest_group_count < 6 else alt.Undefined,
    )
    bars = alt.Chart(alt.Data(values=values)).transform_fold(list(CHANNELS), as_=["Channel", "Accounts"]).mark_bar(
        cornerRadiusEnd=3,
    ).encode(
        x=alt.X("Accounts:Q", axis=count_axis),
        y=alt.Y("Group:N", title=None, sort=None, axis=alt.Axis(labelLimit=190)),
        yOffset=alt.YOffset("Channel:N", sort=list(CHANNELS)),
        color=alt.Color("Channel:N", scale=alt.Scale(domain=list(CHANNELS), range=list(CHANNEL_COLORS)), legend=None),
        tooltip=[*(f"{field}:N" for field in fields), "Channel:N", alt.Tooltip("Accounts:Q", format=",d")],
    ).properties(height=max(252, 56 * len(values) + 36))
    panels[1].subheader(f"Accounts by {' and '.join(field.lower() for field in fields)}")
    panels[1].altair_chart(bars, width="stretch")


def render_blast_dashboard() -> None:
    workbooks = st.session_state.get(GEO_RECO_WORKBOOKS_KEY, [])
    csv_uploads = st.file_uploader(
        "Blast CSV files", type=["csv"], accept_multiple_files=True, key=upload_widget_key("dashboard_source_csv_upload"),
    )
    sources = list(workbooks)
    sources.extend((upload.name, upload.getvalue()) for upload in csv_uploads or ())
    if not sources:
        st.session_state.pop("blast_dashboard_counts", None)
        st.info("Upload a workbook or blast CSV to see its Email and Viber counts.")
        return

    prepared = st.session_state.get("result") or {}
    prepared_digest = prepared.get("source_sha256")
    source_index = 0
    if len(sources) > 1:
        default_source = len(workbooks) if csv_uploads else next(
            (index for index, (_, data) in enumerate(workbooks)
             if prepared_digest and data is not None and sha256(data).hexdigest() == prepared_digest),
            0,
        )
        source_index = st.selectbox(
            "File to summarize", range(len(sources)), index=default_source,
            format_func=lambda index: sources[index][0], key=f"dashboard_source_file_{len(workbooks)}_{len(sources)}",
        )
    filename, data = sources[source_index]
    if data is None:
        return  # The shared uploader prompts for the workbook password.

    digest = sha256(data).hexdigest()
    is_csv = Path(filename).suffix.casefold() == ".csv"
    try:
        if is_csv:
            signature = ("csv", digest, MAPPING_VERSION)
        else:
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
            signature = ("xlsx", digest, sheet_name, header,
                         tuple(source_columns.items()) if source_columns is not None else None,
                         MAPPING_VERSION, WORKBOOK_READER_VERSION)
        cached = st.session_state.get("blast_dashboard_counts")
        if cached is None or cached[0] != signature:
            with st.spinner("Counting blast accounts…"):
                if is_csv:
                    records = read_blast_csv(data)
                else:
                    mapped = read_source(data, sheet_name, header, allow_missing=True, source_columns=source_columns)
                    records = mapped.records
                cached = (signature, placement_counts(records))
            st.session_state["blast_dashboard_counts"] = cached
    except AutomationError as error:
        st.session_state.pop("blast_dashboard_counts", None)
        st.error(f"{filename}: {error}")
        return

    counts = cached[1]
    if not counts:
        st.info("No accounts with a valid email address or mobile number were found.")
        return

    fields = [field for field in ("Area", "Placement") if any(row[field] for row in counts)]
    details = [
        {**{field: row[field] or "Unspecified" for field in fields or ["Placement"]},
         **{channel: row[channel] for channel in CHANNELS}}
        for row in counts
    ]
    render_contact_charts(details, fields)
    st.caption("An account with a valid email address and mobile number counts in both channels.")
    with st.expander("Exact counts"):
        st.dataframe(details, hide_index=True, width="stretch")


if __name__ == "__main__":
    from streamlit.runtime.scriptrunner import get_script_run_ctx

    context = get_script_run_ctx(suppress_warning=True)
    if context and Path(context.main_script_path).resolve() != Path(__file__).resolve():
        # A direct link can reach this script before the app registers the shared uploader.
        from app import main

        main()
    else:
        render_blast_dashboard()
