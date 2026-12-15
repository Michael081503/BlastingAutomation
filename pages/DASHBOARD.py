"""Show blast account counts and prepare the Email and Viber bounce summary."""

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
from bounce_summary import BOUNCE_SUMMARY_VERSION, BounceSummaryError, build_bounce_summary
from email_validation import validated_email
from export_config import CHANNEL_SUFFIXES, NEW_ENDO_OUTPUT_FILENAMES
from exports import GEO_LOAN_PRODUCTS
from inbound_reply import inbound_csv_delimiter
from phone_validation import first_valid_phone
from upload_state import GEO_RECO_SHEET_LAYOUTS_KEY, GEO_RECO_WORKBOOKS_KEY, upload_widget_key


CHANNELS = ("Email", "Viber")
CHANNEL_COLORS = ("#62D8B5", "#BCA7FA")
ALL_CSV_FILES = -1
UNSPECIFIED_PLACEMENT = "Unspecified"
REGIONAL_PLACEMENTS = {"Mindanao", "R3"}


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

        fields = {key: positions[key] for key in ("AREA", "level", "product") if key in positions}
        doclass = next((index for index, label in enumerate(header) if normalize_header(label) == "doclass"), None)
        if doclass is not None:
            fields["doclass"] = doclass
        for row in rows:
            values = {key: row[index] for key, index in fields.items() if index < len(row)}
            email = next((address for index in emails if index < len(row) and (address := validated_email(row[index]))), None)
            phone = next((number for index in phones if index < len(row) and (number := first_valid_phone(row[index]))), None)
            if email or phone:
                yield {**values, "email": email, "phone": phone}
    except csv.Error as error:
        raise AutomationError("The CSV contains an incomplete or invalid quoted field.") from error


def placement_label(value, *, numeric_level: bool = False) -> str:
    """Recognize a placement in a source field, export name, or campaign class."""
    if re.fullmatch(r"RECO PTP - .+ - (?:BP|FFUP) - PL Recovery(?: \(\d+\))?", str(value or ""), re.IGNORECASE):
        return "PL Recovery"
    label = re.sub(r"[_-]+", " ", str(value if value is not None else "")).strip().casefold()
    regions = {
        placement for pattern, placement in ((r"\bmindanao\b", "Mindanao"), (r"\b(?:region|r)\s*3\b", "R3"))
        if re.search(pattern, label)
    }
    if regions:
        return next(iter(regions)) if len(regions) == 1 else ""
    if re.search(r"\bbel\b", label) or normalize_header(label) == normalize_header(NEW_ENDO_OUTPUT_FILENAMES["bel"]):
        return "BEL"
    if re.search(r"\bloans?\b", label) or normalize_header(label) in GEO_LOAN_PRODUCTS:
        return "Loans"
    level = assignment_scheme_level(label).casefold()
    pattern = r"(?:level\s*)?(\d+)(?:\.0+)?" if numeric_level else r"level\s*(\d+)"
    match = re.fullmatch(pattern, level)
    return f"L{int(match[1])}" if match and int(match[1]) > 0 else ""


def placement_counts(records: Iterable[dict], destination: str = "", channel: str = "") -> list[dict]:
    """Count each row in its blast placement and channel."""
    groups = {}
    for record in records:
        email = channel != "viber" and record["email"] is not None
        viber = channel != "email" and record["phone"] is not None
        if not (email or viber):
            continue
        area = placement_label(record.get("AREA"))
        doclass = placement_label(record.get("doclass"))
        placement = (
            (area if area in REGIONAL_PLACEMENTS else "")
            or (doclass if doclass in REGIONAL_PLACEMENTS else "")
            or destination
            or placement_label(record.get("product"))
            or placement_label(record.get("level"), numeric_level=True)
            or doclass
            or UNSPECIFIED_PLACEMENT
        )
        group = groups.setdefault(placement, {"Placement": placement, "Email": 0, "Viber": 0})
        group["Email"] += email
        group["Viber"] += viber
    return sorted(groups.values(), key=placement_sort_key)


def placement_sort_key(row: dict) -> tuple[int, int, str]:
    placement = row["Placement"]
    level = re.fullmatch(r"L(\d+)", placement)
    if level:
        return 1, int(level[1]), placement
    return (0 if placement in REGIONAL_PLACEMENTS else 2), 0, placement


def csv_placement_counts(sources: list[tuple[str, bytes]]) -> tuple[list[dict], list[str]]:
    """Combine channel counts by placement across all selected blast files."""
    groups = {}
    errors = []
    for filename, data in sources:
        stem = Path(filename).stem
        channel = next((key for key, suffix in CHANNEL_SUFFIXES.items()
                        if suffix and stem.casefold().endswith(suffix.casefold())), "")
        if channel:
            stem = stem[:-len(CHANNEL_SUFFIXES[channel])]
        try:
            counts = placement_counts(read_blast_csv(data), placement_label(stem), channel)
        except AutomationError as error:
            errors.append(f"{filename}: {error}")
            continue
        for row in counts:
            group = groups.setdefault(row["Placement"], {**row, "Email": 0, "Viber": 0})
            for channel_name in CHANNELS:
                group[channel_name] += row[channel_name]
    return sorted(groups.values(), key=placement_sort_key), errors


def render_contact_charts(counts: list[dict]) -> None:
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

    has_placement = any(row["Placement"] != UNSPECIFIED_PLACEMENT for row in counts)
    panels = st.columns([1, 2], gap="medium") if has_placement else [st.container()]
    panels[0].subheader("Channel mix")
    panels[0].altair_chart(donut, width="stretch")
    if not has_placement:
        return

    largest_group_count = max(row[channel] for row in counts for channel in CHANNELS)
    count_axis = alt.Axis(
        format=",d", tickCount=6,
        values=list(range(largest_group_count + 1)) if largest_group_count < 6 else alt.Undefined,
    )
    bars = alt.Chart(alt.Data(values=counts)).transform_fold(list(CHANNELS), as_=["Channel", "Accounts"]).mark_bar(
        cornerRadiusEnd=3,
    ).encode(
        x=alt.X("Accounts:Q", axis=count_axis),
        y=alt.Y("Placement:N", title=None, sort=None, axis=alt.Axis(labelLimit=190)),
        yOffset=alt.YOffset("Channel:N", sort=list(CHANNELS)),
        color=alt.Color("Channel:N", scale=alt.Scale(domain=list(CHANNELS), range=list(CHANNEL_COLORS)), legend=None),
        tooltip=["Placement:N", "Channel:N", alt.Tooltip("Accounts:Q", format=",d")],
    ).properties(height=max(252, 56 * len(counts) + 36))
    panels[1].subheader("Accounts by placement")
    panels[1].altair_chart(bars, width="stretch")


def render_bounce_summary() -> None:
    st.subheader("Bounce summary")
    uploads = st.file_uploader(
        "Email or Viber blast and bounce logs", type=["csv", "xlsx"], accept_multiple_files=True,
        key=upload_widget_key("dashboard_bounce_upload"),
        help="Include send or delivery logs to see confirmed Sent counts alongside bounces.",
    )
    cache_key = "dashboard_bounce_summary"
    if not uploads:
        st.session_state.pop(cache_key, None)
        return
    sources = [(upload.name, upload.getvalue()) for upload in uploads]
    signature = (BOUNCE_SUMMARY_VERSION, tuple((name, sha256(data).hexdigest()) for name, data in sources))
    cached = st.session_state.get(cache_key, {})
    if cached.get("signature") != signature:
        cached = {"signature": signature}
        try:
            with st.spinner("Preparing bounce summary…"):
                cached["workbook"] = build_bounce_summary(sources)
        except BounceSummaryError as error:
            cached["error"] = str(error)
        st.session_state[cache_key] = cached
    if "error" in cached:
        st.error(cached["error"])
        return
    st.download_button(
        "Download bounce summary (.xlsx)", data=cached["workbook"], file_name="Bounce Summary.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        key="dashboard_bounce_summary_download", on_click="ignore",
    )


def render_blast_dashboard() -> None:
    workbooks = st.session_state.get(GEO_RECO_WORKBOOKS_KEY, [])
    csv_uploads = st.file_uploader(
        "Blast CSV files", type=["csv"], accept_multiple_files=True, key=upload_widget_key("dashboard_source_csv_upload"),
    )
    render_bounce_summary()
    csv_sources = [(upload.name, upload.getvalue()) for upload in csv_uploads or ()]
    sources = [*workbooks, *csv_sources]
    if not sources:
        st.session_state.pop("blast_dashboard_counts", None)
        st.info("Upload a workbook or blast CSV to see its Email and Viber counts.")
        return

    prepared = st.session_state.get("result") or {}
    prepared_digest = prepared.get("source_sha256")
    options = list(range(len(sources)))
    if len(sources) > 1:
        if len(csv_sources) > 1:
            options.insert(0, ALL_CSV_FILES)
            default_source = ALL_CSV_FILES
        elif csv_sources:
            default_source = len(workbooks)
        else:
            default_source = next(
                (index for index, (_, data) in enumerate(workbooks)
                 if prepared_digest and data is not None and sha256(data).hexdigest() == prepared_digest), 0,
            )
        scope = sha256(repr(tuple(name for name, _ in sources)).encode()).hexdigest()
        source_index = st.selectbox(
            "Files to summarize", options, index=options.index(default_source),
            format_func=lambda index: (
                f"All blast CSV files ({len(csv_sources)})" if index == ALL_CSV_FILES else sources[index][0]
            ),
            key=f"dashboard_source_scope_{scope}",
        )
    else:
        source_index = 0

    cached = st.session_state.get("blast_dashboard_counts")
    if source_index == ALL_CSV_FILES or source_index >= len(workbooks):
        selected_csvs = csv_sources if source_index == ALL_CSV_FILES else [sources[source_index]]
        signature = ("blast-csv-placement", MAPPING_VERSION,
                     tuple((filename, sha256(data).hexdigest()) for filename, data in selected_csvs))
        if cached is None or cached[0] != signature:
            with st.spinner("Counting blast accounts…"):
                counts, errors = csv_placement_counts(selected_csvs)
            cached = (signature, counts, errors)
            st.session_state["blast_dashboard_counts"] = cached
        counts, errors = cached[1:]
        for error in errors:
            if counts:
                st.warning(f"Skipped {error}")
            else:
                st.error(error)
        if errors and not counts:
            return
    else:
        filename, data = workbooks[source_index]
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
            signature = ("xlsx-placement", digest, sheet_name, header,
                         tuple(source_columns.items()) if source_columns is not None else None,
                         MAPPING_VERSION, WORKBOOK_READER_VERSION)
            if cached is None or cached[0] != signature:
                with st.spinner("Counting blast accounts…"):
                    mapped = read_source(data, sheet_name, header, allow_missing=True, source_columns=source_columns)
                    cached = (signature, placement_counts(mapped.records))
                st.session_state["blast_dashboard_counts"] = cached
        except AutomationError as error:
            st.session_state.pop("blast_dashboard_counts", None)
            st.error(f"{filename}: {error}")
            return
        counts = cached[1]

    if not counts:
        st.info("No accounts with a valid email address or mobile number were found.")
        return

    render_contact_charts(counts)
    st.caption("Channel-specific exports count toward their named channel. Other files can count in both channels.")
    with st.expander("Exact counts"):
        st.dataframe(counts, hide_index=True, width="stretch")


if __name__ == "__main__":
    from streamlit.runtime.scriptrunner import get_script_run_ctx

    context = get_script_run_ctx(suppress_warning=True)
    if context and Path(context.main_script_path).resolve() != Path(__file__).resolve():
        # A direct link can reach this script before the app registers the shared uploader.
        from app import main

        main()
    else:
        render_blast_dashboard()
