"""Shared activity-log downloads for GEO/RECO and the AUTOSTAT upload page."""

from __future__ import annotations

from functools import partial
from pathlib import Path

import streamlit as st

from automation import XLSX_MIME
from autostat import (
    AutostatBundle, build_autostat_channel_excel, build_autostat_excel, build_autostat_excel_zip,
)
from exports import build_csv_zip, build_export_csv


AUTOSTAT_DOWNLOADS_VERSION = 1
ZIP_FORMAT_VERSION = 1


def render_autostat_downloads(
    bundle: AutostatBundle, *, state_prefix: str, workbook_name: str = "AUTOSTAT",
    excel_output: bool = True, show_counts: bool = True, compact: bool = False,
    channel_keys: tuple[str, ...] | None = None,
    protect_csv_identifiers: bool = False,
) -> None:
    """Offer individual channel templates, with extra downloads grouped in compact mode."""
    channels = [Path(file.filename).stem.rsplit("_", 1)[-1] for file in bundle.files]

    def combined():
        st.download_button(
            f"Download {workbook_name}.xlsx ({' + '.join(channels)} sheets)",
            partial(build_autostat_excel, bundle), f"{workbook_name}.xlsx",
            mime=XLSX_MIME, on_click="ignore", key=f"{state_prefix}excel", type="secondary",
        )

    def archive():
        zip_format = "Excel" if excel_output else "CSV"
        zip_contents = ".xlsx workbooks" if excel_output else ".csv files"
        data = partial(build_autostat_excel_zip, bundle) if excel_output else (
            partial(build_csv_zip, bundle.files) if protect_csv_identifiers else bundle.zip_data
        )
        st.download_button(
            f"Download {workbook_name.replace('_', ' ')} {zip_format} ZIP ({zip_contents})",
            data,
            f"{workbook_name}_FILES_{zip_format}.zip", mime="application/zip", on_click="ignore",
            key=f"{state_prefix}zip",
        )

    def individual(indexes: list[int], *, primary: bool):
        if not indexes:
            return
        for column, index in zip(st.columns(len(indexes)), indexes):
            channel = channels[index]
            file = bundle.files[index]
            with column:
                if show_counts:
                    st.caption(f"{channel}: {file.count:,} valid accounts")
                filename = Path(file.filename).with_suffix(".xlsx").name if excel_output else file.filename
                data = partial(build_autostat_channel_excel, file) if excel_output else (
                    partial(build_export_csv, file) if protect_csv_identifiers else file.data
                )
                st.download_button(
                    f"Download {filename}", data,
                    filename, mime=XLSX_MIME if excel_output else "text/csv", on_click="ignore",
                    key=channel_keys[index] if channel_keys else f"{state_prefix}download_{index}",
                    type="primary" if primary else "secondary",
                )

    indexes = list(range(len(channels)))
    if not compact:
        individual(indexes, primary=True)
        archive()
        combined()
        return

    templates = [index for index in indexes if channels[index] in ("Email", "Viber")]
    individual(templates, primary=True)
    with st.expander("More downloads"):
        individual([index for index in indexes if index not in templates], primary=False)
        archive()
        combined()
