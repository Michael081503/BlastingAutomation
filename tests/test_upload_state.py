from __future__ import annotations

import json
import unittest
from datetime import date
from io import BytesIO
from pathlib import Path
from unittest.mock import patch

import streamlit as st
from openpyxl import Workbook, load_workbook
from streamlit.runtime.pages_manager import PagesManager
from streamlit.testing.v1 import AppTest

from automation import create_default_csv_template
from upload_state import FILE_STATE_KEYS, UPLOAD_KEYS, clear_all_files, upload_widget_key


ROOT = Path(__file__).resolve().parents[1]


class Upload(BytesIO):
    def __init__(self, name, data):
        super().__init__(data)
        self.name = name


def workbook_bytes(headers, row, name="NEGATIVE"):
    workbook = Workbook()
    workbook.active.title = name
    workbook.active.append(headers)
    workbook.active.append(row)
    output = BytesIO()
    workbook.save(output)
    workbook.close()
    return output.getvalue()


class ClearUploadStateTests(unittest.TestCase):
    def test_clears_all_upload_generations_results_caches_and_source_mapping_but_keeps_settings(self):
        settings = {"csv_file_type": "CSV UTF-8 (Comma delimited)", "campaign_output_format": "CSV (.csv)",
                    "campaign_csv_protect_ids": True, "autostat_remark_by": "USER",
                    "geo_b2_autostat_remark_by": "B2USER", "output_folder": "my-output",
                    "autostat_upload_type": "B2", "unrelated_setting": "keep"}
        file_keys = [*UPLOAD_KEYS, *FILE_STATE_KEYS, *(name + "_clear_2" for name in UPLOAD_KEYS),
                     "source_sheet_digest", "manual_mapping_digest", "source_mapping_digest_email",
                     "autostat_12_file_sheets", "autostat_b2_12_file_sheets", "geo_b2_autostat_12_file_sheets",
                     "b2_sheet_True_digest", "b2_header_False_digest", "geo_b2_autostat_preview_123"]
        state = {**settings, **dict.fromkeys(file_keys, object()), "_upload_generation": 2}
        with patch("upload_state.st.session_state", state):
            clear_all_files()
            self.assertTrue(all(key not in state for key in file_keys))
            self.assertTrue(all(state[key] == value for key, value in settings.items()))
            self.assertEqual(state["_upload_generation"], 3)
            self.assertEqual([upload_widget_key(name) for name in UPLOAD_KEYS],
                             [name + "_clear_3" for name in UPLOAD_KEYS])
            clear_all_files()
            self.assertEqual(state["_upload_generation"], 4)


class ClearUploadPageTests(unittest.TestCase):
    def assert_dashboard_summary(self, app, totals, *, breakdown=True):
        specs = [json.loads(chart.proto.spec) for chart in app.get("arrow_vega_lite_chart")]
        self.assertEqual([spec["mark"]["type"] for spec in specs], ["arc", "bar"] if breakdown else ["arc"])
        self.assertEqual(specs[0]["encoding"]["color"]["scale"]["domain"],
                         [f"{channel}  {count:,}" for channel, count in zip(("Email", "Viber"), totals)])
        if breakdown:
            self.assertEqual(specs[1]["encoding"]["yOffset"]["field"], "Channel")
            self.assertEqual(specs[1]["encoding"]["y"]["field"], "Placement")
            self.assertEqual(specs[1]["encoding"]["color"]["scale"]["domain"], ["Email", "Viber"])
        self.assertIn("Exact counts", [expander.label for expander in app.expander])
        self.assertEqual(list(app.dataframe[-1].value.columns), ["Placement", "Email", "Viber"])

    def test_direct_dashboard_link_renders_shared_source_uploader(self):
        with patch.object(PagesManager, "uses_pages_directory", True):
            app = AppTest.from_file(str(ROOT / "app.py")).switch_page("pages/DASHBOARD.py").run(timeout=20)

        self.assertFalse(app.exception)
        self.assertEqual([title.value for title in app.title], ["DASHBOARD"])
        self.assertEqual([widget.proto.label for widget in app.main.get("file_uploader")],
                         ["Source workbook", "Blast CSV files", "Email or Viber blast and bounce logs"])
        self.assertFalse(app.get("arrow_vega_lite_chart"))

    def test_dashboard_downloads_one_bounce_summary_sheet_and_clears_stale_results(self):
        key = "dashboard_bounce_upload"
        uploads = {key: [
            Upload("Email.csv", b"sg_message_id,email,event_type,indexone_uid\n"
                  b"M1,One@example.com,sent,\n"
                  b"M1,one@example.com,bounce,01\n"
                  b"M1,two@example.com,bounce,\n"
                  b"M2,one@example.com,processed,\n"
                  b"M2,one@example.com,delivered,\n"
                  b"M3,three@example.com,dropped,\n"
                  b"M4,four@example.com,open,\n"
                  b"M5,alternate@example.com,sent,01\n"),
            Upload("Viber.csv", b"ID,Phone,Status,Message Type\n"
                  b"V1,+63 917 123 4567,Bounced,Campaign Message\n"
                  b"V2,09171234567,Bounced,Campaign Message\n"
                  b"V3,09171234567,Delivered / Read,Campaign Message\n"
                  b"V4,09181234567,Sent,Campaign Message\n"
                  b"V5,09181234567,Sent,Agent Reply\n"),
            Upload("Additional.xlsx", workbook_bytes(("ID", "Timestamp", "Phone", "Status"),
                  ("V2", date(2026, 12, 13), "09171234567", "Bounced"), name="Logs")),
        ]}
        with patch.object(PagesManager, "uses_pages_directory", True), \
                patch("streamlit.file_uploader", side_effect=lambda label, **kwargs: uploads.get(kwargs["key"])), \
                patch("streamlit.download_button") as downloads:
            app = AppTest.from_file(str(ROOT / "app.py")).switch_page("pages/DASHBOARD.py").run(timeout=20)
            self.assertFalse(app.exception)
            self.assertFalse(app.error)
            download = next(call for call in downloads.call_args_list
                            if call.kwargs.get("key") == "dashboard_bounce_summary_download")
            self.assertEqual(download.kwargs["file_name"], "Bounce Summary.xlsx")
            book = load_workbook(BytesIO(download.kwargs["data"]), data_only=True)
            try:
                self.assertEqual(book.sheetnames, ["Summary"])
                rows = list(book["Summary"].values)
                totals = rows.index(("Channel", "Unique accounts", "Blast attempts", "Bounced", "Sent"))
                details = rows.index(("Channel", "Account", "Blast attempts", "Bounced", "Sent"))
                self.assertEqual(rows[totals + 1:totals + 3], [("Email", 3, 5, 2, 3), ("Viber", 2, 4, 2, 2)])
                self.assertEqual(rows[details + 1:], [
                    ("Email", "four@example.com", 1, 0, 1), ("Email", "two@example.com", 1, 1, 0),
                    ("Email", "01", 3, 1, 2), ("Viber", "09171234567", 3, 2, 1), ("Viber", "09181234567", 1, 0, 1),
                ])
            finally:
                book.close()

            downloads.reset_mock()
            uploads[key] = [Upload("Viber.csv", b"ID,Phone,Status\nV2,09171234567,Bounced\n")]
            app.run(timeout=20)
            download = next(call for call in downloads.call_args_list
                            if call.kwargs.get("key") == "dashboard_bounce_summary_download")
            book = load_workbook(BytesIO(download.kwargs["data"]), data_only=True)
            try:
                rows = [row for row in book["Summary"].values if row[0] == "Viber"]
                self.assertEqual(rows, [("Viber", 1, 1, 1, None), ("Viber", "09171234567", 1, 1, None)])
            finally:
                book.close()

            downloads.reset_mock()
            uploads[key] = [Upload("Viber.csv", b"Phone,Campaign\n09171234567,B2\n")]
            app.run(timeout=20)
            self.assertIn("Viber.csv", app.error[0].value)
            self.assertFalse(downloads.called)
            app.button(key="clear_all_files").click().run(timeout=20)
            self.assertFalse(app.error)
            self.assertNotIn("dashboard_bounce_summary", app.session_state)

    def test_dashboard_accepts_blast_csv_and_counts_its_contacts_and_placements(self):
        csv_key = "dashboard_source_csv_upload"
        blast_files = [
            Upload("CS AMNESTY GEO CARDS - L1_R3_Email.csv", (
                "Email;Phone;Level;AREA;FullName\n"
                "one@example.com;09171234567;L1;R3;José\n"
                "invalid;;L1;Region 3;Client\n"
            ).encode("cp1252")),
            Upload("GEO NEGA CARDS - R3_Viber.csv", b"email,phone,Level,AREA\n,\t9171234567,Level 6,\n"),
            Upload("RECO.csv", (
                "debtor_email,Phone (01),placement,Area\n"
                "two@example.com,+63 917 123 4567,6,Mindanao\n"
                ",09181234567,Level 1,mindanao\n"
            ).encode("utf-8-sig")),
            Upload("Loans_Viber.csv", b"Email,Phone,Level\n,09191234567,Level 5\n"),
            Upload("CS AMNESTY NEGA CARDS - L1_Email.csv", b"Email\nthree@example.com\n"),
            Upload("RECO PTP - NO PAY - BP - Level 1_Viber.csv", b"Phone,Level\n09171234567,Level 4\n"),
            Upload("Regular blast_Viber.csv", b"Phone,doclass\n09171234567,SBC Cards L6\n"),
            Upload("RECO NEGA BEL - PL_Email.csv", b"Email,Level\nfour@example.com,L6\n"),
            Upload("CS AMNESTY_Email.csv", b"Email,Placement\nfive@example.com,CS AMNESTY\n"),
        ]
        uploads = {csv_key: blast_files, "source_upload": [Upload("Source.xlsx", workbook_bytes(
            ["account", "email", "placement"], ["007", "seven@example.com", "Level 7"],
        ))]}
        file_uploader = st.file_uploader

        def upload_file(label, **kwargs):
            file_uploader(label, **kwargs)
            return uploads.get(kwargs["key"])

        with patch.object(PagesManager, "uses_pages_directory", True), \
                patch("streamlit.file_uploader", side_effect=upload_file):
            app = AppTest.from_file(str(ROOT / "app.py")).switch_page("pages/DASHBOARD.py").run(timeout=20)
            self.assertFalse(app.exception)
            self.assertFalse(app.error)
            self.assertEqual(app.main.get("file_uploader")[1].proto.type, [".csv"])
            self.assert_dashboard_summary(app, (5, 6))
            combined_rows = [
                {"Placement": "Mindanao", "Email": 1, "Viber": 2},
                {"Placement": "R3", "Email": 1, "Viber": 1},
                {"Placement": "L1", "Email": 1, "Viber": 1},
                {"Placement": "L6", "Email": 0, "Viber": 1},
                {"Placement": "BEL", "Email": 1, "Viber": 0},
                {"Placement": "Loans", "Email": 0, "Viber": 1},
                {"Placement": "Unspecified", "Email": 1, "Viber": 0},
            ]
            self.assertEqual(app.dataframe[-1].value.to_dict(orient="records"), combined_rows)
            self.assertEqual(app.selectbox[0].label, "Files to summarize")
            self.assertEqual(app.selectbox[0].options[0], "All blast CSV files (9)")

            app.selectbox[0].set_value(1).run(timeout=20)
            self.assert_dashboard_summary(app, (1, 0))
            bar_spec = json.loads(app.get("arrow_vega_lite_chart")[1].proto.spec)
            self.assertEqual(bar_spec["encoding"]["x"]["axis"]["values"], [0, 1])
            self.assertEqual(app.dataframe[-1].value.to_dict(orient="records"), [
                {"Placement": "R3", "Email": 1, "Viber": 0},
            ])

            app.selectbox[0].set_value(0).run(timeout=20)
            self.assert_dashboard_summary(app, (1, 0))
            self.assertEqual(app.dataframe[-1].value.to_dict(orient="records"), [
                {"Placement": "L7", "Email": 1, "Viber": 0},
            ])

            app.selectbox[0].set_value(-1).run(timeout=20)
            self.assert_dashboard_summary(app, (5, 6))

            uploads[csv_key] = [*blast_files[1:], Upload("Bad.csv", b"Email,Phone\n\"unfinished")]
            app.run(timeout=20)
            self.assert_dashboard_summary(app, (4, 6))
            self.assertFalse(app.error)
            self.assertIn("Skipped Bad.csv", app.warning[0].value)
            self.assertEqual(app.dataframe[-1].value.to_dict(orient="records"),
                             [combined_rows[0], {**combined_rows[1], "Email": 0}, *combined_rows[2:]])

            uploads[csv_key] = [Upload("RECO.csv", b"Email,Phone\n\"unfinished")]
            app.run(timeout=20)
            self.assertFalse(app.get("arrow_vega_lite_chart"))
            self.assertIn("invalid quoted field", app.error[0].value)

            uploads[csv_key] = [Upload("RECO.csv", b"Email,Phone\ninvalid,invalid\n")]
            app.run(timeout=20)
            self.assertFalse(app.error)
            self.assertFalse(app.get("arrow_vega_lite_chart"))
            self.assertTrue(any("No accounts with a valid" in info.value for info in app.info))

            app.button(key="clear_all_files").click().run(timeout=20)
            self.assertFalse(app.error)
            self.assertFalse(app.get("arrow_vega_lite_chart"))
            self.assertNotIn("blast_dashboard_counts", app.session_state)

    def test_dashboard_updates_channel_counts_on_sheet_selection_replacement_and_clear(self):
        headers = ["account", "email", "phone_1", "placement", "Area"]
        workbook = Workbook()
        negative = workbook.active
        negative.title = "NEGATIVE"
        negative.append(headers)
        negative.append(["001", "one@example.com", None, 1, "R3"])
        negative.append(["002", "invalid", "+63 917 123 4567", "L1", "Region 3"])
        negative.append(["003", "three@example.com", "09181234567", "Level 6", "Mindanao"])
        negative.append(["004", "invalid", "invalid", "Level 6", "Mindanao"])
        other = workbook.create_sheet("OTHER")
        other.append(headers)
        other.append(["005", None, "09191234567", None, None])
        data = BytesIO()
        workbook.save(data)
        workbook.close()

        uploads = {"source_upload": [Upload("GEO.xlsx", data.getvalue())]}
        file_uploader = st.file_uploader
        navigation = st.navigation

        def upload_workbook(label, **kwargs):
            file_uploader(label, **kwargs)
            return uploads.get(kwargs["key"])

        with patch("streamlit.file_uploader", side_effect=upload_workbook), \
                patch("streamlit.navigation", wraps=navigation) as pages:
            app = AppTest.from_file(str(ROOT / "app.py")).run(timeout=20)
            self.assertFalse(app.exception)
            self.assertEqual([page.title for page in pages.call_args.args[0]][:2], ["DASHBOARD", "GEO & RECO"])
            source_id = app.main.get("file_uploader")[0].proto.id
            files = app.session_state["result"]["files"]
            totals = [sum(file.count for file in files if file.channel == channel)
                      for channel in ("email", "viber")]

            app.switch_page("pages/DASHBOARD.py").run(timeout=20)
            self.assertFalse(app.exception)
            self.assertEqual(app.main.get("file_uploader")[0].proto.id, source_id)
            self.assert_dashboard_summary(app, totals)
            self.assertEqual(app.dataframe[-1].value.to_dict(orient="records"), [
                {"Placement": "Mindanao", "Email": 1, "Viber": 1},
                {"Placement": "R3", "Email": 1, "Viber": 1},
            ])

            app.selectbox[0].set_value("OTHER").run(timeout=20)
            self.assert_dashboard_summary(app, (0, 1), breakdown=False)
            self.assertEqual(app.dataframe[-1].value.to_dict(orient="records"), [
                {"Placement": "Unspecified", "Email": 0, "Viber": 1},
            ])

            uploads["source_upload"] = [Upload("GEO.xlsx", workbook_bytes(
                ["account", "email", "placement"], ["006", "six@example.com", "Level 6"],
            ))]
            app.run(timeout=20)
            self.assert_dashboard_summary(app, (1, 0))
            self.assertEqual(app.dataframe[-1].value.to_dict(orient="records"), [
                {"Placement": "L6", "Email": 1, "Viber": 0},
            ])

            app.button(key="clear_all_files").click().run(timeout=20)
            self.assertFalse(app.exception)
            self.assertFalse(app.get("arrow_vega_lite_chart"))
            self.assertNotIn("blast_dashboard_counts", app.session_state)

    def test_direct_reco_ptp_link_renders_shared_database_uploader_on_first_run(self):
        with patch.object(PagesManager, "uses_pages_directory", True):
            app = AppTest.from_file(str(ROOT / "app.py")).switch_page("pages/RECO_PTP.py").run(timeout=20)

        self.assertFalse(app.exception)
        self.assertEqual(
            [uploader.proto.label for uploader in app.main.get("file_uploader")],
            ["PTP & PAID workbook", "GEO & RECO databases"],
        )
        self.assertFalse(app.sidebar.get("file_uploader"))

    def test_reco_ptp_uses_geo_reco_uploads_and_clears_results_when_a_database_is_removed(self):
        headers = ["account", "card_no", "placement", "email", "phone_1", "Area"]
        geo = Upload("GEO.xlsx", workbook_bytes(
            headers, ["001", "CARD1", "Level 1", "geo@example.com", "09171234567", "Region 3"], "OVERALL",
        ))
        reco = Upload("RECO.xlsx", workbook_bytes(
            headers, ["002", "CARD2", "Level 6", "reco@example.com", "09181234567", None], "OVERALL",
        ))
        ptp = Upload("PTP & PAID.xlsx", workbook_bytes(
            ["account", "card_no", "ptp_date"], ["001", "CARD1", date(2026, 12, 3)], "PTP",
        ))
        uploads = {"source_upload": [geo, reco], "reco_ptp_upload": ptp}
        file_uploader = st.file_uploader

        def upload_workbook(label, **kwargs):
            file_uploader(label, **kwargs)
            return uploads.get(kwargs["key"])

        with patch("agent_cycle_page.manila_today", return_value=date(2026, 12, 2)) as manila_today, \
                patch("streamlit.file_uploader", side_effect=upload_workbook) as uploader:
            app = AppTest.from_file(str(ROOT / "app.py")).run(timeout=20)
            self.assertEqual(app.selectbox(key="geo_reco_source_workbook").options, [geo.name, reco.name])
            self.assertFalse(app.sidebar.get("file_uploader"))
            shared_uploader, template_uploader = app.main.get("file_uploader")
            self.assertEqual(shared_uploader.proto.label, "Source workbook")
            self.assertEqual(template_uploader.proto.label, "Template (optional)")
            app.switch_page("pages/RECO_PTP.py").run(timeout=20)
            self.assertFalse(app.sidebar.get("file_uploader"))
            ptp_uploader, database_uploader = app.main.get("file_uploader")
            self.assertEqual(ptp_uploader.proto.label, "PTP & PAID workbook")
            self.assertEqual(database_uploader.proto.label, "GEO & RECO databases")
            self.assertTrue(database_uploader.proto.multiple_files)
            self.assertEqual(database_uploader.proto.id, shared_uploader.proto.id)
            self.assertEqual(
                [node.proto.label for node in app.main if node.type in {"file_uploader", "multiselect"}],
                ["PTP & PAID workbook", "Sheets to automate", "GEO & RECO databases"],
            )
            app.multiselect[0].select("PTP").run(timeout=20)
            self.assertFalse(app.exception)
            upcoming = app.session_state["reco_ptp_result"][1]
            self.assertEqual((upcoming.summary[0]["BP matched"], upcoming.summary[0]["FFUP matched"]), (0, 1))
            self.assertTrue(all("Promo" in file.headers and "PTPDate" not in file.headers
                                and file.records[0]["OB"] == date(2026, 12, 3)
                                and file.records[0]["product"] is None for file in upcoming.files))
            self.assertTrue(all(file.records[0]["Terms"] for file in upcoming.files))
            self.assertTrue(any("Area exports are split into R3 and Mindanao." in message.value for message in app.caption))
            self.assertTrue(any("CMS Taggings first" in message.value for message in app.caption))
            self.assertTrue(any("FFUP covers today through the cutoff. BP covers dates before today."
                                in message.value for message in app.caption))
            self.assertEqual([file.filename for file in upcoming.files], [
                "RECO PTP - PTP - FFUP - R3_Email.csv", "RECO PTP - PTP - FFUP - R3_Viber.csv",
            ])

            manila_today.return_value = date(2026, 12, 3)
            app.run(timeout=20)
            current = app.session_state["reco_ptp_result"][1]
            self.assertEqual((current.summary[0]["Matched"], current.summary[0]["BP matched"],
                              current.summary[0]["FFUP matched"]), (1, 0, 1))
            self.assertEqual([file.filename for file in current.files],
                             ["RECO PTP - PTP - FFUP - R3_Email.csv", "RECO PTP - PTP - FFUP - R3_Viber.csv"])
            self.assertEqual({call.kwargs["key"] for call in uploader.call_args_list},
                             {"source_upload", "template_upload", "reco_ptp_upload"})

            manila_today.return_value = date(2026, 12, 4)
            app.run(timeout=20)
            current = app.session_state["reco_ptp_result"][1]
            self.assertEqual((current.summary[0]["BP matched"], current.summary[0]["FFUP matched"]), (1, 0))
            self.assertEqual([file.filename for file in current.files],
                             ["RECO PTP - PTP - BP - R3_Email.csv", "RECO PTP - PTP - BP - R3_Viber.csv"])

            app.switch_page("app.py").run(timeout=20)
            self.assertEqual(app.selectbox(key="geo_reco_source_workbook").options, [geo.name, reco.name])
            shared_uploader = app.main.get("file_uploader")[0]
            self.assertEqual(database_uploader.proto.id, shared_uploader.proto.id)
            app.switch_page("pages/RECO_PTP.py").run(timeout=20)

            uploads["reco_ptp_upload"] = Upload("PTP & PAID.xlsx", workbook_bytes(
                ["account", "card_no", "ptp_date"], ["001", "CARD1", "invalid date"], "PTP",
            ))
            app.run(timeout=20)
            app.multiselect[0].select("PTP").run(timeout=20)
            undated = app.session_state["reco_ptp_result"][1]
            self.assertEqual(undated.summary[0]["Missing or invalid PTP Date"], 1)
            self.assertFalse(undated.files)
            self.assertTrue(any("need a valid PTP Date" in message.value for message in app.warning))

            uploads["source_upload"] = [geo]
            app.run(timeout=20)
            self.assertNotIn("reco_ptp_result", app.session_state)
            self.assertFalse(app.get("download_button"))
            self.assertTrue(any("Add RECO" in message.value for message in app.info))

            app.button(key="clear_all_files").click().run(timeout=20)
            self.assertNotIn("geo_reco_workbooks", app.session_state)
            self.assertNotIn("reco_ptp_database_catalog", app.session_state)

    def test_geo_reco_clears_source_template_and_hidden_page_results_without_resurrecting_uploads(self):
        source = Upload("GEO-RECO.xlsx", workbook_bytes(
            ["primary_key", "cardnumber", "email", "phone"], ["00001", "CARD1", "one@example.com", "09171234567"],
        ))
        template = Upload("template.csv", create_default_csv_template())
        uploads = {"source_upload": source, "template_upload": template}
        seen = []

        def uploader(label, **kwargs):
            seen.append(kwargs["key"])
            return uploads.get(kwargs["key"])

        with patch("streamlit.file_uploader", side_effect=uploader):
            app = AppTest.from_file(str(ROOT / "app.py")).run(timeout=20)
            self.assertEqual(len(app.exception), 0)
            app.run(timeout=20)
            self.assertEqual(len(app.error), 0)
            for key in ("result", "geo_autostat_result"):
                self.assertIn(key, app.session_state)
            for key in ("autostat_result", "autostat_b2_result", "b2_result", "geo_b2_autostat_result"):
                app.session_state[key] = {"previous": True}
            app.button(key="clear_all_files").click().run(timeout=20)
            self.assertEqual(len(app.exception), 0)
            self.assertEqual(len(app.error), 0)
            for key in ("result", "geo_autostat_result", "geo_b2_autostat_result", "autostat_result", "autostat_b2_result", "b2_result"):
                self.assertNotIn(key, app.session_state)
            self.assertTrue({name + "_clear_1" for name in uploads} <= set(seen))
            self.assertEqual(len(app.get("download_button")), 1)  # Built-in blank template only.
            app.run(timeout=20)
            self.assertNotIn("geo_b2_autostat_result", app.session_state)
            uploads["source_upload_clear_1"] = source
            app.run(timeout=20)
            self.assertEqual(len(app.exception), 0)
            self.assertIn("geo_autostat_result", app.session_state)
            app.button(key="clear_all_files").click().run(timeout=20)
            self.assertNotIn("geo_autostat_result", app.session_state)
            self.assertIn("source_upload_clear_2", seen)

    def test_autostat_clear_removes_every_file_in_standard_and_combined_modes(self):
        upload = Upload("contacts.csv", b"primary_key,email,phone\n00001,one@example.com,09171234567\n")
        for mode, prefix in (("Standard", "autostat_"), ("B2 & B4", "autostat_b2_")):
            with self.subTest(mode=mode), patch("streamlit.file_uploader", side_effect=lambda label, **kw: [upload, upload] if kw["key"] == prefix + "uploads" else []):
                app = AppTest.from_file(str(ROOT / "pages" / "AUTOSTAT.py")).run(timeout=20)
                if mode == "B2 & B4":
                    app.radio(key="autostat_upload_type").set_value(mode).run(timeout=20)
                app.text_input(key=prefix + "remark_by").set_value("CUSTOM").run(timeout=20)
                self.assertFalse(any(button.key == prefix + "prepare" for button in app.button))
                self.assertIn(prefix + "result", app.session_state)
                app.button(key="clear_all_files").click().run(timeout=20)
                self.assertEqual(len(app.exception), 0)
                self.assertNotIn(prefix + "result", app.session_state)
                self.assertEqual(len(app.get("download_button")), 0)
                self.assertEqual(app.text_input(key=prefix + "remark_by").value, "MBURGOS")
                self.assertEqual(app.radio(key="autostat_upload_type").value, mode)
                app.run(timeout=20)
                self.assertNotIn(prefix + "result", app.session_state)

    def test_negative_page_clears_both_buckets_matching_uploads_and_results(self):
        database = Upload("SBC.xlsx", workbook_bytes(
            ["Account Key", "Contract Number", "Bucket Code", "Product Category Code", "EMAIL (01)", "Mobile 1"],
            ["00001", "CARD1", 2, "MC", "one@example.com", "09171234567"], "SBC",
        ))
        grid = Upload("DataGrid.xlsx", workbook_bytes(
            ["Account No.", "Financing/Card No.", "Name"], ["00001", "CARD1", "Person"], "DataGrid",
        ))
        b4_database = Upload("B4.xlsx", workbook_bytes(
            ["Account Key", "Contract Number", "Bucket Code", "Product Category Code", "Email (01)", "Phone (01)"],
            ["00004", "CARD4", 4, "MC", "four@example.com", "09181234567"],
        ))
        b4_grid = Upload("B4-list.xlsx", workbook_bytes(
            ["Account No.", "Financing/Card No."], ["00004", "CARD4"],
        ))
        uploads = {"b2_database_upload": database, "b2_grid_upload": grid,
                   "b4_database_upload": b4_database, "b4_grid_upload": b4_grid}
        seen = []

        def uploader(label, **kwargs):
            seen.append(kwargs["key"])
            return uploads.get(kwargs["key"])

        with patch("streamlit.file_uploader", side_effect=uploader):
            app = AppTest.from_file(str(ROOT / "pages" / "NEGATIVE_B2.py")).run(timeout=20)
            self.assertEqual(len(app.exception), 0)
            self.assertEqual(len(app.error), 0)
            self.assertIn("b2_result", app.session_state)
            self.assertIn("b4_result", app.session_state)
            self.assertEqual(set(seen), set(uploads))
            self.assertFalse(any("AutoStat" in panel.label for panel in app.expander))
            app.button(key="clear_all_files").click().run(timeout=20)
            self.assertEqual(len(app.exception), 0)
            self.assertNotIn("b2_result", app.session_state)
            self.assertNotIn("b4_result", app.session_state)
            self.assertEqual(app.session_state["b2_source_info"], {})
            self.assertEqual(app.session_state["b4_source_info"], {})
            self.assertTrue({name + "_clear_1" for name in uploads} <= set(seen))
            self.assertEqual(len(app.get("download_button")), 0)
            app.run(timeout=20)
            self.assertNotIn("b2_result", app.session_state)
            uploads["b2_database_upload_clear_1"] = database
            uploads["b2_grid_upload_clear_1"] = grid
            app.run(timeout=20)
            self.assertEqual(len(app.error), 0)
            self.assertIn("b2_result", app.session_state)
            self.assertNotIn("b4_result", app.session_state)


if __name__ == "__main__":
    unittest.main()
