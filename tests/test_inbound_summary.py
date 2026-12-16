from __future__ import annotations

import unittest
from datetime import date
from io import BytesIO
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import patch

from inbound_email import build_email_unreplied_workbook, match_email_sources, read_email_source
from inbound_reply import (
    INBOUND_ACCOUNT_ROW_HEIGHT, CampaignReplyCounts, build_unreplied_workbook, match_viber_sources, read_reply_source,
)
from inbound_summary import (
    OVERALL_BLAST_LABEL, build_summary_workbook, campaign_totals_key, display_cell,
    overall_blast_row, read_summary_totals, summary_rows,
)
from test_inbound_campaign_lookup import workbook_bytes
from test_inbound_email import DC_HEADERS, HISTORY_HEADERS, csv_bytes


ROOT = Path(__file__).resolve().parents[1]
OUTPUT_SHEETS = ["Summary", "SMS Unreplied", "Viber Unreplied", "Email Unreplied", "Agent Replied"]


def detail_rows(sheet):
    values = list(sheet.iter_rows(min_row=3, values_only=True))
    return [dict(zip(values[0], row)) for row in values[1:]]


def reports():
    dc = read_email_source("DC.csv", csv_bytes(DC_HEADERS, [
        ("000001", "pending@example.com", "Respond Now", "A", None, "=SUM(1,1)"),
        ("000002", "replied@example.com", "Respond Now", "A", None, None),
    ]), kind="dc")
    history = read_email_source("History.csv", csv_bytes(HISTORY_HEADERS, [
        ("H1", "replied@example.com", None, "Agent response", "2026-11-16", "Agent"),
    ]), kind="history")
    headers = ("ID", "Client Name", "Phone", "Bank Campaign", "Message Content")
    logs = read_reply_source("logs.csv", csv_bytes(headers, [
        ("000003", "Replied", "09171234567", "A", "Source message"),
        ("000004", "Pending", "09181234567", "B", "Keep original text"),
    ]))
    replies = read_reply_source("replies.csv", csv_bytes(headers, [
        ("000005", "Replied", "+63 917 123 4567", "A", "Reply message"),
    ]))
    return (match_viber_sources(logs, replies, agent_replied_source="campaign_replies", match_mode="phone"),
            match_email_sources(dc, history))


class OverallBlastCoverageTests(unittest.TestCase):
    report_date = date(2026, 11, 18)

    def totals(self):
        return {campaign_totals_key(self.report_date, label): values for label, values in (
            ("Small", {"active_ticket": 100, "dc_email": 50, "dc_sms": 100, "dc_viber": 50}),
            ("Large", {"active_ticket": 900, "dc_email": 90, "dc_sms": 100, "dc_viber": 450}),
            ("Removed campaign", {"active_ticket": 9999, "dc_email": 9999, "dc_sms": 9999, "dc_viber": 9999}),
        )}

    def rows(self, totals=None, *, campaigns=("Small", "Large"), report_date=None):
        return summary_rows("", report_date or self.report_date, "",
                            campaign_totals=self.totals() if totals is None else totals, source_campaigns=campaigns)

    def test_overall_coverage_divides_summed_counts_and_excludes_other_campaigns_and_dates(self):
        overall = overall_blast_row(self.rows())
        self.assertEqual(overall[:8], [OVERALL_BLAST_LABEL, 1000, 140, .14, 200, .2, 500, .5])
        self.assertEqual(overall[8:], [None] * 10)
        self.assertEqual([display_cell(overall[index], index) for index in (3, 5, 7)],
                         ["14.00%", "20.00%", "50.00%"])
        self.assertEqual(overall_blast_row(self.rows(campaigns=("Small",)))[:4], [OVERALL_BLAST_LABEL, 100, 50, .5])
        self.assertEqual(overall_blast_row(self.rows(report_date=date(2026, 11, 19)))[1:8], [None] * 7)

    def test_missing_counts_zero_blasts_and_zero_active_do_not_create_false_percentages(self):
        totals = self.totals()
        small = totals[campaign_totals_key(self.report_date, "Small")]
        for value in (None, -1, True, "50"):
            with self.subTest(missing_blast=value):
                small["dc_email"] = value
                result = overall_blast_row(self.rows(totals))
                self.assertEqual(result[2], 90)
                self.assertIsNone(result[3])
                self.assertEqual(result[5], .2)
        small["dc_email"] = 0
        result = overall_blast_row(self.rows(totals))
        self.assertEqual(result[3], .09)
        small["active_ticket"] = None
        self.assertTrue(all(overall_blast_row(self.rows(totals))[index] is None for index in (3, 5, 7)))
        for values in totals.values():
            values.update(active_ticket=0, dc_email=0, dc_sms=0, dc_viber=0)
        self.assertEqual(overall_blast_row(self.rows(totals))[1:8], [0, 0, None, 0, None, 0, None])
        small["active_ticket"] = 100
        self.assertEqual(overall_blast_row(self.rows(totals))[1:8], [100, 0, 0, 0, 0, 0, 0])
        self.assertEqual(overall_blast_row([])[1:], [None] * 17)

    def test_html_footer_keeps_campaign_rows_and_shows_overall_channel_percentages(self):
        from inbound_reply_page import build_report_html
        from test_inbound_display import table_cells

        html = build_report_html("", self.report_date, "", campaign_totals=self.totals(),
                                 source_campaigns=("Small", "Large"))
        self.assertEqual([row[0] for row in table_cells(html)], ["Large", "Small"])
        footer = html.split('<tfoot aria-label="Campaign totals">')[1].split('</tfoot>')[0]
        cells = [cell.split('</td>')[0] for cell in footer.split('<td>')[1:]]
        self.assertEqual(cells[:8], [OVERALL_BLAST_LABEL, "1,000", "140", "14.00%", "200", "20.00%", "500", "50.00%"])

    def test_excel_footer_recalculates_from_campaign_cells_and_keeps_all_output_sheets(self):
        from openpyxl import load_workbook

        book = load_workbook(BytesIO(build_summary_workbook("", self.report_date, "", campaign_totals=self.totals(),
                                                          source_campaigns=("Small", "Large"))))
        try:
            self.assertEqual(book.sheetnames, OUTPUT_SHEETS)
            sheet = book["Summary"]
            self.assertEqual(sheet["A6"].value, OVERALL_BLAST_LABEL)
            self.assertEqual(sheet["B6"].value, '=IF(COUNT(B4:B5)=0,"",SUM(B4:B5))')
            self.assertEqual(sheet["C6"].value, '=IF(COUNT(C4:C5)=0,"",SUM(C4:C5))')
            for column, percent_column in (("C", "D"), ("E", "F"), ("G", "H")):
                cell = sheet[f"{percent_column}6"]
                self.assertEqual(cell.data_type, "f")
                self.assertIn(f'SUM({column}$4:{column}$5)/SUM($B$4:$B$5)', cell.value)
                self.assertIn(f'COUNT({column}$4:{column}$5)=ROWS({column}$4:{column}$5)', cell.value)
                self.assertIn('COUNT($B$4:$B$5)=ROWS($B$4:$B$5)', cell.value)
                self.assertEqual(cell.number_format, "0.00%")
                self.assertTrue(cell.font.bold)
            self.assertEqual(sheet.max_row, 6)
            self.assertEqual(sheet.print_area, "'Summary'!$A$1:$R$6")
            self.assertEqual(book.calculation.calcMode, "auto")
            self.assertTrue(book.calculation.fullCalcOnLoad)
            self.assertEqual(sheet["I6"].value, '=IF(COUNT(I4:I5)=0,"",SUM(I4:I5))')
            self.assertEqual(sheet["R6"].value, '=IF(AND(ISNUMBER(K6),K6>0,ISNUMBER(Q6),Q6>=0),Q6/K6,"")')
        finally:
            book.close()

    def test_sblegal_stays_visible_and_is_excluded_from_html_and_excel_totals(self):
        from openpyxl import load_workbook
        from inbound_reply_page import build_report_html
        from test_inbound_display import table_cells

        dc = read_email_source("DC.csv", csv_bytes(DC_HEADERS, [
            ("1", "replied@example.com", "Respond Now", "Large", None, None),
            ("2", "unmatched@example.com", "Respond Now", "SBLEGAL", None, None),
            ("3", "pending@example.com", "Respond Now", "Zebra", None, None),
        ]), kind="dc")
        history = read_email_source("History.csv", csv_bytes(HISTORY_HEADERS, [
            ("1", "replied@example.com", None, "Agent response", "2026-11-18", "Agent"),
            ("2", "unmatched@example.com", None, "Agent response", "2026-11-18", "Agent"),
        ]), kind="history")
        email_report = match_email_sources(dc, history)
        totals = self.totals()
        totals[campaign_totals_key(self.report_date, "Zebra")] = totals[campaign_totals_key(self.report_date, "Small")]
        totals[campaign_totals_key(self.report_date, "sblegal")] = {"active_ticket": 50, "dc_email": 10}
        options = {"campaign_totals": totals, "email_report": email_report}

        html = build_report_html("", self.report_date, "", **options)
        self.assertEqual([row[0] for row in table_cells(html)], ["Large", "sblegal", "Zebra"])
        footer = html.split('<tfoot aria-label="Campaign totals">')[1].split('</tfoot>')[0]
        cells = [cell.split('</td>')[0] for cell in footer.split('<td>')[1:]]
        self.assertEqual(cells[:9], [OVERALL_BLAST_LABEL, "1,000", "140", "14.00%", "200", "20.00%", "500", "50.00%", "2"])
        self.assertEqual(cells[12:14], ["1", "50.00%"])

        data = build_summary_workbook("", self.report_date, "", **options)
        formulas = load_workbook(BytesIO(data))
        cached = load_workbook(BytesIO(data), data_only=True)
        try:
            sheet = formulas["Summary"]
            self.assertEqual([sheet[f"{column}5"].value for column in "ABIM"], ["sblegal", 50, 1, 1])
            for column in ("B", "C", "E", "G", "I", "J", "K", "M", "O", "Q"):
                ranges = f"{column}4:{column}4,{column}6:{column}6"
                self.assertEqual(sheet[f"{column}7"].value, f'=IF(COUNT({ranges})=0,"",SUM({ranges}))')
            self.assertIn("COUNT($B$4:$B$4,$B$6:$B$6)=ROWS($B$4:$B$4)+ROWS($B$6:$B$6)", sheet["D7"].value)
            sheet = cached["Summary"]
            self.assertEqual([sheet[f"{column}7"].value for column in "BCDEFGHIMN"], [1000, 140, .14, 200, .2, 500, .5, 2, 1, .5])
        finally:
            formulas.close()
            cached.close()

    def test_overall_totals_are_blank_when_only_sblegal_is_displayed(self):
        from openpyxl import load_workbook

        totals = {campaign_totals_key(self.report_date, "SBLEGAL"): {"active_ticket": 50, "dc_email": 10}}
        options = {"campaign_totals": totals, "source_campaigns": ("SBLEGAL",)}
        self.assertEqual(overall_blast_row(summary_rows("", self.report_date, "", **options))[1:], [None] * 17)
        book = load_workbook(BytesIO(build_summary_workbook("", self.report_date, "", **options)), data_only=True)
        try:
            self.assertEqual(book["Summary"]["B4"].value, 50)
            self.assertEqual([cell.value for cell in book["Summary"][5]][1:], [None] * 17)
        finally:
            book.close()

    def test_page_download_includes_excel_formulas_without_on_page_inputs(self):
        from openpyxl import load_workbook
        from streamlit.testing.v1 import AppTest

        with patch("branding.render_bank_branding"), patch("streamlit.file_uploader", return_value=None), \
                patch("inbound_reply_page.inbound_report_date", return_value=self.report_date), \
                patch("inbound_reply_page.SAVED_CAMPAIGN_LOOKUP_PATH", ROOT / "tests" / "missing-lookup.zip"), \
                patch("inbound_reply_page.prepare_campaign_inputs", return_value=(("Zebra", "Large", "SBLEGAL"), {})), \
                patch("streamlit.download_button") as downloads:
            app = AppTest.from_file(str(ROOT / "pages" / "INBOUND_REPLY.py"))
            app.session_state["inbound_reply_campaign_totals"] = {
                campaign_totals_key(self.report_date, "SBLEGAL"): {"active_ticket": 50, "dc_email": 10},
            }
            app.run(timeout=20)
            self.assertFalse(app.exception)
            self.assertEqual(len(app.number_input), 0)
            call = next(call for call in reversed(downloads.call_args_list)
                        if call.kwargs.get("key") == "inbound_reply_summary_download")
            book = load_workbook(BytesIO(call.kwargs["data"]()))
            try:
                sheet = book["Summary"]
                self.assertIsNone(sheet["B4"].value)
                self.assertIsNone(sheet["C4"].value)
                self.assertIn("C4/$B4", sheet["D4"].value)
                self.assertEqual([cell.value for cell in sheet[5][:3]], ["sblegal", 50, 10])
                self.assertEqual(sheet["A7"].value, OVERALL_BLAST_LABEL)
                self.assertEqual(sheet["B7"].value, '=IF(COUNT(B4:B4,B6:B6)=0,"",SUM(B4:B4,B6:B6))')
                self.assertEqual(sheet["D7"].data_type, "f")
                self.assertEqual(book.calculation.calcMode, "auto")
            finally:
                book.close()


class GroupedSummaryTests(unittest.TestCase):
    def test_bucket_aliases_merge_imported_and_legacy_totals(self):
        report_date = date(2026, 12, 2)
        rows = [
            ("SBC B2", 110, 25, None, None, None, None),
            ("SBC Cards B2", 100, None, None, 40, None, None),
            ("SBC B4", None, 20, None, None, None, None),
            ("SBC Cards B4", 50, None, None, 15, None, None),
        ]
        for ordered_rows in (rows, rows[::-1]):
            with self.subTest(rows=ordered_rows):
                data = workbook_bytes([("Summary", [
                    ("DECEMBER 2, 2026 DATA",),
                    ("CAMPAIGN", "ACTIVE TICKET", "DC WORKED"),
                    (None, None, "EMAIL", "%", "SMS", "%", "VIBER"),
                    *ordered_rows,
                ])])
                self.assertEqual(read_summary_totals(data), (report_date, {
                    "SBC Cards B2": {"active_ticket": 100, "dc_email": 25, "dc_sms": 40},
                    "SBC Cards B4": {"active_ticket": 50, "dc_email": 20, "dc_sms": 15},
                }))
        legacy_totals = {
            "2026-12-02|sbc b2": {"active_ticket": 110, "dc_email": 25},
            "2026-12-02|sbc cards b2": {"active_ticket": 100, "dc_sms": 40},
            "2026-12-02|sbc b4": {"active_ticket": 50, "dc_sms": 15},
        }
        summary = summary_rows("", report_date, "", campaign_totals=legacy_totals,
                               source_campaigns=tuple(row[0] for row in rows))
        self.assertEqual([(row[0], row[1], row[2], row[4]) for row in summary], [
            ("SBC Cards B2", 100, 25, 40), ("SBC Cards B4", 50, None, 15),
        ])

    def test_level_alias_totals_fill_missing_counts_without_double_counting(self):
        report_date = date(2026, 11, 27)
        level = ("SBC Level 1", 4566, 800, None, None, None, None)
        alias = ("SBC Cards L1", 4566, 700, None, 400, None, None)
        for rows in ((level, alias), (alias, level)):
            data = workbook_bytes([("Summary", [
                ("NOVEMBER 27, 2026 DATA",),
                ("CAMPAIGN", "ACTIVE TICKET", "DC WORKED"),
                (None, None, "EMAIL", "%", "SMS", "%", "VIBER"),
                *rows,
            ])])
            self.assertEqual(read_summary_totals(data), (report_date, {
                "SBC Level 1": {"active_ticket": 4566, "dc_email": 800, "dc_sms": 400},
            }))
        self.assertEqual(campaign_totals_key(report_date, "SBC Cards L1"),
                         campaign_totals_key(report_date, "SBC Level 1"))
        legacy_totals = {
            "2026-11-27|sbc cards l1": {"active_ticket": 4566, "dc_sms": 400},
            "2026-11-27|sbc level 1": {"active_ticket": 4566, "dc_email": 800},
            "2026-11-27|sbc cards l6": {"active_ticket": 5754},
            "2026-11-26|sbc cards l6": {"active_ticket": 6000},
        }
        levels = summary_rows("", report_date, "", campaign_totals=legacy_totals, source_campaigns=(
            "SBC Level 1", "SBC Cards L1", "SBC Cards L6", "SBC Level 6",
        ))
        self.assertEqual([(row[0], row[1], row[2], row[4]) for row in levels], [
            ("SBC Level 1", 4566, 800, 400), ("SBC Level 6", 5754, None, None),
        ])

    def test_all_eighteen_sample_columns_match_the_reference_order_and_percentages(self):
        from inbound_reply_page import build_report_html
        from test_inbound_display import table_cells

        label = "SAMPLE CAMPAIGN"
        report_date = date(2026, 11, 12)
        email = SimpleNamespace(campaigns=(CampaignReplyCounts(label, 51, 20, 31, 20),))
        sms = SimpleNamespace(campaigns=(CampaignReplyCounts(label, 512, 500, 12, 500),), client_touches=None)
        viber = SimpleNamespace(campaigns=(CampaignReplyCounts(label, 321, 10, 311, 10),))
        totals = {campaign_totals_key(report_date, label): {
            "active_ticket": 58431, "dc_email": 46104, "dc_sms": 58412, "dc_viber": 1000,
        }}
        expected = [label, "58,431", "46,104", "78.90%", "58,412", "99.97%", "1,000", "1.71%",
                    "51", "512", "321", "YES", "20", "39.22%", "500", "97.66%", "10", "3.12%"]
        rows = summary_rows(label, report_date, "YES", viber, email, totals, sms)
        self.assertEqual([display_cell(value, column) for column, value in enumerate(rows[0])], expected)
        html = build_report_html(label, report_date, "YES", viber, email, totals, sms_report=sms)
        self.assertEqual(table_cells(html), [expected])

    def test_excel_summary_has_reference_merges_and_separate_channel_details(self):
        from openpyxl import load_workbook

        viber, email = reports()
        report_date = date(2026, 11, 12)
        totals = {campaign_totals_key(report_date, "A"): {
            "active_ticket": 100, "dc_email": 50, "dc_viber": 60,
        }}
        book = load_workbook(BytesIO(build_summary_workbook("", report_date, "YES", viber, email, totals)))
        try:
            self.assertEqual(book.sheetnames, OUTPUT_SHEETS)
            sheet = book["Summary"]
            self.assertEqual({str(area) for area in sheet.merged_cells.ranges},
                             {"A1:K1", "L1:L3", "M1:R2", "A2:A3", "B2:B3", "C2:H2", "I2:K2"})
            self.assertEqual(sheet.max_column, 18)
            self.assertEqual(sheet["A1"].value, "NOVEMBER 12, 2026 DATA")
            self.assertEqual(sheet["L1"].value, "SENT TO OPS")
            self.assertEqual(sheet["M1"].value, "AGENT WORKED")
            self.assertTrue(sheet["I3"].alignment.wrap_text)
            self.assertGreaterEqual(sheet.row_dimensions[3].height, 30)
            self.assertEqual(sheet["B4"].value, 100)
            self.assertEqual(sheet["B4"].data_type, "n")
            self.assertEqual(sheet["C4"].value, 50)
            self.assertEqual(sheet["D4"].value,
                             '=IF(AND(ISNUMBER($B4),$B4>0,ISNUMBER(C4),C4>=0),C4/$B4,"")')
            self.assertEqual(sheet["D4"].data_type, "f")
            self.assertEqual(sheet["D4"].number_format, "0.00%")
            self.assertEqual(sheet["I4"].value, 2)
            self.assertEqual(sheet["M4"].value, 1)
            for percentage, worked, replies in (("N4", "M4", "I4"), ("P4", "O4", "J4"), ("R4", "Q4", "K4")):
                self.assertEqual(sheet[percentage].value,
                                 f'=IF(AND(ISNUMBER({replies}),{replies}>0,ISNUMBER({worked}),{worked}>=0),'
                                 f'{worked}/{replies},"")')
                self.assertEqual(sheet[percentage].number_format, "0.00%")
            self.assertIsNone(sheet["J4"].value)
            self.assertIsNone(sheet["O4"].value)
            self.assertEqual(sheet.freeze_panes, "C4")
            rows = detail_rows(book["Email Unreplied"]) + detail_rows(book["Viber Unreplied"])
            self.assertEqual(len(rows), 2)
            self.assertEqual({(row["Channel"], row["Campaign"]) for row in rows}, {("EMAIL", "A"), ("VIBER", "B")})
            email_row = next(row for row in rows if row["Channel"] == "EMAIL")
            viber_row = next(row for row in rows if row["Channel"] == "VIBER")
            self.assertEqual(email_row["Email"], "pending@example.com")
            self.assertEqual(email_row["Source: Id"], "000001")
            self.assertEqual(email_row["Source: AI Suggestion"], "=SUM(1,1)")
            self.assertEqual(viber_row["Phone"], "09181234567")
            self.assertEqual(viber_row["Source: ID"], "000004")
            self.assertEqual(viber_row["Source: Message Content"], "Keep original text")
            self.assertTrue(all(row["Reply Status"] == "Not replied" for row in rows))
            details = book["Email Unreplied"]
            formula_column = [cell.value for cell in details[3]].index("Source: AI Suggestion") + 1
            self.assertEqual(details.cell(4, formula_column).data_type, "s")
            self.assertEqual(book["SMS Unreplied"]["B1"].value, "Not uploaded")
            self.assertIsNone(book["SMS Unreplied"]["B2"].value)
            self.assertEqual(detail_rows(book["SMS Unreplied"]), [])
            for title in OUTPUT_SHEETS[1:-1]:
                tab = book[title]
                self.assertEqual(tab.sheet_view.zoomScale, 70)
                self.assertEqual(tab.freeze_panes, "A4")
                self.assertEqual(tab.row_dimensions[3].height, 33)
                self.assertEqual(tab["A3"].fill.fgColor.rgb, "00E2EAFB")
            self.assertEqual(details.row_dimensions[4].height, 21)
        finally:
            book.close()

    def test_unreplied_message_columns_wrap_in_compact_main_report_and_expanded_detail_download(self):
        from openpyxl import load_workbook

        body = ("This sample message needs more than one line in the worksheet. " * 4).strip() + "\nSecond paragraph."
        dc = read_email_source("DC.csv", csv_bytes(("sender", "Campaign", "body"), [
            ("pending@example.com", "SBC B2", body),
        ]), kind="dc")
        history = read_email_source("History.csv", csv_bytes(("email", "sent"), []), kind="history")
        report = match_email_sources(dc, history)
        exports = (
            (build_summary_workbook("", date(2026, 11, 19), "", email_report=report), "Email Unreplied", 3, "Source: body"),
            (build_email_unreplied_workbook(report), "Unreplied Details", 1, "body"),
        )
        for data, title, header_row, header in exports:
            with self.subTest(sheet=title):
                workbook = load_workbook(BytesIO(data))
                try:
                    sheet = workbook[title]
                    column = next(cell.column for cell in sheet[header_row] if cell.value == header)
                    message = sheet.cell(header_row + 1, column)
                    self.assertEqual(message.value, body)
                    self.assertTrue(message.alignment.wrap_text)
                    self.assertGreater(sheet.column_dimensions[message.column_letter].width, 75)
                    if header_row == 3:
                        self.assertEqual(sheet.row_dimensions[message.row].height, 21)
                    else:
                        self.assertGreater(sheet.row_dimensions[message.row].height, 30)
                finally:
                    workbook.close()

    def test_email_unreplied_links_to_the_complete_text_of_overflowing_messages(self):
        from openpyxl import load_workbook

        body = "=Long message\n" + "A complete paragraph to display in the worksheet.\n" * 100
        dc = read_email_source("DC.csv", csv_bytes(("sender", "Campaign", "body"), [
            ("pending@example.com", "SBC B2", body),
        ]), kind="dc")
        history = read_email_source("History.csv", csv_bytes(("email", "sent"), []), kind="history")
        report = match_email_sources(dc, history)
        workbook = load_workbook(BytesIO(build_summary_workbook("", date(2026, 11, 19), "", email_report=report)))
        try:
            sheet = workbook["Email Unreplied"]
            source = sheet["I4"]
            self.assertEqual(sheet["B2"].value, 1)
            self.assertEqual(sheet.auto_filter.ref, "A3:I4")
            self.assertEqual(source.value, body)
            self.assertEqual(sheet.row_dimensions[4].height, 21)
            self.assertEqual(source.hyperlink.location, "'Email Unreplied'!A7")
            parts = [sheet.cell(row, 2) for row in range(7, sheet.max_row + 1)]
            self.assertGreater(len(parts), 1)
            self.assertEqual("".join(part.value for part in parts), body)
            for part in parts:
                self.assertIn(f"B{part.row}:E{part.row}", sheet.merged_cells)
                self.assertTrue(part.alignment.wrap_text)
                self.assertEqual(part.data_type, "s")
                self.assertLessEqual(sheet.row_dimensions[part.row].height, 409)
                self.assertEqual(sheet.cell(part.row, 1).hyperlink.location, "'Email Unreplied'!I4")
        finally:
            workbook.close()

    def test_viber_keeps_account_rows_compact_and_links_to_full_wrapped_messages(self):
        from openpyxl import load_workbook

        message = "\n".join(f"Paragraph {line} of the original message." for line in range(15))
        headers = ("Phone", "Bank Campaign", "Message Content")
        customers = read_reply_source("customers.csv", csv_bytes(headers, [("09181234567", "Sample", message)]))
        agents = read_reply_source("agents.csv", csv_bytes(headers, []))
        report = match_viber_sources(customers, agents, agent_replied_source="campaign_replies", match_mode="phone")
        exports = (
            (build_summary_workbook("", date(2026, 11, 24), "", viber_report=report), "Viber Unreplied", 4, 9),
            (build_unreplied_workbook(report), "Unreplied Details", 2, 3),
        )
        for data, title, account_row, message_column in exports:
            with self.subTest(sheet=title):
                book = load_workbook(BytesIO(data))
                try:
                    sheet = book[title]
                    source = sheet.cell(account_row, message_column)
                    self.assertTrue(source.alignment.wrap_text)
                    expected_height = 21 if title == "Viber Unreplied" else INBOUND_ACCOUNT_ROW_HEIGHT
                    self.assertEqual(sheet.row_dimensions[account_row].height, expected_height)
                    self.assertEqual(source.value, message)
                    self.assertEqual(source.hyperlink.location, f"'{title}'!A{account_row + 3}")
                    self.assertEqual("".join(sheet.cell(row, 2).value for row in range(account_row + 3, sheet.max_row + 1)),
                                     message)
                finally:
                    book.close()

    def test_excel_cell_limits_preserve_full_unicode_text_and_line_breaks_in_linked_sections(self):
        from openpyxl import load_workbook

        for body in ("= " + "a" * 32761 + "\U0001f642" * 4, "line\n" * 254):
            with self.subTest(characters=len(body)):
                dc = read_email_source("dc.csv", csv_bytes(("sender", "Campaign", "body"), [
                    ("pending@example.com", "Sample", body),
                ]), kind="dc")
                history = read_email_source("history.csv", csv_bytes(("email", "sent"), []), kind="history")
                report = match_email_sources(dc, history)
                book = load_workbook(BytesIO(build_summary_workbook("", date(2026, 11, 24), "", email_report=report)))
                try:
                    sheet = book["Email Unreplied"]
                    source = sheet["I4"]
                    self.assertEqual(source.data_type, "s")
                    self.assertTrue(source.value.startswith(body[:240]))
                    self.assertEqual(source.hyperlink.location, "'Email Unreplied'!A7")
                    self.assertEqual("".join(sheet.cell(row, 2).value for row in range(7, sheet.max_row + 1)), body)
                    self.assertTrue(all(
                        len(cell.value.encode("utf-16-le")) // 2 <= 32767 and cell.value.count("\n") <= 253
                        for row in sheet for cell in row if isinstance(cell.value, str)
                    ))
                finally:
                    book.close()

    def test_agent_replied_sheet_lists_unique_confirmed_clients_by_campaign_and_channel(self):
        from openpyxl import load_workbook

        headers = ("Account No.", "Client Name", "Phone", "Campaign", "Timestamp")
        customers = read_reply_source("customer.csv", csv_bytes(headers, [
            ("0001", "One", "09171234567", "A", "2026-11-18"),
            ("0001", "One", "+63 917 123 4567", "A", "2026-11-18"),
            ("0001", "One", "09171234567", "B", "2026-11-18"),
            ("0002", "Pending", "09181234567", "A", "2026-11-18"),
        ]))
        agents = read_reply_source("agent.csv", csv_bytes(headers, [
            ("0001", "One", "09171234567", "A", "2026-11-18"),
            ("0001", "One", "+63 917 123 4567", "A", "2026-11-18"),
            ("0001", "One", "09171234567", "B", "2026-11-19"),
            ("0003", "Agent only", "09191234567", "A", "2026-11-18"),
        ]))
        sms = match_viber_sources(customers, agents, agent_replied_source="campaign_replies",
                                  match_mode="phone", allow_later_replies=False)
        viber = match_viber_sources(customers, agents, agent_replied_source="campaign_replies", match_mode="phone")
        dc = read_email_source("dc.csv", csv_bytes(("Sender Email", "Campaign"), [
            ("mail@example.com", "A"), (" MAIL@example.com ", "A"),
            ("pending@example.com", "A"), ("mail@example.com", "B"),
        ]), kind="dc")
        history = read_email_source("history.csv", csv_bytes(HISTORY_HEADERS, [
            ("sent1", "mail@example.com", None, "Agent reply", "2026-11-18", "Agent"),
            ("sent2", "MAIL@example.com", None, "Another reply", "2026-11-18", "Agent"),
        ]), kind="history")
        email = match_email_sources(dc, history)

        book = load_workbook(BytesIO(build_summary_workbook("", date(2026, 11, 18), "", viber, email, sms_report=sms)))
        try:
            sheet = book["Agent Replied"]
            headers, *rows = sheet.values
            self.assertEqual(headers, ("Channel", "Campaign", "Account No.", "Client Name", "Phone", "Email"))
            self.assertEqual(rows, [
                ("EMAIL", "A", None, None, None, "mail@example.com"),
                ("SMS", "A", "0001", "One", "09171234567", None),
                ("VIBER", "A", "0001", "One", "09171234567", None),
                ("EMAIL", "B", None, None, None, "mail@example.com"),
                ("VIBER", "B", "0001", "One", "09171234567", None),
            ])
            self.assertEqual(sheet["C3"].number_format, "@")
            self.assertEqual(sheet.auto_filter.ref, "A1:F6")
        finally:
            book.close()

    def test_manual_only_report_keeps_missing_channels_blank(self):
        from openpyxl import load_workbook

        report_date = date(2026, 11, 12)
        totals = {campaign_totals_key(report_date, "Manual"): {"active_ticket": 0, "dc_email": 10}}
        data = build_summary_workbook("Manual", report_date, "NO", campaign_totals=totals, monthly_activity=True)
        self.assertEqual(read_summary_totals(data), (report_date, {"Manual": {"active_ticket": 0, "dc_email": 10}}))
        book = load_workbook(BytesIO(data))
        try:
            self.assertEqual(book["Summary"]["B4"].value, 0)
            self.assertEqual(book["Summary"]["C4"].value, 10)
            self.assertEqual(book["Summary"]["D4"].data_type, "f")
            self.assertIsNone(book["Summary"]["I4"].value)
            self.assertEqual(book["Agent Replied"].max_row, 1)
            for name in OUTPUT_SHEETS[1:-1]:
                self.assertEqual(book[name].max_row, 3)
                self.assertEqual(book[name]["B1"].value, "Not uploaded")
                self.assertIsNone(book[name]["B2"].value)
        finally:
            book.close()

    def test_blast_coverage_uses_active_total_and_excel_keeps_editable_formulas_for_every_row(self):
        from openpyxl import load_workbook

        report_date = date(2026, 11, 18)
        totals = {campaign_totals_key(report_date, "SBC Level 1"): {
            "active_ticket": 5000, "dc_email": 8, "dc_sms": 2500, "dc_viber": 5000,
        }}
        rows = summary_rows("", report_date, "", campaign_totals=totals, source_campaigns=("SBC Level 1", "SBC Level 2"))
        self.assertEqual([display_cell(rows[0][i], i) for i in (3, 5, 7)], ["0.16%", "50.00%", "100.00%"])
        book = load_workbook(BytesIO(build_summary_workbook("", report_date, "", campaign_totals=totals,
                                                          source_campaigns=("SBC Level 1", "SBC Level 2"))))
        try:
            self.assertEqual(book.calculation.calcMode, "auto")
            self.assertTrue(book.calculation.fullCalcOnLoad)
            for row in (4, 5):
                for numerator, percentage in (("C", "D"), ("E", "F"), ("G", "H")):
                    cell = book["Summary"][f"{percentage}{row}"]
                    self.assertEqual(cell.data_type, "f")
                    self.assertIn(f"{numerator}{row}/$B{row}", cell.value)
                    self.assertEqual(cell.number_format, "0.00%")
            self.assertIsNone(book["Summary"]["B5"].value)
            self.assertIsNone(book["Summary"]["C5"].value)
            self.assertEqual(book["Summary"]["B4"].value, 5000)
            self.assertEqual(book["Summary"]["C4"].value, 8)
        finally:
            book.close()

    def test_main_download_uses_grouped_summary_and_controls_are_visible(self):
        from openpyxl import load_workbook
        from streamlit.testing.v1 import AppTest
        from upload_state import render_clear_all_files

        viber, email = reports()
        with patch("branding.render_bank_branding", side_effect=render_clear_all_files), \
                patch("streamlit.file_uploader", return_value=None), \
                patch("inbound_reply_page.prepare_viber_report", return_value=viber), \
                patch("inbound_reply_page.prepare_email_report", return_value=email), \
                patch("streamlit.download_button") as downloads:
            app = AppTest.from_file(str(ROOT / "pages" / "INBOUND_REPLY.py")).run(timeout=20)
            self.assertFalse(app.exception)
            call = next(call for call in downloads.call_args_list if call.kwargs.get("key") == "inbound_reply_summary_download")
            book = load_workbook(BytesIO(call.kwargs["data"]()))
            try:
                self.assertEqual(book["Summary"].max_column, 18)
                self.assertEqual(book.sheetnames, OUTPUT_SHEETS)
            finally:
                book.close()
            headings = {heading.value for heading in app.subheader}
            for label in ("Upload files", "Email account details", "Viber account details"):
                self.assertIn(label, headings)
            self.assertNotIn("Edit campaign totals", headings)
            self.assertNotIn("Report settings", headings)
            self.assertEqual(len(app.text_input), 0)
            self.assertEqual(len(app.date_input), 0)
            self.assertEqual(len(app.selectbox), 0)
            self.assertFalse(any("CAMPAIGN is filled automatically" in item.value for item in app.caption))
            self.assertEqual(len(app.expander), 0)


if __name__ == "__main__":
    unittest.main()
