import csv
import unittest
from datetime import date
from io import BytesIO, StringIO
from unittest.mock import patch
from zipfile import ZipFile

from openpyxl import Workbook, load_workbook

from agent_cycle import AgentCycle
from exports import build_csv_zip, build_excel_zip
from pages.DASHBOARD import csv_placement_counts
from reco_ptp import (
    AFTER_PTP_WEEK, CONFLICTING_WORKBOOK_AGENT_CODES, EXCLUDED_PTP_STATUS, UNASSIGNED_DESTINATION, prepare_ptp_outputs,
)


def workbook_bytes(*sheets):
    workbook = Workbook()
    workbook.remove(workbook.active)
    for name, headers, rows in sheets:
        sheet = workbook.create_sheet(name)
        sheet.append(headers)
        for row in rows:
            sheet.append(row)
    output = BytesIO()
    workbook.save(output)
    workbook.close()
    return output.getvalue()


class PTPCampaignRoutingTests(unittest.TestCase):
    def test_status_code_excludes_rps_and_reptp_from_both_campaign_channels(self):
        database_headers = ("account", "placement", "Area", "email", "phone_1")
        geo = workbook_bytes(("OVERALL", database_headers, [
            (account, "Level 1", "R3", f"{account}@example.com", "09171234567")
            for account in ("001", "002", "003", "004")
        ]))
        reco = workbook_bytes(("OVERALL", database_headers, [("005", "Level 6", None, None, None)]))
        today = date(2026, 12, 16)
        source = workbook_bytes(
            ("PTP", ("account", "ptp_date", "Status_Code"), [
                ("001", today, "Outgoing Call - PTP OFFERED rps"),
                ("002", today, "PTP - REPTP_NO DISCOUNT"),
                ("003", today, "PTP - REPTP RPS INSTALLMENT"),
                ("004", today, "EMAIL BLAST SENT - PTP NO DISCOUNT"),
            ]),
            ("PAID", ("account", "Status Code"), [
                ("001", "EMAIL BLAST SENT - CLAIMING PAID"),
                ("003", "RePTP_OFFERED OTP DISCOUNT"),
            ]),
        )

        result = prepare_ptp_outputs(source, ("PTP", "PAID"), geo, reco, today=today)

        self.assertEqual({file.filename: [row["primary_key"] for row in file.records] for file in result.files}, {
            f"RECO PTP - {group} - R3_{channel}.csv": [account]
            for group, account in (("PTP - FFUP", "004"), ("PAID", "001"))
            for channel in ("Email", "Viber")
        })
        self.assertEqual([row[EXCLUDED_PTP_STATUS] for row in result.summary], [3, 1])
        self.assertEqual([row["Matched"] for row in result.summary], [1, 1])
        review = load_workbook(BytesIO(result.placement_workbook), read_only=True)
        try:
            headers, *rows = review["PTP"].values
            statuses = [row[headers.index("Lookup Status")] for row in rows]
            self.assertEqual(statuses, [EXCLUDED_PTP_STATUS] * 3 + ["Matched"])
        finally:
            review.close()

    def test_sunday_cutoff_moves_to_next_sunday_on_monday(self):
        headers = ("account", "placement", "Area", "email", "phone_1")
        geo = workbook_bytes(("OVERALL", headers, [("001", "Level 1", "R3", "geo@example.com", "09171234567")]))
        reco = workbook_bytes(("OVERALL", headers, [("002", "Level 6", None, "reco@example.com", "09181234567")]))
        promises = [date(2026, 12, day) for day in (13, 14, 20, 21)]
        source = workbook_bytes(("PTP", ("account", "ptp_date"), [("001", promise) for promise in promises]))

        for today, included in (
            (date(2026, 12, 9), promises[:1]),
            (date(2026, 12, 13), promises[:1]),
            (date(2026, 12, 14), promises[:3]),
        ):
            with self.subTest(today=today):
                result = prepare_ptp_outputs(source, ("PTP",), geo, reco, today=today)
                for channel in ("email", "viber"):
                    exported = [
                        row["PTPDate"] for file in result.files if file.channel == channel for row in file.records
                    ]
                    self.assertCountEqual(exported, included)
                for file in result.files:
                    group = file.filename.split(" - ")[2]
                    for row in file.records:
                        self.assertEqual(group, "FFUP" if row["PTPDate"] >= today else "BP")
                self.assertEqual(result.summary[0][AFTER_PTP_WEEK], len(promises) - len(included))
                review = load_workbook(BytesIO(result.placement_workbook), read_only=True)
                try:
                    headers, *rows = review["PTP"].values
                    status_index = headers.index("Lookup Status")
                    self.assertEqual(
                        [row[status_index] for row in rows],
                        ["Matched"] * len(included) + [AFTER_PTP_WEEK] * (len(promises) - len(included)),
                    )
                finally:
                    review.close()

    def test_selected_sheets_generate_separate_channel_files_per_date_group_and_destination(self):
        def database_row(account, placement, product, area=None, *, balance=100):
            return (account, f"Card-{account}", placement, product, area, f"{account}@example.com", "09171234567", balance)

        headers = ("account", "card_no", "placement", "product", "Area", "email", "phone_1", "OB")
        geo = workbook_bytes(("OVERALL", headers, [
            database_row("001", "Level 6", "BEL", "region 3"),
            database_row("002", None, "CSL", "Mindanao"),
            database_row("012", "Level 1", "CARDS", "R3"),
            database_row("009", "Level 1", "CARDS", "NCR"),
        ]))
        reco = workbook_bytes(("OVERALL", headers, [
            database_row("003", "Level 6", " bel "),
            database_row("004", "Level 1", "CARDS"),
            database_row("005", "Level 5", "MC", balance=900),
            database_row("006", "Recovery (L6 Unsecured)", "CARDS"),
            database_row("007", None, "SLA"),
            database_row("008", "Level 6", None),
            database_row("010", "Level 1", "CARDS"),
            database_row("010", "Level 1", "BEL"),
            database_row("011", "Level 7", "CARDS"),
            database_row("013", "Level 1", "PL"),
            database_row("013", "Level 1", "BEL"),
        ]))
        today, past, future = date(2026, 12, 10), date(2026, 12, 9), date(2026, 12, 12)
        ob_dates = {past: "December 9, 2026", today: "December 10, 2026", future: "December 12, 2026"}
        products = {
            "001": "BEL", "002": "CSL", "003": " bel ", "004": "CARDS", "005": "CARDS",
            "006": "CARDS", "007": "SLA", "008": "PL", "012": "CARDS", "013": "PL",
        }
        promises = [
            (account, f"Card-{account}", promise_date, fallback_product)
            for account, promise_date, fallback_product in [
                ("001", past, "CARDS"), ("002", future, None), ("003", today, "CARDS"),
                ("004", today, None), ("005", today, None), ("006", future, None), ("007", past, None),
                ("008", past, "PL"), ("009", today, None), ("010", today, None), ("011", today, None),
                ("012", future, None), ("013", today, None),
            ]
        ]
        source = workbook_bytes(
            ("NO PAY", ("account", "card_no", "ptp_date", "product"), promises),
            ("PAID", ("account", "card_no"), [("004", "Card-004")]),
            ("Unselected", ("account", "card_no"), [("006", "Card-006")]),
        )
        result = prepare_ptp_outputs(source, ("NO PAY", "PAID"), geo, reco, today=today)
        destinations = {
            "NO PAY - FFUP - PL Recovery": (["003", "013"], today), "NO PAY - FFUP - L1": (["005", "004"], today),
            "NO PAY - BP - R3": (["001"], past), "NO PAY - BP - PL Recovery": (["007", "008"], past),
            "NO PAY - FFUP - MINDANAO": (["002"], future), "NO PAY - FFUP - R3": (["012"], future),
            "NO PAY - FFUP - L6": (["006"], future), "PAID - L1": (["004"], None),
        }
        expected = {
            f"RECO PTP - {destination}_{channel}.csv": (accounts, promise_date)
            for destination, (accounts, promise_date) in destinations.items() for channel in ("Email", "Viber")
        }
        self.assertEqual({file.filename for file in result.files}, set(expected))
        self.assertEqual(len(result.files), len(expected))
        with ZipFile(BytesIO(build_csv_zip(result.files))) as archive:
            self.assertEqual(set(archive.namelist()), set(expected))
            for filename, (accounts, promise_date) in expected.items():
                with self.subTest(filename=filename):
                    reader = csv.DictReader(StringIO(archive.read(filename).decode("utf-8-sig")))
                    rows = list(reader)
                    self.assertEqual([row["primary_key"] for row in rows], [f"\t{account}" for account in accounts])
                    self.assertNotIn("PTPDate", reader.fieldnames)
                    self.assertEqual([row["Promo"] for row in rows], [products[account] for account in accounts])
                    self.assertEqual({row["OB"] for row in rows}, {ob_dates.get(promise_date, "100")})
            placement_counts, errors = csv_placement_counts([(name, archive.read(name)) for name in archive.namelist()])
            self.assertFalse(errors)
            self.assertIn({"Placement": "PL Recovery", "Email": 4, "Viber": 4}, placement_counts)
        with ZipFile(BytesIO(build_excel_zip(result.files))) as archive:
            self.assertEqual(set(archive.namelist()), {f"{filename[:-4]}.xlsx" for filename in expected})
            for filename, (accounts, promise_date) in expected.items():
                with self.subTest(filename=filename):
                    workbook = load_workbook(BytesIO(archive.read(f"{filename[:-4]}.xlsx")), read_only=True)
                    try:
                        header, *rows = workbook.active.iter_rows()
                        columns = [cell.value for cell in header]
                        self.assertNotIn("PTPDate", columns)
                        self.assertEqual([row[columns.index("primary_key")].value for row in rows], accounts)
                        self.assertEqual([row[columns.index("Promo")].value for row in rows],
                                         [products[account] for account in accounts])
                        ob_cells = [row[columns.index("OB")] for row in rows]
                        if promise_date:
                            self.assertEqual({cell.value.date() for cell in ob_cells}, {promise_date})
                            self.assertEqual({cell.number_format for cell in ob_cells}, {"[$-409]mmmm d, yyyy"})
                        else:
                            self.assertEqual({cell.value for cell in ob_cells}, {100})
                    finally:
                        workbook.close()
        summary = result.summary[0]
        self.assertEqual(summary[UNASSIGNED_DESTINATION], 2)
        self.assertEqual(summary["Multiple placements"], 1)
        self.assertEqual((summary["BP matched"], summary["FFUP matched"]), (3, 7))
        review = load_workbook(BytesIO(result.placement_workbook), read_only=True)
        try:
            headers, *rows = review["NO PAY"].values
            status_column = headers.index("Lookup Status")
            statuses = {row[0]: row[status_column] for row in rows}
            self.assertEqual(statuses["009"], UNASSIGNED_DESTINATION)
            self.assertEqual(statuses["010"], "Multiple placements")
            self.assertEqual(statuses["011"], UNASSIGNED_DESTINATION)
            self.assertEqual(statuses["013"], "Matched")
        finally:
            review.close()

    def test_reassigns_spmadrid_from_cms_columns_in_ptp_and_lookup_workbooks(self):
        today = date(2026, 12, 9)
        headers = ("account", "placement", "Area", "email", "phone_1")
        geo = workbook_bytes(("OVERALL", (*headers, "CMS"), [
            ("001", "Level 1", "R3", "geo1@example.com", "09171234567", " SPMADRID "),
            ("002", "Level 1", "R3", "geo2@example.com", "09171234567", "SPMADRID"),
            ("003", "Level 1", "R3", "geo3@example.com", "09171234567", "KTONGCO"),
        ]))
        reco = workbook_bytes(("OVERALL", (*headers, "CMS Taggings"), [
            ("004", "Level 6", None, "reco4@example.com", "09171234567", "SPMADRID"),
            ("005", "Level 6", None, "reco5@example.com", "09171234567", "KTONGCO"),
        ]))
        source = workbook_bytes(("NO PAY", ("account", "PTP Date", "CMS"), [
            (f"{number:03}", today, tag)
            for number, tag in enumerate((None, "APMAMARIL", None, None, "spMadrid"), 1)
        ]))
        result = prepare_ptp_outputs(source, ("NO PAY",), geo, reco, today=today,
                                     agent_orders={"GEO": (), "RECO": ()})

        balbiran = ("FRBALBIRAN", "BALBIRAN, FAMELA FAYE ROSALES")
        expected = {
            "001": balbiran,
            "002": ("APMAMARIL", "MAMARIL, ANDREA PABLO"),
            "003": ("KTONGCO", "TONGCO, KEVIN GABRIEL"),
            "004": balbiran,
            "005": balbiran,
        }
        for channel in ("email", "viber"):
            self.assertEqual({
                row["primary_key"]: (row["Terms"], row["Monthly"])
                for file in result.files if file.channel == channel for row in file.records
            }, expected)
        self.assertEqual(result.summary[0][CONFLICTING_WORKBOOK_AGENT_CODES], 0)

    def test_recognizes_workbook_agent_codes_without_using_the_header(self):
        today = date(2026, 12, 16)
        headers = ("account", "placement", "Area", "email", "phone_1", "CHCode")
        geo = workbook_bytes(("OVERALL", headers, [
            (account, "Level 1", "R3", f"{account}@example.com", "09171234567", "KTONGCO")
            for account in ("001", "002", "003", "004", "005")
        ]))
        reco = workbook_bytes(("OVERALL", headers, [("006", "Level 6", None, None, None, None)]))
        source = workbook_bytes(
            ("PTP", ("account", "ptp_date", "CMS Taggings", "Extra", "Name"), [
                ("001", today, "UNRECOGNIZED", " jjerGuiza ", "Mamaril, Andrea"),
            ]),
            ("PAID", ("account", "Extra", None, "Name"), [
                ("002", "SPMADRID", "FRBALBIRAN", None),
                ("003", "JJERGUIZA", "APMAMARIL", None),
                ("004", "Prior agent APMAMARIL", None, "Mamaril, Andrea"),
                ("005", None, "APMAMARIL", None),
            ]),
        )

        result = prepare_ptp_outputs(source, ("PTP", "PAID"), geo, reco, today=today)

        expected = {
            "001": ("JJERGUIZA", "ERGUIZA, JOHN JOSHUA JIMENEZ"),
            "002": ("FRBALBIRAN", "BALBIRAN, FAMELA FAYE ROSALES"),
            "003": ("KTONGCO", None),
            "004": ("KTONGCO", None),
            "005": ("APMAMARIL", "MAMARIL, ANDREA PABLO"),
        }
        self.assertEqual([row[CONFLICTING_WORKBOOK_AGENT_CODES] for row in result.summary], [0, 1])
        for channel in ("email", "viber"):
            with self.subTest(channel=channel):
                assignments = {
                    row["primary_key"]: (row["Terms"], row["Monthly"])
                    for file in result.files if file.channel == channel for row in file.records
                }
                self.assertEqual(assignments, expected)

    def test_workbook_tags_take_priority_then_use_lookup_tags_or_assign_agents_in_both_formats(self):
        today = date(2026, 12, 9)
        headers = ("account", "card_no", "placement", "Area", "email", "phone_1")
        geo = workbook_bytes(("OVERALL", (*headers, "CMS TAGGING", "TAG TO"), [
            ("001", "C001", "Level 1", "R3", "geo1@example.com", "09171234567", "OTHER", "Vinoya, Rosalie"),
            ("002", "C002", "Level 1", "R3", "geo2@example.com", "09171234567", None, " "),
            ("005", "C005", "Level 1", "R3", "geo5@example.com", "09171234567", None, "SPMADRID"),
        ]))
        reco = workbook_bytes(("OVERALL", (*headers, "CHCode"), [
            ("003", "C003", "Level 6", None, "reco3@example.com", "09171234567", "  EXISTING  "),
            ("004", "C004", "Level 6", None, "reco4@example.com", "09171234567", None),
            ("006", "C006", "Level 6", None, "reco6@example.com", "09171234567", "EXISTING"),
            ("007", "C007", "Level 6", None, "reco7@example.com", "09171234567", "EXISTING"),
            ("008", "C008", "Level 6", None, "reco8@example.com", "09171234567", "EXISTING"),
            ("009", "C009", "Level 6", None, "reco9@example.com", "09171234567", " SPMADRID "),
            ("010", "C010", "Level 6", None, "reco10@example.com", "09171234567", "EXISTING"),
        ]))
        source_tags = (
            None, " ", "#N/A", None, " Mamaril, Andrea ", "WORKBOOKCODE", "JJERGUIZA",
            " spMadrid ", None, "Madrid, Simeon",
        )
        source = workbook_bytes(("NO PAY", ("account", "PTP Date", "CMS Taggings"), [
            (f"{number:03}", today, tag) for number, tag in enumerate(source_tags, 1)
        ]))
        cycle = AgentCycle(today, ("ROSVINOYA", "JBATALLER", "APMAMARIL"))
        availability = {"days": {today.isoformat(): {"geo_reco": ["JBATALLER", "APMAMARIL"]}}}
        with patch("reco_ptp.load_cycle", return_value=cycle), \
                patch("agent_availability._read_settings", return_value=availability):
            result = prepare_ptp_outputs(source, ("NO PAY",), geo, reco, today=today)

        expected = {
            "001": ("C001", "ROSVINOYA", ""), "002": ("C002", "APMAMARIL", "Andrea Mamaril"),
            "003": ("C003", "EXISTING", ""), "004": ("C004", "JBATALLER", "Jenayrine Bataller"),
            "005": ("C005", "APMAMARIL", "MAMARIL, ANDREA PABLO"), "006": ("C006", "EXISTING", ""),
            "007": ("C007", "JJERGUIZA", "ERGUIZA, JOHN JOSHUA JIMENEZ"),
            "008": ("C008", "FRBALBIRAN", "BALBIRAN, FAMELA FAYE ROSALES"),
            "009": ("C009", "FRBALBIRAN", "BALBIRAN, FAMELA FAYE ROSALES"),
            "010": ("C010", "FRBALBIRAN", "BALBIRAN, FAMELA FAYE ROSALES"),
        }
        self.assertEqual(result.summary[0][CONFLICTING_WORKBOOK_AGENT_CODES], 0)
        with ZipFile(BytesIO(build_csv_zip(result.files))) as csv_zip, ZipFile(BytesIO(build_excel_zip(result.files))) as excel_zip:
            for channel in ("Email", "Viber"):
                csv_assignments, excel_assignments = {}, {}
                for destination in ("R3", "L6"):
                    filename = f"RECO PTP - NO PAY - FFUP - {destination}_{channel}"
                    csv_rows = csv.DictReader(StringIO(csv_zip.read(f"{filename}.csv").decode("utf-8-sig")))
                    for row in csv_rows:
                        account = row["primary_key"].strip()
                        csv_assignments[account] = row["Terms"].strip(), row["CHCode"], row["Monthly"]
                        self.assertEqual(row["OB"], "December 9, 2026")
                    workbook = load_workbook(BytesIO(excel_zip.read(f"{filename}.xlsx")), read_only=True)
                    try:
                        columns, *rows = workbook.active.values
                        self.assertNotIn("PTPDate", columns)
                        for values in rows:
                            row = dict(zip(columns, values))
                            excel_assignments[row["primary_key"]] = row["Terms"], row["CHCode"], row["Monthly"] or ""
                            self.assertEqual(row["OB"].date(), today)
                    finally:
                        workbook.close()
                self.assertEqual(csv_assignments, expected)
                self.assertEqual(excel_assignments, expected)
