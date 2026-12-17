from __future__ import annotations

import csv
import unittest
from datetime import date, datetime
from decimal import Decimal
from io import BytesIO, StringIO
from pathlib import Path
from unittest.mock import patch
from zipfile import ZipFile

from openpyxl import Workbook, load_workbook
from streamlit.testing.v1 import AppTest

from automation import DEFAULT_TEMPLATE_HEADERS, create_default_csv_template
from autostat import SourceSelection, build_autostat_exports, inspect_contact_source
from exports import campaign_output_files, build_export_csv, build_excel_zip, build_export_excel, build_geo_exports, build_negative_exports, build_sheet_exports


class ExcelExportTests(unittest.TestCase):
    def test_account_uid_zip_uses_both_overall_sheets_and_keeps_contactless_accounts(self):
        def database(name, uid_header, rows, *, geo=False):
            book = Workbook()
            overall = book.active
            overall.title = "OVERALL"
            headers = [uid_header, "Account No.", "Product", "Level", "Christmas Amnesty", "Email", "Phone"]
            if geo:
                headers.append("Area")
            overall.append(headers)
            for row in rows:
                overall.append(row)
            negative = book.create_sheet("NEGATIVE")
            negative.append(headers)
            first = list(rows[0])
            first[0], first[5] = "NEGATIVE-ONLY", "negative@example.com"
            negative.append(first)
            output = BytesIO()
            book.save(output)
            book.close()
            upload = BytesIO(output.getvalue())
            upload.name = name
            return upload

        geo = database("GEO.xlsx", "old_ic", [
            ("0000000123456789", "GEO1", "CARDS", 6, None, None, None, "Mindanao"),
            ("GEO-R3", "GEO2", "BEL", 6, "QUALIFIED", None, None, "Region 3"),
        ], geo=True)
        reco_rows = [
            ("RECO-L1", "RECO1", "CARDS", 1, "QUALIFIED", None, None),
            ("RECO-L6", "RECO2", "CARDS", 6, None, None, None),
            (None, "RECO3", "CARDS", 6, None, None, None),
        ]
        reco = database("RECO.xlsx", "Old I.C.", reco_rows)
        uploads = [geo, reco]
        expected = {
            "GEO NEGA CARDS - MINDANAO": "0000000123456789",
            "CS AMNESTY GEO BEL - R3": "GEO-R3",
            "CS AMNESTY NEGA CARDS - L1": "RECO-L1",
            "RECO NEGA CARDS - L6": "RECO-L6",
        }
        root = Path(__file__).resolve().parents[1]
        with patch("streamlit.file_uploader", side_effect=lambda label, **kwargs:
                   uploads if kwargs["key"] == "source_upload" else None), patch("streamlit.download_button") as download:
            app = AppTest.from_file(str(root / "app.py")).run(timeout=20)
            self.assertFalse(app.exception)
            self.assertFalse(app.error)
            self.assertEqual(app.session_state["result"]["source_sheet"], "NEGATIVE")
            self.assertTrue(any("1 account in OVERALL" in item.value for item in app.warning))
            calls = {call.kwargs.get("key"): call for call in download.call_args_list}
            self.assertIn("csv_zip", calls)
            lookup = calls["account_uid_zip"]
            with ZipFile(BytesIO(lookup.args[1])) as archive:
                self.assertEqual(set(archive.namelist()), {f"{group}.csv" for group in expected})
                for group, uid in expected.items():
                    rows = list(csv.reader(StringIO(archive.read(f"{group}.csv").decode("cp1252"))))
                    self.assertEqual(rows, [["index_one_uid"], [uid]])

            download.reset_mock()
            app.selectbox(key="campaign_output_format").set_value("Excel (.xlsx)").run(timeout=20)
            lookup = next(call for call in download.call_args_list if call.kwargs.get("key") == "account_uid_zip")
            with ZipFile(BytesIO(lookup.args[1])) as archive:
                self.assertEqual(set(archive.namelist()), {f"{group}.xlsx" for group in expected})
                for group, uid in expected.items():
                    book = load_workbook(BytesIO(archive.read(f"{group}.xlsx")))
                    try:
                        self.assertEqual(list(book.active.values), [("index_one_uid",), (uid,)])
                        self.assertEqual((book.active["A2"].data_type, book.active["A2"].number_format), ("s", "@"))
                    finally:
                        book.close()
            uploads[1] = database("RECO.xlsx", "Old I.C.", [
                ("REPLACEMENT-L6", "RECO4", "CARDS", 6, None, None, None),
            ])
            download.reset_mock()
            app.run(timeout=20)
            lookup = next(call for call in download.call_args_list if call.kwargs.get("key") == "account_uid_zip")
            with ZipFile(BytesIO(lookup.args[1])) as archive:
                book = load_workbook(BytesIO(archive.read("RECO NEGA CARDS - L6.xlsx")))
                try:
                    self.assertEqual(list(book.active.values), [("index_one_uid",), ("REPLACEMENT-L6",)])
                finally:
                    book.close()
            uploads.clear()
            download.reset_mock()
            app.button(key="clear_all_files").click().run(timeout=20)
            self.assertFalse(any(call.kwargs.get("key") == "account_uid_zip" for call in download.call_args_list))
            self.assertNotIn("geo_reco_account_uid_archive", app.session_state)

    def test_excel_download_preserves_full_rows_and_literal_identifiers_through_autostat(self):
        accounts = ["5156041234567897", "001234567890123456", "123456789012345678901234", "=2+2",
                    *[f"000000{index:012d}" for index in range(110)]]
        records = [{
            "primary_key": f"KEY-{index}", "cardnumber": account, "indexoneuid": f"UID-{index}",
            "email": f"account{index}@example.com", "phone": "09171234567", "OB": index,
        } for index, account in enumerate(accounts)]
        for encoding in ("cp1252", "utf-8-sig"):
            with self.subTest(encoding=encoding):
                bundle = build_sheet_exports(
                    create_default_csv_template(), records, "", 1, base_name="Accounts", label="Accounts",
                    template_extension=".csv", encoding=encoding,
                )
                original_csvs = [file.data for file in bundle.files]
                with ZipFile(BytesIO(build_excel_zip(bundle.files))) as archive:
                    self.assertEqual(archive.namelist(), ["Accounts_Email.xlsx", "Accounts_Viber.xlsx"])
                    for file in bundle.files:
                        id_header = "index_one_uid" if file.channel == "email" else "indexoneuid"
                        excel_data = archive.read(Path(file.filename).with_suffix(".xlsx").name)
                        workbook = load_workbook(BytesIO(excel_data))
                        sheet = workbook.active
                        raw_rows = list(csv.reader(StringIO(file.data.decode(encoding))))
                        expected = [tuple(raw_rows[0])]
                        ob_column = file.headers.index("OB")
                        expected.extend(tuple(int(value) if column == ob_column else value or None
                                              for column, value in enumerate(row)) for row in raw_rows[1:])
                        self.assertEqual(list(sheet.values), expected)
                        self.assertEqual(sheet.max_row, len(accounts) + 1)
                        for row in sheet.iter_rows(min_row=2):
                            for column in ("primary_key", "Terms", id_header):
                                cell = row[file.headers.index(column)]
                                self.assertEqual(cell.data_type, "s")
                                self.assertEqual(cell.number_format, "@")
                        workbook.close()
                        selection = SourceSelection("Accounts.xlsx", excel_data, inspect_contact_source(excel_data, ".xlsx")[0])
                        logs = build_autostat_exports([selection], timestamp=None)
                        log = next(log for log in logs.files if log.count)
                        actual = list(csv.DictReader(StringIO(log.data.decode("cp1252"))))
                        self.assertEqual([row["Account No."] for row in actual], list(reversed(accounts)))
                        self.assertEqual(sum(row["Account precision issues"] for row in logs.summary), 0)
                self.assertEqual([file.data for file in bundle.files], original_csvs)

    def test_geo_reco_excel_keeps_numeric_and_date_types_and_general_text_with_reordered_headers(self):
        headers = [*reversed(DEFAULT_TEMPLATE_HEADERS), "Unused column"]
        template_output = StringIO(newline="")
        csv.writer(template_output).writerow(headers)
        template = template_output.getvalue().encode()
        records = [
            {"primary_key": "0005156041234567897", "cardnumber": "000001234567890123",
             "indexoneuid": "000045", "email": "first@example.com", "phone": "09171234567",
             "FullName": "=literal text", "OB": 1234.5, "level": 1, "product": "CARDS",
             "endodate": datetime(2026, 10, 30, 13, 14, 15), "AREA": "Mindanao", "ChristmasAmnesty": "QUALIFIED"},
            {"primary_key": "000002", "cardnumber": "000000000000000002", "indexoneuid": "000046",
             "email": "second@example.com", "phone": "09181234567", "FullName": "Second Person",
             "OB": Decimal("-2.25"), "level": 1, "product": "CARDS", "endodate": date(2026, 10, 29),
             "AREA": "Mindanao", "ChristmasAmnesty": "QUALIFIED"},
        ]
        for builder in (build_geo_exports, build_negative_exports):
            with self.subTest(workflow=builder.__name__):
                bundle = builder(template, records, "", 1, template_extension=".csv")
                original_csvs = [file.data for file in bundle.files]
                with ZipFile(BytesIO(build_excel_zip(bundle.files))) as archive:
                    for file in bundle.files:
                        id_header = "index_one_uid" if file.channel == "email" else "indexoneuid"
                        expected_headers = [id_header if header == "indexoneuid" else header for header in headers]
                        workbook = load_workbook(BytesIO(archive.read(Path(file.filename).with_suffix(".xlsx").name)))
                        sheet = workbook.active
                        self.assertEqual([cell.value for cell in sheet[1]], expected_headers)
                        self.assertTrue(all(cell.number_format == "General" for cell in sheet[1]))
                        first = dict(zip(expected_headers, sheet[2]))
                        second = dict(zip(expected_headers, sheet[3]))
                        for header, field in (("primary_key", "primary_key"), ("Terms", "cardnumber"), (id_header, "indexoneuid")):
                            self.assertEqual(first[header].value, records[0][field])
                            self.assertEqual((first[header].data_type, first[header].number_format), ("s", "@"))
                        self.assertEqual((first["OB"].value, first["OB"].data_type, first["OB"].number_format),
                                         (1234.5, "n", "General"))
                        self.assertEqual((second["OB"].value, second["OB"].data_type), (-2.25, "n"))
                        self.assertEqual((first["Level"].value, first["Level"].data_type, first["Level"].number_format),
                                         (1, "n", "General"))
                        self.assertEqual((first["EndoDate"].value, first["EndoDate"].data_type),
                                         (datetime(2026, 10, 30, 13, 14, 15), "d"))
                        self.assertEqual(second["EndoDate"].value, datetime(2026, 10, 29))
                        self.assertEqual(first["FullName"].value, "=literal text")
                        self.assertEqual(first["FullName"].data_type, "s")
                        for header in ("FullName", "Promo", "AREA", "doclass", "email"):
                            self.assertEqual(first[header].number_format, "General")
                        self.assertEqual(first["doclass"].value, "SBC GEO Mindanao" if builder is build_geo_exports else "SBC Cards L1")
                        if file.channel == "viber":
                            self.assertEqual((first["phone"].value, first["phone"].data_type, first["phone"].number_format),
                                             ("9171234567", "s", "@"))
                            self.assertIsNone(first["email"].value)
                        else:
                            self.assertIsNone(first["phone"].value)
                        self.assertIsNone(first["Unused column"].value)
                        workbook.close()
                self.assertEqual([file.data for file in bundle.files], original_csvs)

    def test_empty_excel_channel_keeps_headers_with_general_format(self):
        bundle = build_sheet_exports(create_default_csv_template(),
            [{"primary_key": "0001", "email": "one@example.com", "OB": 100}], "", 1,
            base_name="RECO", label="RECO", template_extension=".csv")
        file = next(file for file in bundle.files if file.channel == "viber")
        workbook = load_workbook(BytesIO(build_export_excel(file)))
        self.assertEqual(workbook.active.max_row, 1)
        self.assertEqual([cell.value for cell in workbook.active[1]], list(DEFAULT_TEMPLATE_HEADERS))
        self.assertTrue(all(cell.number_format == "General" for cell in workbook.active[1]))
        workbook.close()

    def test_main_page_offers_excel_zip_and_individual_workbooks_without_building_them_on_rerun(self):
        # A real source workbook exercises the page's normal preparation flow.
        workbook = Workbook()
        workbook.active.title = "NEGATIVE"
        workbook.active.append(["ACCOUNT NUMBER / LONG PN #", "CARD NUMBER / SHORT PN #",
                                "EMAIL ADDRESS", "OB", "Level", "Assignment Date"])
        workbook.active.append(["0012345678901234", "5156041234567897", "first@example.com",
                                1000, 1, datetime(2026, 10, 30, 13, 14, 15)])
        output = BytesIO()
        workbook.save(output)
        workbook.close()
        upload = BytesIO(output.getvalue())
        upload.name = "accounts.xlsx"
        contact_sheet, = inspect_contact_source(output.getvalue(), ".xlsx")
        self.assertTrue(contact_sheet.ready)
        self.assertEqual(contact_sheet.account_column, 1)
        root = Path(__file__).resolve().parents[1]
        with patch("streamlit.file_uploader", side_effect=lambda label, **kw: upload if kw.get("key") == "source_upload" else None), \
                patch("exports.build_excel_zip", wraps=build_excel_zip) as zip_builder, \
                patch("exports.build_export_excel", wraps=build_export_excel) as excel_builder, \
                patch("streamlit.download_button") as download:
            app = AppTest.from_file(str(root / "app.py")).run(timeout=20)
            self.assertEqual(app.selectbox(key="campaign_output_format").value, "CSV (.csv)")
            self.assertTrue(any(call.kwargs.get("key") == "csv_zip" for call in download.call_args_list))
            lookup_zip = next(call for call in download.call_args_list if call.kwargs.get("key") == "excel_zip")
            self.assertEqual(lookup_zip.args[0], "Download Excel ZIP for XLOOKUP")
            zip_builder.assert_not_called()
            with ZipFile(BytesIO(lookup_zip.args[1]())) as archive:
                email_file = next(name for name in archive.namelist() if name.endswith("_Email.xlsx"))
                with_archive = load_workbook(BytesIO(archive.read(email_file)))
                try:
                    cells = dict(zip(next(with_archive.active.values), with_archive.active[2]))
                    for field, identifier in (("primary_key", "0012345678901234"), ("Terms", "5156041234567897")):
                        self.assertEqual((cells[field].value, cells[field].data_type), (identifier, "s"))
                finally:
                    with_archive.close()
            zip_builder.reset_mock()
            excel_builder.reset_mock()
            app.selectbox(key="campaign_output_format").set_value("Excel (.xlsx)").run(timeout=20)
            download.reset_mock()
            app.run(timeout=20)
            self.assertEqual(len(app.exception), 0)
            self.assertEqual(len(app.error), 0)
            zip_builder.assert_not_called()
            excel_builder.assert_not_called()
            zip_call = next(call for call in download.call_args_list if call.kwargs.get("key") == "excel_zip")
            self.assertEqual(zip_call.kwargs["type"], "primary")
            self.assertTrue(callable(zip_call.args[1]))
            self.assertTrue(zip_call.args[2].endswith("_Excel.zip"))
            with ZipFile(BytesIO(zip_call.args[1]())) as archive:
                self.assertEqual(len(archive.namelist()), 2)
                self.assertTrue(all(name.endswith(".xlsx") for name in archive.namelist()))
            single = next(call for call in download.call_args_list if call.kwargs.get("key", "").startswith("excel_download_"))
            workbook = load_workbook(BytesIO(single.args[1]()))
            headers = [cell.value for cell in workbook.active[1]]
            cell = workbook.active.cell(2, headers.index("Terms") + 1)
            self.assertEqual(cell.value, "5156041234567897")
            self.assertEqual(cell.data_type, "s")
            self.assertEqual(cell.number_format, "@")
            for header, value, cell_type in (("OB", 1000, "n"), ("Level", 1, "n"),
                                            ("EndoDate", datetime(2026, 10, 30, 13, 14, 15), "d")):
                cell = workbook.active.cell(2, headers.index(header) + 1)
                self.assertEqual((cell.value, cell.data_type), (value, cell_type))
                self.assertNotEqual(cell.number_format, "@")
            workbook.close()


    def test_geo_individual_excel_download_shows_xlsx_and_retains_both_source_identifiers(self):
        workbook = Workbook()
        workbook.active.title = "NEGATIVE"
        workbook.active.append(["account", "card_no", "old_ic", "email", "Phone 1", "OB", "Product", "placement", "Area", "Christmas Amnesty", "assign_date"])
        workbook.active.append(["00001234567890123456", "5156041234567897", "000019", "one@example.com", "09171234567",
                                1234.5, "MC", 1, "Mindanao", "QUALIFIED", datetime(2026, 10, 30)])
        data = BytesIO()
        workbook.save(data)
        workbook.close()
        upload = BytesIO(data.getvalue())
        upload.name = "GEO.xlsx"
        root = Path(__file__).resolve().parents[1]
        with patch("streamlit.file_uploader", side_effect=lambda label, **kw: upload if kw.get("key") == "source_upload" else None), \
                patch("streamlit.download_button") as download:
            app = AppTest.from_file(str(root / "app.py")).run(timeout=20)
            app.selectbox(key="campaign_output_format").set_value("Excel (.xlsx)").run(timeout=20)
            download.reset_mock()
            app.run(timeout=20)
            self.assertEqual(len(app.exception), 0)
            self.assertEqual(len(app.error), 0)
            picker = next(widget for widget in app.selectbox if widget.label == "File to preview")
            self.assertTrue(all(name.endswith(".xlsx") for name in picker.options))
            calls = download.call_args_list
            single_index = next(index for index, call in enumerate(calls) if call.kwargs.get("key", "").startswith("excel_download_"))
            self.assertFalse(any(call.kwargs.get("key", "").startswith("download_") for call in calls))
            call = calls[single_index]
            self.assertEqual(call.args[0], "Download " + call.args[2])
            self.assertEqual(call.kwargs["type"], "primary")
            saved = load_workbook(BytesIO(call.args[1]()))
            headers = [cell.value for cell in saved.active[1]]
            for header, expected in (("primary_key", "00001234567890123456"), ("Terms", "5156041234567897"), ("index_one_uid", "000019")):
                cell = saved.active.cell(2, headers.index(header) + 1)
                self.assertEqual((cell.value, cell.data_type, cell.number_format), (expected, "s", "@"))
            self.assertEqual(saved.active.cell(2, headers.index("OB") + 1).data_type, "n")
            self.assertEqual(saved.active.cell(2, headers.index("EndoDate") + 1).data_type, "d")
            reopened_data = BytesIO()
            saved.save(reopened_data)
            saved.close()
            reopened = load_workbook(BytesIO(reopened_data.getvalue()))
            for header, expected in (("primary_key", "00001234567890123456"), ("Terms", "5156041234567897"), ("index_one_uid", "000019")):
                cell = reopened.active.cell(2, headers.index(header) + 1)
                self.assertEqual((cell.value, cell.data_type, cell.number_format), (expected, "s", "@"))
            reopened.close()

    def test_geo_reco_format_controls_downloads_and_zip_and_clears_stale_results(self):
        for geo in (True, False):
            for grouped in (True, False):
                with self.subTest(geo=geo, grouped=grouped):
                    workbook = Workbook()
                    workbook.active.title = "NEGATIVE"
                    headers = ["Account No.", "Financing/Card No.", "Old I.C.", "Debtor Email", "Phone 1",
                               "OB", "Product", "Level", "Christmas Amnesty", "Assign Date"]
                    values = ["00001234567890123456", "5156041234567897", "000019", "one@example.com",
                              "09171234567", 1234.5, "MC", 1, "QUALIFIED", datetime(2026, 10, 30)]
                    if geo:
                        headers.append("Area")
                        values.append("Mindanao")
                    workbook.active.append(headers)
                    workbook.active.append(values)
                    data = BytesIO()
                    workbook.save(data)
                    workbook.close()
                    upload = BytesIO(data.getvalue())
                    upload.name = "GEO.xlsx" if geo else "RECO.xlsx"
                    with patch("streamlit.file_uploader", side_effect=lambda label, **kw: upload if kw.get("key") == "source_upload" else None), \
                            patch("streamlit.download_button") as download:
                        app = AppTest.from_file(str(Path(__file__).resolve().parents[1] / "app.py"))
                        app.session_state["campaign_csv_protect_ids"] = False  # Legacy sessions cannot disable protection.
                        app.run(timeout=20)
                        self.assertEqual(app.selectbox(key="campaign_output_format").value, "CSV (.csv)")
                        self.assertFalse(any(widget.key == "campaign_csv_protect_ids" for widget in app.checkbox))
                        app.session_state["result"] = {"signature": ("old-unprotected",), "protect_csv_identifiers": False}
                        app.run(timeout=20)
                        self.assertNotEqual(app.session_state["result"]["signature"], ("old-unprotected",))
                        self.assertTrue(app.session_state["result"]["protect_csv_identifiers"])
                        if not grouped:
                            app.radio[0].set_value("All accounts in one group").run(timeout=20)
                        for excel, protected in ((False, True), (True, False)):
                            download.reset_mock()
                            app.run(timeout=20)
                            self.assertEqual(len(app.exception), 0)
                            self.assertEqual(len(app.error), 0)
                            result = app.session_state["result"]
                            self.assertEqual(result["excel_output"], excel)
                            self.assertEqual(result["protect_csv_identifiers"], protected)
                            self.assertEqual(result["geo"], geo)
                            self.assertEqual(result["grouped"], grouped)
                            suffix = ".xlsx" if excel else ".csv"
                            picker = next(widget for widget in app.selectbox if widget.label == "File to preview")
                            self.assertTrue(all(name.endswith(suffix) for name in picker.options))
                            zip_call = next(call for call in download.call_args_list if call.kwargs.get("key") == ("excel_zip" if excel else "csv_zip"))
                            zip_data = zip_call.args[1]()
                            workflow = "GEO" if geo else "RECO"
                            zip_format = "Excel" if excel else "CSV"
                            zip_contents = ".xlsx workbooks" if excel else ".csv files"
                            self.assertEqual(zip_call.args[0], f"Download {workflow} {zip_format} ZIP ({zip_contents})")
                            self.assertTrue(zip_call.args[2].endswith(f"_{zip_format}.zip"))
                            single = next(call for call in download.call_args_list if call.kwargs.get("key", "").startswith("excel_download_" if excel else "download_"))
                            self.assertTrue(single.args[2].endswith(suffix))
                            with ZipFile(BytesIO(zip_data)) as archive:
                                self.assertTrue(all(name.endswith(suffix) for name in archive.namelist()))
                                for file in result["files"]:
                                    filename = Path(file.filename).with_suffix(suffix).name
                                    id_header = "index_one_uid" if file.channel == "email" else "indexoneuid"
                                    if excel:
                                        book = load_workbook(BytesIO(archive.read(filename)))
                                        cells = dict(zip([cell.value for cell in book.active[1]], book.active[2]))
                                        for header, value in (("primary_key", values[0]), ("Terms", values[1]), (id_header, values[2])):
                                            self.assertEqual((cells[header].value, cells[header].data_type, cells[header].number_format), (value, "s", "@"))
                                        self.assertEqual((cells["OB"].value, cells["OB"].data_type), (1234.5, "n"))
                                        self.assertEqual(cells["EndoDate"].data_type, "d")
                                        book.close()
                                    else:
                                        expected_data = build_export_csv(file, protect_identifiers=protected)
                                        self.assertEqual(archive.read(filename), expected_data)
                                        row = next(csv.DictReader(StringIO(expected_data.decode("cp1252"))))
                                        prefix = "\t" if protected else ""
                                        self.assertEqual((row["primary_key"], row["Terms"]), tuple(prefix + value for value in values[:2]))
                                        self.assertEqual(row[id_header], values[2])
                                        self.assertEqual(row["OB"], "1234.5")
                                        self.assertEqual(row["Promo"], "CARDS")
                                        if file.key == result["files"][0].key:
                                            self.assertEqual(single.args[1](), expected_data)
                            if not excel:
                                app.selectbox(key="campaign_output_format").set_value("Excel (.xlsx)").run(timeout=20)
                                self.assertTrue(app.session_state["result"]["excel_output"])
                        app.button(key="clear_all_files").click().run(timeout=20)
                        self.assertEqual(app.selectbox(key="campaign_output_format").value, "Excel (.xlsx)")
                        self.assertFalse(any(widget.key == "campaign_csv_protect_ids" for widget in app.checkbox))

    def test_previous_excel_default_migrates_to_csv_once_and_retains_later_explicit_choices(self):
        app = AppTest.from_file(str(Path(__file__).resolve().parents[1] / "app.py"))
        app.session_state["campaign_output_format"] = "Excel (.xlsx)"
        app.run(timeout=20)
        self.assertEqual(len(app.exception), 0)
        self.assertEqual(app.selectbox(key="campaign_output_format").value, "CSV (.csv)")
        app.selectbox(key="campaign_output_format").set_value("Excel (.xlsx)").run(timeout=20)
        self.assertEqual(app.selectbox(key="campaign_output_format").value, "Excel (.xlsx)")

    def test_folder_delivery_protects_csv_identifiers_without_building_excel(self):
        bundle = build_sheet_exports(create_default_csv_template(), [{
            "primary_key": "00001234567890123456", "cardnumber": "5156041234567897", "email": "one@example.com",
        }], "", 1, base_name="RECO", label="RECO", template_extension=".csv")
        with patch("exports.build_export_excel") as excel_builder:
            self.assertEqual(campaign_output_files(bundle.files, excel=False),
                             [(file.filename, build_export_csv(file)) for file in bundle.files])
            excel_builder.assert_not_called()


if __name__ == "__main__":
    unittest.main()
