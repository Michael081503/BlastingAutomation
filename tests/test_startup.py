from __future__ import annotations

import subprocess
import sys
import textwrap
import unittest
from pathlib import Path


PROJECT_DIRECTORY = Path(__file__).resolve().parents[1]


class StartupTests(unittest.TestCase):
    def test_cached_phone_policy_refreshes_campaigns_and_bucket_activity_logs(self):
        self.run_isolated("""
            import app_startup
            app_startup.refresh_application_modules()
            import phone_validation, automation, autostat, exports, b2_autostat
            del phone_validation.PHONE_NORMALIZATION_VERSION
            del b2_autostat.TEN_DIGIT_PHONE_VERSION
            refreshed = app_startup.refresh_application_modules()
            assert {'phone_validation', 'automation', 'autostat', 'exports', 'b2_autostat'} <= refreshed
            assert autostat.validated_phone is phone_validation.validated_phone
            assert exports.first_valid_phone is phone_validation.first_valid_phone
            assert automation.MAPPING_VERSION == 15
            assert b2_autostat.B2_AUTOSTAT_VERSION == 8
            assert b2_autostat.B4_AUTOSTAT_VERSION == 4
            assert app_startup.refresh_application_modules() == set()
        """)

    def test_cached_new_endo_mapping_password_and_source_tagging_refresh_together(self):
        self.run_isolated("""
            import app_startup
            app_startup.refresh_application_modules()
            import automation, exports, workbook_password, upload_state
            del automation.NEW_ENDO_SOURCE_VERSION
            del workbook_password.ENCRYPTED_WORKBOOK_VERSION
            del upload_state.ENCRYPTED_SOURCE_UPLOADS_VERSION
            refreshed = app_startup.refresh_application_modules()
            assert {'automation', 'exports', 'workbook_password', 'upload_state'} <= refreshed
            assert automation.MAPPING_VERSION == 15
            assert workbook_password.AutomationError is automation.AutomationError
            assert 'source_password_' in upload_state.FILE_STATE_PREFIXES
            assert app_startup.refresh_application_modules() == set()
        """)

    def test_cached_modules_refresh_for_tag_to_agent_codes(self):
        self.run_isolated("""
            import app_startup
            app_startup.refresh_application_modules()
            import automation, exports, geo_autostat
            del automation.TAG_TO_CHCODE_VERSION
            automation.MAPPING_VERSION = 12
            refreshed = app_startup.refresh_application_modules()
            assert {'automation', 'exports', 'geo_autostat'} <= refreshed
            assert automation.MAPPING_VERSION == 15
            assert exports.source_column_positions is automation.source_column_positions
            assert automation.source_column_positions(['TAG TO', 'CMS TAGGING', 'TAGGING'])['cms_tagging'] == 0
            assert app_startup.refresh_application_modules() == set()
        """)

    def test_cached_modules_refresh_for_combined_new_endo_reference_output(self):
        self.run_isolated("""
            import app_startup
            app_startup.refresh_application_modules()
            import export_config, exports, upload_state
            del export_config.NEW_ENDO_OUTPUT_FILENAMES
            del exports.NEW_ENDO_COMBINED_OUTPUT_VERSION
            del upload_state.NEW_ENDO_OUTPUT_UPLOADS_VERSION
            refreshed = app_startup.refresh_application_modules()
            assert {'export_config', 'exports', 'upload_state'} <= refreshed
            assert 'new_endo_source_' in upload_state.FILE_STATE_PREFIXES
            records = [{'primary_key': '0001', 'product': 'MC', 'level': 6,
                        'email': 'client@example.com', 'phone': '09171234567', 'cms_tagging': 'SOURCE-AGENT'}]
            from automation import create_default_csv_template
            bundle = exports.build_new_endo_exports(create_default_csv_template(), records, '', 1, '.csv')
            assert [file.filename for file in bundle.files] == ['NEW ENDO L6.csv']
            assert bundle.files[0].records[0]['email'] == 'client@example.com'
            assert bundle.files[0].records[0]['phone'] == '9171234567'
            assert not bundle.files[0].protect_csv_phone
            assert app_startup.refresh_application_modules() == set()
        """)

    def test_cached_modules_refresh_for_fresh_endorsement_assignment_scheme(self):
        self.run_isolated("""
            import app_startup
            app_startup.refresh_application_modules()
            import automation, exports, geo_autostat
            del automation.ASSIGNMENT_SCHEME_VERSION
            refreshed = app_startup.refresh_application_modules()
            assert {'automation', 'exports', 'geo_autostat'} <= refreshed
            assert automation.MAPPING_VERSION == 15
            assert exports.assignment_scheme_level is automation.assignment_scheme_level
            assert automation.assignment_scheme_level('Recovery (L1 Unsecured)') == 'Level 1'
            assert app_startup.refresh_application_modules() == set()
        """)

    def test_cached_modules_refresh_for_regular_level_grouping(self):
        self.run_isolated("""
            import app_startup
            app_startup.refresh_application_modules()
            import inbound_campaign_lookup, inbound_reply_page
            del inbound_campaign_lookup.REGULAR_LEVEL_GROUPING_VERSION
            inbound_campaign_lookup.EMAIL_CAMPAIGN_LOOKUP_VERSION = 5
            refreshed = app_startup.refresh_application_modules()
            assert {'inbound_campaign_lookup', 'inbound_reply_page'} <= refreshed
            assert inbound_reply_page.build_email_campaign_lookup is inbound_campaign_lookup.build_email_campaign_lookup
            data = b'email,LEVEL,phone_1\\nshared@example.com,Level 2,09171234567\\nshared@example.com,Level 5,09171234567\\nsix@example.com,Level 6,09181234567\\n'
            lookup = inbound_reply_page.build_email_campaign_lookup([('Regular.csv', data)])
            assert lookup.campaigns == ('SBC Level 1', 'SBC Level 6')
            assert lookup.campaigns_by_email['shared@example.com'] == ('SBC Level 1',)
            assert lookup.campaigns_by_phone['09171234567'] == ('SBC Level 1',)
            assert lookup.signature[0] == inbound_reply_page.EMAIL_CAMPAIGN_LOOKUP_VERSION
            assert app_startup.refresh_application_modules() == set()
        """)

    def test_cached_modules_refresh_to_group_unmatched_campaign_accounts(self):
        self.run_isolated("""
            import app_startup
            app_startup.refresh_application_modules()
            import inbound_campaign_lookup, inbound_reply, inbound_reply_page
            del inbound_reply.SBLEGAL_CAMPAIGN
            inbound_campaign_lookup.EMAIL_CAMPAIGN_LOOKUP_VERSION = 6
            inbound_reply_page.EMAIL_CAMPAIGN_LOOKUP_VERSION = 6
            refreshed = app_startup.refresh_application_modules()
            assert {'inbound_reply', 'inbound_campaign_lookup', 'inbound_reply_page'} <= refreshed
            assert inbound_reply_page.apply_email_campaign_lookup is inbound_campaign_lookup.apply_email_campaign_lookup
            assert inbound_reply_page.apply_phone_campaign_lookup is inbound_campaign_lookup.apply_phone_campaign_lookup
            data = b'email,LEVEL,phone_1\\nmatched@example.com,Level 1,09171234567\\n'
            lookup = inbound_reply_page.build_email_campaign_lookup([('Regular.csv', data)])
            assert lookup.signature[0] == inbound_reply_page.EMAIL_CAMPAIGN_LOOKUP_VERSION > 6
            source = inbound_reply_page.read_email_source('dc.csv', b'sender\\nunmatched@example.com\\n',
                                                         kind='dc', require_campaign=False)
            assert inbound_reply_page.apply_email_campaign_lookup(source, lookup).records[0].campaign == 'sblegal'
            source = inbound_reply_page.read_reply_source('sms.csv', b'Phone\\n09181234567\\n', require_campaign=False)
            assert inbound_reply_page.apply_phone_campaign_lookup(source, lookup).records[0].campaign == 'sblegal'
            assert app_startup.refresh_application_modules() == set()
        """)

    def test_cached_modules_refresh_for_separate_geo_campaigns(self):
        self.run_isolated("""
            import app_startup
            app_startup.refresh_application_modules()
            import inbound_reply, inbound_campaign_lookup, inbound_reply_page
            del inbound_reply.R3_CAMPAIGN
            refreshed = app_startup.refresh_application_modules()
            assert {'inbound_reply', 'inbound_email', 'inbound_campaign_lookup', 'inbound_summary', 'inbound_reply_page'} <= refreshed
            data = b'email,Area\\nshared@example.com,Region 3\\nshared@example.com,Mindanao\\n'
            lookup = inbound_reply_page.build_email_campaign_lookup([('GEO.csv', data)])
            assert lookup.signature[0] == inbound_campaign_lookup.EMAIL_CAMPAIGN_LOOKUP_VERSION
            assert lookup.campaigns_by_email == {'shared@example.com': ('SBC Mindanao', 'SBC R3')}
            assert app_startup.refresh_application_modules() == set()
        """)

    def test_cached_modules_refresh_for_overall_blast_coverage(self):
        self.run_isolated("""
            import app_startup
            app_startup.refresh_application_modules()
            import inbound_summary, inbound_reply_page
            del inbound_summary.OVERALL_BLAST_COVERAGE_VERSION
            refreshed = app_startup.refresh_application_modules()
            assert {'inbound_summary', 'inbound_reply_page'} <= refreshed
            assert inbound_reply_page.overall_blast_row is inbound_summary.overall_blast_row
            rows = [['A', 100, 50, None, 0, None, 100, None] + [None] * 10,
                    ['B', 900, 90, None, 100, None, 0, None] + [None] * 10]
            assert inbound_reply_page.overall_blast_row(rows)[1:8] == [1000, 140, .14, 100, .1, 100, .1]
            assert app_startup.refresh_application_modules() == set()
        """)

    def test_cached_modules_refresh_for_lookup_campaign_totals_editor(self):
        self.run_isolated("""
            import app_startup
            app_startup.refresh_application_modules()
            import inbound_campaign_lookup, inbound_reply_page
            del inbound_campaign_lookup.LOOKUP_CAMPAIGN_LABELS_VERSION
            refreshed = app_startup.refresh_application_modules()
            assert {'inbound_campaign_lookup', 'inbound_reply_page'} <= refreshed
            assert inbound_reply_page.EmailCampaignLookup is inbound_campaign_lookup.EmailCampaignLookup
            assert hasattr(inbound_campaign_lookup.EmailCampaignLookup, 'campaigns')
            assert app_startup.refresh_application_modules() == set()
        """)

    def test_cached_modules_refresh_for_b4_primary_email_lookup(self):
        self.run_isolated("""
            import app_startup
            app_startup.refresh_application_modules()
            import inbound_campaign_lookup, inbound_reply_page
            del inbound_campaign_lookup.B4_PRIMARY_EMAIL_LOOKUP_VERSION
            refreshed = app_startup.refresh_application_modules()
            assert {'inbound_campaign_lookup', 'inbound_reply_page'} <= refreshed
            assert inbound_reply_page.build_email_campaign_lookup is inbound_campaign_lookup.build_email_campaign_lookup
            assert inbound_campaign_lookup.B4_PRIMARY_EMAIL_LOOKUP_VERSION == 1
            assert app_startup.refresh_application_modules() == set()
        """)

    def test_cached_modules_refresh_for_b2_b4_campaign_lookup(self):
        self.run_isolated("""
            import app_startup
            app_startup.refresh_application_modules()
            import inbound_campaign_lookup, inbound_reply_page
            del inbound_campaign_lookup.BUCKET_CAMPAIGN_LOOKUP_VERSION
            refreshed = app_startup.refresh_application_modules()
            assert {'inbound_campaign_lookup', 'inbound_reply_page'} <= refreshed
            assert inbound_reply_page.build_email_campaign_lookup is inbound_campaign_lookup.build_email_campaign_lookup
            assert inbound_campaign_lookup.BUCKET_CAMPAIGN_LOOKUP_VERSION == 1
            assert app_startup.refresh_application_modules() == set()
        """)

    def test_cached_modules_refresh_for_all_channel_customer_populations_and_phone_lookups(self):
        self.run_isolated("""
            import app_startup
            app_startup.refresh_application_modules()
            import inbound_reply, inbound_campaign_lookup, inbound_summary, inbound_reply_page
            del inbound_reply.CUSTOMER_REPLY_POPULATION_VERSION
            del inbound_campaign_lookup.PHONE_CAMPAIGN_LOOKUP_VERSION
            del inbound_summary.ALL_CHANNEL_REPLY_LABELS_VERSION
            refreshed = app_startup.refresh_application_modules()
            assert {'inbound_reply', 'inbound_email', 'inbound_campaign_lookup', 'inbound_summary', 'inbound_reply_page'} <= refreshed
            assert inbound_reply_page.apply_phone_campaign_lookup is inbound_campaign_lookup.apply_phone_campaign_lookup
            assert inbound_reply_page.PHONE_CAMPAIGN_LOOKUP_VERSION == inbound_campaign_lookup.PHONE_CAMPAIGN_LOOKUP_VERSION == 4
            assert app_startup.refresh_application_modules() == set()
        """)

    def test_cached_modules_refresh_for_email_campaign_lookup_uploads(self):
        self.run_isolated("""
            import app_startup
            app_startup.refresh_application_modules()
            import inbound_email, inbound_campaign_lookup, inbound_reply_page, inbound_summary, upload_state
            del inbound_email.EMAIL_CAMPAIGN_LOOKUP_VERSION
            del upload_state.EMAIL_CAMPAIGN_LOOKUP_UPLOADS_VERSION
            del upload_state.INBOUND_TOTALS_UPLOAD_KEY
            del inbound_summary.BLAST_PERCENTAGE_FORMULAS_VERSION
            del inbound_summary.read_summary_totals
            refreshed = app_startup.refresh_application_modules()
            assert {'inbound_email', 'inbound_campaign_lookup', 'inbound_summary', 'inbound_reply_page', 'upload_state'} <= refreshed
            assert inbound_campaign_lookup.EmailSource is inbound_email.EmailSource
            assert inbound_reply_page.apply_email_campaign_lookup is inbound_campaign_lookup.apply_email_campaign_lookup
            assert inbound_reply_page.BLAST_PERCENTAGE_FORMULAS_VERSION == 1
            assert 'inbound_reply_email_lookup_uploads' in upload_state.UPLOAD_KEYS
            assert upload_state.INBOUND_TOTALS_UPLOAD_KEY in upload_state.UPLOAD_KEYS
            assert inbound_reply_page.read_summary_totals is inbound_summary.read_summary_totals
            assert 'inbound_reply_email_lookup' in upload_state.FILE_STATE_KEYS
            assert app_startup.refresh_application_modules() == set()
        """)

    def test_cached_bucket_modules_refresh_for_spm_endorsement_database_support(self):
        self.run_isolated("""
            import app_startup
            app_startup.refresh_application_modules()
            import b2_matching, b2_page
            del b2_matching.SPM_ENDORSEMENT_VERSION
            refreshed = app_startup.refresh_application_modules()
            assert {'b2_matching', 'b2_page'} <= refreshed
            assert b2_page.SPM_ENDORSEMENT_VERSION == 1
            assert b2_page.build_b4_exports is b2_matching.build_b4_exports
            assert app_startup.refresh_application_modules() == set()
        """)

    def test_cached_activity_downloads_refresh_to_protected_bucket_csvs(self):
        self.run_isolated("""
            import app_startup
            app_startup.refresh_application_modules()
            import exports, autostat_downloads, autostat_page
            del exports.ACTIVITY_CSV_IDENTIFIERS_VERSION
            refreshed = app_startup.refresh_application_modules()
            assert {'exports', 'autostat_downloads', 'autostat_page', 'b2_page'} <= refreshed
            assert autostat_downloads.build_export_csv is exports.build_export_csv
            assert autostat_downloads.build_csv_zip is exports.build_csv_zip
            assert autostat_page.render_autostat_downloads is autostat_downloads.render_autostat_downloads
            assert app_startup.refresh_application_modules() == set()
        """)

    def test_cached_bucket_page_refreshes_to_protected_csv_downloads(self):
        self.run_isolated("""
            import app_startup
            app_startup.refresh_application_modules()
            import b2_page, exports
            del b2_page.B2_B4_CSV_PROTECTION_VERSION
            b2_page.render_b2_page = lambda: None
            refreshed = app_startup.refresh_application_modules()
            assert 'b2_page' in refreshed
            assert b2_page.B2_B4_CSV_PROTECTION_VERSION == 1
            assert b2_page.build_export_csv is exports.build_export_csv
            assert b2_page.build_csv_zip is exports.build_csv_zip
            assert b2_page.render_b2_page.__name__ == 'render_b2_page'
            assert app_startup.refresh_application_modules() == set()
        """)

    def test_startup_recovers_a_module_evicted_during_import_or_reload(self):
        self.run_isolated("""
            import importlib, sys
            from importlib.machinery import SourceFileLoader
            from unittest.mock import patch
            import app_startup
            app_startup.refresh_application_modules()
            import automation, agent_order, agent_cycle_page, b2_page
            error_class = automation.AutomationError
            original_exec = SourceFileLoader.exec_module
            for mode in ('import', 'reload'):
                module = importlib.import_module('agent_availability_page')
                if mode == 'import':
                    del sys.modules['agent_availability_page']
                else:
                    del module.AGENT_ABSENCE_CHECKBOX_VERSION
                evictions = []
                def interrupt_import(loader, module):
                    original_exec(loader, module)
                    if module.__name__ == 'agent_availability_page' and not evictions:
                        evictions.append(module.__name__)
                        del sys.modules[module.__name__]
                with patch.object(SourceFileLoader, 'exec_module', interrupt_import):
                    refreshed = app_startup.refresh_application_modules()
                current = sys.modules['agent_availability_page']
                assert evictions == ['agent_availability_page']
                assert {'agent_availability_page', 'agent_order', 'agent_cycle_page', 'b2_page'} <= refreshed
                assert agent_order.render_agent_availability is current.render_agent_availability
                assert b2_page.render_agent_availability is current.render_agent_availability
                assert agent_cycle_page.render_agent_order is agent_order.render_agent_order
                assert automation.AutomationError is error_class
                assert app_startup.refresh_application_modules() == set()
        """)

    def test_startup_limits_recovery_for_repeated_module_eviction(self):
        self.run_isolated("""
            import sys
            from importlib.machinery import SourceFileLoader
            from unittest.mock import patch
            import app_startup
            app_startup.refresh_application_modules()
            del sys.modules['agent_availability_page']
            original_exec = SourceFileLoader.exec_module
            evictions = []
            def interrupt_import(loader, module):
                original_exec(loader, module)
                if module.__name__ == 'agent_availability_page':
                    evictions.append(module.__name__)
                    del sys.modules[module.__name__]
            with patch.object(SourceFileLoader, 'exec_module', interrupt_import):
                try:
                    app_startup.refresh_application_modules()
                except KeyError as error:
                    assert error.args == ('agent_availability_page',)
                else:
                    raise AssertionError('Repeated import failures must remain visible')
            assert len(evictions) == 3
        """)

    def test_startup_does_not_retry_an_application_key_error(self):
        self.run_isolated("""
            import sys
            from importlib.machinery import SourceFileLoader
            from unittest.mock import patch
            import app_startup
            app_startup.refresh_application_modules()
            del sys.modules['agent_availability_page']
            original_exec = SourceFileLoader.exec_module
            calls = []
            def broken_module(loader, module):
                if module.__name__ == 'agent_availability_page':
                    calls.append(module.__name__)
                    raise KeyError('agent_availability_page')
                original_exec(loader, module)
            with patch.object(SourceFileLoader, 'exec_module', broken_module):
                try:
                    app_startup.refresh_application_modules()
                except KeyError as error:
                    assert error.args == ('agent_availability_page',)
                else:
                    raise AssertionError('Application errors must remain visible')
            assert calls == ['agent_availability_page']
        """)

    def test_simultaneous_sessions_serialize_module_refreshes(self):
        self.run_isolated("""
            import importlib, threading, time
            from concurrent.futures import ThreadPoolExecutor
            from unittest.mock import patch
            import app_startup
            app_startup.refresh_application_modules()
            import agent_availability_page
            del agent_availability_page.AGENT_ABSENCE_CHECKBOX_VERSION
            original_reload = importlib.reload
            active, maximum = 0, 0
            counter_lock = threading.Lock()
            start = threading.Barrier(4)
            def observed_reload(module):
                global active, maximum
                with counter_lock:
                    active += 1
                    maximum = max(maximum, active)
                try:
                    time.sleep(0.03)
                    return original_reload(module)
                finally:
                    with counter_lock:
                        active -= 1
            def open_session():
                start.wait(timeout=10)
                return app_startup.refresh_application_modules()
            with patch('app_startup.importlib.reload', observed_reload):
                with ThreadPoolExecutor(max_workers=4) as pool:
                    results = list(pool.map(lambda _: open_session(), range(4)))
            assert maximum == 1
            assert sum(bool(result) for result in results) == 1
            assert app_startup.refresh_application_modules() == set()
        """)

    def test_app_refreshes_cached_startup_helper_before_importing_new_endo_config(self):
        self.run_isolated("""
            from unittest.mock import Mock
            import app_startup
            app_startup.refresh_application_modules()
            import automation, export_config, exports
            del export_config.NEW_ENDO_OUTPUT_FILENAMES
            del export_config.NEW_ENDO_AGENT_CODES
            del export_config.NEW_ENDO_CMS_AGENT_NAMES
            del automation.CMS_TAGGINGS_HEADER
            automation.MAPPING_VERSION = 13
            app_startup.STARTUP_INTERFACE_VERSION = 13
            legacy_refresh = Mock(return_value=set())
            app_startup.refresh_application_modules = legacy_refresh

            import app

            legacy_refresh.assert_not_called()
            assert app_startup.STARTUP_INTERFACE_VERSION == 24
            assert app.NEW_ENDO_OUTPUT_FILENAMES is export_config.NEW_ENDO_OUTPUT_FILENAMES
            assert exports.NEW_ENDO_OUTPUT_FILENAMES is export_config.NEW_ENDO_OUTPUT_FILENAMES
            assert app.NEW_ENDO_AGENT_CODES is export_config.NEW_ENDO_AGENT_CODES
            assert app.NEW_ENDO_CMS_AGENT_NAMES is export_config.NEW_ENDO_CMS_AGENT_NAMES
            assert automation.source_column_positions(['CMS', 'TAG TO'])['cms'] == 0
            assert automation.source_column_positions(['CMS', 'CMS Taggings'])['cms'] == 1
            assert app.MAPPING_VERSION == 15
            assert app.NEW_ENDO_OUTPUT_FILENAMES['cards_level_6'] == 'NEW ENDO L6'
            assert app_startup.refresh_application_modules() == set()
        """)

    def test_app_refreshes_cached_schedule_before_loading_the_page(self):
        self.run_isolated("""
            from unittest.mock import Mock
            import app_startup, blast_schedule
            app_startup.STARTUP_INTERFACE_VERSION = 5
            legacy_refresh = Mock(return_value=set())
            app_startup.refresh_application_modules = legacy_refresh
            del blast_schedule.MIN_PLANNED_CHANNELS

            import app

            legacy_refresh.assert_not_called()
            assert blast_schedule.MIN_PLANNED_CHANNELS == 2
            assert app_startup.refresh_application_modules() == set()
        """)

    def test_app_refreshes_a_cached_reco_ptp_before_exporting(self):
        self.run_isolated("""
            from unittest.mock import Mock
            import app_startup, reco_ptp
            from pages import RECO_PTP

            app_startup.STARTUP_INTERFACE_VERSION = 17
            legacy_refresh = Mock(return_value=set())
            app_startup.refresh_application_modules = legacy_refresh
            del reco_ptp.EXCLUDED_PTP_STATUS
            legacy_prepare = Mock()
            RECO_PTP.prepare_ptp_outputs = legacy_prepare

            import app

            legacy_refresh.assert_not_called()
            assert reco_ptp.EXCLUDED_PTP_STATUS == 'Excluded RPS or REPTP'
            assert RECO_PTP.prepare_ptp_outputs is reco_ptp.prepare_ptp_outputs
            assert app.render_reco_ptp is RECO_PTP.render_reco_ptp
        """)

    def test_schedule_page_refreshes_when_the_app_entry_point_is_still_cached(self):
        self.run_isolated("""
            from runpy import run_path
            import app_startup, blast_schedule

            app_startup.STARTUP_INTERFACE_VERSION = 5
            del blast_schedule.MIN_PLANNED_CHANNELS

            page = run_path("pages/SCHEDULE.py")

            assert page["MIN_PLANNED_CHANNELS"] == 2
            assert all(2 <= len(day.channels) <= 3 for day in page["build_schedule"]({}).values())
        """)

    def test_app_uses_startup_helper_without_forcing_a_reload(self):
        self.run_isolated("""
            from unittest.mock import patch
            import app_startup
            app_startup.refresh_application_modules()
            refresh = app_startup.refresh_application_modules
            with patch.object(app_startup, 'refresh_application_modules', wraps=refresh) as tracked:
                import app
                assert tracked.call_count == 1
                assert app_startup.refresh_application_modules is tracked
        """)

    def test_production_disables_background_module_eviction(self):
        import tomllib
        settings = tomllib.loads((PROJECT_DIRECTORY / ".streamlit" / "config.toml").read_text(encoding="utf-8"))
        self.assertEqual(settings["server"]["fileWatcherType"], "none")

    def test_cached_agent_ui_refreshes_to_native_rows_and_absence_checkboxes(self):
        self.run_isolated("""
            import agent_order, agent_availability_page, agent_cycle_page
            del agent_order.AGENT_NATIVE_ROWS_VERSION
            del agent_availability_page.AGENT_ABSENCE_CHECKBOX_VERSION
            from app_startup import refresh_application_modules
            refreshed = refresh_application_modules()
            assert {'agent_order', 'agent_availability_page', 'agent_cycle_page', 'b2_page'} <= refreshed
            assert agent_order.AGENT_NATIVE_ROWS_VERSION == 1
            assert agent_cycle_page.render_agent_order is agent_order.render_agent_order
            assert refresh_application_modules() == set()
        """)

    def test_cached_autostat_refreshes_to_month_first_dates_and_am_pm_timestamps(self):
        self.run_isolated("""
            from datetime import datetime
            import autostat, autostat_page, geo_autostat
            del autostat.AUTOSTAT_MONTH_FIRST_AM_PM_VERSION
            from app_startup import refresh_application_modules
            refreshed = refresh_application_modules()
            assert {'autostat', 'autostat_page', 'geo_autostat'} <= refreshed
            data = b'cardnumber,email\\n0001,one@example.com\\n'
            source = autostat.SourceSelection('contacts.csv', data, autostat.inspect_contact_source(data, '.csv')[0])
            bundle = autostat_page.build_autostat_exports([source], timestamp=datetime(2026, 11, 4, 16, 30))
            assert bundle.files[0].preview[0]['Time'] == '11/04/2026 04:30:00 PM'
            assert refresh_application_modules() == set()
        """)

    def test_cached_availability_controls_refresh_with_export_builders(self):
        self.run_isolated("""
            import agent_availability, agent_availability_page, exports, b2_matching
            del agent_availability.AGENT_AVAILABILITY_VERSION
            del exports.GEO_AGENT_AVAILABILITY_VERSION
            del b2_matching.B2_B4_AVAILABILITY_VERSION
            from app_startup import refresh_application_modules
            refreshed = refresh_application_modules()
            assert {'agent_availability', 'agent_availability_page', 'agent_cycle_page',
                    'exports', 'b2_matching', 'b2_page'} <= refreshed
            from automation import create_default_csv_template
            bundle = exports.build_geo_exports(create_default_csv_template(),
                [{'primary_key': '0001', 'email': 'one@example.com', 'product': 'CARDS', 'AREA': 'Mindanao'}],
                '', 1, '.csv', available_agent_codes=('ROSVINOYA',))
            assert bundle.files[0].preview[0]['Terms'] == 'ROSVINOYA'
            assert refresh_application_modules() == set()
        """)

    def test_cached_geo_exports_refresh_for_current_agent_roster(self):
        self.run_isolated("""
            import automation, exports, export_config
            del export_config.GEO_AGENT_ROSTER_VERSION
            export_config.GEO_AGENTS = (('Almera Ranceli', 'AMRANCELI'), ('Kyarill Palima', 'KPALIMA'))
            exports.GEO_AGENTS = export_config.GEO_AGENTS
            from app_startup import refresh_application_modules
            refreshed = refresh_application_modules()
            assert {'exports', 'export_config'} <= refreshed
            bundle = exports.build_geo_exports(automation.create_default_csv_template(),
                [{'primary_key': '0001', 'email': 'one@example.com', 'product': 'CARDS', 'AREA': 'Mindanao'}],
                '', 1, '.csv')
            assert bundle.files[0].preview[0]['Monthly'] == 'Andrea Mamaril'
            assert bundle.files[0].preview[0]['Terms'] == 'APMAMARIL'
            assert export_config.GEO_AGENTS == (
                ('Andrea Mamaril', 'APMAMARIL'), ('Rosalie Vinoya', 'ROSVINOYA'), ('Jenayrine Bataller', 'JBATALLER'))
            assert refresh_application_modules() == set()
        """)

    def test_selected_sheet_policy_refreshes_cached_readers_and_export_guards(self):
        self.run_isolated("""
            import automation, exports
            del automation.SOURCE_SHEET_SELECTION_VERSION
            del exports.SOURCE_MEMBERSHIP_VERSION
            from app_startup import refresh_application_modules
            refreshed = refresh_application_modules()
            assert {'automation', 'exports', 'geo_autostat'} <= refreshed
            assert automation.SOURCE_SHEET_SELECTION_VERSION == 1
            assert exports.SOURCE_MEMBERSHIP_VERSION == 1
            assert callable(automation.default_source_sheet)
            assert callable(exports.validate_source_exports)
            assert refresh_application_modules() == set()
        """)

    def run_isolated(self, script: str) -> None:
        result = subprocess.run(
            [sys.executable, "-c", textwrap.dedent(script)],
            cwd=PROJECT_DIRECTORY, capture_output=True, text=True, timeout=30,
        )
        self.assertEqual(result.returncode, 0, result.stdout + result.stderr)

    def test_normal_reruns_keep_module_classes_and_settings(self):
        self.run_isolated("""
            from app_startup import refresh_application_modules
            assert refresh_application_modules() == set()
            import automation, export_config, exports
            error_class = automation.AutomationError
            file_class = exports.ExportFile
            filenames = export_config.OUTPUT_FILENAMES
            assert refresh_application_modules() == set()
            import app
            assert automation.AutomationError is error_class
            assert app.AutomationError is error_class
            assert exports.ExportFile is file_class
            assert export_config.OUTPUT_FILENAMES is filenames
        """)

    def test_cached_autostat_refreshes_to_cardnumber_mapping(self):
        self.run_isolated("""
            import autostat, autostat_page
            del autostat.PREFERRED_ACCOUNT_HEADER
            autostat.AUTOSTAT_VERSION = 1
            autostat.ACCOUNT_ALIASES = ('primary_key', 'Account No.')
            from app_startup import refresh_application_modules
            refreshed = refresh_application_modules()
            assert 'autostat' in refreshed
            assert 'autostat_page' in refreshed
            data = b'primary_key,cardnumber,email\\nOTHER,000123,first@example.com\\n'
            sheet = autostat.inspect_contact_source(data, '.csv')[0]
            contacts = autostat.extract_contacts(autostat.SourceSelection('contacts.csv', data, sheet))
            assert contacts.emails == [('000123', 'first@example.com')]
            assert autostat_page.AUTOSTAT_VERSION == autostat.AUTOSTAT_VERSION
            assert refresh_application_modules() == set()
        """)

    def test_cached_modules_refresh_to_mburgos_as_the_only_autostat_author(self):
        self.run_isolated("""
            import autostat, b2_autostat, autostat_page, geo_autostat
            del autostat.AUTOSTAT_REMARK_BY
            from app_startup import refresh_application_modules
            refreshed = refresh_application_modules()
            assert {'autostat', 'b2_autostat', 'autostat_page', 'geo_autostat'} <= refreshed
            assert autostat.AUTOSTAT_REMARK_BY == 'MBURGOS'
            assert autostat_page.AUTOSTAT_REMARK_BY == geo_autostat.AUTOSTAT_REMARK_BY == 'MBURGOS'
            data = b'primary_key,cardnumber,email,phone,Terms\\n000123,CARD,one@example.com,09171234567,KPALIMA\\n'
            source = autostat.SourceSelection('accounts.csv', data, autostat.inspect_contact_source(data, '.csv')[0])
            selection = b2_autostat.B2ActivitySource(source, *b2_autostat.b2_metadata_columns(source.sheet.headers))
            for author in ('PBBALUYOT', 'OTHER', ''):
                bundle = autostat.build_autostat_exports([source], timestamp=None, remark_by=author)
                assert all(file.preview[0]['Remark By'] == 'MBURGOS' for file in bundle.files)
                for builder in (b2_autostat.build_b2_autostat_exports, b2_autostat.build_b4_autostat_exports):
                    bundle = builder([selection], timestamp=None, remark_by=author)
                    assert all(file.preview[0]['REMARKS BY'] == 'MBURGOS' for file in bundle.files)
                    assert bundle.files[0].preview[0]['Collector'] == 'KPALIMA'
            assert refresh_application_modules() == set()
        """)

    def test_cached_modules_refresh_for_mc_product_normalization_before_grouping(self):
        self.run_isolated("""
            import automation, exports
            del automation.PRODUCT_NORMALIZATION_VERSION
            automation.normalize_product = lambda value: value
            from app_startup import refresh_application_modules
            refreshed = refresh_application_modules()
            assert {'automation', 'exports'} <= refreshed
            assert automation.normalize_product(' mc ') == 'CARDS'
            assert exports.normalize_product is automation.normalize_product
            records = [{'primary_key': '0001', 'email': 'one@example.com', 'phone': '09171234567',
                        'product': 'MC', 'level': 1, 'AREA': 'Mindanao'}]
            template = automation.create_default_csv_template()
            reco = exports.build_negative_exports(template, records, '', 1, '.csv')
            assert reco.counts['blank_cards_level_1'] == 1
            geo = exports.build_geo_exports(template, records, '', 1, '.csv')
            assert geo.counts['mindanao_blank_cards'] == 1
            assert all(file.preview[0]['product'] == 'CARDS' for bundle in (reco, geo) for file in bundle.files)
            assert automation.MAPPING_VERSION == 15
            assert refresh_application_modules() == set()
        """)

    def test_cached_geo_loan_filenames_and_labels_refresh_together(self):
        self.run_isolated("""
            import export_config, exports
            del export_config.GEO_LOANS_FILENAMES_VERSION
            del exports.GEO_LOANS_VERSION
            export_config.GEO_OUTPUT_FILENAMES['mindanao_blank_other_products'] = 'Wrong CARDS destination'
            from app_startup import refresh_application_modules
            refreshed = refresh_application_modules()
            assert {'export_config', 'exports'} <= refreshed
            assert export_config.GEO_OUTPUT_FILENAMES['mindanao_blank_other_products'] == 'GEO NEGA LOANS - MINDANAO'
            assert exports.GEO_OUTPUT_FILENAMES is export_config.GEO_OUTPUT_FILENAMES
            assert 'LOANS' in exports.GEO_PRODUCT_GROUP_LABELS['blank_other_products']
            assert exports.GEO_FILENAME_CONFIG_VERSION == 3
            record = {'primary_key': '0001', 'email': 'one@example.com', 'product': 'CSL',
                      'AREA': 'Mindanao', 'ChristmasAmnesty': 'QUALIFIED'}
            groups = exports.separate_geo([record])
            assert groups['mindanao_blank_other_products'] == [record]
            assert groups['mindanao_qualified_review'] == []
            assert refresh_application_modules() == set()
        """)

    def test_cached_modules_refresh_for_ob_ordering(self):
        self.run_isolated("""
            import automation, autostat, autostat_page, exports
            del automation.OB_SORT_VERSION
            from app_startup import refresh_application_modules
            refreshed = refresh_application_modules()
            assert {'automation', 'exports', 'autostat', 'autostat_page'} <= refreshed
            data = b'cardnumber,email,OB\\n0001,low@example.com,9\\n0002,high@example.com,1000\\n'
            source = autostat.SourceSelection('source.csv', data, autostat.inspect_contact_source(data, '.csv')[0])
            bundle = autostat_page.build_autostat_exports([source], timestamp=None)
            assert [row['Account No.'] for row in bundle.files[0].preview] == ['0002', '0001']
            records = [
                {'primary_key': 'low', 'email': 'low@example.com', 'OB': '9'},
                {'primary_key': 'high', 'email': 'high@example.com', 'OB': '1,000'},
            ]
            bundle = exports.build_sheet_exports(
                automation.create_default_csv_template(), records, '', 1,
                base_name='RECO', label='RECO', template_extension='.csv',
            )
            assert [row['primary_key'] for row in bundle.files[0].preview] == ['high', 'low']
            assert refresh_application_modules() == set()
        """)

    def test_cached_autostat_refreshes_for_exact_whole_number_account_text(self):
        self.run_isolated("""
            import autostat, autostat_page
            del autostat.ACCOUNT_NUMBER_NORMALIZATION_VERSION
            autostat.AUTOSTAT_VERSION = 10
            autostat.account_number_text = lambda value: value
            from app_startup import refresh_application_modules
            refreshed = refresh_application_modules()
            assert {'autostat', 'autostat_page'} <= refreshed
            data = b'cardnumber,email\\n5156041234567897.0,first@example.com\\n000123.00,second@example.com\\n'
            source = autostat.SourceSelection('accounts.csv', data, autostat.inspect_contact_source(data, '.csv')[0])
            bundle = autostat_page.build_autostat_exports([source], timestamp=None)
            assert [row['Account No.'] for row in bundle.files[0].preview] == ['5156041234567897', '000123']
            assert autostat_page.AUTOSTAT_VERSION == 18
            assert refresh_application_modules() == set()
        """)

    def test_cached_autostat_refreshes_to_skip_bad_source_rows_in_all_active_workflows(self):
        self.run_isolated("""
            import autostat, geo_autostat, b2_autostat, autostat_page
            del autostat.SOURCE_ROW_SKIP_VERSION
            from app_startup import refresh_application_modules
            refreshed = refresh_application_modules()
            assert {'autostat', 'geo_autostat', 'b2_autostat', 'autostat_page'} <= refreshed
            data = b'primary_key,cardnumber,email\\n0001,5.15604E+15,badcard@example.com\\n5.15604E+15,0002,badprimary@example.com\\n0003,0004,valid@example.com\\n'
            source = autostat.SourceSelection('source.csv', data, autostat.inspect_contact_source(data, '.csv')[0])
            bundle = autostat_page.build_autostat_exports([source], timestamp=None)
            assert [row['Account No.'] for row in bundle.files[0].preview] == ['0002', '0004']
            assert bundle.summary[0]['Source error rows skipped'] == 1
            geo_source = geo_autostat.mapped_contact_source('source.csv', data, 'CSV', 1, 3,
                {'primary_key': 0, 'cardnumber': 1, 'email': 2})
            bundle = geo_autostat.build_autostat_exports([geo_source], timestamp=None)
            assert [row['Account No.'] for row in bundle.files[0].preview] == ['0002', '0004']
            bundle = b2_autostat.build_b2_autostat_exports([b2_autostat.B2ActivitySource(source)], timestamp=None)
            assert [row['Account No.'] for row in bundle.files[0].preview] == ['0001', '0003']
            assert bundle.summary[0]['Source error rows skipped'] == 1
            assert autostat.AUTOSTAT_VERSION == 18
            assert autostat_page.build_autostat_exports is autostat.build_autostat_exports
            assert refresh_application_modules() == set()
        """)

    def test_cached_autostat_refreshes_for_bel_split_and_filenames(self):
        self.run_isolated("""
            from datetime import datetime
            import autostat, autostat_page, export_config
            del export_config.AUTOSTAT_BEL_FILENAMES
            del autostat.build_bel_exports
            from app_startup import refresh_application_modules
            refreshed = refresh_application_modules()
            assert {'export_config', 'autostat', 'autostat_page'} <= refreshed
            data = b'primary_key,email\\n@BEL-1,first@example.com\\n'
            sheet = autostat.inspect_contact_source(data, '.csv')[0]
            bundle = autostat.build_bel_exports(
                [autostat.SourceSelection('contacts.csv', data, sheet)], timestamp=datetime(2026, 10, 28),
            )
            assert [file.filename for file in bundle.files] == ['NEGATIVE B4 - BEL.csv', 'NEGATIVE B4 - CARDS.csv']
            assert autostat_page.build_autostat_exports is autostat.build_autostat_exports
            assert refresh_application_modules() == set()
        """)

    def test_cached_autostat_refreshes_for_account_deduplication(self):
        self.run_isolated("""
            from datetime import datetime
            import autostat, autostat_page
            del autostat.ACCOUNT_DEDUP_VERSION
            del autostat.unique_account_contacts
            from app_startup import refresh_application_modules
            refreshed = refresh_application_modules()
            assert {'autostat', 'autostat_page'} <= refreshed
            data = b'cardnumber,email,phone\\n0001,first@example.com,09171234567\\n0001,next@example.com,09181234567\\n'
            sheet = autostat.inspect_contact_source(data, '.csv')[0]
            bundle = autostat.build_autostat_exports(
                [autostat.SourceSelection('contacts.csv', data, sheet)], timestamp=datetime(2026, 10, 28),
            )
            assert [file.count for file in bundle.files] == [1, 1]
            assert autostat_page.AUTOSTAT_VERSION == autostat.AUTOSTAT_VERSION
            assert refresh_application_modules() == set()
        """)

    def test_cached_autostat_refreshes_for_text_formatted_excel_download(self):
        self.run_isolated("""
            from io import BytesIO
            from openpyxl import load_workbook
            import automation, autostat, autostat_page, autostat_downloads
            del automation.AUTOSTAT_COLUMN_FORMAT_VERSION
            del autostat.ACCOUNT_TEXT_EXPORT_VERSION
            del autostat.build_autostat_excel
            from app_startup import refresh_application_modules
            refreshed = refresh_application_modules()
            assert {'autostat', 'autostat_page'} <= refreshed
            data = b'cardnumber,email\\n5156041234567897,first@example.com\\n'
            sheet = autostat.inspect_contact_source(data, '.csv')[0]
            bundle = autostat.build_autostat_exports(
                [autostat.SourceSelection('source.csv', data, sheet)], timestamp=None,
            )
            workbook = load_workbook(BytesIO(autostat_downloads.build_autostat_excel(bundle)))
            assert workbook['Email']['B2'].value == '5156041234567897'
            assert workbook['Email']['B2'].data_type == 's'
            assert workbook['Email']['B2'].number_format == '@'
            assert workbook['Email']['B1'].number_format == 'General'
            assert workbook['Email']['E2'].number_format == 'General'
            workbook.close()
            assert refresh_application_modules() == set()
        """)

    def test_cached_autostat_refreshes_to_two_compiled_channel_files(self):
        self.run_isolated("""
            from datetime import datetime
            import autostat, autostat_page
            del autostat.COMPILED_OUTPUT_VERSION
            autostat.AUTOSTAT_VERSION = 5
            autostat_page.build_autostat_exports = lambda *args, **kwargs: None
            from app_startup import refresh_application_modules
            refreshed = refresh_application_modules()
            assert {'autostat', 'autostat_page'} <= refreshed
            contents = [
                b'cardnumber,email,phone\\n0001,first@example.com,\\n',
                b'cardnumber,email,phone\\n0001,later@example.com,09171234567\\n0002,second@example.com,09181234567\\n',
            ]
            sources = [autostat.SourceSelection(
                f'source-{index}.csv', data, autostat.inspect_contact_source(data, '.csv')[0],
            ) for index, data in enumerate(contents)]
            bundle = autostat_page.build_autostat_exports(sources, timestamp=datetime(2026, 10, 28))
            assert [file.filename for file in bundle.files] == ['AUTOSTAT_Email.csv', 'AUTOSTAT_Viber.csv']
            assert [file.count for file in bundle.files] == [2, 2]
            assert len(bundle.summary) == 2
            assert autostat.AUTOSTAT_VERSION == 18
            assert autostat_page.AUTOSTAT_PAGE_VERSION == 14
            assert refresh_application_modules() == set()
        """)

    def test_cached_old_configuration_is_refreshed_before_app_import(self):
        self.run_isolated("""
            import automation, export_config, exports, folder_output
            error_class = automation.AutomationError
            for name in ('GEO_OUTPUT_FILENAMES', 'GEO_ZIP_FILENAME'):
                delattr(export_config, name)
            try:
                from export_config import GEO_OUTPUT_FILENAMES
            except ImportError:
                pass
            else:
                raise AssertionError('Expected the old configuration import to fail')
            import app
            assert app.GEO_OUTPUT_FILENAMES is export_config.GEO_OUTPUT_FILENAMES
            assert exports.GEO_OUTPUT_FILENAMES is export_config.GEO_OUTPUT_FILENAMES
            assert app.AutomationError is error_class
            assert folder_output.AutomationError is error_class
            from app_startup import refresh_application_modules
            assert refresh_application_modules() == set()
        """)

    def test_cached_pre_geo_modules_refresh_together_and_export(self):
        self.run_isolated("""
            import csv
            from io import StringIO
            import automation, export_config, exports, folder_output
            for name in ('GEO_OUTPUT_FILENAMES', 'GEO_ZIP_FILENAME'):
                delattr(export_config, name)
            for name in ('MAPPING_VERSION', 'OPTIONAL_FIELD_MAPPING'):
                delattr(automation, name)
            for name in ('GEO_GROUP_LABELS', 'GEO_REVIEW_GROUP_KEYS', 'build_geo_exports'):
                delattr(exports, name)
            import app
            assert exports.AutomationError is automation.AutomationError
            assert folder_output.AutomationError is automation.AutomationError
            assert app.AutomationError is automation.AutomationError
            records = [{
                'email': 'ana@example.com', 'phone': '09171234567',
                'primary_key': '0001', 'AREA': 'Region 3', 'ChristmasAmnesty': 'QUALIFIED',
                'product': 'CARDS', 'level': 'Level 6',
            }]
            bundle = app.build_geo_exports(
                automation.create_default_csv_template(), records, '', 1, '.csv',
            )
            assert len(bundle.files) == 2
            assert all(file.group_key == 'r3_qualified_cards' for file in bundle.files)
            for file in bundle.files:
                rows = list(csv.DictReader(StringIO(file.data.decode('cp1252'))))
                assert rows[0]['AREA'] == 'Region 3'
                assert rows[0]['primary_key'] == '0001'
        """)

    def test_cached_level_grouping_refreshes_to_product_groups(self):
        self.run_isolated("""
            import app_startup, automation, export_config, exports
            error_class = automation.AutomationError
            export_config.GEO_OUTPUT_FILENAMES = {
                'qualified_cards_level_1': 'Old Level 1',
                'qualified_cards_level_6': 'Old Level 6',
            }
            del exports.GEO_PRODUCT_GROUP_LABELS
            import app
            assert 'mindanao_qualified_cards' in app.GEO_OUTPUT_FILENAMES
            assert 'r3_qualified_cards' in app.GEO_OUTPUT_FILENAMES
            assert 'qualified_cards_level_1' not in app.GEO_OUTPUT_FILENAMES
            assert app.AutomationError is error_class
            records = [
                {'email': 'ana@example.com', 'phone': '09171234567', 'AREA': 'Mindanao',
                 'ChristmasAmnesty': 'QUALIFIED', 'product': 'CARDS', 'level': level}
                for level in (1, 2, 3, 4, 5, 6)
            ]
            bundle = app.build_geo_exports(automation.create_default_csv_template(), records, '', 1, '.csv')
            assert len(bundle.files) == 2
            assert all(file.group_key == 'mindanao_qualified_cards' and file.count == 6 for file in bundle.files)
        """)

    def test_cached_modules_refresh_for_filename_config_and_email_counts(self):
        self.run_isolated("""
            import automation, exports, folder_output
            del automation.MappedData.valid_email_rows
            del automation.MappedData.missing_email_rows
            del exports.GEO_FILENAME_CONFIG_VERSION
            import app
            assert hasattr(automation.MappedData, 'valid_email_rows')
            assert hasattr(automation.MappedData, 'missing_email_rows')
            assert app.GEO_FILENAME_CONFIG_VERSION == 3
            assert exports.AutomationError is automation.AutomationError
            assert folder_output.AutomationError is automation.AutomationError
        """)

    def test_cached_modules_refresh_for_geo_doclass_and_export_preview(self):
        self.run_isolated("""
            import csv
            from io import StringIO
            import automation, exports, folder_output
            del automation.geo_doclass
            del automation.DERIVED_TEMPLATE_HEADERS
            import app
            assert app.MAPPING_VERSION == 15
            assert 'doclass' in automation.DERIVED_TEMPLATE_HEADERS
            assert exports.geo_doclass is automation.geo_doclass
            assert folder_output.AutomationError is automation.AutomationError
            bundle = exports.build_sheet_exports(
                automation.create_default_csv_template(),
                [{'email': 'first@example.com', 'AREA': 'Mindanao'}],
                '', 1, template_extension='.csv', base_name='GEO', label='GEO',
            )
            rows = list(csv.DictReader(StringIO(bundle.files[0].data.decode('cp1252'))))
            assert rows[0]['doclass'] == 'SBC GEO Mindanao'
            assert bundle.files[0].preview[0]['doclass'] == 'SBC GEO Mindanao'
            from app_startup import refresh_application_modules
            assert refresh_application_modules() == set()
        """)

    def test_cached_modules_refresh_for_reco_filename_doclass_in_csv_and_excel(self):
        self.run_isolated("""
            import csv
            from io import BytesIO, StringIO
            from openpyxl import load_workbook
            import automation, export_config, exports
            del export_config.RECO_DOCLASS_BY_FILENAME
            del automation.RECO_DOCLASS_WRITER_VERSION
            del exports.RECO_DOCLASS_VERSION
            from app_startup import refresh_application_modules
            refreshed = refresh_application_modules()
            assert {'automation', 'export_config', 'exports'} <= refreshed
            assert exports.fill_csv_template is automation.fill_csv_template
            assert exports.write_typed_template_sheet is automation.write_typed_template_sheet
            bundle = exports.build_negative_exports(automation.create_default_csv_template(),
                [{'email': 'one@example.com', 'product': 'CARDS', 'level': 1}], '', 1, '.csv')
            file = bundle.files[0]
            assert list(csv.DictReader(StringIO(file.data.decode('cp1252'))))[0]['doclass'] == 'SBC Cards L1'
            workbook = load_workbook(BytesIO(exports.build_export_excel(file)))
            assert workbook.active.cell(2, file.headers.index('doclass') + 1).value == 'SBC Cards L1'
            workbook.close()
            assert refresh_application_modules() == set()
        """)


    def test_cached_exports_refresh_for_grouping_other_source_sheets(self):
        self.run_isolated("""
            import automation, exports, folder_output
            error_class = automation.AutomationError
            del exports.GROUPED_SHEET_EXPORT_VERSION
            import app
            assert app.GROUPED_SHEET_EXPORT_VERSION == 1
            assert exports.AutomationError is error_class
            assert folder_output.AutomationError is error_class
            bundle = app.build_negative_exports(
                automation.create_default_csv_template(),
                [{'email': 'first@example.com', 'product': 'CARDS', 'level': 1,
                  'ChristmasAmnesty': 'QUALIFIED'}],
                '', 1, '.csv', source_sheet='POSITIVE',
            )
            assert all(file.filename.startswith('POSITIVE - ') for file in bundle.files)
            assert bundle.counts['qualified_cards_level_1'] == 1
            from app_startup import refresh_application_modules
            assert refresh_application_modules() == set()
        """)

    def test_cached_modules_refresh_for_partial_source_headers(self):
        self.run_isolated("""
            from io import BytesIO
            from openpyxl import Workbook
            import automation, exports
            del automation.SheetInfo.available_fields
            del automation.inspect_source_sheet
            import app
            assert app.MAPPING_VERSION == 15
            assert exports.AutomationError is automation.AutomationError
            workbook = Workbook()
            workbook.active.append(['primary_key', 'email', 'PHONE'])
            workbook.active.append(['0001', 'first@example.com', '09171234567'])
            output = BytesIO()
            workbook.save(output)
            workbook.close()
            data = output.getvalue()
            info = automation.inspect_workbook(data)[0]
            assert set(info.available_fields) == {'primary_key', 'email', 'phone'}
            mapped = app.read_source(data, info.name, 1, allow_missing=True)
            assert mapped.records[0]['primary_key'] == '0001'
            assert mapped.records[0]['phone'] == '9171234567'
            assert mapped.records[0]['product'] is None
        """)


    def test_cached_modules_refresh_for_b2_matching_and_workbook_dimensions(self):
        self.run_isolated("""
            import automation, autostat, b2_matching, b2_page, export_config
            del automation.WORKBOOK_READER_VERSION
            del export_config.AUTOSTAT_B2_FILENAMES
            del b2_matching.build_b2_exports
            import app
            assert app.MAPPING_VERSION == 15
            assert automation.WORKBOOK_READER_VERSION == 1
            assert b2_page.build_b2_exports is b2_matching.build_b2_exports
            assert export_config.AUTOSTAT_B2_FILENAMES['CARDS'] == 'NEGATIVE B2 - CARDS'
            assert autostat.AutomationError is automation.AutomationError
            from app_startup import refresh_application_modules
            assert refresh_application_modules() == set()
        """)

    def test_cached_b2_page_refreshes_for_blasting_template(self):
        self.run_isolated("""
            import inspect
            import b2_matching, b2_page
            del b2_matching.DATAGRID_ROUTING_VERSION
            del b2_matching.B2_TEMPLATE_VERSION
            b2_page.render_b2_page = lambda: None
            import app
            assert b2_matching.is_datagrid_sheet(['Account No.', 'Financing/Card No.', 'Status Code'])
            assert b2_matching.B2_MATCHING_VERSION == 8
            assert len(b2_page.B2_TEMPLATE_HEADERS) == 16
            assert b2_page.B2_TEMPLATE_HEADERS[2] == 'index_one_uid'
            assert 'Time' not in b2_page.B2_TEMPLATE_HEADERS
            assert 'timestamp' not in inspect.signature(b2_matching.build_b2_exports).parameters
            from app_startup import refresh_application_modules
            assert refresh_application_modules() == set()
        """)

    def test_cached_b2_modules_refresh_for_upload_role_detection(self):
        self.run_isolated("""
            import b2_matching, b2_page
            del b2_matching.B2_UPLOAD_ROLES_VERSION
            from app_startup import refresh_application_modules
            refreshed = refresh_application_modules()
            assert {'b2_matching', 'b2_page'} <= refreshed
            assert b2_page.is_sbc_database_sheet(['Account Key', 'Contract Number', 'Bucket Code', 'Product Category Code'])
            assert b2_page.validate_b2_source is b2_matching.validate_b2_source
            assert refresh_application_modules() == set()
        """)

    def test_cached_autostat_page_refreshes_after_b2_moves_to_its_own_page(self):
        self.run_isolated("""
            import autostat_page
            del autostat_page.AUTOSTAT_PAGE_VERSION
            autostat_page.render_autostat = lambda: None
            from app_startup import refresh_application_modules
            refreshed = refresh_application_modules()
            assert 'autostat_page' in refreshed
            assert autostat_page.AUTOSTAT_PAGE_VERSION == 14
            assert autostat_page.render_autostat.__name__ == 'render_autostat'
            assert refresh_application_modules() == set()
        """)


    def test_cached_b2_activity_templates_and_upload_page_refresh_together(self):
        self.run_isolated("""
            import b2_autostat, autostat_page
            del b2_autostat.B2_COLLECTOR_TERMS_VERSION
            del b2_autostat.B2_B4_REMARK_DATE_VERSION
            del autostat_page.B2_UPLOAD_VERSION
            from app_startup import refresh_application_modules
            refreshed = refresh_application_modules()
            assert {'b2_autostat', 'autostat_page'} <= refreshed
            assert autostat_page.build_b2_autostat_exports is b2_autostat.build_b2_autostat_exports
            assert autostat_page.B2_UPLOAD_VERSION == 1
            assert b2_autostat.B2_AUTOSTAT_VERSION == 8
            assert b2_autostat.B4_AUTOSTAT_VERSION == 4
            data = b'cardnumber,primary_key,email,phone,Collector,Terms\\nCARD,000123,one@example.com,09171234567,OLD,AGENT1\\n'
            import autostat
            source = autostat.SourceSelection('B2.csv', data, autostat.inspect_contact_source(data, '.csv')[0])
            selection = b2_autostat.B2ActivitySource(source, *b2_autostat.b2_metadata_columns(source.sheet.headers))
            from datetime import datetime
            bundle = b2_autostat.build_b2_autostat_exports([selection], timestamp=datetime(2026, 1, 2, 0, 4, 5))
            assert all(file.preview[0]['REMARKS DATE'] == '01/02/2026 00:04:05' for file in bundle.files)
            b4 = b2_autostat.build_b4_autostat_exports([selection], timestamp=datetime(2026, 1, 2, 23, 4, 5))
            assert all(file.preview[0]['REMARKS DATE'] == '01/02/2026 23:04:05' for file in b4.files)
            assert bundle.files[0].preview[0]['Account No.'] == '000123'
            assert bundle.files[1].preview[0]['Account number'] == '000123'
            assert bundle.files[2].preview[0]['Account number'] == '000123'
            assert bundle.files[0].preview[0]['Collector'] == 'AGENT1'
            assert refresh_application_modules() == set()
        """)

    def test_cached_geo_financing_mapping_and_dedicated_bucket_uploads_refresh(self):
        self.run_isolated("""
            import geo_autostat, autostat_page
            del geo_autostat.GEO_FINANCING_ACCOUNT_VERSION
            del autostat_page.DEDICATED_BUCKET_UPLOADS_VERSION
            from app_startup import refresh_application_modules
            refreshed = refresh_application_modules()
            assert {'geo_autostat', 'autostat_page'} <= refreshed
            assert callable(autostat_page.render_autostat)
            source = geo_autostat.mapped_contact_source('source.csv', b'', 'CSV', 1, 3,
                {'primary_key': 0, 'cardnumber': 1, 'email': 2})
            assert source.sheet.account_column == 1
            assert geo_autostat.GEO_AUTOSTAT_VERSION == 5
            assert refresh_application_modules() == set()
        """)

    def test_cached_pages_refresh_for_the_shared_clear_all_files_action(self):
        self.run_isolated("""
            import branding, b2_page, autostat_page, upload_state
            del upload_state.CLEAR_UPLOADS_VERSION
            del branding.render_clear_all_files
            del b2_page.upload_widget_key
            del autostat_page.upload_widget_key
            from app_startup import refresh_application_modules
            refreshed = refresh_application_modules()
            assert {'upload_state', 'branding', 'b2_page', 'autostat_page'} <= refreshed
            assert branding.render_clear_all_files is upload_state.render_clear_all_files
            assert b2_page.upload_widget_key is upload_state.upload_widget_key
            assert autostat_page.upload_widget_key is upload_state.upload_widget_key
            assert refresh_application_modules() == set()
        """)


    def test_cached_b4_matching_agent_names_and_uploads_refresh_together(self):
        self.run_isolated("""
            import export_config, b2_matching, b2_page, upload_state
            del export_config.AUTOSTAT_B4_FILENAMES
            del b2_matching.B4_MATCHING_VERSION
            del b2_page.B4_PAGE_VERSION
            del upload_state.B4_UPLOADS_VERSION
            from app_startup import refresh_application_modules
            refreshed = refresh_application_modules()
            assert {'export_config', 'b2_matching', 'b2_page', 'upload_state'} <= refreshed
            assert b2_page.build_b4_exports is b2_matching.build_b4_exports
            assert b2_matching.B2_TEMPLATE_VERSION == 5
            assert export_config.AUTOSTAT_B4_FILENAMES['CARDS'] == 'NEGATIVE B4 - CARDS'
            assert export_config.COLLECTION_AGENTS == (('Almera Ranceli', 'AMRANCELI'), ('Kyarill Palima', 'KPALIMA'))
            assert 'b4_database_upload' in upload_state.UPLOAD_KEYS
            assert 'b4_grid_upload' in upload_state.UPLOAD_KEYS
            assert refresh_application_modules() == set()
        """)


    def test_cached_geo_reco_exports_refresh_for_consistent_output_format(self):
        self.run_isolated("""
            import exports
            del exports.CAMPAIGN_OUTPUT_FORMAT_VERSION
            del exports.CSV_CAMPAIGN_DEFAULT_VERSION
            del exports.EXCEL_SAFE_CSV_VERSION
            del exports.CSV_PROTECTED_IDENTIFIER_FIELDS
            del exports.REQUIRED_CSV_PROTECTION_VERSION
            del exports.campaign_output_files
            from app_startup import refresh_application_modules
            assert 'exports' in refresh_application_modules()
            import app
            assert app.build_export_csv is exports.build_export_csv
            assert app.build_csv_zip is exports.build_csv_zip
            assert exports.EXCEL_SAFE_CSV_VERSION == 3
            assert exports.CSV_PROTECTED_IDENTIFIER_FIELDS == {'primary_key', 'cardnumber', 'phone'}
            assert exports.REQUIRED_CSV_PROTECTION_VERSION == 1
            assert refresh_application_modules() == set()
        """)

    def test_cached_geo_reco_exports_refresh_for_native_excel_types(self):
        self.run_isolated("""
            import automation, exports
            del automation.write_typed_template_sheet
            del exports.TYPED_EXCEL_EXPORT_VERSION
            from app_startup import refresh_application_modules
            refreshed = refresh_application_modules()
            assert {'automation', 'exports'} <= refreshed
            assert exports.EXCEL_EXPORT_VERSION == 2
            assert 'records' in exports.ExportFile.__dataclass_fields__
            from io import BytesIO
            from openpyxl import load_workbook
            bundle = exports.build_sheet_exports(automation.create_default_csv_template(),
                [{'primary_key': '000123', 'email': 'one@example.com', 'OB': 123.5}], '', 1,
                base_name='RECO', label='RECO', template_extension='.csv')
            workbook = load_workbook(BytesIO(exports.build_export_excel(bundle.files[0])))
            assert workbook.active['B2'].value == '000123'
            assert workbook.active['B2'].number_format == '@'
            assert workbook.active['G2'].value == 123.5
            assert workbook.active['G2'].data_type == 'n'
            assert workbook.active['G2'].number_format == 'General'
            workbook.close()
            assert refresh_application_modules() == set()
        """)


    def test_cached_geo_autostat_refreshes_for_separate_email_and_viber_downloads(self):
        self.run_isolated("""
            import geo_autostat, autostat, autostat_downloads
            del geo_autostat.GEO_AUTOSTAT_CHANNEL_DOWNLOADS_VERSION
            del autostat_downloads.ZIP_FORMAT_VERSION
            from app_startup import refresh_application_modules
            refreshed = refresh_application_modules()
            assert 'geo_autostat' in refreshed
            assert 'autostat_downloads' in refreshed
            assert geo_autostat.render_autostat_downloads is autostat_downloads.render_autostat_downloads
            assert autostat_downloads.build_autostat_excel_zip is autostat.build_autostat_excel_zip
            assert geo_autostat.GEO_AUTOSTAT_VERSION == 5
            assert refresh_application_modules() == set()
        """)


    def test_cached_modules_refresh_for_reco_only_agent_assignment_fields(self):
        self.run_isolated("""
            from datetime import date
            import automation, agent_cycle, exports, agent_cycle_page
            del automation.ASSIGNMENT_TEMPLATE_HEADERS
            del exports.AGENT_ASSIGNMENT_EXPORT_VERSION
            del exports.RECO_ONLY_AGENTS_VERSION
            from app_startup import refresh_application_modules
            refreshed = refresh_application_modules()
            assert {'automation', 'agent_cycle', 'exports', 'agent_cycle_page'} <= refreshed
            agents = agent_cycle.cycle_agents(agent_cycle.default_cycle(), date(2026, 10, 31))
            assert agents[0] == ('Rosalie Vinoya', 'ROSVINOYA')
            bundle = exports.build_negative_exports(automation.create_default_csv_template(),
                [{'primary_key': '0001', 'email': 'one@example.com', 'product': 'CARDS', 'level': 1}],
                '', 1, '.csv', agents=agents)
            assert bundle.files[0].preview[0]['Monthly'] == 'Rosalie Vinoya'
            assert bundle.files[0].preview[0]['Terms'] == 'ROSVINOYA'
            assert b'Rosalie Vinoya,ROSVINOYA' in bundle.files[0].data
            geo = exports.build_geo_exports(automation.create_default_csv_template(),
                [{'primary_key': '0001', 'email': 'one@example.com', 'product': 'CARDS', 'AREA': 'Mindanao'}],
                '', 1, '.csv', agents=agents)
            assert all(row['Monthly'] == 'Andrea Mamaril' and row['Terms'] == 'APMAMARIL'
                for file in geo.files for row in file.preview)
            assert agent_cycle_page.AGENT_CYCLE_PAGE_VERSION == 4
            assert refresh_application_modules() == set()
        """)


    def test_cached_agent_cycle_refreshes_for_drag_and_drop_ordering(self):
        self.run_isolated("""
            from datetime import date
            import agent_cycle, agent_cycle_page, agent_order
            del agent_cycle.reorder_cycle
            del agent_cycle_page.AGENT_DRAG_ORDER_VERSION
            del agent_cycle_page.AGENT_STABLE_ORDER_VERSION
            del agent_order.AGENT_ORDER_CALLBACK_VERSION
            from app_startup import refresh_application_modules
            refreshed = refresh_application_modules()
            assert {'agent_cycle', 'agent_cycle_page', 'agent_order'} <= refreshed
            assert agent_cycle_page.render_agent_order is agent_order.render_agent_order
            cycle = agent_cycle.reorder_cycle(agent_cycle.default_cycle(), date(2026, 10, 31),
                ['JBATALLER', 'APMAMARIL', 'ROSVINOYA'])
            assert agent_cycle.cycle_agents(cycle, date(2026, 10, 31))[0][1] == 'JBATALLER'
            assert refresh_application_modules() == set()
        """)


    def test_cached_bucket_pages_refresh_for_descending_ob_ordering(self):
        self.run_isolated("""
            import automation, b2_matching, b2_page
            del b2_matching.B2_B4_OB_SORT_VERSION
            from app_startup import refresh_application_modules
            refreshed = refresh_application_modules()
            assert {'b2_matching', 'b2_page'} <= refreshed
            assert b2_matching.B2_MATCHING_VERSION == 8
            assert b2_page.B2_B4_OB_SORT_VERSION == b2_matching.B2_B4_OB_SORT_VERSION == 1
            assert b2_matching.ob_sort_key is automation.ob_sort_key
            assert b2_page.OB_SORT_VERSION == automation.OB_SORT_VERSION
            assert refresh_application_modules() == set()
        """)


    def test_cached_bucket_pages_refresh_for_automatic_downloads_and_bucket_errors(self):
        self.run_isolated("""
            import b2_matching, b2_page
            del b2_matching.B2_BUCKET_DIAGNOSTICS_VERSION
            del b2_page.B2_COMPACT_DOWNLOADS_VERSION
            from app_startup import refresh_application_modules
            refreshed = refresh_application_modules()
            assert {'b2_matching', 'b2_page'} <= refreshed
            assert b2_matching.B2_MATCHING_VERSION == 8
            assert b2_page.B2_COMPACT_DOWNLOADS_VERSION == 1
            assert b2_page.B4_PAGE_VERSION == 2
            assert callable(b2_page.no_matching_rows_message)
            assert refresh_application_modules() == set()
        """)


    def test_cached_bucket_contact_mapping_refreshes_to_primary_headers(self):
        self.run_isolated("""
            import b2_matching, b2_page
            from autostat import ContactSheet
            del b2_matching.B2_B4_CONTACT_HEADERS_VERSION
            b2_matching._b4_contact_sheet = lambda sheet, account_column: sheet
            from app_startup import refresh_application_modules
            refreshed = refresh_application_modules()
            assert {'b2_matching', 'b2_page'} <= refreshed
            sheet = ContactSheet('Sheet1', 1,
                ('Contract Number', 'Phone (01)', 'Email (01)', 'Mobile 1', 'Email (1)'),
                0, (2, 4), (1, 3))
            contacts = b2_matching._b4_contact_sheet(sheet, 0)
            assert contacts.email_columns == (4,)
            assert contacts.phone_columns == (3,)
            assert b2_page.B2_B4_CONTACT_HEADERS_VERSION == 1
            assert refresh_application_modules() == set()
        """)

    def test_cached_autostat_pages_refresh_for_b4_templates_uploads_and_clear_all(self):
        self.run_isolated("""
            import b2_autostat, autostat_page, upload_state
            del b2_autostat.B4_AUTOSTAT_VERSION
            del autostat_page.DEDICATED_BUCKET_UPLOADS_VERSION
            del upload_state.B4_AUTOSTAT_UPLOADS_VERSION
            from app_startup import refresh_application_modules
            refreshed = refresh_application_modules()
            assert {'b2_autostat', 'autostat_page', 'upload_state'} <= refreshed
            assert callable(b2_autostat.build_b4_autostat_exports)
            assert autostat_page.BUCKET_AUTOSTAT_WORKBOOK == b2_autostat.BUCKET_AUTOSTAT_WORKBOOK
            assert {'autostat_b4_uploads', 'b4_autostat_uploads'} <= set(upload_state.UPLOAD_KEYS)
            assert {'autostat_b4_result', 'b4_autostat_result'} <= upload_state.FILE_STATE_KEYS
            assert autostat_page.AUTOSTAT_PAGE_VERSION == 14
            assert refresh_application_modules() == set()
        """)


    def test_cached_autostat_pages_refresh_for_shared_downloads_and_automatic_uploads(self):
        self.run_isolated("""
            import autostat_downloads, autostat_page, geo_autostat
            del autostat_page.AUTOSTAT_AUTOMATIC_UPLOADS_VERSION
            del geo_autostat.GEO_AUTOSTAT_SHARED_DOWNLOADS_VERSION
            from app_startup import refresh_application_modules
            refreshed = refresh_application_modules()
            assert {'autostat_page', 'geo_autostat'} <= refreshed
            assert autostat_page.render_autostat_downloads is autostat_downloads.render_autostat_downloads
            assert geo_autostat.render_autostat_downloads is autostat_downloads.render_autostat_downloads
            del autostat_downloads.AUTOSTAT_DOWNLOADS_VERSION
            refreshed = refresh_application_modules()
            assert {'autostat_downloads', 'autostat_page', 'geo_autostat'} <= refreshed
            assert autostat_page.render_autostat_downloads is geo_autostat.render_autostat_downloads
            assert refresh_application_modules() == set()
        """)


if __name__ == "__main__":
    unittest.main()
