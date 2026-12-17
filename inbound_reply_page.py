"""Multi-file upload workspace and the inbound reply report layout."""

from __future__ import annotations

from dataclasses import replace
from datetime import date, datetime
from html import escape
from hashlib import sha256
from functools import partial

import streamlit as st

from inbound_reply import (
    VIBER_REPLY_VERSION, VIBER_REPLY_WINDOW_DAYS, VIBER_AGENT_TOUCH_VERSION, VIBER_AGENT_REPLIED_SOURCE, VIBER_MATCH_MODE,
    MONTHLY_AGENT_ALIASES,
    INBOUND_CSV_DELIMITER_VERSION, SMS_AGENT_WORKED_VERSION, SMS_CLIENT_TOUCH_VERSION,
    MANILA_TIMEZONE, SBLEGAL_CAMPAIGN, InboundReplyError, ReplySource, ViberReplyReport,
    build_people_csv, build_unreplied_workbook, combine_reply_rows, deduplicate_client_accounts, filter_monthly_agent_activity,
    match_client_touches, match_viber_sources, matches_reply_time, normalized_name, normalized_phone, people_rows,
    read_reply_source,
)
from inbound_email import (
    EMAIL_REPLY_VERSION, EMAIL_REPLY_WINDOW_DAYS, EmailReplyReport, EmailSource, build_email_unreplied_workbook,
    match_email_sources, merge_email_sources, read_email_source,
)
from inbound_campaign_lookup import (
    EMAIL_CAMPAIGN_LOOKUP_VERSION, PHONE_CAMPAIGN_LOOKUP_VERSION, SAVED_CAMPAIGN_LOOKUP_PATH, EmailCampaignLookup,
    apply_email_campaign_lookup, apply_phone_campaign_lookup, build_email_campaign_lookup,
    read_saved_campaign_lookup_files, save_campaign_lookup_files,
)
from upload_state import INBOUND_LOOKUP_FALLBACK_CACHE_KEY, INBOUND_TOTALS_UPLOAD_KEY, upload_widget_key
from inbound_summary import (
    BLAST_PERCENTAGE_FORMULAS_VERSION, build_client_accounts_workbook, build_summary_workbook, build_unmatched_workbook,
    campaign_totals_key, display_cell, merge_campaign_totals, overall_blast_row, read_summary_totals, report_heading, summary_rows,
)


INBOUND_REPLY_PAGE_VERSION = 42
INBOUND_REPLY_TITLE = "INBOUND REPLY"
VIBER_MATCHING_PAGE_VERSION = 6
EMAIL_MATCHING_PAGE_VERSION = 1
GROUPED_SUMMARY_OUTPUT_VERSION = 1
VISIBLE_WORKSPACE_SECTIONS_VERSION = 1
SMS_MATCHING_PAGE_VERSION = 1
AGENT_FIRST_UPLOADS_VERSION = 1
READABLE_SUMMARY_HEADERS_VERSION = 1
REPORT_SETTINGS_REMOVED_VERSION = 1
PL_RECOVERY_LOOKUP_VERSION = 2
CHANNELS = ("SMS", "EMAIL", "VIBER")


def build_report_html(campaign: str, report_date: date, sent_to_ops: str,
                      viber_report: ViberReplyReport | None = None,
                      email_report: EmailReplyReport | None = None,
                      campaign_totals: dict | None = None, sms_report=None, *, source_campaigns=(),
                      monthly_activity: bool = False) -> str:
    """Fill each uploaded channel independently, joining by reporting campaign."""
    date_label = report_heading(report_date, monthly_activity=monthly_activity)
    channel_headers = "".join(
        f'<th scope="col">{channel}</th><th scope="col">%</th>'
        for channel in ("EMAIL", "SMS", "VIBER")
    )
    body = []
    rows = summary_rows(campaign, report_date, sent_to_ops, viber_report, email_report, campaign_totals, sms_report,
                        source_campaigns=source_campaigns, monthly_activity=monthly_activity)
    for cells in rows:
        body.append("<tr>" + "".join(f"<td>{escape(display_cell(value, column))}</td>"
                                    for column, value in enumerate(cells)) + "</tr>")
    footer = "".join(f"<td>{escape(display_cell(value, column))}</td>"
                     for column, value in enumerate(overall_blast_row(rows)))
    return f"""
    <style>
      .inbound-reply-report {{
        width: 100%; overflow-x: auto; border: 1px solid #303744;
        border-radius: 4px; background: #fff;
      }}
      .inbound-reply-report:focus-visible {{ outline: 2px solid #f6923f; outline-offset: 3px; }}
      .inbound-reply-report table {{
        width: 100%; min-width: 1510px; border-collapse: collapse;
        color: #242831; font-family: Arial, sans-serif; font-size: 12px;
      }}
      .inbound-reply-report th, .inbound-reply-report td {{
        border: 1px solid #303744; padding: 9px 8px;
        text-align: center; vertical-align: middle; white-space: nowrap;
      }}
      .inbound-reply-report th {{ background: #e2eafb; font-weight: 700; }}
      .inbound-reply-report td {{ background: #fff; font-variant-numeric: tabular-nums; }}
      .inbound-reply-report td:first-child {{ min-width: 155px; white-space: normal; overflow-wrap: anywhere; }}
      .inbound-campaign-report {{ max-width: 100%; box-sizing: border-box; }}
      .inbound-campaign-report table {{ min-width: 1080px; table-layout: auto; font-size: 11px; }}
      .inbound-campaign-report th, .inbound-campaign-report td {{ padding: 6px 4px; line-height: 1.35; }}
      .inbound-campaign-report th {{ white-space: normal; overflow-wrap: normal; word-break: normal; }}
      .inbound-campaign-report tfoot td {{ background: #e8f2ec; font-weight: 700; border-top-width: 2px; }}
    </style>
    <div class="inbound-reply-report inbound-campaign-report" role="region" aria-label="Inbound reply summary" tabindex="0">
      <table aria-label="Inbound reply campaign report">
        <colgroup><col style="width:14.634%">{''.join('<col style="width:4.878%">' for _ in range(10))}
        <col style="width:7.317%">{''.join('<col style="width:4.878%">' for _ in range(6))}</colgroup>
        <thead>
          <tr>
            <th colspan="11" scope="colgroup">{date_label}</th>
            <th rowspan="3" scope="col">SENT TO OPS</th>
            <th colspan="6" rowspan="2" scope="colgroup">AGENT WORKED</th>
          </tr>
          <tr>
            <th rowspan="2" scope="col">CAMPAIGN</th>
            <th rowspan="2" scope="col">ACTIVE TICKET</th>
            <th colspan="6" scope="colgroup">DC WORKED</th>
            <th colspan="3" scope="colgroup">UNIQUE RESULT</th>
          </tr>
          <tr>
            {channel_headers}
            <th scope="col" title="Unique customer accounts that replied by email, regardless of receiving mailbox or assigned agent. Counted once per customer email address within each campaign.">EMAIL REPLY</th>
            <th scope="col" title="Unique customer accounts that replied by SMS, regardless of receiving inbox or assigned agent. Repeated replies count once per phone number within each campaign.">SMS REPLY</th>
            <th scope="col" title="Unique customer accounts that replied by Viber, regardless of receiving inbox or assigned agent. Repeated replies count once per phone number within each campaign.">VIBER REPLY</th>
            {channel_headers}
          </tr>
        </thead>
        <tbody>{''.join(body)}</tbody>
        <tfoot aria-label="Campaign totals"><tr>{footer}</tr></tfoot>
      </table>
    </div>
    """


def upload_contents(uploads):
    return tuple((upload.name, upload.getvalue()) for upload in uploads)


def upload_signature(files):
    return tuple((name, sha256(content).hexdigest()) for name, content in files)


def prepare_viber_report(agent_uploads, customer_uploads, lookup: EmailCampaignLookup | None = None, *,
                         report_month: date | None = None) -> ViberReplyReport | None:
    """Keep prepared files session-local and invalidate on upload content changes."""
    if not agent_uploads or not customer_uploads:
        st.session_state.pop("inbound_reply_viber_result", None)
        return None
    agent_files, customer_files = upload_contents(agent_uploads), upload_contents(customer_uploads)
    signature = (PL_RECOVERY_LOOKUP_VERSION, AGENT_FIRST_UPLOADS_VERSION, VIBER_MATCHING_PAGE_VERSION,
                 VIBER_REPLY_VERSION, VIBER_AGENT_TOUCH_VERSION, INBOUND_CSV_DELIMITER_VERSION,
                 VIBER_AGENT_REPLIED_SOURCE, VIBER_MATCH_MODE, PHONE_CAMPAIGN_LOOKUP_VERSION, report_month,
                 upload_signature(agent_files), upload_signature(customer_files),
                 lookup.signature if lookup is not None else None)
    cached = st.session_state.get("inbound_reply_viber_result")
    if cached is None or cached["signature"] != signature:
        st.session_state.pop("inbound_reply_viber_result", None)
        try:
            agents, customers = read_viber_uploads(agent_files, customer_files, report_month=report_month)
            agent_activity_available = (any(normalized_phone(row.phone) for row in agents.records) if agents.records
                                        else bool(agents.headers))
            if lookup is not None:
                customers = apply_phone_campaign_lookup(customers, lookup)
                agents = apply_phone_campaign_lookup(agents, lookup)
            report = match_viber_sources(customers, agents, agent_replied_source=VIBER_AGENT_REPLIED_SOURCE,
                                         match_mode=VIBER_MATCH_MODE, match_timestamps=report_month is None,
                                         agent_activity_available=agent_activity_available)
            cached = {"signature": signature, "report": report}
        except InboundReplyError as error:
            cached = {"signature": signature, "error": str(error)}
        st.session_state["inbound_reply_viber_result"] = cached
    if "error" in cached:
        st.error(cached["error"])
        return None
    return cached["report"]


def prepare_email_lookup(signature, read_files, *, cache_key: str) -> tuple[EmailCampaignLookup | None, bool]:
    signature = (EMAIL_CAMPAIGN_LOOKUP_VERSION, signature)
    cached = st.session_state.get(cache_key)
    if cached is None or cached["signature"] != signature:
        try:
            cached = {"signature": signature, "lookup": build_email_campaign_lookup(read_files())}
        except InboundReplyError as error:
            cached = {"signature": signature, "error": str(error), "lookup": (cached or {}).get("lookup")}
        st.session_state[cache_key] = cached
    if "error" in cached:
        st.error(cached["error"])
        if cached.get("lookup") is not None:
            st.caption("Using the previous valid campaign lookup.")
        return cached.get("lookup"), False
    return cached["lookup"], True


def render_campaign_lookup(uploads) -> EmailCampaignLookup | None:
    """Check saved databases before using current uploads to fill missing matches."""
    path = SAVED_CAMPAIGN_LOOKUP_PATH
    saved_file = None
    saved_lookup = None
    saved_key = "inbound_reply_email_lookup"
    try:
        saved_file = path.stat()
    except FileNotFoundError:
        st.session_state.pop(saved_key, None)
    except OSError:
        st.error("Could not access the saved campaign databases. Check the app's uploads folder.")
        saved_lookup = st.session_state.get(saved_key, {}).get("lookup")

    if saved_file is not None:
        if st.button("Remove saved lookup files", key="inbound_reply_remove_saved_lookup"):
            try:
                path.unlink(missing_ok=True)
            except OSError:
                st.error("Could not remove the saved campaign databases.")
            else:
                st.rerun()
        signature = (path, saved_file.st_ino, saved_file.st_mtime_ns, saved_file.st_size)
        saved_lookup, _ = prepare_email_lookup(signature, partial(read_saved_campaign_lookup_files, path), cache_key=saved_key)
        if saved_lookup is not None:
            st.caption("Using saved campaign lookup files.")

    if not uploads:
        st.session_state.pop(INBOUND_LOOKUP_FALLBACK_CACHE_KEY, None)
        return saved_lookup

    files = [(upload.name, upload.getvalue()) for upload in uploads]
    signature = ("uploads", tuple((name, sha256(data).hexdigest()) for name, data in files))
    uploaded_lookup, upload_valid = prepare_email_lookup(signature, lambda: files, cache_key=INBOUND_LOOKUP_FALLBACK_CACHE_KEY)
    if upload_valid:
        label = "Replace saved lookup files" if saved_file is not None else "Save lookup files"
        if st.button(label, key="inbound_reply_save_lookup",
                     help="Use the full uploaded set as the primary lookup for future sessions."):
            try:
                save_campaign_lookup_files(path, files)
            except InboundReplyError as error:
                st.error(str(error))
            else:
                st.rerun()

    if saved_lookup is None:
        return uploaded_lookup
    if uploaded_lookup is None:
        return saved_lookup
    st.caption("Uploaded lookup files fill contacts without a match in the saved databases.")
    return saved_lookup.with_fallback(uploaded_lookup)


def prepare_email_report(history_uploads, dc_uploads, lookup: EmailCampaignLookup | None = None, *,
                         report_month: date | None = None) -> EmailReplyReport | None:
    cache_key = "inbound_reply_email_result"
    if not dc_uploads:
        st.session_state.pop(cache_key, None)
        return None
    history_files, dc_files = upload_contents(history_uploads), upload_contents(dc_uploads)
    history_signature, dc_signature = upload_signature(history_files), upload_signature(dc_files)
    customer_signature = (PL_RECOVERY_LOOKUP_VERSION, EMAIL_REPLY_VERSION, dc_signature, report_month,
                          lookup.signature if lookup is not None else None)
    signature = (customer_signature, history_signature)
    cached = st.session_state.get(cache_key, {})
    if cached.get("signature") != signature:
        customers = cached.get("customers", {})
        if customers.get("signature") != customer_signature:
            # Release the previous customer report before reading its replacement.
            st.session_state.pop(cache_key, None)
            del cached
            customers = {"signature": customer_signature}
            try:
                with st.spinner("Reading Email customer files…"):
                    customers["source"] = read_email_customers(dc_files, lookup, report_month=report_month)
            except InboundReplyError as error:
                customers["error"] = str(error)
        cached = {"signature": signature, "customers": customers}
        if "error" in customers:
            cached["error"] = customers["error"]
        else:
            history = None
            if history_files:
                try:
                    dc_digests = {digest for _, digest in dc_signature}
                    for name, digest in history_signature:
                        if digest in dc_digests:
                            raise InboundReplyError(f"{name}: this Email History file is identical to a DC Checking upload.")
                    sources = [read_email_source(name, data, kind="history", report_month=report_month)
                               for name, data in history_files]
                    if report_month is not None:
                        sources = [filter_monthly_agent_activity(source) for source in sources]
                    history = merge_email_sources(sources)
                except InboundReplyError as error:
                    cached["error"] = str(error)
            cached["report"] = match_email_sources(customers["source"], history)
        st.session_state[cache_key] = cached
    if "error" in cached:
        st.error(cached["error"])
    return cached.get("report")


def read_email_customers(files, lookup: EmailCampaignLookup | None, *, report_month: date | None = None) -> EmailSource:
    sources = [read_email_source(name, data, kind="dc", require_campaign=False, retain_duplicate_details=False,
                                 report_month=report_month)
               for name, data in files]
    if lookup is not None:
        return apply_email_campaign_lookup(merge_email_sources(sources), lookup)
    return merge_email_sources([apply_email_campaign_lookup(source, None) for source in sources])


def merge_phone_sources(sources: list[ReplySource]) -> ReplySource:
    if not sources:
        return ReplySource("", ())
    if len(sources) == 1:
        return sources[0]
    headers, records, _ = combine_reply_rows(sources)
    return replace(
        sources[0], filename=", ".join(source.filename for source in sources), headers=headers, records=records,
        excluded_rows=sum(source.excluded_rows for source in sources),
        duplicate_rows=sum(source.duplicate_rows for source in sources),
        has_reply_dates=any(source.has_reply_dates for source in sources),
    )


def read_viber_uploads(agent_files, customer_files, *, report_month: date | None = None) -> tuple[ReplySource, ReplySource]:
    """Read Viber message logs and agent touch lists from the selected upload slots."""
    monthly = report_month is not None
    agents, customers = [], []
    for files, slot in ((customer_files, customers), (agent_files, agents)):
        for name, data in files:
            source = read_reply_source(name, data, require_campaign=False, report_month=report_month)
            headers = [normalized_name(header).replace(" ", "") for header in source.headers]
            if "messagetype" not in headers:
                slot.append(source)
                continue

            by_type = {"agent reply": [], "inbound reply": []}
            status_column = headers.index("status") if monthly and headers.count("status") == 1 else None
            for row in source.records:
                message_type = normalized_name(row.message_type)
                if (message_type == "agent reply" and status_column is not None and status_column < len(row.source_values)
                        and normalized_name(str(row.source_values[status_column] or "")) == "bounced"):
                    continue
                if message_type in by_type:
                    by_type[message_type].append(row)
            inbound_only = source.records and len(by_type["inbound reply"]) == len(source.records)
            if slot is agents and inbound_only:
                continue
            for destination, records in ((agents, by_type["agent reply"]), (customers, by_type["inbound reply"])):
                if records or destination is slot:
                    destination.append(replace(source, records=tuple(records),
                                               excluded_rows=source.excluded_rows if destination is slot else 0))
    if monthly:
        for sources in (agents, customers):
            sources[:] = [
                filter_monthly_agent_activity(source, author_headers=("createdby",), require_author=True)
                for source in sources
            ]
    return merge_phone_sources(agents), merge_phone_sources(customers)


def read_phone_customers(files, *, sms=False, has_agent_touches=False, report_month: date | None = None) -> ReplySource:
    sources = [read_reply_source(name, data, require_campaign=False, report_month=report_month) for name, data in files]
    if sms:
        for source in sources:
            if source.layout == "agent_touch":
                raise InboundReplyError(f"{source.filename}: upload Agent Touch workbooks in SMS file 1.")
    customers = merge_phone_sources(sources)
    if sms and (has_agent_touches or any(source.layout == "client" for source in sources)):
        if len(sources) > 1 or customers.layout != "client":
            customers = deduplicate_client_accounts(customers)
    return customers


def read_sms_agent_uploads(files, *, report_month: date | None = None) -> tuple[list[ReplySource], list[str]]:
    sources, email_history_files = [], []
    for name, content in files:
        try:
            source = read_reply_source(name, content, require_campaign=False, report_month=report_month)
        except InboundReplyError as sms_error:
            try:
                read_email_source(name, content, kind="history")
            except InboundReplyError:
                raise sms_error from None
            email_history_files.append(name)
            continue
        if source.layout == "client":
            raise InboundReplyError(f"{source.filename}: upload Client workbooks in SMS file 2.")
        sources.append(filter_monthly_agent_activity(source) if report_month is not None else source)
    return sources, email_history_files


def prepare_sms_report(agent_uploads, customer_uploads, lookup: EmailCampaignLookup | None = None, *,
                       report_month: date | None = None) -> ViberReplyReport | None:
    """Build the SMS reply report or the Client and Agent Touch report."""
    if not agent_uploads or not customer_uploads:
        st.session_state.pop("inbound_reply_sms_result", None)
        return None
    agent_files, customer_files = upload_contents(agent_uploads), upload_contents(customer_uploads)
    signature = (PL_RECOVERY_LOOKUP_VERSION, AGENT_FIRST_UPLOADS_VERSION, SMS_MATCHING_PAGE_VERSION,
                 VIBER_REPLY_VERSION, INBOUND_CSV_DELIMITER_VERSION, SMS_CLIENT_TOUCH_VERSION, SMS_AGENT_WORKED_VERSION,
                 PHONE_CAMPAIGN_LOOKUP_VERSION, report_month,
                 upload_signature(agent_files), upload_signature(customer_files),
                 lookup.signature if lookup is not None else None)
    cached = st.session_state.get("inbound_reply_sms_result")
    if cached is None or cached["signature"] != signature:
        st.session_state.pop("inbound_reply_sms_result", None)
        try:
            agent_sources, email_history_files = read_sms_agent_uploads(agent_files, report_month=report_month)
            if not agent_sources:
                raise InboundReplyError(
                    f"Upload {', '.join(email_history_files)} in Email file 1 and add an agent touch or reply file to SMS file 1."
                )
            touch_sources = [source for source in agent_sources if source.layout == "agent_touch"]
            accounts = read_phone_customers(customer_files, sms=True, has_agent_touches=bool(touch_sources),
                                            report_month=report_month)
            replied = merge_phone_sources([source for source in agent_sources if source.layout != "agent_touch"])
            if lookup is not None:
                accounts = apply_phone_campaign_lookup(accounts, lookup)
            if accounts.layout == "client":
                touches = merge_phone_sources(touch_sources)
                report = match_client_touches(accounts, touches, replied, monthly_activity=report_month is not None)
            else:
                if lookup is not None:
                    replied = apply_phone_campaign_lookup(replied, lookup)
                report = match_viber_sources(accounts, replied, agent_replied_source="campaign_replies",
                                             match_mode="phone", allow_later_replies=False)
            cached = {"signature": signature, "report": report, "email_history_files": email_history_files}
        except InboundReplyError as error:
            cached = {"signature": signature, "error": str(error)}
        st.session_state["inbound_reply_sms_result"] = cached
    if "error" in cached:
        st.error(cached["error"])
        return None
    if email_history_files := cached["email_history_files"]:
        st.warning(f"Upload {', '.join(email_history_files)} in Email file 1. The SMS report uses the SMS files.")
    return cached["report"]


def prepare_campaign_inputs(channels, email_lookup: EmailCampaignLookup | None = None, *, report_month: date | None = None) -> tuple[
        tuple[str, ...], dict[str, EmailSource | ReplySource]]:
    """Collect campaign labels and unmatched customer rows, including from pending uploads."""
    sources, unmatched = [], {}
    for channel, (_, uploads), report in channels:
        if report is not None:
            source = report.dc if channel == "EMAIL" else report.message_logs
            if source.unmatched_records:
                unmatched[channel] = source
        elif uploads and channel != "EMAIL":
            sources.append((channel, upload_contents(uploads)))
    if not sources:
        st.session_state.pop("inbound_reply_campaign_labels", None)
        return (), unmatched
    signature = (PL_RECOVERY_LOOKUP_VERSION, VIBER_REPLY_VERSION, VIBER_MATCHING_PAGE_VERSION, EMAIL_CAMPAIGN_LOOKUP_VERSION,
                 SMS_CLIENT_TOUCH_VERSION, PHONE_CAMPAIGN_LOOKUP_VERSION, report_month,
                 email_lookup.signature if email_lookup is not None else None,
                 tuple((channel, upload_signature(files)) for channel, files in sources))
    cached = st.session_state.get("inbound_reply_campaign_labels")
    if cached is None or cached["signature"] != signature:
        labels = []
        pending_unmatched = {}
        for channel, files in sources:
            try:
                if channel == "VIBER":
                    _, source = read_viber_uploads((), files, report_month=report_month)
                else:
                    source = read_phone_customers(files, sms=True, report_month=report_month)
                if email_lookup is not None:
                    source = apply_phone_campaign_lookup(source, email_lookup)
                labels.extend(record.campaign for record in source.records
                              if source.layout == "client" or normalized_phone(record.phone))
            except InboundReplyError:
                continue  # Full-pair preparation displays input errors.
            if source.unmatched_records:
                pending_unmatched[channel] = source
        cached = {"signature": signature, "labels": tuple(dict.fromkeys(labels)), "unmatched": pending_unmatched}
        st.session_state["inbound_reply_campaign_labels"] = cached
    return cached["labels"], unmatched | cached["unmatched"]


def channel_source_status(uploads, report) -> str:
    if report is not None:
        return "Processed"
    count = sum(bool(upload) for upload in uploads)
    if count == 0:
        return "Not uploaded"
    if count == 1:
        return "Incomplete: upload agent and customer replies"
    return "Could not process: check the upload errors on the page"


def render_sms_details(report: ViberReplyReport, report_date: date, *, monthly_activity: bool = False) -> None:
    totals = report.totals
    if report.client_touches is not None:
        unique_touches = len(deduplicate_client_accounts(report.campaign_replies).records)
        clients_touched = sum(touched for _, touched in report.client_touches)
        for column, label, count in zip(st.columns(5),
                                       ("Unique client accounts", "Replied by agents", "Awaiting agent reply",
                                        "Clients touched", "Accounts in Agent Touch files"),
                                       (totals.unique_people, totals.agent_replied, totals.awaiting_reply,
                                        clients_touched, unique_touches)):
            column.metric(label, f"{count:,}")
        counted_activity = "a logged call or SMS reply in the report month" if monthly_activity else "a logged call"
        st.caption(f"Removed {report.message_logs.duplicate_rows:,} duplicate Client rows. "
                   f"Agent Worked counts each client with {counted_activity}.")
        if report.message_logs.lookup_applied:
            st.caption("The report keeps Client campaign labels and checks placements against database phone numbers.")
        else:
            st.info("Upload or save campaign lookup files to verify placements by phone. The current labels come from the Client uploads.")
        if report.message_logs.unmatched_addresses:
            st.caption(f"{report.message_logs.unmatched_addresses:,} client accounts have an unconfirmed placement. "
                       "See the unmatched accounts download for details.")
        st.download_button(
            "Download unique client accounts (.xlsx)", data=partial(build_client_accounts_workbook, report),
            file_name=f"INBOUND_CLIENT_ACCOUNTS_{report_date.isoformat()}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            key="inbound_reply_client_accounts_download", on_click="ignore",
        )
        return
    for column, label, value in zip(st.columns(3),
                                    ("Customer SMS replies", "SMS replied by agents", "SMS awaiting agent reply"),
                                    (totals.unique_people, totals.agent_replied, totals.awaiting_reply)):
        column.metric(label, f"{value:,}")
    st.caption(
        "SMS matches normalized phone numbers within each campaign. SMS Unreplied in the main output workbook "
        "contains the full account details."
    )
    excluded = report.message_logs.excluded_rows + report.campaign_replies.excluded_rows + report.excluded_phone_rows
    if excluded:
        st.warning(f"Skipped {excluded:,} SMS rows without a usable phone number.")
    if report.message_logs.unmatched_addresses:
        st.caption(f"{report.message_logs.unmatched_addresses:,} SMS customer phone numbers without a campaign match "
                   f"are grouped under {SBLEGAL_CAMPAIGN}.")


def render_email_details(report: EmailReplyReport, report_date: date) -> None:
    totals = report.totals
    for column, label, value in zip(st.columns(3),
                                    ("Customer email replies", "Email replied by agents", "Email awaiting agent reply"),
                                    (totals.unique_people, totals.agent_replied, totals.awaiting_reply)):
        column.metric(label, display_cell(value, 8))
    if report.dc.workbook_placements:
        placement_source = "Campaign placements come from the lookup results included in DC Checking. "
    elif report.dc.lookup_applied:
        placement_source = "Campaigns come from the lookup files and any PL RECOVERY labels in DC Checking. "
    else:
        placement_source = "DC Checking supplies incoming customer emails and campaigns. "
    st.caption(
        placement_source +
        "UNIQUE RESULT — EMAIL REPLY counts customer accounts that replied by email, regardless of receiving mailbox "
        "or assigned agent. Repeated replies count once per customer email address within each campaign. "
        "Email reply details use the timing rules below."
    )
    if report.dc.corrected_dc_columns:
        st.caption("Some DC Checking exports store customer addresses in Label and received dates in Status. "
                   "Inbound Reply used those fields for matching.")
    if report.dc.unmatched_addresses:
        st.caption(f"{report.dc.unmatched_addresses:,} email addresses without a campaign match "
                   f"are grouped under {SBLEGAL_CAMPAIGN}.")
    if report.history is None:
        st.info("Upload a valid Email History file in EMAIL file 1 to see Agent Worked and unreplied accounts.")
        if report.dc.excluded_rows:
            st.warning(f"Skipped {report.dc.excluded_rows:,} rows with blank or invalid email addresses.")
        return
    if totals.agent_replied == 0 and report.dc.has_reply_dates and report.history.has_reply_dates:
        customer_days = {row.reply_day for row in report.dc.records if row.reply_day is not None}
        sent_days = {row.reply_day for row in report.history.records if row.sent and row.reply_day is not None}
        if customer_days and sent_days and not matches_reply_time(customer_days, sent_days,
                                                                 window_days=EMAIL_REPLY_WINDOW_DAYS):
            st.info(f"The uploaded history contains no sent replies dated within {EMAIL_REPLY_WINDOW_DAYS} Manila "
                    "calendar days after the customer emails.")
    st.subheader("Email unreplied accounts by campaign")
    rows = "".join(f"<tr><td>{escape(campaign.campaign)}</td><td>{campaign.awaiting_reply:,}</td></tr>"
                   for campaign in report.campaigns)
    st.html(
        '<div class="inbound-reply-report" style="max-width:640px" role="region" '
        'aria-label="Email unreplied accounts by campaign" tabindex="0">'
        '<table style="min-width:0"><thead><tr><th scope="col">Campaign</th>'
        f'<th scope="col">Not replied</th></tr></thead><tbody>{rows}</tbody></table></div>'
    )
    st.download_button(
        "Download Email unreplied report (.xlsx)", data=partial(build_email_unreplied_workbook, report),
        file_name=f"EMAIL_Unreplied_{report_date.isoformat()}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        key="inbound_reply_email_unreplied_download", on_click="ignore", type="primary",
    )
    st.caption("The Excel workbook contains Summary and Unreplied Details sheets, retaining the original DC Checking fields."
               + (" Lookup Campaign contains the resolved campaign." if report.dc.lookup_applied else ""))
    with st.container():
        st.markdown("**Email matching details**")
        st.write(
            f"DC Checking: {len(report.dc.records):,} valid rows. Email History: {len(report.history.records):,} valid rows, "
            f"including {sum(row.sent for row in report.history.records):,} sent entries. "
            f"{report.history_only_addresses:,} history-only email addresses are outside the DC account list and are excluded."
        )
        st.caption(
            "Addresses are matched without case or surrounding whitespace. Received-only messages, agent names, "
            "assignment fields, AI suggestions and DC workflow labels do not mark an account as replied. "
            "Sent replies match that address at or after a customer message on the same Manila calendar day "
            f"or within the next {EMAIL_REPLY_WINDOW_DAYS} calendar days."
        )
        excluded = report.dc.excluded_rows + report.history.excluded_rows
        if excluded:
            st.warning(f"Skipped {excluded:,} rows with blank or invalid email addresses.")


def render_viber_details(report: ViberReplyReport, report_date: date | None = None, *,
                         monthly_activity: bool = False) -> None:
    totals = report.totals
    worked_label = "Worked by agents" if monthly_activity else "Replied by agents"
    for column, label, value in zip(st.columns(4),
                                    ("Customer Viber replies", worked_label, "Awaiting agent reply", "Found in both reply sources"),
                                    (totals.unique_people, totals.agent_replied, totals.awaiting_reply, totals.matched_both_files)):
        column.metric(label, display_cell(value, 10))
    st.caption(
        "Viber matches normalized phone numbers within each campaign. The totals above count each phone number "
        "once across all campaigns."
    )
    if report.message_logs.unmatched_addresses:
        st.caption(f"{report.message_logs.unmatched_addresses:,} Viber customer phone numbers without a campaign match "
                   f"are grouped under {SBLEGAL_CAMPAIGN}.")
    if not report.agent_activity_available:
        return
    st.subheader("Unreplied accounts by campaign")
    summary_rows = "".join(
        f"<tr><td>{escape(campaign.campaign)}</td><td>{campaign.awaiting_reply:,}</td></tr>"
        for campaign in report.campaigns
    )
    st.html(
        '<div class="inbound-reply-report" style="max-width:640px" role="region" '
        'aria-label="Unreplied accounts by campaign" tabindex="0">'
        '<table style="min-width:0"><thead><tr><th scope="col">Campaign</th>'
        f'<th scope="col">Not replied</th></tr></thead><tbody>{summary_rows}</tbody></table></div>'
    )
    st.caption(
        "The Excel download has a Summary sheet and an Unreplied Details sheet with the original source fields. "
        "Accounts are counted once per phone number within each campaign."
    )
    st.download_button(
        "Download unreplied report (.xlsx)", data=partial(build_unreplied_workbook, report),
        file_name=f"VIBER_Unreplied_{report_date.isoformat()}.xlsx" if report_date else "VIBER_Unreplied.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        key="inbound_reply_viber_unreplied_download", on_click="ignore", type="primary",
    )
    st.download_button(
        "Download matched Viber phone numbers (.csv)", data=build_people_csv(report),
        file_name="VIBER_Inbound_reply_phones.csv", mime="text/csv",
        key="inbound_reply_viber_download", on_click="ignore",
    )
    with st.container():
        st.markdown("**Viber matching details**")
        st.write(
            f"Agent activity: {len(report.campaign_replies.records):,} rows. "
            f"Customer replies: {len(report.message_logs.records):,} rows. "
            f"{totals.unique_people:,} unique customer phone numbers."
        )
        if monthly_activity:
            st.caption("Agent Worked counts each customer once per campaign when the uploads contain an agent reply "
                       "or a verified agent touch in the report month. Bounced agent replies are excluded.")
        else:
            st.caption("Agent replies match the same phone number and campaign at or after a customer message "
                       f"on the same Manila calendar day or within the next {VIBER_REPLY_WINDOW_DAYS} calendar days.")
        excluded = report.message_logs.excluded_rows + report.campaign_replies.excluded_rows + report.excluded_phone_rows
        if excluded:
            st.warning(f"Skipped {excluded:,} rows without a usable phone number.")
        rows = people_rows(report)
        headers = list(rows[0]) if rows else []
        header = "".join(f"<th scope='col'>{escape(key)}</th>" for key in headers)
        body = "".join("<tr>" + "".join(f"<td>{escape(str(row[key]))}</td>" for key in headers) + "</tr>"
                       for row in rows[:100])
        if rows:
            st.html(
                '<div class="inbound-reply-report" role="region" aria-label="Matched Viber phone numbers" tabindex="0">'
                f'<table><thead><tr>{header}</tr></thead><tbody>{body}</tbody></table></div>'
            )
            st.caption(f"Showing {min(len(rows), 100):,} of {len(rows):,} phone numbers. Download the CSV for all numbers.")


def inbound_report_date() -> date:
    return datetime.now(MANILA_TIMEZONE).date()


def render_inbound_reply() -> None:
    st.title("INBOUND REPLY")
    output_area = st.container(key="inbound_summary_output")

    campaign = ""
    report_date = inbound_report_date()
    sent_to_ops = "—"
    imported_totals = {}

    reply_uploads = {channel: [] for channel in CHANNELS}
    with st.container(border=True, key="inbound_upload_files"):
        st.subheader("Upload files")
        monthly_activity = st.radio(
            "Report mode", ("Daily replies", "Monthly activity"), horizontal=True, key="inbound_report_mode",
            help="Monthly activity counts clients who replied and had at least one agent touch in the report month.",
        ) == "Monthly activity"
        st.caption("Select one or more files in each upload field. File 1 is for agent replies or SMS Agent Touch. "
                   "File 2 is for customer replies or SMS Client workbooks.")
        for column, channel in zip(st.columns(3), CHANNELS):
            with column:
                st.markdown(f"**{channel}**")
                if channel == "VIBER" and monthly_activity:
                    st.caption(f"Monthly Viber uses {' or '.join(MONTHLY_AGENT_ALIASES)} in Created By.")
                for number in (1, 2):
                    role = "Agent replies" if number == 1 else "Customer replies"
                    label = f"{channel} file {number} — {role}"
                    help_text = None
                    if channel == "EMAIL":
                        help_text = ("Email History with sent agent replies." if number == 1 else
                                     "DC Checking supplies Email Reply counts from all receiving mailboxes, matched by sender.")
                    elif channel == "VIBER":
                        agent_help = ("Upload Viber Agent Reply logs or a verified agent touch list." if monthly_activity else
                                      "Upload Viber Agent Reply logs.")
                        help_text = (agent_help if number == 1 else
                                     "Campaign replies export containing Inbound Reply rows from customers.")
                    elif channel == "SMS":
                        help_text = ("Upload SMS agent replies or one or more Agent Touch workbooks." if number == 1 else
                                     "Upload SMS customer replies or Client workbooks with incoming messages.")
                    uploads = st.file_uploader(
                        label, type=["xlsx", "csv"], help=help_text,
                        accept_multiple_files=True,
                        key=upload_widget_key(f"inbound_reply_{channel.lower()}_{number}_upload"),
                    )
                    if uploads is None:
                        uploads = []
                    elif not isinstance(uploads, list):
                        uploads = [uploads]
                    reply_uploads[channel].append(uploads)
                channel_count = sum(map(len, reply_uploads[channel]))
                if channel_count:
                    st.caption(f"{channel_count:,} {'file' if channel_count == 1 else 'files'} selected")

        summary_upload = st.file_uploader(
            "Campaign totals workbook", type=["xlsx"], key=upload_widget_key(INBOUND_TOTALS_UPLOAD_KEY),
            help="Use an Inbound Reply workbook to carry forward its report date, Active Ticket, and DC Worked counts.",
        )
        if summary_upload is not None:
            try:
                report_date, imported_totals = read_summary_totals(summary_upload.getvalue())
            except InboundReplyError as error:
                st.error(str(error))

        st.markdown("**Campaign lookup — Email, SMS and Viber**")
        lookup_uploads = st.file_uploader(
            "Campaign lookup files", type=["xlsx", "csv"], accept_multiple_files=True,
            key=upload_widget_key("inbound_reply_email_lookup_uploads"),
            help="Saved databases are checked first. Upload newer Regular, GEO, B2 or B4 files to fill missing matches. "
                 "Keep B2 or B4 in those filenames. Current bucket uploads supply Active Ticket counts. "
                 "Regular uses LEVEL or placement; GEO uses Area. B4 email matching uses only Email (01). "
                 "Email uses email addresses; SMS and Viber use phone numbers. The OVERALL worksheet is used when available.",
        )
        st.caption("Regular: Levels 1–5 → SBC Level 1; Level 6 → SBC Level 6. "
                   "GEO maps Region 3 to SBC R3 and Mindanao to SBC Mindanao. "
                   "B2 maps to SBC Cards B2. B4 maps to SBC Cards B4 using only Email (01) for email matching. "
                   "B2 takes priority for contacts in both bucket files. "
                   "Area takes priority over product PL within each lookup set. Product PL without an Area match uses PL RECOVERY. "
                   "SMS and Viber keep the campaigns in the reply files. The lookup fills missing campaigns.")
        email_lookup = render_campaign_lookup(lookup_uploads)
        if email_lookup is not None:
            sources = email_lookup.sources
            if email_lookup.fallback is not None:
                sources += email_lookup.fallback.sources
            for source in sources:
                label = f" ({source.campaign_label})" if source.campaign_label else ""
                st.caption(f"{source.filename}{label}: {len(source.campaigns_by_email):,} email addresses and "
                           f"{len(source.campaigns_by_phone):,} phone numbers with campaigns "
                           f"from {', '.join(source.sheets)}.")
                if source.missing_campaign_rows:
                    st.warning(f"{source.filename}: {source.missing_campaign_rows:,} rows have contact details but no usable campaign.")

    report_month = report_date.replace(day=1) if monthly_activity else None
    viber_report = prepare_viber_report(*reply_uploads["VIBER"], email_lookup, report_month=report_month)
    email_report = prepare_email_report(*reply_uploads["EMAIL"], email_lookup, report_month=report_month)
    sms_report = prepare_sms_report(*reply_uploads["SMS"], email_lookup, report_month=report_month)
    channels = (("SMS", reply_uploads["SMS"], sms_report), ("VIBER", reply_uploads["VIBER"], viber_report),
                ("EMAIL", reply_uploads["EMAIL"], email_report))
    source_campaigns, unmatched_sources = prepare_campaign_inputs(channels, email_lookup, report_month=report_month)
    campaign_totals = merge_campaign_totals(report_date, st.session_state.get("inbound_reply_campaign_totals"))
    active_ticket_counts = email_lookup.active_ticket_counts if email_lookup is not None else {}
    has_phone_customers = bool(reply_uploads["SMS"][1] or reply_uploads["VIBER"][1])
    has_email_replies = email_report is not None and bool(email_report.campaigns)
    if email_lookup is not None:
        if not imported_totals and (has_email_replies or not has_phone_customers):
            source_campaigns = (*source_campaigns, *email_lookup.campaigns, *active_ticket_counts)
        else:
            source_campaigns = (*source_campaigns, *email_lookup.bucket_active_ticket_counts)
    if active_ticket_counts:
        for name, count in active_ticket_counts.items():
            key = campaign_totals_key(report_date, name)
            campaign_totals[key] = {**campaign_totals.get(key, {}), "active_ticket": count}
    for name, counts in imported_totals.items():
        key = campaign_totals_key(report_date, name)
        campaign_totals[key] = {**campaign_totals.get(key, {}), **counts}
    source_campaigns = (*source_campaigns, *imported_totals)
    statuses = {channel: channel_source_status(uploads, report) for channel, uploads, report in channels}
    with output_area:
        st.html(build_report_html(campaign, report_date, sent_to_ops, viber_report, email_report, campaign_totals, sms_report,
                                  source_campaigns=source_campaigns, monthly_activity=monthly_activity))
        if viber_report is not None and not viber_report.agent_activity_available:
            st.warning("Viber Agent Worked is unavailable. Upload Viber Agent Reply records or a verified agent touch list "
                       "in Viber file 1.")
        if email_report is not None and not has_email_replies:
            dc = email_report.dc
            reason = (f" The SBF filter excluded {dc.sbf_rows_excluded:,} rows." if dc.sbf_rows_excluded else "")
            st.warning(f"{dc.filename} has no eligible Email replies.{reason}")
        elif email_report is not None and email_lookup is None:
            if email_report.dc.workbook_placements:
                st.caption("Email placements use the lookup results included in DC Checking.")
            else:
                st.info("Email uses the source campaign labels. Save account databases under Campaign lookup files "
                        "to look up placements automatically on this app.")
        st.caption(
            "Active Ticket counts distinct accounts in the B2 and B4 databases and in the GEO and RECO OVERALL worksheets. "
            "Upload a Campaign totals workbook to use its report date and entered counts."
        )
        st.caption(
            "UNIQUE RESULT counts each replying customer once per channel and campaign. "
            + (f"For {report_date:%B %Y}, Agent Worked counts each client once per channel and campaign after a dated "
               f"customer reply and at least one dated touch by {' or '.join(MONTHLY_AGENT_ALIASES)} in that Manila "
               "calendar month. Either can happen first."
               if monthly_activity else "Daily Agent Worked uses the channel's reply or touch rules.")
        )
        if source_campaigns or any(report is not None for _, _, report in channels):
            report_name = "INBOUND_REPLY_MONTHLY" if monthly_activity else "INBOUND_REPLY"
            st.download_button(
                "Download report (.xlsx)",
                data=partial(build_summary_workbook, campaign, report_date, sent_to_ops, viber_report, email_report,
                             campaign_totals, sms_report=sms_report, channel_statuses=statuses,
                             source_campaigns=source_campaigns, monthly_activity=monthly_activity),
                file_name=f"{report_name}_{report_date.isoformat()}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                key="inbound_reply_summary_download", on_click="ignore", type="primary",
            )
            st.caption("Includes Summary, the three unreplied sheets, and Agent Replied. "
                       "Click a highlighted cell to read the full text.")
        if unmatched_sources:
            st.download_button(
                "Download unmatched accounts (.xlsx)",
                data=partial(build_unmatched_workbook, unmatched_sources),
                file_name=f"INBOUND_REPLY_UNMATCHED_{report_date.isoformat()}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                key="inbound_reply_unmatched_download", on_click="ignore",
            )
    if sms_report is not None:
        with st.container(border=True, key="inbound_sms_details"):
            st.subheader("SMS account details")
            render_sms_details(sms_report, report_date, monthly_activity=monthly_activity)
    if has_email_replies:
        with st.container(border=True, key="inbound_email_details"):
            st.subheader("Email account details")
            render_email_details(email_report, report_date)
    if viber_report is not None:
        with st.container(border=True, key="inbound_viber_details"):
            st.subheader("Viber account details")
            render_viber_details(viber_report, report_date, monthly_activity=monthly_activity)
