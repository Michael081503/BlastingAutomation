# Blasting Automation

A local Streamlit app that exports **only your selected worksheet** from a GEO or RECO workbook into your template's column layout. Choose **Source sheet** directly below the upload. It separates Christmas Amnesty, product and level, followed by Email and Viber files for every group. When the selected sheet has an Area column, GEO first separates Mindanao and R3 and combines levels within each product. Accounts from other worksheets are never combined with your selection.

## Run

Requires Python 3.11 or newer. In PowerShell, from this folder:

```powershell
python -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
.\.venv\Scripts\python.exe -m streamlit run app.py
```

Open **http://localhost:8501**. If the dependencies are already installed, run `python -m streamlit run app.py` directly. Stop the server with **Ctrl+C**.

Use the sidebar to switch pages.

- **DASHBOARD** shows Email and Viber counts side by side for each placement, including Mindanao, R3, L1, L6, BEL, and Loans. **All blast CSV files** is the default when several CSVs are uploaded and combines counts for the same placement across campaigns. Use **Files to summarize** to inspect an individual file or **Source workbook** to see contact counts for a GEO or RECO worksheet. A channel-specific export counts toward its named channel. Rows without a recognizable placement appear under **Unspecified**.
- **GEO & RECO**: the original workbook-to-template workflow, with the existing Area, product, level, and Christmas Amnesty grouping and configured filenames.
- **RECO PTP** accepts both lookup workbooks in one **GEO & RECO databases** upload below the sheet picker. The same files are available on **GEO & RECO**. Upload the PTP & PAID workbook and select its sheets to generate Email and Viber files by destination. Region 3 and Mindanao get separate **R3** and **MINDANAO** exports. Other matched accounts route to **PL Recovery** for BEL and other loans, **L1** for card Levels 1–5, or **L6** for card Level 6. PTP dates from today through the current week's Sunday in Manila go to **FFUP** files. PTP dates before today go to **BP** files. BP and FFUP files put the source PTP date in **OB** (for example, December 12, 2026) and the product in **Promo**. **CHCode** uses the selected PTP workbook sheet's **CMS Taggings** value first and falls back to the lookup database tag when the workbook cell is blank. **Monthly** shows the matching full agent name from the roster. **SPMADRID** exports as **FRBALBIRAN** with the name **BALBIRAN, FAMELA FAYE ROSALES**. Tags with no matching name are flagged in the placement summary. For untagged accounts, Region 3 and Mindanao use the fixed GEO roster and other destinations use the daily RECO cycle. Both use saved availability for the Manila date and put automatically assigned names in **Monthly**. **Placement lookup details** tracks later promises and rows missing a valid date or destination.
- **NEGATIVE B2 & B4**: B2 and B4 account matching and separate CARDS/BEL campaign files for each bucket. Prepare their activity logs on the AUTOSTAT page.
- **AUTOSTAT**: upload the automation's output files to prepare logs automatically. Standard uses the GEO/RECO Email and Viber layouts; B2 and B4 use their Email, SMS and Viber templates.
- **SBC INSURANCE**: upload an unfiltered DataGrid to automatically filter statuses, remove duplicate financing/card accounts and prepare the cleaned output and shared campaign template.
- **INBOUND REPLY**: each Agent replies and Customer replies field accepts multiple CSV or XLSX files for SMS, Email and Viber. Files uploaded to the same field contribute to one channel report, with repeated customers counted once per campaign. The campaign summary includes DC Worked, Unique Result, Sent to OPS and Agent Worked. Email matches DC Checking accounts against sent Email History entries by email address. SMS and Viber match by phone number. The main output has a summary and separate unreplied-account sheets for all three channels. Campaigns containing the SBF label are excluded. The report uses the current Manila date automatically, with Sent to OPS left blank. Clear all files empties the upload fields and their prepared results while keeping manual campaign totals.
- **SCHEDULE** shows the daily blast plan in Philippine time. Planned blasts use two or three channels in rotation. Weekends, nationwide non-working holidays, and days marked Skipped pause the rotation. Use **Edit a day** to adjust channel order or record a completed blast.

Workbooks stay on the page you select. A DataGrid-looking sheet does not switch GEO/RECO into B2 matching.

The shared Christmas theme uses evergreen, cranberry red and gold, with falling snow behind the workspace and a Christmas tree and garland in the header. The snowfall becomes static when reduced motion is enabled.

Use **Clear all files** with the gold snowflake icon in the upper-right of the workspace header on any page to empty every upload box at once, including GEO/RECO sources and templates, all AUTOSTAT modes, and the B2/B4 database/account-list uploads. It also clears prepared downloads, previews and source mappings across all pages. Log settings and output preferences are kept. Files already saved to a folder are kept. You can immediately upload a new batch after clearing.

On **INBOUND REPLY**, the main output is the grouped 18-column table shown in the supplied example, placed first on the page. Its columns are Campaign, Active Ticket, DC Worked (Email/%, SMS/%, Viber/%), Unique Result (Email Reply, SMS Reply, Viber Reply), Sent to OPS, and Agent Worked (Email/%, SMS/%, Viber/%). **Download report (.xlsx)** produces **Summary**, **SMS Unreplied**, **Viber Unreplied**, **Email Unreplied**, and **Agent Replied** sheets, in that order. Summary keeps the same grouped layout, merged headings, entered counts, numeric totals and percentage formatting. Each channel sheet contains its unreplied accounts with Channel, Campaign, contact fields and every original source field. Its first two rows show source status and the unreplied count; row 3 contains the account headers. Missing, incomplete or invalid inputs are identified explicitly, with an unavailable count rather than a false zero. Successfully processed channels with no unreplied accounts show zero and no account rows. The **Agent Replied** sheet lists each client with a confirmed reply once per channel and campaign. It uses the matching rules for each channel and includes SMS clients only when an agent reply is matched. The individual Email and Viber downloads remain available under their account-detail panels.

SMS and Viber use the customer-replies file (file 2) for **CAMPAIGN**. The lookup fills missing campaigns by phone. For Email, lookup files resolve campaigns by email address, and DC Checking can supply recorded placements. The on-screen and Excel summaries group accounts without a resolved campaign under **sblegal**. Matching names across channels share one row. A usable Email customer upload shows Email Reply counts immediately. Agent Worked and Email Unreplied require Email History in the first slot. SMS and Viber reply counts require both files for their channel. The SMS and Viber summary shows the campaigns in the reply data. Manual totals remain associated with each campaign and report date as more files are added.

When the campaign list comes from the primary lookup, it includes campaigns without customer replies. With SMS or Viber customer files present, an Email upload expands the lookup campaign list only if it contains eligible replies. Supplemental uploads add campaign rows when they match customer accounts. A failed lookup upload keeps the previous valid lookup available for the current report.

**Upload files** and available channel account details appear below the main output. **Campaign totals workbook** uses the date, campaign names, Active Ticket and DC Worked counts from an existing Inbound Reply Excel Summary. These entered counts take priority over lookup totals. The default report date is today's date in Asia/Manila. GEO and RECO fill **ACTIVE TICKET** using distinct account numbers in their **OVERALL** worksheets, including accounts without contact details. GEO's Region 3 contributes to **SBC R3**, and Mindanao contributes to **SBC Mindanao**. RECO's **CARDS** accounts in Levels 1–5 contribute to **SBC Level 1**, while Level 6 contributes to **SBC Level 6**. Every other RECO product contributes to **PL RECOVERY**. The B2 and B4 campaign lookup databases fill **ACTIVE TICKET** for **SBC Cards B2** and **SBC Cards B4**. Each bucket counts distinct Account Keys, including accounts without contact details. When present, Bucket Code must match the campaign and Account Status Code must be A or Active. A current upload supplies that bucket's count in place of the saved database count. You can enter remaining Active Ticket and DC Worked counts in the Excel **Summary** sheet.

**ACTIVE TICKET** is the total active accounts. **DC WORKED Email, SMS and Viber** are the accounts blasted through each channel. Coverage is **accounts blasted ÷ ACTIVE TICKET × 100**: 8 emails blasted out of 5,000 active accounts is **0.16%**. The main Excel download uses formulas in these three percentage columns, so editing ACTIVE TICKET or a blast count in Excel recalculates coverage. Blank or zero ACTIVE TICKET leaves coverage blank; a zero blast count with positive ACTIVE TICKET shows 0.00%.

The **TOTAL — ALL CAMPAIGNS** row sums Active Ticket, DC Worked, Unique Result and Agent Worked across the displayed campaigns and excludes **sblegal**. Overall blast coverage divides total DC Worked by total Active Ticket. It appears once every included campaign has both counts for the channel and total Active Ticket is positive. Enter **0** for a campaign with no blasts in that channel. Overall Agent Worked percentages divide total Agent Worked by total replies for each channel. The Excel totals and percentages recalculate when campaign counts are edited.

Rows whose campaign contains the standalone **SBF** label are ignored before matching and duplicate removal in all inbound channels. Matching ignores case and accepts spaces, underscores or hyphens around SBF. Excluded rows do not appear in campaign previews, totals, matched-contact CSVs, or any Excel download. Email History also excludes SBF rows when it includes a campaign column. If Email Client contains only SBF rows, the page and Excel identify the exclusion and keep the other channel results available. Original uploaded files remain unchanged.

For **Email, SMS and Viber**, **UNIQUE RESULT** counts unique customer accounts that replied, regardless of the receiving inbox or assigned agent. **AGENT WORKED** counts matched agent replies for Email and Viber, customers in the same campaign in the SMS agent reply files, and clients with a logged touch in SMS Agent Touch reports. Unique Result is the percentage denominator. When both source files have date columns, Email and SMS unreplied sheets check for replies on the same Manila calendar day. Viber also counts agent replies on either of the next two Manila calendar days. Email identifies accounts by normalized sender email address. SMS and Viber use normalized customer phone numbers.

## INBOUND REPLY — SMS

For every channel, **file 1 is Agent replies** and **file 2 is Customer replies**. Upload the **SMS agent-replied list** first and the **SMS customer-reply list** second. Both CSV and XLSX inputs require **Phone** and accept an optional **Campaign** or **Bank Campaign** column. A client/contact name is optional. **SMS REPLY** counts unique customers in file 2. The app matches agent replies by phone number and campaign. Accounts awaiting a same-day reply populate **SMS Unreplied**, with the first original customer row and all its source fields. Blank or invalid phone numbers are excluded and counted. SMS can run by itself or alongside either other channel. Replacing, removing or clearing files invalidates its previous results.

For the **Agent Touch / Client** workbooks, upload the Agent Touch files and any SMS agent-reply lists in **SMS file 1** and the Client workbooks in **SMS file 2**. The app keeps the first incoming-message row per **Account No.** across the Client workbooks and retains alternate phones from repeat rows for the database lookup. When the account number is blank, the normalized phone identifies the client. Agent activity matches by account number first and by an unambiguous phone when an account number is unavailable. The Client download shows the call touch, reply status, and the database phone that verified each placement. The report keeps the Client campaign and uses a confirmed database placement to fill a blank campaign. The unmatched download includes the phones checked and any placement issue. With no lookup databases, the Client download labels source-file placements as unverified.

## INBOUND REPLY — Email

Upload **Email History** files in the first Email slot and **DC Checking** files in the second. DC Checking supplies the account population using **sender** and an optional **Campaign** column. Its **Email** column contains workflow labels such as Respond Now and is never used as the customer's address. History uses **email** for the address and a nonblank **sent** value to identify an agent reply, as confirmed by the user. Received-only entries, Person/agent names, assignment fields and AI suggestions do not count as replies. CSV exports and XLSX files are accepted. A single worksheet with both sender and Campaign takes precedence over worksheets that only have sender.

Saved account databases are loaded automatically for new sessions on the same app installation. To enable placement lookups for raw DC Checking exports on another installation, upload the databases under **Campaign lookup files** and save them there. DC Checking workbooks that already contain **Reporting Campaign** and **Lookup Status** use those placement results when the app has no database loaded. Senders with no matched placement in that workbook are available in the unmatched download.

Upload active-account workbooks together under **Campaign lookup files** to resolve campaigns for **Email, SMS and Viber**. Regular/GEO placement comes from the columns below; upload order does not affect matching. Regular files use **LEVEL** (or **placement**): Levels **1–5** are grouped under **SBC Level 1**, and **Level 6** remains **SBC Level 6**. Repeated email addresses or phone numbers across Levels 1–5 count once within the combined campaign. Other positive levels retain their own labels. GEO files use **Area** to map Region 3 to **SBC R3** and Mindanao to **SBC Mindanao**. Area takes priority when a GEO file also has placement. Email matches **debtor_email** or **email**. SMS/Viber match all **Phone**, **Phone 1**, **Phone 2**, **phone_1**, **phone_2**, **phone_3** or Mobile-number columns, normalizing Philippine +63/0 formats. A matching **OVERALL** worksheet is used when available; otherwise eligible worksheets are combined, with duplicate contact/campaign memberships removed. CSV lookup files and phone-only lookup files are also accepted.

Click **Save lookup files** to set up the primary lookup on the computer running the app. The app checks these saved databases first, including after **Clear all files**. New uploads are checked for email addresses and phone numbers missing from the saved set. SMS Client reports check all available phones for a saved match before checking the uploads. To intentionally change the primary set, upload its complete replacement and click **Replace saved lookup files**. **Remove saved lookup files** deletes the stored copy. The app stores the original filenames and file contents in `uploads/inbound-campaign-databases.zip`, which is excluded from Git.

Add **B2.xlsx** and **B4.xlsx** in the same lookup uploader alongside Regular and GEO. Files with a standalone **B2** or **B4** in their names map their contacts to **SBC Cards B2** or **SBC Cards B4**. B2 reads all valid **Email (01)** through **Email (05)** addresses. **B4 uses only Email (01)** (also accepting the spelling Email (1)); blank or invalid primary addresses do not fall back to other email columns. The file label takes priority over Area or individual Bucket Code values: rows with codes 6 or 70 in B4.xlsx still belong to **SBC Cards B4**. If an email or phone appears in both bucket files, **SBC Cards B2** takes priority, independent of upload order. Other Regular/GEO campaign memberships are retained. Without a bucket filename, a **Bucket Code** value of 2 or 4 can also identify SBC Cards B2 or SBC Cards B4, with the same primary-email restriction for bucket 4 rows. Keep B2/B4 in the filenames to classify the entire corresponding file. Numbered Phone and Mobile columns also populate SMS/Viber lookup.

Replies labeled **PL RECOVERY** stay in that campaign for Email, SMS and Viber. Within each lookup set, a match through **Area** takes priority over a match through `PL` in **Product Type** or **Product**. Product `PL` uses **PL RECOVERY** when there is no Area match. The **Summary** sheet and unreplied downloads show the resolved campaign, and the account details retain the original source values.

DC Checking requires **sender**, and SMS/Viber files require **Phone**. A source campaign column can identify **PL RECOVERY** replies even without a database match. Matching ignores email capitalization and surrounding spaces. A contact with several other campaign matches is counted once in each matching campaign after B2/B4 precedence within the selected lookup set. A caption shows how many unique contacts were grouped under **sblegal** because the lookup found no placement. Unreplied sheets retain the accounts awaiting an agent response and their original source fields. **Lookup Campaign** shows the reported campaign in the main report and individual downloads. Replacing or removing lookup files updates campaign rows and downloads automatically. An invalid primary lookup blocks processing until corrected. **Clear all files** clears lookup uploads and their prepared results.

Use **Download unmatched accounts (.xlsx)** to review customer contacts that have no usable database campaign match. The workbook has a sheet for each affected channel and keeps the first original row and all its source columns for each normalized email address or phone number. This download is available once a customer file and a usable lookup are present. **PL RECOVERY** replies stay in the campaign report.

The Excel account sheets wrap text and cap account row heights so the list stays easy to scan. Click a highlighted cell to read the complete entry below the table. Text that exceeds Excel's cell capacity is shown as a preview in the account row, with its full contents in the linked section.

Matching and duplicate removal use valid email addresses, ignoring capitalization and surrounding whitespace. **UNIQUE RESULT — EMAIL REPLY** counts unique senders from all receiving mailboxes in DC Checking, grouped by the resolved campaign. A sent reply applies to each campaign containing that address and a customer message from the same day. When three customers email and two get a same-day reply, **Email Reply = 3**, **Agent Worked Email = 2**, and **Agent Worked Email % = 66.67%**.

The individual Email download has **Summary** first, with each campaign's unreplied count and a total, followed by **Unreplied Details**, retaining the first original DC row per unreplied email/campaign plus Matched Email and Reply Status. The main output puts these accounts in **Email Unreplied**. Summary counts equal details row counts, including when an address occurs in more than one campaign. The report compares message dates across all uploaded days. Today's date labels the report. Replacing either file rebuilds the report, and removing a file or clearing uploads removes previous results. Invalid addresses are excluded and counted. Active Ticket and DC Worked are entered in the manual campaign totals.

## INBOUND REPLY — Viber

Upload the **agent replies** files in the first Viber slot (**message logs**) and the **customer replies** files in the second (**campaign replies**). Viber exports with Message Type and a Message Content or Reply Content column use **Agent Reply** and **Inbound Reply** to identify each row's role across both slots. Other message types in those exports are excluded. Custom reply lists use the selected upload slot. The CSV exports use Client Name or Contact Name, Phone and Bank Campaign. Excel files with one eligible data worksheet are also accepted. Invalid files show an error and clear the previous report totals.

Viber matching and duplicate removal use **phone numbers only**. Spaces and punctuation are normalized; Philippine +63, 0 and ten-digit mobile formats match the same number. Each distinct normalized phone number forms one entry, including when different names share it. Identical names with different phone numbers remain separate entries. Names are optional and are shown for reference. Rows with blank or unusable phone numbers are excluded and counted without a name fallback. Source messages are treated as data; their content is not used for matching.

Each customer campaign gets a report row. **Viber Reply** counts unique phone numbers in the customer-replies file. Agent responses match by phone and campaign. Numbers appearing in several customer campaigns remain in each relevant campaign. Overall metrics and the matched-phone CSV contain one entry per normalized customer phone number across all campaigns, retaining the first source name and customer campaign memberships. Identical customer and agent files are accepted for a fully replied population.

Both Viber files are enough to populate these results; SMS and Email need not be uploaded first. The report includes every usable-phone row for the included campaigns; today's date labels the report and does not filter messages by timestamp. **Active Ticket and DC Worked** use the entered campaign totals. Missing channels' reply totals remain blank. Replacing either file, even with the same filename, rebuilds the results; removing an upload or using Clear all files removes the previous results. Matching data stays in the current browser session. The matched-phone CSV uses UTF-8 and protects phone numbers with a leading tab for Excel.

**Unreplied accounts by campaign** displays each campaign's not-replied count on the page. **Download unreplied report (.xlsx)** produces two worksheets in this order: **Summary**, with every campaign's not-replied count and a total, and **Unreplied Details**, with the corresponding accounts' original source fields plus Matched Phone and Reply Status. Details retain the first source row for each unreplied phone number within each campaign, including names, identifiers, timestamps, CH Code, agent, message content and delivery fields when provided. Original phone values and identifiers remain text, and source text is never written as an Excel formula. The summary total equals the details row count. A phone number awaiting a reply in several campaigns appears once in each applicable campaign, including when it was replied to in another campaign. A campaign with no unreplied accounts remains in the summary with zero and has no detail rows.

## SBC INSURANCE

Upload the unfiltered insurance DataGrid on **SBC INSURANCE**. The app automatically applies the status policy and prepares **SBC INSURANCE Output.xlsx**. The output retains the selected sheet's name, source order and exact account identifiers. **Output preview** shows the same columns as the workbook. Campaign CSV/Excel and optional masterlist Contacts downloads are also available.

The automatic policy keeps the 23 status values observed in the supplied example output, including blank status, RNA, BUSY and NEW. Other and previously unseen status values are excluded; **Automatic status summary** shows the rule applied to each uploaded status. Matching ignores case and incidental whitespace. The policy is defined by `SBC_INSURANCE_INCLUDED_STATUSES` in `sbc_insurance.py` and does not depend on filenames or particular account numbers. Previous manual selections are discarded.

The automation filters rows by that policy **before** deduplication. It then keeps the first eligible source row for each **Financing/Card No.**, even when duplicate rows have different Account No. values. Excluded-status rows do not reserve an account or prevent a later eligible row from being included. As in the supplied output, blank financing/card numbers form one duplicate group and the first eligible row is kept. Their source count is shown separately under **Processing details**. Blank rows and totals without account identifiers are skipped. The selected worksheet is read completely even when the workbook declares incorrect dimensions.

The supplied DataGrid and example output are different snapshots: 10 retained accounts have changed statuses, and some status values occur on both retained and removed accounts. They do not determine an exact status-only rule that reproduces every reference row. Applying the observed-status policy to the supplied unfiltered DataGrid produces **4,090 unique accounts**; the example output contains **4,081**. Reprocessing the already-cleaned reference retains all 4,081 rows. The app applies the policy to current source data rather than forcing a historical row count.

**SBC INSURANCE.csv** uses the same 16-column campaign template as GEO, RECO, B2 and B4. Account No. maps to primary_key, Financing/Card No. to Terms, Old I.C. to indexoneuid, Name to FullName, Amount Referred to OB, and Collector to CHCode. doclass is SBC INSURANCE. Other recognized source fields are copied and unavailable fields stay blank. CSV defaults to UTF-8 to preserve names and retains the shared Excel protection for account identifiers. Select **Excel (.xlsx)** for typed campaign output; **SBC INSURANCE Output.xlsx** always remains an Excel DataGrid workbook.

Optionally upload the **SBC INSURANCE masterlist** to fill contacts. The supplied November masterfile's **LIST** sheet is selected by default; choose a different eligible sheet or header row under **Masterlist options**. Only that sheet is read. After filtering and deduplication, each retained **Account No.** matches the masterlist's **IS Ref No#** first. When that reference is unavailable, **Financing/Card No.** matches **PN_Number**, preserving leading zeros and identifier digits. The supplied masterfile repeats the IS Ref No# header in two columns; agreeing values identify the same record. A matched reference with conflicting nonblank PN_Number values leaves contacts blank and is counted. Names and blank identifiers are not used as fallback matches. The masterlist does not add accounts or change the DataGrid's status filtering, order or account identifiers, including blank financing numbers.

With the masterlist uploaded, **SBC INSURANCE Output.xlsx** and its preview fill **EMAIL** and **MOBILE**, adding either header if needed. A missing lookup value leaves the corresponding DataGrid cell as-is, or blank in a newly added column. The campaign template uses the looked-up values in its **email** and **phone** fields. Repeated matching references or PN_Number fallback rows supply the first valid email, first valid normalized mobile and first nonblank address in masterlist order. Processing details show reference and fallback matches, contact counts and alternative-contact counts. **ADDRESS1–ADDRESS3** appear in **Masterlist contact details** and in **SBC INSURANCE Contacts.xlsx**, alongside the matched email and mobile. Processing details also count unusable masterlist identifiers and contact cells with Excel errors or formulas without saved values.

Changing either upload's content, selected sheet, header row, automatic-policy version or CSV encoding rebuilds prepared outputs, including replacement masterlists with the same filename. Removing the masterlist restores the DataGrid's source columns and clears contacts from the campaign file. **Clear all files** clears both uploads, source caches and prepared results while retaining output preferences. Insurance files remain excluded from the standard AUTOSTAT workflow.

## Selected worksheet protection

Both GEO and RECO offer a **Source sheet** dropdown with every worksheet in the uploaded workbook. NEGATIVE is selected by default when usable; workbooks without it can use another sheet. Each campaign CSV and Excel record is checked against the selected sheet's complete account/card/reference identity and duplicate count before downloads are offered. Inconsistent or outside accounts block both campaign and automatic activity downloads. Changing sheets rebuilds campaign files and automatic AUTOSTAT logs using only that sheet, with separate header and column mapping settings. An empty or unusable selection does not substitute accounts from another sheet. Upload content hashes and the source-policy version invalidate old prepared results, including same-filename replacements and sessions open before this change. Existing downloaded files are not rewritten; generate a fresh ZIP after changing your selection.

Campaign outputs for GEO, RECO, B2 and B4 use `CHCode` for the former `Terms` agent code, `Terms` for the former `cardnumber` financing/card number, and `Promo` for the former `Product`. Values and column positions are retained in CSV, Excel, ZIPs and previews, including custom templates. AUTOSTAT output headers are unchanged. Its uploads accept both the legacy and renamed campaign layouts.

## Automatic AUTOSTAT on GEO & RECO

Uploading a source workbook on **GEO & RECO** automatically prepares campaign files and the selected worksheet's AUTOSTAT logs. The AUTOSTAT section and its downloads appear directly below the campaign ZIP, above the template controls, without opening a collapsible panel. The section stays visible and the main page scrolls as content grows. Use **Download AUTOSTAT_Email.xlsx** or **Download AUTOSTAT_Viber.xlsx** for separate files, or **Download AUTOSTAT Excel ZIP (.xlsx workbooks)**. The combined **AUTOSTAT.xlsx** remains available with separate Email and Viber sheets. Each channel shows its valid account count. Viber follows **TEMPLATE_VIBER.xlsx**: `Time`, `Account No.`, `Status`, `Remark`, `Remark By`, the `VIBER BLAST SENT - WAITING FOR REPLY` status, and a remark ending with the validated mobile followed by `VIBER SENT - BLASTING`. A missing phone mapping or no valid mobile accounts produces an explanation beside the downloads. No exported campaign files need to be uploaded again. The logs read the original source cells directly, use the selected source columns and header row, and map **Financing/Card No. (`cardnumber`) to Account No.**, ahead of `primary_key` when both are present. Account digits and leading zeros remain text, zero decimal suffixes are removed, accounts are deduplicated by source identity, and each channel is sorted by OB from highest to lowest. Blank financing/card numbers are excluded without substituting primary_key; account-only files without a mapped cardnumber column retain the existing account-column fallback. Campaign exports retain primary_key and the financing/card number in their own columns; the latter is headed Terms. The existing contact checks and scientific-notation rejection apply.

**Remark By / REMARKS BY is fixed to MBURGOS for RECO, GEO, B2 and B4 AUTOSTAT files**, including every channel, CSV, Excel and ZIP. Older saved authors are replaced and the author field is read-only. The AUTOSTAT controls let you leave Time blank. Otherwise, Time uses the current Manila date and time when the logs are prepared and stays fixed on routine reruns. Changing the upload, selected worksheet, source mapping, header row, timestamp option, or CSV encoding automatically rebuilds the logs. Removing the upload clears them. SBC INSURANCE, B2, and B4 files or worksheets are excluded from this standard log; select **B2** or **B4** on the **AUTOSTAT** page for those activity files. The separate AUTOSTAT page remains available for compiling several files and worksheets into one pair of logs.

## AUTOSTAT

Standard **GEO/RECO AUTOSTAT** uses **MM/dd/yyyy** dates and **hh:mm:ss AM/PM** times in the existing `Time` column, for example `11/04/2026 04:30:00 PM`. Midnight is `12:00:00 AM` and noon is `12:00:00 PM`. This applies to automatic logs on GEO & RECO and Standard uploads on AUTOSTAT, including previews, CSVs, individual Excel files, the combined workbook and ZIPs. The current Manila timestamp and blank-date settings are retained, and prepared logs rebuild when the format policy changes. B2/B4 `REMARKS DATE` values retain their existing `MM/DD/YYYY HH:MM:SS` 24-hour format, for example `11/04/2026 16:30:00`.

AUTOSTAT checks account lists for valid email addresses and mobile numbers, then compiles every selected file and sheet into one Email and one Viber activity log using the supplied `TEMPLATE_EMAIL.xlsx` and `TEMPLATE_VIBER.xlsx` layouts. Both layouts are built in; the sample account, email address, and old timestamp are not included. **Excel (.xlsx)** is the default output: individual downloads are **`AUTOSTAT_Email.xlsx`** and **`AUTOSTAT_Viber.xlsx`**, the ZIP contains those same two workbooks. GEO/RECO's **Time column uses Excel Text format**, preserving the timestamp exactly as displayed, including blank timestamps. This applies to individual workbooks, the combined workbook and Excel ZIPs. Account and phone-number columns also use Excel Text formatting to retain their digits. Other headers, names, remarks, authors and activity columns use General formatting; their supplied values are preserved. A combined **`AUTOSTAT.xlsx`** download contains the full logs on **Email** and **Viber** sheets.

1. Open **AUTOSTAT** in the sidebar and upload the `.xlsx` or `.csv` output files generated by the automation. For GEO/RECO, select **Standard** and upload the generated Email and Viber files together to include both channels. No original workbook or endorsement database is needed.
   `SBC INSURANCE` files and files or worksheets containing a separate `B2` or `B4` label are excluded automatically from Standard's channel totals and exports, matching GEO/RECO's automatic logs. Case, spaces, underscores and punctuation are supported. The collapsed **Excluded files** panel lists skipped uploads and worksheets. Use the corresponding B2/B4 upload type for bucket outputs.
2. Source columns are detected automatically. All file and sheet controls are hidden inside one collapsed **Edit source columns** panel. Open it only to change selected sheets, header rows, account columns, or contact columns. Several email or phone columns can be selected. Account numbers must use a separate column from contacts.
3. Open **Log settings** to change the timestamp (default current Asia/Manila time). Select **Leave date and time blank** to leave the `Time` column empty in both Email and Viber files.
4. Logs appear automatically after upload, with **Valid email accounts** and **Valid phone accounts**, counting each exported account once per channel. There is no prepare button. Changing files, sheets, mappings, timestamp settings or output format automatically rebuilds the logs; routine reruns keep the prepared timestamp. When no valid contacts remain, the page explains why and hides downloads.
5. Use the prominent **Download AUTOSTAT_Email.xlsx** and **Download AUTOSTAT_Viber.xlsx** buttons, **Download AUTOSTAT Excel ZIP (.xlsx workbooks)**, or the combined **AUTOSTAT.xlsx (Email + Viber sheets)** download. These download controls are shared with GEO/RECO to keep both pages consistent. If a receiving system requires CSV, explicitly select **Output files → CSV (.csv)** in the sidebar; individual files and the ZIP then use CSV. CSV has no cell types and can be rounded when opened directly in Excel. **Preview** appears directly on the page after upload for Standard, B2 and B4, without an expander.

CSV cannot specify text column types. Opening a CSV directly in Excel can remove leading zeros or round identifiers longer than 15 digits. Excel downloads write identifiers as literal text, without adding apostrophes or formulas, and are generated only when clicked. Format the destination account column as Text before pasting. **AUTOSTAT skips bad database rows and continues preparing valid accounts.** Rows are skipped when the selected account is written in scientific notation, or a selected source cell contains an Excel error or a formula without a saved value. The page shows the number of skipped rows. This applies to GEO/RECO's automatic logs and the Standard and B2/B4 activity uploads. Skipped accounts are never expanded, guessed, or replaced with a different identifier from the row. A source with no valid remaining accounts produces empty activity logs; GEO/RECO explains this without offering stale downloads. Numeric Excel account cells with 16 or more digits still trigger a precision warning; their supplied values are preserved. Missing digits are never guessed. Formatting an already rounded number as text cannot restore it. See [Microsoft's explanation of Excel number precision](https://support.microsoft.com/en-us/excel/keeping-leading-zeros-and-large-numbers).

Email validation uses the same local format checks as the existing workflow. **RECO, GEO, B2 and B4 use the same phone rule for campaigns and AUTOSTAT:** remove common phone formatting, count from the right and keep the **last 10 digits**, accepting the result only when it **starts with 9**. For example, `09171234567`, `+63 (917) 123-4567`, and `9171234567` become `9171234567`. This applies to phone/mobile columns, SMS/Viber remarks, previews, CSVs, Excel workbooks and ZIPs. Short numbers, results beginning with another digit, and text containing letters are rejected. Numeric Excel phones and integral CSV numbers with `.0` or scientific notation are supported. When a selected source cell contains multiple phone contacts, the first valid number is used. Account numbers, card/PN numbers and reference identifiers retain their full digits.

AUTOSTAT Standard uploads automatically select **`cardnumber`** as the source for **`Account No.`** in both logs, taking priority over `primary_key` and other account headers when present. Header matching ignores case, spaces, and punctuation. When `cardnumber` is absent, the existing account-header detection and manual column selection remain available. A blank `cardnumber` value is treated as a missing account; another identifier from the same row is never substituted automatically.

AUTOSTAT removes a decimal suffix made entirely of zeros from whole-number account values: `5156041234567897.0` becomes `5156041234567897`, and `000123.00` becomes `000123`. This uses the original text digits without a floating-point conversion. The cleaned account is used consistently in previews, both channel logs, the ZIP, and the combined Excel download, including account deduplication. Alphanumeric accounts and nonzero decimal parts are preserved. Scientific account notation stops preparation because expanding an abbreviated value would not restore missing digits. Excel account cells remain **Text**, since Number format with zero decimal places can still replace digits beyond Excel's 15-digit precision limit with zeros.

AUTOSTAT keeps the first valid email and first valid phone per account. When `index_one_uid`, `index_one_id`, `indexoneuid`, or `Old I.C.` is present, its value distinguishes records that share the same card number; different source IDs are retained. Rows with the same account number and source ID are deduplicated independently for Email and Viber across selected rows, sheets, and files. Without a source ID, deduplication uses the account number alone. `Account No.` still comes from the selected account column, with `cardnumber` preferred. Matching trims surrounding spaces and ignores letter case while preserving leading zeros and punctuation. Multiple contacts in one cell can be separated by commas, semicolons, pipes, or line breaks; the first valid contact in the selected column order is kept for each channel. Missing account numbers are excluded. An account with valid email and phone details appears in both logs; an account with neither appears in neither. Source data is not changed.

All selected sources contribute to the same two files. After deduplication, each channel is sorted by **OB, highest to lowest**, across all uploaded files and selected sheets. OB is detected from `OB` or `OB (Masterlist)` headers, ignoring case and punctuation. Numeric amounts and comma-formatted amounts are compared numerically. Equal amounts retain upload, sheet, and row order; missing or invalid amounts go last. Sources without OB retain their relative order at the bottom. This order applies to previews, CSVs, the ZIP, and the Excel download. BEL, CARDS, and other accounts are compiled together by channel. Duplicate filenames do not create additional output files. If a channel has no valid contacts, its file contains headers only. The Email output keeps all 11 supplied headers, including the extra reference header at the end; unused fields stay blank. The Viber output keeps its five headers. The Email remark formula is rendered as text with the validated address; the Viber `NUMBER` placeholder is replaced with the normalized phone. Email uses `EMAIL BLAST SENT - WAITING FOR REPLY`; Viber uses `VIBER BLAST SENT - WAITING FOR REPLY`. Remark By is always MBURGOS; Time comes from the page settings.

Preparing these logs does not send emails or Viber messages. Source files are never modified. Changing source files, sheets, columns, header rows, timestamp settings, or CSV encoding automatically rebuilds the prepared result from the new inputs.

### B2 & B4 uploads in AUTOSTAT

Select **Upload type → B2 & B4** and upload the generated CARDS and BEL files from either or both buckets together. Download the **Email** and **Viber** templates separately. Each file combines the eligible rows from both buckets in its channel’s layout. **More downloads** contains the SMS template, the combined Excel workbook, and the ZIP. Choose CSV in the sidebar when required for system upload.

B2 & B4 maps source **`primary_key`** to Email **`Account No.`** and SMS/Viber **`Account number`**, even when `cardnumber` is also present. GEO and RECO use Financing/Card No. instead. This mapping applies to previews, CSVs, Excel files, ZIPs, and account deduplication uses the same identifier. Blank primary keys are excluded without substituting another identifier. Header matching ignores case, spaces and punctuation. When a source has no `primary_key` header, the existing account-column detection and manual selection remain available for account-only files and the supplied activity layouts.

B2/B4 AUTOSTAT CSV downloads and CSV ZIPs protect their account and mobile columns with the same leading tab as campaign CSVs, preserving full digits and leading zeros when opened and resaved in Excel. Excel downloads use literal Text cells, and previews show the original account values.

The built-in layouts copy the headers, status codes and remark formats from **BUCKET 2 EMAIL AS 10212026.xlsx**, **FOR AS SMS BLASTING 10212026.xlsx**, and **FOR AS VIBER BLASTING 10212026.xlsx**. Email has `Name`, `Account No.`, `STATUS CODE`, `REMARKS`, `REMARKS BY`, `REMARKS DATE`, `Email`, and `Collector`. SMS and Viber have `Account number`, `Name`, `STATUS CODE`, `REMARKS`, `REMARKS BY`, `REMARKS DATE`, and `Mobile Number`; the unused trailing blank column in the Viber sample is omitted.

Email remarks use `<email> | EMAIL SENT | <collector>`. SMS remarks use `<mobile> |  SMS SENT` (including the template's two spaces), and Viber remarks use `<mobile> | VIBER SENT`. Status codes are respectively `EMAIL BLAST SENT - WAITING FOR REPLY`, `SMS BLAST SENT - WAITING FOR REPLY`, and `VIBER BLAST SENT - WAITING FOR REPLY`. Mobile numbers use the rightmost ten-digit format (`9171234567`) in both the Mobile Number column and remarks; both phone channels use the first valid mobile per account.

**Remarks By** is fixed to `MBURGOS` for B2 and B4, matching RECO and GEO. Source/template authors and older saved preferences cannot override it. For both B2 and B4, **REMARKS DATE** uses the current Manila timestamp in `MM/DD/YYYY HH:MM:SS` format with a 24-hour clock, for example `10/30/2026 16:02:03`. This applies to Email, SMS and Viber CSVs, Excel files, ZIPs. Log settings also support a fixed timestamp or blank dates. Names come from the current upload. **CHCode supplies the collector agent code**, copied into the Email output's **Collector** column and email remarks, ahead of any Collector column in the source. Legacy files still use Terms for the collector code; Collector, Collectory or Collector Code remain fallbacks. In renamed campaign files, Terms contains the financing/card number and is never used as the collector code. Header matching ignores case, spaces and punctuation. Optional column overrides are available under **Edit source columns**. Missing values stay blank; **Default collector** supplies a fallback when desired. Historical dates, customer rows, and collectors from the sample workbooks are never inserted into new uploads. This mapping applies to the campaign files generated by NEGATIVE B2 & B4 and uploaded to AUTOSTAT.

B2 & B4 uses the same contact validation, account text preservation, scientific-notation rejection, identity-based deduplication and descending OB order as Standard. Each valid email produces an Email row and each valid phone produces an SMS and a Viber row. Changing or replacing a file rebuilds the logs. Removing the uploads clears the prepared logs.

## NEGATIVE B2 & B4: match account lists with the SBC database

Open **NEGATIVE B2 & B4** and upload the full SBC database and the DataGrid account list. The page selects the full `SBC` sheet by its required headers. DataGrid defines the account population; database accounts absent from DataGrid are excluded.

B2 matching runs only on its dedicated page. Daily filenames can change because matching uses source columns and file contents. The B2 and B4 CARDS and BEL exports use a 16-column layout with `email`, `primary_key`, `index_one_uid`, `Terms`, `FullName`, `phone`, `OB`, `Monthly`, `CHCode`, `doclass`, `Level`, `Promo`, `EndoDate`, `AREA`, `ChristmasAmnesty`, `NewEndo`. Sample rows from the template are never included.

Upload the latest database and account list; downloads are prepared automatically. Use the CARDS/BEL download buttons or the ZIP when both files have rows. There is no separate prepare step. **B2/B4 options** contains the automatically selected worksheet and header controls and stays collapsed. **B2/B4 details** displays the summary, matching report and preview directly on the page after upload. Prepare activity logs on the AUTOSTAT page. Replacing either upload automatically rebuilds the downloads from the new contents, including when the filename is unchanged. The app uses the database you upload; it does not synchronize a changing database on your computer automatically.

`NEGATIVE B2 - BP.xlsx` and `NEGATIVE B2 - CARDS AND BEL.xlsx` are DataGrid account lists. Choose the list you want to process and pair it with the `sbc cards-bel database as of ...xlsx` contact database, selecting its full **SBC** sheet rather than **SBC Lite** or **SBC BEL Lite**. B2 recognizes reversed uploads from their columns and assigns the database and account-list roles automatically. If both uploads are account lists, it requests the missing database before matching; an account list is never treated as the contact database.

DataGrid `Account No.` matches database `Account Key`, and `Financing/Card No.` matches database `Contract Number`. Both identifiers must identify the same record when both are supplied. Matching retains leading zeros and uses exact identifiers after trimming spaces and ignoring letter case. Unmatched, conflicting, ambiguous, and missing identifiers appear in the matching report. Matching never uses customer names. Only database Bucket Code `2` / `B2` qualifies; other or missing buckets are excluded. Product Category Code `BEL` creates **`NEGATIVE B2 - BEL.csv`**; supported card categories such as `MC` create **`NEGATIVE B2 - CARDS.csv`**. `primary_key` retains Account Key and `Terms` retains Contract Number.

The first valid email and first valid mobile come from the matched database record. **Email (1)** (or **Email (01)**) supplies the preferred email and **Mobile 1** supplies the preferred phone, regardless of their positions in the worksheet. When both email spellings exist, Email (1) is checked first. Other recognized Email/Phone, Mobile, Cellphone, Home Phone, and Business Phone fields are checked in source order when the preferred value is missing or invalid, or the preferred header is absent. Duplicate preferred headers block preparation so the selected column is unambiguous. Header matching ignores case, spaces and punctuation. Numbers must normalize to ten digits starting with 9. Errors or uncached formulas in contact cells count as invalid contacts, allowing other contact fields to be checked. Matching/classification cell errors must be corrected. Duplicate DataGrid accounts are excluded. Each exported account has **one row**, with both contacts in `email` and `phone`; an account with only one valid contact is still included. Accounts without valid contacts produce no row.

DataGrid Old I.C. supplies `index_one_uid`. Database Name, Total Outstanding, Assignment Date, and Area supply `FullName`, `OB`, `EndoDate`, and `AREA`; recognized DataGrid fields supply these when database values are missing. `Promo` is CARDS or BEL and `doclass` is SBC CARDS B2 or SBC BEL B2. **Monthly contains the assigned agent name and CHCode contains the matching agent code**, using the even assignment below. Level, ChristmasAmnesty, and NewEndo are copied only when explicitly present; other unavailable fields stay blank. Dates use ISO text. B2 blasting exports have no activity statuses, remarks, author, or log timestamp; the AUTOSTAT page's B2 mode prepares activity logs from those exports.

Review matching and contact counts, preview either group, and download the CSVs or their ZIP. B2 names are configurable in `AUTOSTAT_B2_FILENAMES` in `export_config.py`.

B2 and B4 campaign CSV downloads, including every file in their ZIPs, use the same Excel protection as GEO/RECO: a leading tab keeps `primary_key`, `cardnumber`, and phone values as text when Excel opens and resaves the CSV. `index_one_uid` values have no added tab, space, or other prefix. This preserves leading zeros and account digits beyond Excel's numeric precision limit in the protected columns. Previews retain the original values, and AUTOSTAT removes the surrounding tab when reading identifiers and contacts. Generate fresh downloads from the original source workbooks; this cannot recover digits already changed by Excel in older CSVs.

### B4 matching on the NEGATIVE B2 & B4 page

**SPM ENDORSEMENT B4 can be used as the B4 database.** Upload it in **1. SPM endorsement / B4 database**. Select **Use all B4 accounts from this database** to generate CARDS and BEL files directly, without an account-list upload. Only bucket 4 accounts with both account identifiers and a valid primary email or Mobile 1 are exported; ambiguous matches and unsupported products are excluded. Leave the option unchecked to restrict exports to the existing B4 account list. Replacing the endorsement or changing this option rebuilds the downloads.

The endorsement supplies Account Key, Contract Number, Name, Total Outstanding, Assignment Date and contacts. Its **chcode supplies index_one_uid**, ahead of an account-list Old I.C.; a blank reference can fall back to the account list when supplied. This endorsement reference is separate from the output **CHCode**, which retains the assigned collector agent code. Account numbers and reference digits retain their text values and leading zeros. Agent availability and OB ordering apply to the 16-column campaign output.

The **NEGATIVE B4** section uses the same matching rules with independent uploads and results. Upload **NEGATIVE B4 DATABASE.xlsx** as the **B4 contact database** and **NEGATIVE B4 DB.xlsx** as the **B4 account list**. For B2, use **NEGATIVE B2 DATABASE.xlsx** as its contact database. The supplied B2 database uses the full **SBC** sheet; the supplied B4 database uses **Sheet1**. Both use header row 1 and contain **Email (01)** and **Mobile 1**. Daily filenames may change. Account No. matches Account Key; Financing/Card No. matches Contract Number, with both required to agree when both are supplied. Only database Bucket Code `4` / `B4` qualifies for B4. Other buckets, missing identifiers, ambiguous matches and duplicates are excluded and reported.

The contact database must contain the accounts from the selected bucket. A workbook called a full SBC database can still contain only B2 accounts, with no B4 accounts or matching identifiers. In that case the page explains the database mismatch instead of offering empty files. A database with the right bucket but unrelated account numbers produces a separate account-mismatch message. Matching rules are retained; contacts and account numbers are never invented to fill an empty result. When only one CARDS/BEL file has rows, only that file is offered for download.

B4 selects **Email (1) → email** (or **Email (01)** when that spelling is used) and **Mobile 1 → phone**, regardless of column position. Both contact headers must be unambiguous. Older databases without Mobile 1 can use **Phone (01)**. Invalid or blank values in the selected columns stay blank; other contact values are not substituted. The existing email validation and mobile normalization apply. Accounts without a valid selected contact are excluded. Outputs are **NEGATIVE B4 - CARDS.csv** and **NEGATIVE B4 - BEL.csv**, using the same 16-column template with `primary_key` from Account Key, `Terms` from Contract Number, and `doclass` set to SBC CARDS B4 or SBC BEL B4. B4 filenames are configurable in `AUTOSTAT_B4_FILENAMES`.

For **both B2 and B4**, each CARDS/BEL output is automatically sorted by **OB, highest to lowest**, then divided evenly among the available agents below. Open **B2 agent availability** or **B4 agent availability** to check Absent beside unavailable agents for the current Manila date. With both selected, Almera receives the first account, then Kyarill; with one selected, that agent receives all exported accounts. Numeric and comma-formatted amounts are compared numerically; equal amounts keep account-list order, and blank or invalid amounts go last. Previews, individual CSVs and ZIPs share this order. Assignment happens after matching, deduplication and contact exclusions, so selected agents' counts differ by at most one. Names and codes stay paired, and each group's split starts independently. The summary shows each configured agent's account count, including zero for an unavailable agent.

| Monthly | CHCode |
| --- | --- |
| Almera Ranceli | AMRANCELI |
| Kyarill Palima | KPALIMA |

The agent pairs are configured in `COLLECTION_AGENTS` in `export_config.py`. Feeding a B2 blasting file into B2 AutoStat copies CHCode into Collector and the email remarks. **Clear all files** clears B2 and B4 matching uploads, results and source selections together.

Some Excel exports incorrectly save their worksheet range as `A1:C1` despite containing more columns and thousands of rows. Both readers now use the actual worksheet cells, recovering these hidden headers and data without modifying the original files.

## Deploy on Streamlit Community Cloud

1. Sign in at [share.streamlit.io](https://share.streamlit.io/) with the GitHub account that can access the repository.
2. Click **Create app** and select the existing GitHub repository:
   - Repository: `Michael081503/BlastingAutomation`
   - Branch: `main`
   - Main file path: `app.py`
3. In **Advanced settings**, select **Python 3.13**, the version used for local testing.
4. Click **Deploy**.

See Streamlit's [official deployment instructions](https://docs.streamlit.io/deploy/streamlit-community-cloud/deploy-your-app/deploy). The pinned dependencies in `requirements.txt` install automatically. No secrets, API keys, or database setup are needed for this app.

Upload the source workbook and template in the deployed app. Input workbooks, generated files, environment files, and Streamlit secrets are excluded from Git; the repository contains the application code and tests.

Startup checks required module interfaces in dependency order and serializes refreshes across browser sessions. It retries up to three times when Python import machinery loses an application module during a cache change, while preserving ordinary application errors. The startup helper is no longer forcibly reloaded on every page rerun. This addresses intermittent startup crashes such as `KeyError: 'agent_availability_page'`.

The hosted configuration sets `server.fileWatcherType = "none"` to prevent background file watchers from deleting modules during imports. **After deploying this update, choose Manage app > ... > Reboot app once**, then refresh the browser. Future code/configuration updates require an app restart; uploads, settings and normal page interactions still rebuild outputs as before. For local code editing with automatic file watching, run `python -m streamlit run app.py --server.fileWatcherType=auto`. See Streamlit's [reboot instructions](https://docs.streamlit.io/deploy/streamlit-community-cloud/manage-your-app/reboot-your-app).

Use individual file downloads or the ZIP download to save files to your computer, then extract the ZIP. The website has no server-folder save controls.

## Use

1. Open **GEO & RECO workbooks** in the sidebar and upload your source `.xlsx` workbook. The app detects the header row, selects **NEGATIVE** when present, and prepares the output files automatically using the built-in 16-column template.
2. Click **Download RECO CSV ZIP (.csv files)** or **Download GEO CSV ZIP (.csv files)** directly below the upload. No separate prepare button is needed. ZIP filenames end in **_CSV.zip** or **_Excel.zip** to identify their contents.

Custom template uploads (`.xlsx` or `.csv`) and grouping controls remain directly on the page, without explanatory paragraphs or extra headings. **Source sheet** appears on the main page. **Header rows** and **Source columns** are in the sidebar for adjustments to the detected choices. GEO agent availability and the RECO agent cycle appear directly on the main page, above the template controls; the RECO section stays visible without opening a dropdown. RECO groups by Christmas Amnesty, product and level; GEO groups by Area, Christmas Amnesty and product. When grouping columns are absent, the app uses **All accounts in one group**. Every group produces Email and Viber files, and each worksheet remembers its output mode.

Fresh endorsement workbooks with **Assignment Scheme** are also accepted on **GEO & RECO**, using the same 16-column RECO template. `Recovery (L1 Unsecured)` supplies **Level 1** and `Recovery (L6 Unsecured)` supplies **Level 6**; unknown or conflicting placements remain in the review groups. **Account Code** maps to `primary_key`, **Card Number/ Short PN** to `Terms`, **Customer Name** to `FullName`, **Assignment Date** to `EndoDate`, **EMAIL ADD** to `email`, and **PHONE 1** to `phone`. MC becomes CARDS. Choose **Separate RECO placement groups** to use the existing L1/L6/BEL/LOANS filenames and doclass values. A missing Christmas Amnesty column stays blank and does not prevent placement grouping. Automatic AUTOSTAT uses the mapped card/PN column.

**CMS agent lookup** uses the selected worksheet's **CMS Taggings** column. If the worksheet has no **CMS Taggings** column, it uses **CMS**. Each unique CMS code or agent code in the roster fills `Monthly` with the full agent name and `CHCode` with the agent code. A blank, unknown, or shared code leaves both fields blank and keeps the account in the export. The app flags rows with unknown or shared codes. Numeric CMS IDs can be resolved by setting the private runtime variable `BLASTING_NEW_ENDO_CMS_ALIASES` to a JSON object mapping CMS IDs to agent codes.

**Legacy source agent codes** come from **TAG TO**, **CMS TAGGING** or **TAGGING**, with **TAG TO** taking priority among those headers. The saved NEW ENDO roster in `export_config.py` converts known agent names to their codes in `CHCode` in previews, CSVs, Excel files and ZIPs. Names can use surname-first or given-name-first order. Matching ignores capitalization, spacing, punctuation, and accents. Existing source codes pass through. Blank tags and roster entries without a code export as blank `CHCode`. Legacy tagged files use source assignments and leave `Monthly` and `NewEndo` blank. Files without a tagging column use the existing agent assignments. For GEO reallocation, **ACCOUNT NUMBER / LONG PN #** supplies `primary_key`, **CARD NUMBER / SHORT PN #** supplies `Terms`, and **Region** supplies `AREA`. **Separate Mindanao and R3 groups** separates accounts with populated GEO areas using the existing GEO filenames and Area-based doclass, even when Christmas Amnesty is absent. Summary worksheets are ignored when the account worksheet is selected automatically.

**NEW ENDO reference output:** source-tagged accounts whose selected worksheet has no populated Area/Region values use **Separate NEW ENDO placement groups**, including workbooks with an empty Region column. This produces one file per placement with **both email and phone retained on each account row**. CARDS Level 6 produces **NEW ENDO L6.csv** with `doclass` **SBC Cards L6**; Level 1 produces **NEW ENDO L1.csv**, BEL produces **NEW ENDO PL.csv**, other loan products use **NEW ENDO LOANS - PL.csv**, and CARDS with an unknown placement stay in a review file. The built-in output follows the supplied 16-column layout and sorts OB highest first. CSV EndoDate uses **dd/MM/yyyy H:mm**, such as `13/11/2026 0:00`. Account/card identifiers retain protective tabs, while phone stays in its normalized ten-digit form without a tab. Blank template fields remain blank. Excel copies keep native dates and exact text identifiers; ZIP and individual downloads use the same account data. Filenames are editable in `NEW_ENDO_OUTPUT_FILENAMES` in `export_config.py`.

Password-protected source uploads show a masked **Workbook password** field. Enter the opening password to prepare campaign files and AUTOSTAT directly from the original encrypted workbook. Decryption happens in memory; the original file is not changed. **Clear all files** also removes the password from the current session.

**Output files** in the sidebar defaults to **CSV (.csv)** for both GEO and RECO; choose **Excel (.xlsx)** for workbook copies. Individual downloads and ZIP contents follow this setting. GEO and RECO Email files label the source ID `index_one_uid`. Account-number protection is always on for CSV: nonempty `primary_key`, `cardnumber` and `phone` receive a leading tab so Excel preserves their digits through open/save cycles. Source IDs, amounts and other columns have no added prefix. **CSV file type** defaults to Windows-1252 without a UTF-8 marker; choose **CSV UTF-8 (Comma delimited)** for other characters.

Changes to uploads, filenames, sheets, header rows, mappings, agent order, format, grouping or filename configuration automatically rebuild the download. Routine reruns reuse the prepared result. Errors hide campaign downloads until valid inputs are supplied. Filenames from `export_config.py` apply to individual downloads, ZIP contents and previews, with `.xlsx` or `.csv` matching the selected format.

**Results** displays validation counts, group summaries, individual downloads and the selected export's preview directly on the page as soon as the uploaded workbook is prepared. B2/B4 matching details and previews also appear automatically after their uploads are prepared. No preview dropdown panel needs to be opened. AUTOSTAT activity-log downloads appear from the same source without another upload.

After downloading the ZIP, right-click it and choose **Extract All**, then open the CSV files or Excel workbooks from the extracted folder. Account-number protection is automatic for GEO/RECO CSV downloads. Opening files directly inside the ZIP can make Excel show a read-only temporary copy and ask you to save another file. Individual downloads can also be opened from their saved location. The app does not set read-only permissions or protect the exported files. See Microsoft's [ZIP extraction instructions](https://support.microsoft.com/en-us/windows/experience/storage-filemanagement/zip-and-unzip-files).

## Email and Viber files

Every nonempty group creates two files in the selected format using the same template and the campaign headers:

- **Valid email only:** included in `_Email` only.
- **Phone only:** included in `_Viber` only.
- **Valid email and phone:** included in both files.
- **Invalid email and phone:** included in `_Viber` only.
- **No valid email and no phone:** excluded from both files.

The **email and phone headers remain in both files**. In `_Email` files, the `phone` column is blank; in `_Viber` files, the `email` column is blank. All other mapped values remain intact. Source rows are not changed, and their order is retained within each file.

For example, the base name `CS AMNESTY NEGA CARDS - L1` produces:

```text
CS AMNESTY NEGA CARDS - L1_Email.csv
CS AMNESTY NEGA CARDS - L1_Viber.csv
```

If a group has accounts but one channel has no matching accounts, that channel's file still contains the template headers with no account data. A group with no accounts produces no files. This behavior applies to qualified, blank, review, and other-sheet exports, including individual downloads and ZIP downloads.

The app shows account counts separately from Email and Viber row counts. Accounts with both contact details contribute a row to each channel, so adding the channel counts may exceed the number of included source accounts.

### Email validation

Email addresses are checked automatically before export using `email-validator`. Leading and trailing whitespace is trimmed, and valid addresses are normalized. Internal spaces, consecutive dots, dots at the start or end of the local part, missing `@` signs, incomplete domains, and other invalid formats are removed from Email exports. Valid dots and plus tags are retained; the app does not guess corrections to malformed addresses.

Every nonempty source account is checked, including accounts later excluded for having no valid contact details. The app displays **Accounts checked for email**, **Valid email formats**, **Invalid emails removed**, and **Missing emails**. The three email-status counts add up to the accounts checked; entirely empty rows are counted separately.

An account with an invalid email still goes into its Viber file when it has a valid ten-digit mobile number. Without a valid phone number, the account is excluded from both files. Invalid-address counts include accounts excluded entirely. Blank email cells are counted as missing, not invalid. This applies to GEO groups, standard NEGATIVE groups, and single-group CSV exports with either template format, ZIP downloads. Source workbooks are never changed.

Validation runs locally without DNS queries, sending messages, or contacting mail servers. It checks the address format, not whether the individual mailbox exists or whether a message will be delivered. A well-formed address may still bounce.

## Worksheet separation

### RECO doclass by filename

RECO fills `doclass` from the generated output filename:

| Filename label | doclass |
| --- | --- |
| L1 | SBC Cards L1 |
| L6 | SBC Cards L6 |
| PL | PL Recovery |

Matching ignores capitalization and checks whole labels in L1, L6, PL order. Both Email and Viber receive the same class. This also applies to renamed outputs, previews, CSV and Excel downloads, ZIPs and RECO's all-accounts mode. The mapping is configurable in `RECO_DOCLASS_BY_FILENAME` in `export_config.py`. Filenames without these labels leave `doclass` blank. A missing `doclass` template column is appended automatically. GEO continues to use its Area-based class, and B2/B4 retain their bucket classes.

### Daily RECO agent cycle

**Daily availability:** check **Absent** beside an agent's name to exclude them from assignments for that date. Leave the checkbox unchecked when they are present. The names and checkboxes use native Streamlit controls and appear directly in the page. For RECO this is in the always-visible **RECO agent cycle** section; for GEO it is in **GEO agent assignment** on the main page. The remaining agents share accounts evenly in the existing order, starting with the highest OB. RECO's saved rotation stays intact and GEO keeps its fixed order. Names and codes stay paired in every channel. Availability is shared between GEO and RECO for the same date, and separately between B2 and B4. Changing it automatically rebuilds prepared campaigns. When all agents are marked absent, campaign downloads are blocked. Selections survive **Clear all files** and new sessions, and each new date defaults to all agents available. The settings are saved separately in `settings/agent_availability.json`, excluded from Git. AUTOSTAT continues to read collector codes from the campaign files you upload; prepare fresh campaigns after changing availability.

The **RECO agent cycle** section shows the assignment date, agent names for `Monthly`, codes for `Terms`, and the upcoming three-day order. The date, names, Absent checkboxes and order buttons appear immediately below the source upload box, before downloads and the template controls, both before uploading files and with a RECO upload. The section uses a plain heading without a boxed header or expander arrow. The upcoming schedule is available in the collapsed **Upcoming assignments** panel. If the running app still shows a collapsible RECO agent cycle header, restart it to load the updated code. GEO uses the same three agents in a fixed order without daily rotation. Starting **30 October 2026**, the saved default order is:

| Monthly | CHCode |
| --- | --- |
| Andrea Mamaril | APMAMARIL |
| Rosalie Vinoya | ROSVINOYA |
| Jenayrine Bataller | JBATALLER |

The first agent moves to the end each calendar day in **Asia/Manila**: 30 October starts with APMAMARIL, 31 October with ROSVINOYA, and 1 November with JBATALLER, then the cycle repeats. The assignment date defaults to the current Manila date each day; select another date to preview or generate its assignments.

In the **RECO agent cycle** panel, each row shows the agent name, code, an **Absent** checkbox, and up/down buttons. Use the arrows to change their order. The new order saves automatically for the selected assignment date: the top agent receives the first account, then the second and third agents follow. Changes save automatically; a save error blocks prepared downloads until the order is saved successfully. Daily rotation continues from this order, and names and codes stay paired. The cycle start date is preserved even when reordering a different day's assignments. Changing the order automatically rebuilds the prepared RECO downloads.

Open **Change RECO agent cycle** in the sidebar for the start date and the alternative position selectors, then click **Save agent cycle** to apply those settings. Each agent must appear exactly once. The saved RECO cycle survives **Clear all files** and new browser sessions. Existing saved settings remain in `settings/geo_reco_agent_cycle.json` on the app's computer/server, separately from Git; back up this file when moving or replacing the server's storage. The defaults remain in `export_config.py`.

Each separated RECO product/status/level group distributes distinct accounts evenly across the day's order after sorting by OB, highest first. Counts differ by at most one account per agent. Email and Viber retain the same agent for the same account, and duplicate source rows within a group keep the assignment. Individual channel counts can differ because some accounts have only one contact method. This also applies to RECO's all-accounts mode, previews, CSVs, Excel files, ZIPs. Changing the date or saved order clears previous RECO campaign downloads. Missing `Monthly` or `Terms` headers are appended to RECO templates. GEO downloads do not depend on RECO cycle settings. B2/B4 retain their separate two-agent assignments.

GEO follows **Andrea Mamaril / APMAMARIL**, then **Rosalie Vinoya / ROSVINOYA**, then **Jenayrine Bataller / JBATALLER**, skipping agents marked unavailable for the current Manila date. It repeats this fixed order across distinct accounts after sorting each group by OB, highest first. Counts differ by at most one account per available agent, with extra accounts assigned from the start of the selected order. Each Area/product/status group starts independently; all-accounts mode uses the same order for its single group. Assignment happens after contact exclusions, and duplicate rows within a group keep their assignment. Email and Viber retain the same agent for each account. Names fill `Monthly` and codes fill `Terms` in previews, CSV, Excel and ZIP downloads. Missing Monthly/Terms headers are appended to custom templates. **GEO agent assignment** on the main page displays the available order. `GEO_AGENTS` shares the roster in `GEO_RECO_AGENTS` in `export_config.py`. RECO's rotation does not change GEO's order.

**GEO and RECO normalize Product first:** `MC` becomes `CARDS` before any Area, Christmas Amnesty, product, level, or Email/Viber split. Matching ignores capitalization and surrounding spaces, so `mc` and ` MC ` also become `CARDS`. These accounts follow the existing CARDS destination rules, and the exported Product value is `CARDS` in previews, CSVs, Excel files and ZIPs, including all-accounts mode. Other products retain their values. Original uploaded workbooks are unchanged.

The following grouping rules apply only to the uploaded workbook's **selected worksheet**. Choose it using **Source sheet** on GEO & RECO. An empty selection produces no account files and never pulls accounts from another worksheet. NEGATIVE keeps the configured group filenames; other sheets add their sheet name as a filename prefix.

| Christmas Amnesty | Product | Level | Base filename |
| --- | --- | --- | --- |
| QUALIFIED | CARDS | Level 1 | CS AMNESTY NEGA CARDS - L1 |
| QUALIFIED | CARDS | Level 6 | CS AMNESTY NEGA CARDS - L6 |
| QUALIFIED | BEL | All levels | CS AMNESTY NEGA BEL - PL |
| Blank / not qualified | CARDS | Level 1 | NEGATIVE_BLANK_CARDS_LEVEL_1 |
| Blank / not qualified | CARDS | Level 6 | NEGATIVE_BLANK_CARDS_LEVEL_6 |
| Blank / not qualified | BEL | All levels | NEGATIVE_BLANK_BEL |
| Blank / not qualified | Other than CARDS and BEL | All levels | NEGATIVE_BLANK_OTHER_PRODUCTS |

The template's `ChristmasAmnesty` column contains `QUALIFIED` when the source is qualified; otherwise it is blank. Matching ignores case and surrounding whitespace. `LEVEL 1` and `Level 1` belong to the same group. BEL includes every level.

Accounts are removed when **there is no valid `debtor_email` and `phone_1` has no valid mobile number**. An account with a valid email or a valid ten-digit phone number is kept in its matching channel file(s). Whitespace-only cells count as empty. This condition applies to all qualified and blank groups within the selected sheet. The app displays the number of accounts removed separately from entirely empty rows and the number of invalid emails removed.

Empty groups produce no file. Qualified rows outside the product/level rules and blank-status CARDS at levels other than 1 or 6 are put in separate, clearly identified review groups with Email/Viber files. They are never mixed into the other-products group. Every account with at least one contact field is assigned to exactly one group, then routed to its matching channel(s).

Before email validation, the sample dated October 26, 2026 had qualified group counts of **8**, **4,277**, and **131**, and blank group counts of **3,066**, **2,155**, **121**, and **4,059**. It included **13,817** source accounts after removing **541** without either contact field, with **12,414 Email rows** and **13,489 Viber rows**. Validation can reduce Email counts and remove accounts with an invalid email and no phone; prepare the sample again to see its current counts.

## GEO Area separation

**CSV is the default for GEO and RECO. Account-number protection is always on** for individual downloads and **CSV ZIP (.csv files)**, in both grouped and all-accounts modes. The protection adds one leading tab inside nonempty `primary_key`, `cardnumber` and `phone` fields. It preserves the supplied digits and leading zeros in these columns without formulas or apostrophes through normal Excel open/save/close cycles. Email exports use `index_one_uid` for the source ID. Source ID values have no added tab, space, or other prefix, and Excel downloads retain them as literal Text cells. AUTOSTAT strips the surrounding whitespace and uses Financing/Card No. for its account number as before. Blank identifiers stay blank. Old sessions that disabled protection can no longer generate unprotected downloads, and older prepared results are cleared. Original source records and the internal plain CSV bytes are retained.

The tab is part of the CSV field value and must be kept when editing. CSV cannot lock cell types: manually removing the prefix, converting account columns to numbers or using an importer that discards the prefix can allow leading zeros or long-number precision to be lost. See [Microsoft's instructions for retaining leading zeros and large numbers](https://support.microsoft.com/en-us/excel/keeping-leading-zeros-and-large-numbers). No export can recover account digits already missing from the source.

Optional **Excel (.xlsx)** copies keep only identifier/phone columns as Text. Numeric balances and levels retain their source number types, dates remain Excel dates, and names, email addresses, labels and headers use General formatting. Extra template columns stay blank. The individual button downloads the selected file; ZIPs use the same format choice.

GEO, RECO, B2 and B4 automatically sort their output files by **OB, highest to lowest**. GEO and RECO apply this to every Email and Viber file, including review groups and all-accounts mode; B2 and B4 apply it independently to CARDS and BEL. Equal amounts keep source order; blank or invalid amounts go last. Previews, CSV and Excel downloads, ZIPs all use the same order. Source values are preserved.

Both GEO and RECO show filenames matching the selected format. Changing format clears previous results; prepare fresh downloads. An older session that inherited the previous Excel default switches back to CSV once, after which explicit format choices are retained. **Clear all files** keeps the chosen format; CSV account protection remains automatic.

For GEO workbooks, the app detects the **Area** source column and defaults to **Separate Area and Christmas Amnesty groups**. `Mindanao` and `Region 3` / `R3` form separate groups, ignoring case, spacing, and punctuation. Each Area uses these five main groups, combining **all levels** within each product:

| Christmas Amnesty | Product |
| --- | --- |
| QUALIFIED | CARDS |
| QUALIFIED | BEL |
| Blank / not qualified | CARDS |
| Blank / not qualified | BEL |
| Any status for CSL/PL/SLA; blank / not qualified for other loan products | LOANS |

Every nonempty group then produces Email and Viber CSV files, so five populated groups in each Area produce **20 files**. **CSL, PL and SLA always go directly to the area's existing LOANS files:** `GEO NEGA LOANS - MINDANAO_Email/Viber.csv` or `GEO NEGA LOANS - R3_Email/Viber.csv`. This routing takes priority over Christmas Amnesty grouping, including QUALIFIED accounts. The Product and ChristmasAmnesty columns retain each account's source values. Level values are retained and do not affect GEO grouping. Unrecognized qualified products, and other or missing Area values, are kept in clearly named review files when present. RECO retains its existing grouping rules.

The GEO source headers `email`, `old_ic`, `account`, `card_no`, `assign_date`, `placement`, `Product`, `OB (MASTERLIST}`, and `Phone 1` are accepted. `assign_date` supplies `EndoDate`; `placement` supplies `Level`. The source Area is copied into `AREA`, preserving `Region 3` as the source value even though its group is named R3. The `doclass` template column is filled automatically with **`SBC GEO Mindanao`** for Mindanao accounts and **`SBC GEO R3`** for Region 3 / R3 accounts, ignoring capitalization, spacing, and punctuation in Area. This applies to both Email and Viber files, previews, ZIPs, and the all-accounts mode. Other or missing Areas leave `doclass` blank. Area is optional for existing workbooks. GEO grouped exports require an AREA template header; the built-in 16-column template already includes AREA and doclass.

GEO grouping reads **the selected sheet only**, with that sheet's Area column determining GEO routing. Other worksheets are ignored even if they contain an Area column. The source workbook filename and selected worksheet appear above the downloads.

Edit the GEO filenames directly in `GEO_OUTPUT_FILENAMES` at the top of [export_config.py](export_config.py). Mindanao and R3 each have five entries, followed by the review filenames. Each quoted value is the full base name for that Area and group. The app appends `_Email` or `_Viber` and `.csv`. For example, `CS AMNESTY GEO CARDS_MINDANAO` produces `CS AMNESTY GEO CARDS_MINDANAO_Email.csv` and `CS AMNESTY GEO CARDS_MINDANAO_Viber.csv`. Change the ZIP name in `GEO_ZIP_FILENAME`.

## Edit filenames

Open **[export_config.py](export_config.py)** and edit the quoted filenames on the right. For GEO, the entries are listed separately for Mindanao and R3, for example:

```python
"mindanao_qualified_cards": "CS AMNESTY GEO CARDS_MINDANAO",
"r3_qualified_cards": "CS AMNESTY GEO CARDS_R3",
```

The standard NEGATIVE filenames are in the same file:

```python
OUTPUT_FILENAMES = {
    "qualified_cards_level_1": "CS AMNESTY NEGA CARDS - L1",
    "qualified_cards_level_6": "CS AMNESTY NEGA CARDS - L6",
    "qualified_bel": "CS AMNESTY NEGA BEL - PL",
    "blank_cards_level_1": "NEGATIVE_BLANK_CARDS_LEVEL_1",
    "blank_cards_level_6": "NEGATIVE_BLANK_CARDS_LEVEL_6",
    "blank_bel": "NEGATIVE_BLANK_BEL",
    "blank_other_products": "NEGATIVE_BLANK_OTHER_PRODUCTS",
    "qualified_review": "NEGATIVE_QUALIFIED_REVIEW",
    "blank_review": "NEGATIVE_BLANK_REVIEW",
}
CHANNEL_SUFFIXES = {"email": "_Email", "viber": "_Viber"}
ZIP_FILENAME = "NEGATIVE_CHRISTMAS_AMNESTY_FILES.zip"
OUTPUT_FOLDER = "output"
```

Keep the keys on the left unchanged. Edit the base names in `GEO_OUTPUT_FILENAMES` or `OUTPUT_FILENAMES`; the app adds `_Email` or `_Viber` before `.csv`. You can edit these suffixes separately in `CHANNEL_SUFFIXES`. Final filenames must be unique and must not contain folder paths. Save the code, rerun the app, and prepare the files again to use the updated names.

## Mapping

| Source header | Template header |
| --- | --- |
| debtor_email | email |
| OLD I.C | indexoneuid |
| Account no. | primary_key |
| financing/Card no. | Terms |
| Name | FullName |
| endo date | endodate |
| level | level |
| product | Promo |
| OB (Masterlist) | OB |
| phone_1 | phone |
| Christmas Amnesty | ChristmasAmnesty |
| Area (optional) | AREA |
| GEO Area / RECO filename (calculated) | doclass |

Header matching ignores capitalization, whitespace, and punctuation. Source files accept both the original source names and the template names, including `primary_key`, `indexoneuid`, `Terms`, `FullName`, `EndoDate`, `email`, and `phone`. `Product Type` is also accepted for `product`, and `OB` is accepted for `OB (Masterlist)`. Phone aliases include `Phone number`, `Mobile`, `Mobile number`, and `Contact number`. GEO aliases are listed above.

Source files need an account identifier column (`Account no.` / `primary_key` or `financing/Card no.` / `cardnumber`) and at least one email or phone column. Other missing source fields stay blank in the template, and the app lists them before export. It never copies one identifier into a different identifier field or invents missing values. **Source columns** in the sidebar shows the actual headers and sample values. Select **Map source columns manually** to map differently named columns or resolve ambiguous headers; a visible message directs you to these settings when account/contact columns are not recognized. Mapping changes automatically rebuild the downloads. Account identifiers and contacts must use separate columns. Standard grouping requires Christmas Amnesty, product, and level; GEO grouping requires Area, Christmas Amnesty, and product. When grouping columns are missing, the app prepares a single Email file and a single Viber file with the available values. Uploaded templates still require the eleven mapped destination headers. Header detection scans the first 50 rows; change the header row manually when headers appear later. A usable account/contact sheet is preferred over summary sheets when choosing the default.

The built-in template uses your original 16-column layout: `email`, `primary_key`, `indexoneuid`, `Terms`, `FullName`, `phone`, `OB`, `Monthly`, `CHCode`, `doclass`, `Level`, `Promo`, `EndoDate`, `AREA`, `ChristmasAmnesty`, and `NewEndo`. `Monthly` and `CHCode` come from the daily RECO agent cycle for RECO exports or GEO's fixed Andrea, Rosalie, Jenayrine order. `NewEndo` remains blank. AREA is filled when present in the source and otherwise stays blank. GEO calculates `doclass` from Area for Mindanao and R3; other or missing Areas leave it blank. RECO uses its filename's L1, L6 or PL label. No source doclass column is required. Uploaded templates keep their column order, with Terms renamed to CHCode, cardnumber (or cardbnumber) to Terms, and Product to Promo; missing Monthly/CHCode columns are appended when agents are assigned, and missing doclass is appended for RECO. Export previews show all file headers, including columns with blank values and channels with no rows.

## Output behavior

- Source order is retained within each output group. Hidden and filtered source rows are included.
- Rows with no values in any mapped field are skipped. Accounts with neither a valid email nor a phone are removed and counted separately. Invalid emails are removed and counted. Duplicates are retained. Accounts with only a valid email or only a phone go to that channel; accounts with both go to both channels.
- GEO/RECO campaign Email/Viber files default to CSV, including individual downloads, ZIP contents. Account protection is always on and affects only identifiers and phones. Optional Excel copies remain available. The blank template download remains CSV. AUTOSTAT has its own Excel/CSV selection.
- IDs, account numbers, card numbers, and phones retain existing leading zeros and simple Excel zero masks such as `000000`. GEO and RECO CSV exports add a protective leading tab to account numbers, card numbers, and phones. `indexoneuid` stays plain, with no added tab or space. Keep the protection in account and phone columns and leave account columns as text during editing. Digits already lost in the source cannot be recovered.
- Excel dates and numeric balances retain their source types. CSV dates use ISO text and balances use their source values without currency formatting. **CSV (Comma delimited)** uses Windows-1252 without a BOM and Windows line endings. **CSV UTF-8 (Comma delimited)** uses UTF-8 with BOM. Characters unsupported by the standard format produce an actionable error; they are never silently replaced or dropped.
- Excel templates supply the selected sheet's header labels and column order from the chosen header row. Their CSV outputs use commas. Content above the header, stale template rows, styles, and other worksheets are omitted. Extra template columns are blank. The original template is never changed.
- CSV templates supply their first-row headers and column order. Comma, semicolon, tab, and pipe delimiters are accepted as inputs; outputs always use commas. Extra template columns are blank.
- Formula source cells use values cached by Excel. A mapped formula without a saved result stops processing; recalculate and save the source in Excel before uploading again.
- Use ordinary `.xlsx` or `.csv` templates with a single, unambiguous header row containing all mapped fields. Excel formatting and workbook objects are not included in CSV outputs.
- Uploaded files and prepared outputs are held in memory. Use ZIP or individual downloads to save outputs to your computer. Originals are never overwritten. Files are not emailed or sent to external services.

## Verification

```powershell
python -m unittest discover -s tests -v
```

The tests use generated sample data, including CSV output from Excel and CSV templates, reordered headers, leading-zero identifiers, multiple sheets, stale template rows, Excel formulas/errors, all qualified/blank group boundaries, email format validation and removal, channel routing, retained contact headers, header-only channels, contact exclusions, ZIP contents, and the Streamlit upload-to-download flow.

On Windows with Microsoft Excel installed, this optional integration test runs a hidden Excel instance against generated sample files. It checks identifiers on every reopen through 20 open/save/close cycles for GEO and RECO Email/Viber files in both CSV encodings, then verifies the final CSV contents. The regular test suite skips it unless explicitly enabled.

```powershell
$env:RUN_EXCEL_CSV_TESTS = "1"
python -m unittest discover -s tests -p test_excel_csv_roundtrip.py -v
```

The app uses Streamlit's [file uploader](https://docs.streamlit.io/develop/api-reference/widgets/st.file_uploader) and [download button](https://docs.streamlit.io/develop/api-reference/widgets/st.download_button).
