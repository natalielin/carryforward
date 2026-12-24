# Carryforward

Carryforward is a tool that helps volunteer-run groups carry their relationships and know-how forward from one year to the next.

Its first use is an auction outreach hub for a public school PTA. Objective: help school volunteers ask for, and keep track of, every auction gift, year over year.

## At a glance

| | |
|---|---|
| **What it does** | Runs a school auction's donor and sponsor outreach from one Google Sheet: drafts personalized asks, reads replies, sets follow-ups and tracks each gift until it's paid. |
| **Who uses it** | The auction's volunteer team ([number] volunteers, [number] contacts) and the admin who keeps OneCause up to date. |
| **How it works** | Google Sheets holds the contacts and rules. Gmail holds the drafts: a volunteer reviews and sends every email by hand. An LLM (Claude, or Gemini) summarizes each reply and reads its intent and timing. OneCause, the auction platform, syncs gifts back nightly through its read-only API. |
| **Tech stack** | Google Apps Script in TypeScript, deployed with clasp; Gmail and Google Docs services; Anthropic Messages API (Gemini optional); OneCause Public API; a Node test harness with mock Google services. |
| **Results** | [emails drafted], [replies handled], [gifts tracked], [dollars raised] |

## What it does

| Area | What volunteers get |
|---|---|
| Outreach | One Google Sheet of donors and prospects; personalized Gmail **drafts** from templates (nothing sends without a person) |
| Replies | Replies read and summarized every 15 minutes; follow-up dates set from what the donor said |
| Gifts | A gift tracker synced nightly with OneCause (read-only API) and an import file for new gifts |
| Learning | Contact History per donor, engagement scores, template A/B results and a dashboard |
| Safety | Opt-outs and bounces honored everywhere; bulk email with one-click unsubscribe; no personal data in tracked links |

## How it's built

Google Apps Script written in TypeScript, bound to a Google Sheet and deployed with [clasp](https://github.com/google/clasp). A second small script adds a "Merge tags" menu to the templates Google Doc. Tests run the compiled code against mock Sheets, Gmail and OneCause objects: `npm test`.

## Using it for your own group

1. Copy the sheet structure (tab and column names are in `src/config.ts`) and put your IDs in place of the `YOUR_…` placeholders.
2. `Code.js` is a placeholder for an optional import from an older spreadsheet.
3. API keys go in Script Properties, never in code.

Names, emails and IDs in this repository are placeholders; the live deployment's data stays private.

## Technical reference (from the first deployment)

Objective: Help school volunteers ask for, and keep track of, every auction gift, year over year. Built for a public school PTA; it is the first use of Carryforward, a small tool that helps volunteer-run groups carry their relationships and know-how forward from one year to the next.

Volunteer guide: the sheet's Read_Me tab. Technical guide (architecture, jobs, rules, merge tags, OneCause, troubleshooting): https://docs.google.com/document/d/YOUR_TECH_GUIDE_DOC_ID/edit — keep it in step with code changes.

Apps Script for `Auction_CRM`, written in TypeScript and pushed with clasp. It only ever creates **drafts**; volunteers review and send every email.

## Setup (once)

| Step | Do this |
|---|---|
| 1. Legacy code | Copy the existing `Code.js` (with `syncFromLegacySheet()`) into this folder. The build copies it unchanged and refuses to run without it. |
| 2. Script ID | Sheet → Extensions → Apps Script → Project Settings → copy **Script ID** into `.clasp.json`. |
| 3. Install | `npm install` then `npx clasp login` (as auction@example.org). |
| 4. Script properties | Project Settings → Script properties: `LLM_API_KEY`, `ONECAUSE_API_KEY`, `ONECAUSE_ORG_ID`, `ONECAUSE_EVENT_ID`. Optional: `LLM_PROVIDER` = `gemini` (default Claude), `ONECAUSE_BASE_URL`. |
| 5. Push | `npm run push` (builds `dist/`, then `clasp push`). |
| 6. Triggers | Signed in as auction@example.org, open the sheet → **School Auction → Admin → Setup → Install automatic triggers**. |
| 7. Tab banners | Same account, after the push: **Admin → Setup → Add or refresh tab banners** (row 1 "About this tab"; the code finds the header row with `cfHeaderRow`). |
| 8. Unsubscribe link | Apps Script → Deploy → New deployment → Web app (Execute as: Me, Access: Anyone). Copy the `/exec` URL into Script Property `UNSUB_URL`. Bulk sends to real contacts stay blocked until it is set. |
| 10. After every code update | **Admin → Setup → Apply sheet updates** (new columns, banners, dropdown values), then **Install automatic triggers** if the release notes add an automation. |

## Modules

| File | Does |
|---|---|
| `src/crmEdit.ts` | Installable onEdit for `1_Master_CRM`: new-row Contact_ID + defaults, Ask → Comms Track, Sent stage → Last Contact / Next Follow_Up dates (by header name) |
| `src/config.ts` | Keys, exact `1_Master_CRM` headers, `8_Rules_Config` reader, eligibility checks |
| `src/queue.ts` | Menu 3: queues eligible bulk rows; skips 1:1 High-Touch |
| `src/draftGenerator.ts` | Admin ▸ Run now + hourly: Gmail drafts from templates; AI opening for High-Touch |
| `src/replyWatcher.ts` | Menu 5 + every 15 min: classifies replies, updates stage, reply drafts |
| `src/sentTracker.ts` | Every 15 min + before queuing: counts a touch only when a draft is actually sent |
| `src/templates.ts` | Picks the template by Ask, A_B Variant and Touch_Number; seeds touch 2–4 follow-up copy once |
| `src/oneCauseSync.ts` | Admin ▸ Run now + nightly 2 AM: Pending → Ready for CSV Export (API is read-only); reads the event's items, sponsorships, donations and auction sales; sets CRM Stage "In OneCause" and cancels follow-ups; keeps the gift tracker in 5_OneCause_Sync |
| `src/dashboard.ts` | Admin ▸ Run now, after each reply scan and each sync: rebuilds the Dashboard tab, the first tab and landing page: hub header, objective line and links, KPI tiles, in-cell bar charts (SPARKLINE; no chart objects), needs-attention counts, then detail tables |
| `src/crmRows.ts` | Menu "Add a contact" + onChange trigger: rows inserted above row 2 of 1_Master_CRM get contact-row formatting, dropdowns and column formulas |
| `src/inboxHealth.ts` | Deliverability: address check (syntax + mail server) before drafts, at bulk preview/send and via Admin → Troubleshoot → Check all email addresses; bounce detection in the reply scan; opt-outs (replies, unsubscribe link, a person picking Unsubscribed). Email Status is the single opt-out column (Email Opt Out merged into it Dec 15); any value stops all email, and a person can clear it to override (logged). Feeds the Dashboard's Inbox health panel |
| `src/batches.ts` | 4_Send_Batches: bulk sends of Broadcast/Nurture templates. Preview on edit (frozen recipient list, sample), Launch checkbox (no separate approval: only Admins have access to the sheet), paced sending every 10 minutes via the Gmail API with one-click unsubscribe headers and a footer, per-recipient re-checks at send time |
| `src/unsubscribe.ts` | Web app (doGet confirm page, doPost unsubscribe incl. Gmail one-click). Signed links (HMAC, Script Property `UNSUB_SECRET`) |
| `src/templateDoc.ts` | Admin → Run now → Import templates from the doc: reads the templates Google Doc (TEMPLATES_DOC_URL), checks merge tags and field values, previews, then writes Approved/Live templates to 3_Templates_and_Tests by Template_ID and marks Approved ones Live in the doc. |
| `doc-addon/` | Separate script bound to the templates doc: Merge tags menu (tag picker sidebar, Insert tag, Check tags, Insert blank template). First time: `npm run doc:setup`; after changes: `npm run doc:push`. |
| `src/engagement.ts` | 9_Engagement tab (one row per engagement event) and Engagement Score / Last Engaged in 1_Master_CRM, rebuilt with Contact History. All points, fading (half-life), cap and edge rules are SCORE_* rows in 8_Rules_Config. |
| `src/links.ts` | Links in emails: UTM tags on UTM_DOMAINS links (UTM_TAGS), tracked short links via the web app when TRACK_CLICKS = TRUE (hidden Link_Registry tab; the click page records the click from the browser, first click logs CLICKED). |
| `src/campaigns.ts` | Campaign registry (simplified from the project owner's UTM framework): Campaign_Lists (coded Source, Medium, Audience, Stage, Goal), Campaigns (one row per ID like 27-014 with every detail plus Links clicked and Email-assisted gifts). Admin → Run now → Create a campaign link: 7 questions → link, ID, QR. Emails get one ID per template per season; each bulk send gets its own ID (Origin "Batch <id>"). Shared vocabulary with the CRM: Goal, Category and Owner come from 8_Rules_Config's Dropdown_ lists; Audience and Stage rows carry a "Matches (CRM)" filter (e.g. `Prior Years Donated: any`, `Engagement Score: >=60`) used by menu 3, bulk sends (Audience column) and the form's live count. cfPiiProblem keeps emails, phone numbers and Contact_IDs out of links. |
| `src/contactHistory.ts` | Contact History column: plain-English history per contact, newest season first (Admin → Run now → Update contact history), built from 6_Agent_Log, 5_OneCause_Sync and Last Touch Date/Channel, keeping 2024–26 notes as written lines; no AI. It replaced AI Latest Summary and Historic Notes Summary on Dec 15 (backup in the Notes_Backup tab); refreshed after each reply scan that finds activity and after the OneCause sync. Seasons run July–June, named for the spring auction. |
| `src/contacts.ts` | Date Added column (+ backfill from the log), same-email merge (`cfMergeByEmail`: automatic when a new contact or a changed email matches another contact; oldest contact kept, newest non-blank details win, removed row saved in 6_Agent_Log as MERGED; backlog via Admin → Troubleshoot → Merge contacts with the same email), same-company flags (note + log, never merged), AI name clean-up, shared segment filters, On Hold stage setup, and **Admin → Setup → Apply sheet updates** |
| `src/intake.ts` | Volunteer intake without 1_Master_CRM access: (A) Google Form, processed on submit; (B) separate short spreadsheet, imported hourly. Both add or update a contact by email, then company; "They said yes" starts the gift |
| `src/ocExport.ts` | Option B: Admin → Run now → Make OneCause import file lists "Ready for CSV Export" gifts on the OneCause_Import tab (no banner; downloaded as the CSV). Mark OneCause import as uploaded sets them "Uploaded to OneCause"; the nightly sync marks them Synced. Column layout in CF_OC_EXPORT_COLUMNS is a placeholder until OneCause's template arrives. TEST- rows and payment data are never exported; External ID is left blank |
| `src/tabBanners.ts` | "About this tab" row 1 on data tabs (Admin → Setup → Add or refresh tab banners) |
| `src/sendHistory.ts` | 7_Send_History: one row per email sent (template link, Gmail link, delivery, replies, commitments, opt-outs; opens and clicks once tracking is on). Rebuilt from 6_Agent_Log on every dashboard refresh; visible to all, protected |
| `src/journeys.ts` | On a new Committed reply: drafts the thank-you (Touch_Number "Committed") in the same Gmail thread with the donation-form or sponsorship link from 8_Rules_Config (ITEM_DONATION_FORM_URL, SPONSORSHIP_PAYMENT_URL); skips and logs if a link is missing. Also recomputes Sent/Reply/Committed per template from 6_Agent_Log |
| `src/menu.ts` | `onOpen()` menu and trigger setup |
| `src/sheets.ts`, `src/llm.ts` | Shared sheet/log helpers; Claude/Gemini client |

## Sheet headers and rules

`1_Master_CRM` columns are found by header name (see Sheet layout); order can change freely. To rename a header, add the new name to the alias lists first. `3_Templates_and_Tests` needs `Ask`, `A_B Variant`, `Subject`, `Body`, plus `Touch_Number` (1, 2, 3, 4 or ALL), which is added on the first draft run along with seeded follow-up copy for touches 2–4 (edit it in the sheet). A follow-up without its own template uses ALL, then 1. Bodies can use `{{Any CRM Header}}`.

`5_OneCause_Sync` `Sync_Status`: Pending → Ready for CSV Export → Synced (found in OneCause).

Gift tracker (columns added at the end of 5_OneCause_Sync on first sync, never moved):

| Column | Meaning |
|---|---|
| `Gift_Stage` | Committed → In OneCause → Item received → Listed → Sold (items) · Committed → In OneCause → Paid (sponsorships/donations) |
| `OneCause_Item_Status` | Item status in OneCause, or paid/unpaid |
| `Lot_Numbers` | Auction lot(s) the item is in |
| `Amount_Raised` | Winning bid paid (split evenly if a lot has several items) or amount paid |
| `Last_OneCause_Sync` | When the row was last updated from OneCause |

Matching order: email → company name. (A Contact_ID in OneCause's External ID would match first, but volunteers use External ID for sponsorship status such as Paid/Confirmed, so leave it alone — decided Dec 3, 2026.) Gifts entered straight into OneCause get their own row. A paid win's lot is `source_id` (aucl:…) when `source` is lot; `Amount_Raised` counts paid wins only.

Outreach rules live in the `8_Rules_Config` tab (`Rule_Key` | `Value` | `Description`). The code only appends missing default keys; it never overwrites existing rows. Defaults: `COOLDOWN_DAYS` 5, `MAX_TOUCHES` 4, `MAX_WINDOW_DAYS` 30, `DAILY_DRAFT_CAP` 75, `CC_OWNER_ON_HIGH_TOUCH` TRUE.

| Rule key | Value | Effect (no code change needed) |
|---|---|---|
| `OWNER_EMAIL_<Owner Name>` | email | CC for High-Touch drafts whose `Owner` is that name. Blank or missing → draft made without CC, `CC_SKIPPED` logged. Legacy first names (`Sam`) match a unique full name (`Sam Rivera`). |
| `CATEGORY_OWNER_<Category>` | owner name | Fills a blank or `Unassigned` owner for that `Category` when rows are queued or drafted; logged as `OWNER_ROUTED`. |

`npm run build` fails if any global name, including `onOpen`, is defined in more than one file (e.g. if `Code.js` gains its own `onOpen()`).

## Names from emails (menu 6)

| Step | What happens |
|---|---|
| Run **6. Suggest names from emails** | Rows with First Name "Team" or blank and a valid Primary Email get a name. Sure (≥ 0.85) → First Name (and Last Name if blank). Unsure → First Name becomes "[Company Name] Team" and the row is added to `2_Name_Review`. |
| Review in `2_Name_Review` | Edit **Final First/Last Name** if needed, then pick an **Action**: Accepted the suggestion · Edited the name · Use company default · Needs research. Final First/Last Name starts as the tool's best guess (or the company default). The decision is written to `1_Master_CRM` right away (Status = "Pushed to CRM"). |
| Net-new only | Rows up to `NAME_TOOL_EXISTING_UP_TO` in `8_Rules_Config` (CF-0802 at go-live) are never edited. |
| Safety | Real names are never overwritten. If First Name was changed in the CRM after flagging, nothing is pushed and Status says why. **6b** re-applies any rows the automatic push missed (e.g. after a paste). |

Company names always come from Company Name (column B); the email domain is only a check. The AI (Claude Haiku) is asked only when the rules are unsure, and can only write directly when its first name is on the built-in common-names list.

## Sync schedule (everything is one way)

| What moves | When | Direction |
|---|---|---|
| Old Outreach sheet → 1_Master_CRM | Nightly ~3 AM (`syncFromLegacySheet`) or Admin → Setup → Import | One way. Adds contacts, fills blanks, appends notes; a Declined/Committed status carries over. Never writes the old sheet. |
| OneCause → this sheet | Nightly ~2 AM (`syncWithOneCause`) or Admin → Run now | One way (read-only API). Also adds contacts: donors who match no contact (stage In OneCause, source "OneCause") and businesses added in OneCause after the first run (stage New, source "OneCause (business)"). Matching: External ID, then email, then company; a match only fills blanks. Ready for CSV Export rows go into OneCause by hand. |
| Gmail → this sheet | Every 15 min (`scanGmailReplies`) or Menu 5 | One way in (only a `cf-processed` label is added in Gmail). |
| This sheet → Gmail | Drafts on demand (Menu 3 Queue and draft now, Menu 4. Start drafting now; within a minute when not signed in as auction@) or on `DRAFT_SCHEDULE` (Off by default; Hourly, Daily, Weekdays at `DRAFT_SCHEDULE_HOUR`), via the 1-minute `cfDraftRunner` trigger; bulk sends every 10 min while a batch is launched | One way out. Drafts are never sent automatically. |
| 2_Name_Review → 1_Master_CRM | Seconds after an Action | One way. |
| Yes → 5_OneCause_Sync | 15-min reply scan, or seconds after Committed is set by hand | One way, once per contact. |
| Volunteer form / intake sheet → this sheet | Form on submit; sheet hourly | One way (intake sheet gets a Status back). |
| Dashboard, 7_Send_History, template results | After each reply scan | Rebuilt, read only. |
| Unsubscribe link → this sheet | Instantly | One way. |

## Test mode for drafts

While `DRAFT_TEST_ONLY_PREFIX` in `8_Rules_Config` is `TEST-`, menu 3 and the hourly trigger only draft rows whose Contact_ID starts with `TEST-`. Clear the value to draft for every Queued row. **Admin: Test AI connection** checks the Anthropic key (Script Property `LLM_API_KEY`) without showing it.

## Sheet layout

Tabs (workflow order): Dashboard · 1_Master_CRM · 2_Name_Review · 3_Templates_and_Tests · 4_Send_Batches · <<Read_Me>> · 5_OneCause_Sync · 6_Agent_Log · 7_Send_History · 8_Rules_Config · Historic_Archive. The scripts find tabs by name even if the number prefix changes. Data tabs may have an "About this tab" banner in row 1; code finds the header row with `cfHeaderRow()` / `cfDataRow()` (sheets.ts), never a hard-coded row. Newest entries are inserted right under the headers.

Message registry (3_Templates_and_Tests): **Class** (Personal, Nurture, Transactional, Broadcast), **Trigger** (Queued, No reply, Committed, Listed, Sold/Paid, Manual batch), **Delivery** (Draft or Send). Only Broadcast and Nurture templates can be used in 4_Send_Batches. Delivery = Send for transactional templates is not wired yet (they stay drafts).

Template IDs (Dec 16): `Template_ID` is a permanent short code, `em1-###` for 1:1 drafts and `emb-###` for bulk sends (the Medium codes in Campaign_Lists). The descriptive name is in `Name`; `Created` and `Last_Changed` are stamped automatically (Last_Changed on edits to Subject, Body or Name). The CRM's Email Template column shows `Name (ID)` and still accepts A, B or a bare ID. Results, campaigns and links key on the ID, so renaming keeps history. Apply sheet updates migrates old name-style IDs (`cfAssignTemplateIds`). Templates are written in the original "2027 Auction Email Template_Donations" doc (TEMPLATES_DOC_URL), one tab per template plus a Guide tab and a Drafts to review tab; the import reads every tab and child tab. Headings read `em1-003 · Item follow-up`, and the import adds IDs to new ones. A template's Segment (a Campaign_Lists Audience, e.g. Past donors, New supporters) beats a general one for contacts in it; a follow-up with no template is skipped, never replaced by the first ask. Link tags ({{Donation_Form_URL}}, {{Auction_Site_URL}}, {{Sponsorship_Payment_URL}}) fill in every draft. Bulk-only templates use Touch_Number `Batch`, so the 1:1 picker never selects them and sends don't count as follow-ups.

1_Master_CRM zones (header colors): Who (Owner, Company Name) · Decide (Goal, Category, Prospect Source, Prior Years Donated, Last Donation Value) · Contact (First/Last Name, Primary Email, Email Status) · Act (Outreach Stage, Email Template, Draft Link) · Results (Contact_ID, Last Touch Date, Last Touch Channel, Touch Count, AI Latest Summary, Historic Notes Summary) · collapsed More details · collapsed System (Gmail Thread ID, Last Processed Msg ID).

Header renames are handled by `CF_HEADER_ALIASES` (sheets.ts) and `HEADER_ALIASES` (Code.js): Ask→Goal, Opt_Out→Email Opt Out, A_B Variant→Email Template, Last Contact Date→Last Touch Date, Ask_Type→Goal_Type, Highest Historic Tier_Value→Last Donation Value (a $ amount from the latest year in Historic Notes that states one; rebuild via Admin menu, src/donationValue.ts). A blank Email Template gets the least-used variant at first draft. Last Touch Channel: Email is written automatically; offline touches restart the cooldown but don't count toward MAX_TOUCHES.

Item Name (Dec 17, itemName.ts): a 1_Master_CRM column before Lot URL, named after OneCause's Item Name (item_name on item donations). The nightly OneCause sync fills it (several items joined with "; "); OneCause wins over a typed value, and the old value is logged as FROM_ONECAUSE. Added by Apply sheet updates. Usable as {{Item_Name}}.
