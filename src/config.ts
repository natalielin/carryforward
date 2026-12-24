/**
 * config.ts — keys, sheet/column names, and the editable rules in 8_Rules_Config.
 *
 * All files compile to plain Apps Script globals (no imports), so names are
 * prefixed (AUCTION_*, cf*) to avoid clashing with the legacy Code.js.
 * scripts/build.mjs fails the build if any global name (or onOpen) is defined twice.
 */

/** Script Properties used by the project (Project Settings → Script properties). */
const AUCTION_PROPS = {
  LLM_API_KEY: 'LLM_API_KEY',
  /** Optional: "anthropic" (default) or "gemini". */
  LLM_PROVIDER: 'LLM_PROVIDER',
  ONECAUSE_API_KEY: 'ONECAUSE_API_KEY',
  ONECAUSE_ORG_ID: 'ONECAUSE_ORG_ID',
  ONECAUSE_EVENT_ID: 'ONECAUSE_EVENT_ID',
  /** Optional override for the OneCause API host. */
  ONECAUSE_BASE_URL: 'ONECAUSE_BASE_URL',
} as const;

const AUCTION_CFG = {
  SPREADSHEET_ID: 'YOUR_SPREADSHEET_ID',
  INBOX: 'auction@example.org',

  SHEETS: {
    // Tabs are found by these names, or by the same name with any other number prefix
    // (cfSheet), so renumbering tabs never breaks the scripts.
    CRM: '1_Master_CRM',
    TEMPLATES: '3_Templates_and_Tests',
    NAME_REVIEW: '2_Name_Review',
    LOG: '6_Agent_Log',
    ONECAUSE_SYNC: '5_OneCause_Sync',
    RULES: '8_Rules_Config',
    DASHBOARD: 'Dashboard',
    /** Dec 15: one row per engagement event, rebuilt with Contact History (engagement.ts). */
    ENGAGEMENT: '9_Engagement',
  },

  /**
   * 1_Master_CRM headers. Every script (and Code.js) finds columns by these names, so the
   * sheet's column order can change. Rename a header here if it is renamed in the sheet.
   */
  COL: {
    CONTACT_ID: 'Contact_ID',
    /** When the contact was added (Add a contact, a new row, Import, volunteer intake). Right after Contact_ID. */
    DATE_ADDED: 'Date Added',
    COMPANY: 'Company Name',
    CATEGORY: 'Category',
    ASK: 'Ask',
    COMMS_TRACK: 'Comms Track',
    /** Renamed from "Owner" (Dec 15; alias in CF_HEADER_ALIASES). */
    OWNER: 'Owner',
    PROSPECT_SOURCE: 'Prospect Source',
    OPT_OUT: 'Opt_Out',
    /** Blank, Bounced, Invalid address or Unsubscribed (inboxHealth.ts). Any value stops drafts. */
    EMAIL_STATUS: 'Email Status',
    FIRST_NAME: 'First Name',
    LAST_NAME: 'Last Name',
    PRIMARY_EMAIL: 'Primary Email',
    SECONDARY_EMAIL: 'Secondary Email',
    PHONE: 'Phone',
    FULL_ADDRESS: 'Full Address',
    PRIOR_YEARS: 'Prior Years Donated',
    /** $ amount of the most recent year in Historic Notes that states one (donationValue.ts). */
    HIGHEST_TIER: 'Last Donation Value',
    HISTORIC_NOTES: 'Historic Notes Summary',
    /** Renamed from "Outreach Stage" (Dec 15; alias in CF_HEADER_ALIASES). */
    STAGE: 'Outreach Stage',
    /** Blank = automatic (A/B split); A or B; or a Template_ID to force that template. */
    AB_VARIANT: 'Email Template',
    TOUCH_COUNT: 'Touch Count',
    /** Last touch of any kind. Gmail fills email touches; volunteers enter offline ones. */
    LAST_CONTACT: 'Last Touch Date',
    /** Email (automatic) · Phone · In person · Text · Other. Offline touches restart the cooldown but don't count toward MAX_TOUCHES. */
    LAST_TOUCH_CHANNEL: 'Last Touch Channel',
    THREAD_ID: 'Gmail Thread ID',
    LAST_MSG_ID: 'Last Processed Msg ID',
    AI_SUMMARY: 'AI Latest Summary',
    /** Dec 15: the one notes column (replaces AI Latest Summary and Historic Notes Summary; contactHistory.ts). */
    CONTACT_HISTORY: 'Contact History',
    DRAFT_LINK: 'Draft Link',
    /** Formula column (with a template dropdown). A typed-in Template_ID here forces that template. */
    TEMPLATE_PREVIEW: 'Active_Template_Preview',
    /** Optional: only written when the column exists (stamped by onCrmEdit). */
    NEXT_FOLLOW_UP: 'Next Follow_Up Date',
  },

  /** Comms Track values (Comms Track column is optional; written by onCrmEdit when present). */
  BULK_TRACK: 'Bulk Eligible',

  /** Headers in 3_Templates_and_Tests. Subject/Body support {{Any CRM Header}} placeholders. */
  /** Live 3_Templates_and_Tests headers. Placeholders like {{First_Name}} map to CRM headers (templates.ts). */
  TEMPLATE_COL: {
    /** Dec 16: short permanent ID, em1-001 (1:1 drafts) or emb-001 (bulk sends). */
    ID: 'Template_ID',
    /** Dec 16: the descriptive name (was the Template_ID). */
    NAME: 'Name',
    /** Dec 16: a Campaign_Lists Audience (e.g. Past donors, New supporters); blank = anyone. */
    SEGMENT: 'Segment',
    CREATED: 'Created',
    LAST_CHANGED: 'Last_Changed',
    ASK: 'Ask_Type',
    AB_VARIANT: 'Variant',
    /** 1, 2, 3, 4 or ALL; added automatically by templates.ts if missing. */
    TOUCH_NUMBER: 'Touch_Number',
    SUBJECT: 'Subject_Template',
    BODY: 'Body_Template',
    /** FALSE = template is skipped. Blank counts as active. */
    ACTIVE: 'Active',
    // Message registry (option B, templates.ts cfEnsureRegistryColumns). Added if missing.
    /** Personal · Nurture · Transactional · Broadcast. */
    CLASS: 'Class',
    /** What starts it: Queued, No reply, Committed, Listed, Sold/Paid, Manual batch. */
    TRIGGER: 'Trigger',
    /** Draft (a volunteer reviews and sends) or Send (the tool sends). Admins only. */
    DELIVERY: 'Delivery',
  },

  /** Extra headers in 5_OneCause_Sync (besides the CRM headers copied into it). */
  SYNC_COL: {
    CONTACT_ID: 'Contact_ID',
    STATUS: 'Sync_Status',
    OC_SUPPORTER_ID: 'OneCause_Supporter_ID',
    OC_ITEM_ID: 'OneCause_Item_ID',
    COMPANY: 'Company Name',
    ADDRESS: 'Company Address',
    FIRST_NAME: 'Contact First Name',
    LAST_NAME: 'Contact Last Name',
    EMAIL: 'Contact Email',
    PHONE: 'Contact Phone',
    CONTRIBUTION_TYPE: 'Contribution_Type',
    ITEM_OR_TIER: 'Item_or_Sponsor_Title',
    ESTIMATED_VALUE: 'Estimated_Value',
    COMMITTED_AT: 'Date_Confirmed',
    // Gift tracker columns, added at the end of 5_OneCause_Sync if missing (oneCauseSync.ts).
    GIFT_STAGE: 'Gift_Stage',
    ITEM_STATUS: 'OneCause_Item_Status',
    LOTS: 'Lot_Numbers',
    RAISED: 'Amount_Raised',
    LAST_SYNC: 'Last_OneCause_Sync',
  },

  /** Gift_Stage values, in lifecycle order. */
  GIFT_STAGE: {
    COMMITTED: 'Committed', // agreed by email; not found in OneCause yet
    IN_ONECAUSE: 'In OneCause', // entered in OneCause (item not yet received / sponsorship unpaid)
    RECEIVED: 'Item received',
    LISTED: 'Listed', // assigned to an auction lot
    SOLD: 'Sold', // lot won and paid
    PAID: 'Paid', // sponsorship or donation paid
  },

  /** Sync_Status values in 5_OneCause_Sync. */
  SYNC_STATUS: {
    PENDING: 'Pending', // written by replyWatcher.ts on COMMITTED
    PUSHED: 'Pushed', // POST to OneCause succeeded
    CSV: 'Ready for CSV Export', // OneCause answered 403/405: enter by CSV import instead
    SYNCED: 'Synced', // seen in the nightly GET reconciliation
  },

  STAGE: {
    NEW: 'New', // set by Code.js for new rows
    QUEUED: 'Queued',
    DRAFT_READY: 'Draft Ready',
    SENT: 'Sent (Awaiting Reply)', // set by Code.js too, for legacy "Requested"
    IN_CONVERSATION: 'In Conversation',
    COMMITTED: 'Committed',
    IN_ONECAUSE: 'In OneCause',
    DECLINED: 'Declined',
    MAX_TOUCHES: 'Max Touches Reached',
    /** Parked by a person: queueing, bulk sends and follow-ups skip it until the stage changes. */
    ON_HOLD: 'On Hold',
  },

  /** Stages that bulk queuing may move to "Queued" (blank = never contacted). */
  QUEUEABLE_STAGES: ['', 'New', 'Sent (Awaiting Reply)', 'Not Contacted', 'Contacted', 'Follow Up'],

  HIGH_TOUCH_TRACK: '1:1 High-Touch',
  HARD_STOP_STAGES: ['Committed', 'In OneCause', 'Declined', 'Max Touches Reached'],

  LLM_MODELS: {
    anthropic: 'claude-haiku-4-5-20251001',
    gemini: 'gemini-2.5-flash',
  },

  GMAIL_PROCESSED_LABEL: 'cf-processed',
  REPLY_SEARCH: 'in:inbox -label:cf-processed newer_than:7d',

  /** OneCause Public API host (help.onecause.com/s/article/api-documentation). */
  ONECAUSE_DEFAULT_BASE_URL: 'https://phaas-public-api.onecause.com',
} as const;

// ---------------------------------------------------------------------------
// 8_Rules_Config: editable Rule_Key | Value | Description rows. Created if missing; existing
// rows are never overwritten, only missing default keys are appended. Keys match ignoring
// case. Values are read once per execution.
//   OWNER_EMAIL_<Owner Name>      → email to CC for rows whose Owner is that name
//   CATEGORY_OWNER_<Category>     → default Owner for unowned rows in that Category
// ---------------------------------------------------------------------------

type CfRules = {
  COOLDOWN_DAYS: number;
  MAX_TOUCHES: number;
  MAX_WINDOW_DAYS: number;
  DAILY_DRAFT_CAP: number;
  CC_OWNER_ON_HIGH_TOUCH: boolean;
  /** lower-cased owner name → email, from OWNER_EMAIL_<Name> rows with a valid email. */
  ownerEmails: { [ownerName: string]: string };
  /** lower-cased owner name → raw value, for every OWNER_EMAIL_<Name> row (blank or not). */
  ownerRows: { [ownerName: string]: string };
  /** lower-cased Category → owner name, from CATEGORY_OWNER_<Category> rows. */
  categoryOwners: { [category: string]: string };
  /** Every rule as UPPER-CASED key → raw value. */
  raw: { [upperKey: string]: unknown };
};

/** Standard Prospect Source values (Dec 15). The dropdown only warns, so people may type others (e.g. ChatGPT). */
const CF_SOURCE = {
  PAST_DONOR: 'Past donor',
  PAST_PROSPECT: 'Past prospect',
  VOLUNTEER: 'Volunteer referral',
  OC_DONOR: 'OneCause donor',
  /** Dec 16: renamed from "OneCause business": added in OneCause, hasn't given yet. */
  OC_BUSINESS: 'OneCause prospect',
  ALUMNI: 'Alumni / parent network',
  INBOUND: 'They contacted us',
  OTHER: 'Other',
};

const CF_OWNER_EMAIL_PREFIX = 'OWNER_EMAIL_';
const CF_CATEGORY_OWNER_PREFIX = 'CATEGORY_OWNER_';
/** Owner values that count as "no owner" for category routing. Code.js writes "Unassigned". */
const CF_UNOWNED = ['', 'unassigned'];

const CF_RULE_DEFAULTS: Array<[string, number | boolean | string, string]> = [
  ['COOLDOWN_DAYS', 5, 'Minimum days between sent emails to one contact.'],
  ['MAX_TOUCHES', 4, 'Most sent outreach emails per contact; then the stage becomes "Max Touches Reached".'],
  ['MAX_WINDOW_DAYS', 30, 'Follow-ups stop this many days after the first sent email, even if touches remain.'],
  ['DAILY_DRAFT_CAP', 75, 'Most outreach drafts created per day (New York time).'],
  ['DRAFT_SCHEDULE', 'Off', 'When Queued contacts get drafts automatically: Off (only when someone clicks menu 4. Start drafting now or Queue and draft now), Hourly, Daily or Weekdays. Takes effect within a minute.'],
  ['DRAFT_SCHEDULE_HOUR', 8, 'For Daily or Weekdays: the hour drafts are made (0-23, New York time). 8 = 8 AM.'],
  ['PROSPECT_SOURCES', 'Past donor, Past prospect, Volunteer referral, OneCause donor, OneCause prospect, Alumni / parent network, They contacted us, Other', 'Choices in the Prospect Source dropdown (comma-separated). People may still type their own; the cell then shows a small warning. Apply sheet updates refreshes the dropdown.'],
  // Engagement scoring framework (engagement.ts). Change a value; the next refresh rescores everyone.
  ['SCORE_SAID_YES', 30, 'Engagement points: they said yes (a reply read as Committed).'],
  ['SCORE_GIFT_IN_ONECAUSE', 40, 'Engagement points: a gift of theirs is in OneCause (received, listed, sold or paid).'],
  ['SCORE_PRIOR_YEAR', 20, 'Engagement points for each past year they gave (Prior Years Donated). Not reduced for age.'],
  ['SCORE_PRIOR_YEARS_COUNTED', 3, 'How many past auction years count toward SCORE_PRIOR_YEAR (3 = the 3 years before AUCTION_YEAR).'],
  ['SCORE_QUESTION', 15, 'Engagement points: they replied with a question.'],
  ['SCORE_OTHER_REPLY', 10, 'Engagement points: any other reply.'],
  ['SCORE_CLICK', 8, 'Engagement points: they clicked a link in an email (needs TRACK_CLICKS).'],
  ['SCORE_CALL_OR_VISIT', 5, 'Engagement points: a call, visit, text or other offline touch (Last Touch Channel).'],
  ['SCORE_OUT_OF_OFFICE', 2, 'Engagement points: an out-of-office reply (a real inbox received the email).'],
  ['SCORE_SAID_NO', -10, 'Engagement points: they said no. Negative lowers the score.'],
  ['SCORE_ASSISTED_GIFT', 0, 'Extra points when a gift follows a click within SCORE_ASSIST_DAYS (the gift itself already scores).'],
  ['SCORE_ASSIST_DAYS', 14, 'A gift within this many days after a click counts as an email-assisted gift.'],
  ['SCORE_HALF_LIFE_DAYS', 180, 'Points lose half their weight every this many days (180 = after 6 months they count half). 0 = no fading.'],
  ['SCORE_CAP', 100, 'Highest possible Engagement Score.'],
  ['SCORE_UNREACHABLE', 0, 'Score for contacts whose Email Status is Bounced or Invalid address.'],
  // Links in emails (links.ts)
  ['TRACK_CLICKS', false, 'TRUE = links in drafts and bulk emails become short tracked links (the web app in Script Property UNSUB_URL) that record who clicked, then open the real page. The email then shows a script.google.com address instead of the OneCause one, so check a test draft before turning this on.'],
  ['UTM_TAGS', true, 'TRUE = links to the domains in UTM_DOMAINS get UTM tags (utm_source=carryforward, utm_medium=email, utm_campaign=<template>) for Google Analytics.'],
  ['UTM_DOMAINS', 'onecause.com, example.org', 'Domains whose links get UTM tags (comma-separated).'],
  ['AUCTION_SITE_URL', '', 'Link to the auction site in OneCause. A preset in the UTM link builder.'],
  ['TEMPLATES_DOC_URL', 'https://docs.google.com/document/d/YOUR_TEMPLATES_DOC_ID/edit', 'The Google Doc where email templates are written and approved. Admin → Run now → Import templates from the doc reads Approved templates from it.'],
  ['ONECAUSE_DEFAULT_OWNER', 'General Admin', 'Owner given to contacts the OneCause sync adds (OneCause has no owner field). Reassign them in 1_Master_CRM as needed.'],
  ['AUCTION_YEAR', 2027, 'Year of the auction being worked now. Fills {{Auction_Year}} in email templates. Change it when the next season starts.'],
  ['CC_OWNER_ON_HIGH_TOUCH', true, 'CC the Owner on 1:1 High-Touch drafts. Needs an OWNER_EMAIL_<Name> row below.'],
  [CF_OWNER_EMAIL_PREFIX + 'General Admin', 'auction@example.org', 'CC email for owner "General Admin".'],
  [CF_OWNER_EMAIL_PREFIX + 'Jordan', '', 'CC email for owner "Jordan". Blank = drafts have no CC.'],
  [CF_OWNER_EMAIL_PREFIX + 'Taylor', '', 'CC email for owner "Taylor". Blank = drafts have no CC.'],
  [CF_OWNER_EMAIL_PREFIX + 'Sam Rivera', '', 'CC email for owner "Sam Rivera" (legacy "Sam" also matches). Set in 8_Rules_Config.'],
  [CF_OWNER_EMAIL_PREFIX + 'Alex Kim', '', 'CC email for owner "Alex Kim". Set in 8_Rules_Config.'],
  ['ROLE_ADMINS', '', 'Google account emails (comma-separated) of the Admins who have access to this sheet. For reference; the sheet\'s sharing settings decide who gets in.'],
  ['BATCH_SENDS_PER_RUN', 20, 'Most bulk emails sent every 10 minutes (about 120 an hour). Keeps sending steady.'],
  ['BATCH_SKIP_REPLIED_DAYS', 14, 'Bulk sends skip anyone who replied within this many days.'],
  ['BROADCAST_CAP_30_DAYS', 2, 'Most bulk emails per contact in 30 days (placeholder until PTA leadership decides).'],
  ['BATCH_FROM_NAME', 'School PTA Auction', 'Sender name on bulk emails (address is auction@example.org).'],
  ['BATCH_FOOTER', "You're receiving this because {{Company Name}} has supported or been invited to support the school PTA auction.\nUnsubscribe: {{Unsubscribe_URL}}", 'Added to every bulk email. Keep {{Unsubscribe_URL}}. Add the PTA mailing address if leadership wants it.'],
];

let CF_RULES_CACHE: CfRules | null = null;

/** Current rules from 8_Rules_Config. Invalid values fall back to the defaults and are logged. */
function cfRules(): CfRules {
  if (CF_RULES_CACHE) return CF_RULES_CACHE;
  const values = cfEnsureRulesSheet();
  const def = (key: string) => CF_RULE_DEFAULTS.filter((r) => r[0] === key)[0][1];
  // Look up fixed keys ignoring case, so "cooldown_days" in the sheet still works.
  const byUpper: { [k: string]: unknown } = {};
  Object.keys(values).forEach((k) => (byUpper[k.toUpperCase()] = values[k]));
  const get = (key: string): unknown => byUpper[key.toUpperCase()];

  const num = (key: string): number => {
    const raw = get(key);
    const n = Number(raw);
    if (raw === undefined || String(raw).trim() === '' || isNaN(n) || n < 0) {
      if (raw !== undefined && String(raw).trim() !== '') {
        cfLog('rules', 'RULE_INVALID', `${key} = "${raw}" is not a number ≥ 0; using ${def(key)}.`);
      }
      return Number(def(key));
    }
    return Math.floor(n);
  };
  const bool = (key: string): boolean => {
    const raw = get(key);
    if (raw === undefined || String(raw).trim() === '') return Boolean(def(key));
    return cfTruthy(raw as CfCell);
  };

  const ownerEmails: { [name: string]: string } = {};
  const ownerRows: { [name: string]: string } = {};
  const categoryOwners: { [category: string]: string } = {};
  Object.keys(values).forEach((k) => {
    const upper = k.toUpperCase();
    const raw = String(values[k] === null || values[k] === undefined ? '' : values[k]).trim();
    if (upper.indexOf(CF_OWNER_EMAIL_PREFIX) === 0) {
      const name = k.slice(CF_OWNER_EMAIL_PREFIX.length).trim().toLowerCase();
      if (!name) return;
      ownerRows[name] = raw;
      const email = cfIsEmail(raw) ? raw.toLowerCase() : '';
      if (email) ownerEmails[name] = email;
    } else if (upper.indexOf(CF_CATEGORY_OWNER_PREFIX) === 0) {
      const category = k.slice(CF_CATEGORY_OWNER_PREFIX.length).trim().toLowerCase();
      if (category && raw) categoryOwners[category] = raw;
    }
  });

  CF_RULES_CACHE = {
    COOLDOWN_DAYS: num('COOLDOWN_DAYS'),
    MAX_TOUCHES: num('MAX_TOUCHES'),
    MAX_WINDOW_DAYS: num('MAX_WINDOW_DAYS'),
    DAILY_DRAFT_CAP: num('DAILY_DRAFT_CAP'),
    CC_OWNER_ON_HIGH_TOUCH: bool('CC_OWNER_ON_HIGH_TOUCH'),
    ownerEmails,
    ownerRows,
    categoryOwners,
    raw: byUpper,
  };
  return CF_RULES_CACHE;
}

/** Rule_Category for a default key, matching the live tab's grouping. */
function cfRuleCategory(key: string): string {
  if (key.indexOf(CF_OWNER_EMAIL_PREFIX) === 0) return '3. Owner Directory & CC Emails';
  if (key.indexOf(CF_CATEGORY_OWNER_PREFIX) === 0) return '3. Owner Directory & CC Emails';
  if (key.indexOf('CC_') === 0) return '2. High-Touch Routing';
  if (key.indexOf('NAME_TOOL') === 0) return '4. Name Tool';
  if (/^(ROLE_|BATCH_|BROADCAST_)/.test(key)) return '5. Roles & Bulk Sending';
  if (key.indexOf('VOLUNTEER_') === 0) return '6. Volunteer Intake';
  if (key.indexOf('SCORE_') === 0) return '8. Engagement Scoring';
  if (/^(TRACK_|UTM_|AUCTION_SITE)/.test(key)) return '9. Links & Tracking';
  return '1. Cadence & Limits';
}

type CfRulesLayout = {
  headerRow: number;
  sheet: GoogleAppsScript.Spreadsheet.Sheet;
  keyCol: number; // 1-based
  valCol: number;
  catCol: number; // 0 = absent
  descCol: number;
  lastKeyRow: number;
};

/**
 * Finds 8_Rules_Config's columns by header (Rule_Key, Value, Rule_Category, How It Works /
 * Description), creating the tab if it is missing. Returns null if the headers are missing,
 * in which case nothing is written and the built-in defaults are used.
 */
function cfRulesLayout(): CfRulesLayout | null {
  const ss = cfSpreadsheet();
  let sheet = cfSheet(AUCTION_CFG.SHEETS.RULES);
  if (!sheet) {
    sheet = ss.insertSheet(AUCTION_CFG.SHEETS.RULES);
    sheet
      .getRange(1, 1, 1, 4)
      .setValues([['Rule_Category', 'Rule_Key', 'Value', 'How It Works (Admin Explanation)']])
      .setFontWeight('bold');
    sheet.setFrozenRows(1);
    cfLog('rules', 'RULES_TAB_CREATED', `Created ${AUCTION_CFG.SHEETS.RULES}.`);
  }
  const width = Math.max(sheet.getLastColumn(), 1);
  const H = cfHeaderRow(sheet);
  const headers = sheet.getRange(H, 1, 1, width).getValues()[0].map((h) => String(h).trim().toLowerCase());
  const find = (...names: string[]) => {
    for (const n of names) {
      const i = headers.indexOf(n.toLowerCase());
      if (i !== -1) return i + 1;
    }
    return 0;
  };
  const keyCol = find('Rule_Key', 'Key');
  const valCol = find('Value');
  if (!keyCol || !valCol) {
    cfLog('rules', 'RULES_HEADERS_MISSING', `${AUCTION_CFG.SHEETS.RULES} needs "Rule_Key" and "Value" headers; using built-in defaults.`);
    return null;
  }
  let lastKeyRow = H;
  if (sheet.getLastRow() >= H + 1) {
    sheet
      .getRange(H + 1, keyCol, sheet.getLastRow() - H, 1)
      .getValues()
      .forEach((v, i) => {
        if (String(v[0]).trim()) lastKeyRow = i + H + 1;
      });
  }
  return {
    sheet,
    headerRow: H,
    keyCol,
    valCol,
    catCol: find('Rule_Category', 'Category'),
    descCol: find('How It Works (Admin Explanation)', 'Description', 'Notes'),
    lastKeyRow,
  };
}

/** Writes one new rule row below the last Rule_Key (only its own cells; other columns untouched). */
function cfAppendRule(layout: CfRulesLayout, key: string, value: unknown, description: string): void {
  const row = ++layout.lastKeyRow;
  const sh = layout.sheet;
  if (layout.catCol) sh.getRange(row, layout.catCol).setValue(cfRuleCategory(key));
  sh.getRange(row, layout.keyCol).setValue(key);
  sh.getRange(row, layout.valCol).setValue(value as CfCell);
  if (layout.descCol) sh.getRange(row, layout.descCol).setValue(description);
}

/**
 * Reads Rule_Key → Value, appending only the default keys that are missing (matched ignoring
 * case). Never edits, reorders or deletes existing rows.
 */
function cfEnsureRulesSheet(): { [key: string]: unknown } {
  const layout = cfRulesLayout();
  const values: { [key: string]: unknown } = {};
  if (!layout) {
    CF_RULE_DEFAULTS.forEach((r) => (values[r[0]] = r[1]));
    return values;
  }
  const D = layout.headerRow + 1;
  if (layout.lastKeyRow >= D) {
    const n = layout.lastKeyRow - D + 1;
    const keys = layout.sheet.getRange(D, layout.keyCol, n, 1).getValues();
    const vals = layout.sheet.getRange(D, layout.valCol, n, 1).getValues();
    keys.forEach((k, i) => {
      const key = String(k[0]).trim();
      if (key) values[key] = vals[i][0];
    });
  }
  const present: { [upperKey: string]: true } = {};
  Object.keys(values).forEach((k) => (present[k.toUpperCase()] = true));
  const missing = CF_RULE_DEFAULTS.filter((r) => !present[r[0].toUpperCase()]);
  if (missing.length) {
    missing.forEach((r) => {
      cfAppendRule(layout, r[0], r[1], r[2]);
      values[r[0]] = r[1];
    });
    cfLog('rules', 'RULES_DEFAULTS_ADDED', `Added missing keys: ${missing.map((r) => r[0]).join(', ')}`);
  }
  return values;
}

/** Raw value of any rule key (case-insensitive), e.g. NAME_TOOL_EXISTING_UP_TO. '' if absent. */
function cfRuleValue(key: string): string {
  const v = cfRules().raw[key.toUpperCase()];
  return v === undefined || v === null ? '' : String(v).trim();
}

// ---------------------------------------------------------------------------
// Row checks shared by queue.ts and draftGenerator.ts
// ---------------------------------------------------------------------------

/** Read a Script Property; throws a clear error when a required one is missing. */
function cfGetProp(key: string, required = true): string {
  const value = PropertiesService.getScriptProperties().getProperty(key);
  if (required && !value) {
    throw new Error(`Missing Script Property "${key}". Add it in Apps Script → Project Settings → Script properties.`);
  }
  return value || '';
}

/** True when the row must never be contacted again (opt-out or a hard-stop stage). */
function cfIsHardStopped(row: CfRow): boolean {
  // Fail closed: if neither opt-out column can be found, nobody is contacted.
  const C = AUCTION_CFG.COL;
  if (!row.table.has(C.EMAIL_STATUS) && !row.table.has(C.OPT_OUT)) return true;
  if (row.table.has(C.EMAIL_STATUS) && cfEmailBlocked(row.str(C.EMAIL_STATUS))) return true;
  // Email Opt Out (merged into Email Status on Dec 15) still counts until Apply sheet updates runs.
  if (row.table.has(C.OPT_OUT) && cfTruthy(row.get(C.OPT_OUT))) return true;
  const stage = row.str(AUCTION_CFG.COL.STAGE);
  return (AUCTION_CFG.HARD_STOP_STAGES as readonly string[]).indexOf(stage) !== -1;
}

/**
 * 1:1 High-Touch = Ask is Sponsorship (AI-tailored opening, owner CC, never bulk-queued).
 * The old "Comms Track" column was removed; if it is ever added back, it takes precedence.
 */
function cfIsHighTouch(row: CfRow): boolean {
  if (row.table.has(AUCTION_CFG.COL.COMMS_TRACK)) {
    return row.str(AUCTION_CFG.COL.COMMS_TRACK) === AUCTION_CFG.HIGH_TOUCH_TRACK;
  }
  return row.str(AUCTION_CFG.COL.ASK).toLowerCase() === 'sponsorship';
}

/** Sent outreach emails so far. Only sentTracker.ts increments it, after a real send. */
function cfTouchCount(row: CfRow): number {
  const n = Number(row.get(AUCTION_CFG.COL.TOUCH_COUNT));
  return isNaN(n) ? 0 : n;
}

/** Primary Email, then Secondary Email (normalized, non-empty). */
function cfRowEmails(row: CfRow): string[] {
  return [row.str(AUCTION_CFG.COL.PRIMARY_EMAIL), row.str(AUCTION_CFG.COL.SECONDARY_EMAIL)]
    .map(cfNormalizeEmail)
    .filter((e, i, all) => e && all.indexOf(e) === i);
}

function cfContactName(row: CfRow): string {
  return [row.str(AUCTION_CFG.COL.FIRST_NAME), row.str(AUCTION_CFG.COL.LAST_NAME)].filter(Boolean).join(' ');
}

/**
 * CC email for the row's Owner, resolved live from 8_Rules_Config. Never throws.
 * Order: the owner cell itself if it is an email → OWNER_EMAIL_<Owner> → legacy short name
 * that matches the first name of exactly one owner with an email ("Sam" → "Sam Rivera").
 * When it returns no email, `reason` says why, for the 6_Agent_Log note.
 */
function cfResolveOwnerEmail(row: CfRow, rules: CfRules): { email: string; owner: string; reason: string } {
  return cfResolveOneOwner(row.str(AUCTION_CFG.COL.OWNER), rules);
}

/**
 * CC emails for every owner in a multi-select Owner cell ("Alex Kim, Sam Rivera").
 * The whole cell is tried first (legacy combined rules like "OWNER_EMAIL_Pat Lee , Robin"), then
 * each name split on , ; / & — each resolved like cfResolveOwnerEmail. Emails are de-duplicated;
 * `reasons` lists the owners that had no usable email. Never throws.
 */
function cfResolveOwnerEmails(row: CfRow, rules: CfRules): { emails: string[]; owners: string[]; reasons: string[] } {
  const cell = row.str(AUCTION_CFG.COL.OWNER);
  const whole = cfResolveOneOwner(cell, rules);
  if (whole.email) return { emails: [whole.email], owners: [cell], reasons: [] };
  const parts = cell
    .split(/\s*[,;\/&]\s*/)
    .map((s) => s.trim())
    .filter((s, i, all) => s && all.indexOf(s) === i);
  if (parts.length <= 1) return { emails: [], owners: [cell], reasons: [whole.reason] };
  const emails: string[] = [];
  const reasons: string[] = [];
  parts.forEach((p) => {
    const r = cfResolveOneOwner(p, rules);
    if (r.email) {
      if (emails.indexOf(r.email) === -1) emails.push(r.email);
    } else {
      reasons.push(`${p}: ${r.reason}`);
    }
  });
  return { emails, owners: parts, reasons };
}

function cfResolveOneOwner(ownerName: string, rules: CfRules): { email: string; owner: string; reason: string } {
  const owner = String(ownerName || '').trim();
  const key = owner.toLowerCase();
  if (cfIsEmail(owner)) return { email: owner.toLowerCase(), owner, reason: '' };
  if (CF_UNOWNED.indexOf(key) !== -1) return { email: '', owner, reason: 'Owner is blank/Unassigned' };
  if (rules.ownerEmails[key]) return { email: rules.ownerEmails[key], owner, reason: '' };

  if (key.indexOf(' ') === -1) {
    const matches = Object.keys(rules.ownerEmails).filter((n) => n.split(' ')[0] === key);
    if (matches.length === 1) return { email: rules.ownerEmails[matches[0]], owner, reason: '' };
  }
  const rule = CF_OWNER_EMAIL_PREFIX + owner;
  if (key in rules.ownerRows) {
    const raw = rules.ownerRows[key];
    return { email: '', owner, reason: raw ? `${rule} value "${raw}" is not a valid email` : `${rule} is blank` };
  }
  return { email: '', owner, reason: `${rule} is missing from ${AUCTION_CFG.SHEETS.RULES}` };
}

/** Owner's CC email, or '' (see cfResolveOwnerEmail). */
function cfOwnerEmail(row: CfRow, rules: CfRules): string {
  return cfResolveOwnerEmail(row, rules).email;
}

/**
 * If the row has no owner (blank or "Unassigned") and a CATEGORY_OWNER_<Category> rule exists,
 * writes that owner into Owner and logs it. Returns true when it assigned one.
 */
function cfApplyCategoryOwner(module: string, row: CfRow, rules: CfRules): boolean {
  const current = row.str(AUCTION_CFG.COL.OWNER);
  if (CF_UNOWNED.indexOf(current.toLowerCase()) === -1) return false;
  const category = row.str(AUCTION_CFG.COL.CATEGORY);
  const owner = category ? rules.categoryOwners[category.toLowerCase()] : '';
  if (!owner) return false;
  row.set(AUCTION_CFG.COL.OWNER, owner);
  cfLog(module, 'OWNER_ROUTED', `Owner "${current || 'blank'}" → "${owner}" via ${CF_CATEGORY_OWNER_PREFIX}${category}.`, row);
  return true;
}

function cfIsEmail(s: string): boolean {
  return /^[^\s@<>"]+@[^\s@<>"]+\.[^\s@<>"]+$/.test(String(s || '').trim());
}

type CfBlock = '' | 'stopped' | 'cap' | 'window' | 'cooldown';

/**
 * Why the row may not get another outreach email now ('' = it may).
 * 'cap' and 'window' are permanent: callers move the row to "Max Touches Reached".
 */
function cfOutreachBlock(row: CfRow, rules: CfRules, log: CfLogIndex, now: Date): CfBlock {
  if (cfIsHardStopped(row)) return 'stopped';
  if (cfTouchCount(row) >= rules.MAX_TOUCHES) return 'cap';
  const first = log.firstTouch[cfRowKey(row)];
  if (first && cfDaysBetween(first, now) > rules.MAX_WINDOW_DAYS) return 'window';
  const last = cfAsDate(row.get(AUCTION_CFG.COL.LAST_CONTACT));
  if (last && cfDaysBetween(last, now) < rules.COOLDOWN_DAYS) return 'cooldown';
  return '';
}

/** Moves a row that hit the touch cap or the window to "Max Touches Reached" and logs why. */
function cfMarkMaxTouches(module: string, row: CfRow, why: 'cap' | 'window', rules: CfRules): void {
  const oldStage = row.str(AUCTION_CFG.COL.STAGE);
  row.set(AUCTION_CFG.COL.STAGE, AUCTION_CFG.STAGE.MAX_TOUCHES);
  const detail =
    why === 'cap'
      ? `Touch Count ${cfTouchCount(row)} reached MAX_TOUCHES (${rules.MAX_TOUCHES}).`
      : `First sent email was more than MAX_WINDOW_DAYS (${rules.MAX_WINDOW_DAYS}) days ago.`;
  cfLog(module, 'MAX_TOUCHES', detail, row, { oldStage, newStage: AUCTION_CFG.STAGE.MAX_TOUCHES });
}
