/**
 * oneCauseSync.ts — menu item 6 and the nightly 2:00 AM (America/New_York) trigger.
 *
 * Uses the OneCause Public API (help.onecause.com/s/article/api-documentation):
 *   base   https://phaas-public-api.onecause.com/v2/organizations/{ONECAUSE_ORG_ID}
 *   auth   header "Authorization: api {ONECAUSE_API_KEY}" (key from OneCause → Integrations)
 *   pages  pageSize (max 1000) + pageNumber; stop when next_page_number is null
 *   limit  15 requests/second; HTTP 429 is retried after a short pause
 * The Public API is read-only (no endpoint creates records), so:
 *
 * 1. CSV HAND-OFF: every "Pending" row in 5_OneCause_Sync becomes "Ready for CSV Export"
 *    (to be entered in OneCause by CSV import or by hand).
 * 2. RECONCILE: pulls this event's gifts (ONECAUSE_EVENT_ID, sent as "vevt:{id}"):
 *    item donations (status, auction lots, sale price once the winner pays) and sponsorships /
 *    donations (unpaid or paid). Each gift is matched to 1_Master_CRM by Contact_ID (OneCause's
 *    External ID field, only if it equals a CRM Contact_ID; volunteers use External ID for sponsorship
 *    status, so in practice), then Primary/Secondary Email, then normalized Company Name. Matched
 *    contacts get Stage "In OneCause" and their unsent follow-up drafts are deleted.
 * 3. GIFT TRACKER: 5_OneCause_Sync keeps one row per gift with Gift_Stage
 *    Committed → In OneCause → Item received → Listed → Sold (items) or → Paid (sponsorships).
 *    Gifts entered straight into OneCause get a row too.
 *    Tickets, raffle, fixed-price and other purchases are ignored: they are not donor gifts.
 */
/** One gift as seen in OneCause: a donated item, or a sponsorship/donation (paid or unpaid). */
type CfOcGift = {
  kind: 'item' | 'sponsorship' | 'donation';
  id: string; // OneCause item_ID or activity source_id
  title: string;
  status: string; // item_status for items
  value: number; // fair market value (items) or amount (sponsorships/donations)
  raised: number; // auction sale share (items) or amount paid (sponsorships/donations)
  paid: boolean;
  lots: string[]; // lot numbers (items)
  supporterId: string;
  contactId: string; // our Contact_ID, from OneCause's External ID field when set
  email: string;
  company: string;
  /** Raw donor details, for adding a contact who isn't in 1_Master_CRM yet. */
  who?: { company: string; first: string; last: string };
};

/** A business supporter record in OneCause (org-wide, any year). */
type CfOcCompany = { id: string; name: string; email: string; contactId: string };

type CfOcResult = { pushed: number; csv: number; failed: number; matched: number; gifts?: number };

function syncWithOneCause(): CfOcResult {
  const result = cfWithLock('oneCauseSync', () => {
    cfEnsureSyncColumns();
    const push = cfOcPushPending(new CfTable(AUCTION_CFG.SHEETS.ONECAUSE_SYNC));
    const fetched = cfOcFetchGifts();
    const gifts = fetched.gifts;
    cfLog('oneCauseSync', 'FETCHED', `${gifts.length} gifts for the event (${gifts.filter((g) => g.kind === 'item').length} items, ${gifts.filter((g) => g.kind !== 'item').length} sponsorships/donations)`);

    const C = AUCTION_CFG.COL;
    // New contacts from OneCause first (A: donors not in the sheet; B: businesses added in
    // OneCause), because adding rows at the top shifts every row below.
    const addedContacts = cfOcAddNewContacts(gifts, fetched.companies);
    const crm = new CfTable(AUCTION_CFG.SHEETS.CRM);
    const crmRows = crm.rows();
    const crmById: { [id: string]: CfRow } = {};
    const crmByEmail: { [e: string]: CfRow } = {};
    const crmByCompany: { [c: string]: CfRow } = {};
    crmRows.forEach((r) => {
      const id = r.str(C.CONTACT_ID).toUpperCase();
      if (id) crmById[id] = r;
      cfRowEmails(r).forEach((e) => (crmByEmail[e] = crmByEmail[e] || r));
      const co = cfNormalizeCompany(r.str(C.COMPANY));
      if (co) crmByCompany[co] = crmByCompany[co] || r;
    });
    // A Contact_ID typed into a 5_OneCause_Sync row links that OneCause gift to the contact by hand
    // (for gifts whose email and company don't match anyone in 1_Master_CRM).
    const linked: { [ocItemId: string]: string } = {};
    new CfTable(AUCTION_CFG.SHEETS.ONECAUSE_SYNC).rows().forEach((r) => {
      const oc = r.str(AUCTION_CFG.SYNC_COL.OC_ITEM_ID).toLowerCase();
      const cid = r.str(AUCTION_CFG.SYNC_COL.CONTACT_ID).toUpperCase();
      if (oc && cid) linked[oc] = cid;
    });
    const crmFor = (g: CfOcGift): CfRow | undefined =>
      (g.contactId && crmById[g.contactId.toUpperCase()]) ||
      (linked[String(g.id).toLowerCase()] && crmById[linked[String(g.id).toLowerCase()]]) ||
      (g.email && crmByEmail[g.email]) ||
      (g.company && crmByCompany[g.company]) ||
      undefined;

    // 1. CRM: any gift in this season's OneCause event → Stage "In OneCause", follow-ups stop.
    let draftsByMsgId: { [msgId: string]: GoogleAppsScript.Gmail.GmailDraft } = {};
    try {
      draftsByMsgId = cfDraftIndex();
    } catch (e) {
      cfLog('oneCauseSync', 'WARN', 'Could not read drafts, so none were cancelled: ' + e);
    }
    let matched = 0;
    const done: { [rowNumber: number]: true } = {};
    gifts.forEach((g) => {
      const row = crmFor(g);
      if (!row || done[row.rowNumber]) return;
      done[row.rowNumber] = true;
      // Prospects are often added without an email; OneCause has it once they give. Fill it in
      // (gray = filled by the tool), never replacing an email already in the sheet.
      if (g.email && cfIsEmail(g.email) && !row.str(C.PRIMARY_EMAIL) && row.table.has(C.PRIMARY_EMAIL)) {
        row.set(C.PRIMARY_EMAIL, g.email);
        cfStyleCell(row.table, row.rowNumber, C.PRIMARY_EMAIL, 'ai');
        cfLog('oneCauseSync', 'EMAIL_FROM_ONECAUSE', `Primary Email was blank; filled ${g.email} from OneCause (${g.kind} "${g.title}").`, row, { review: true });
      }
      const oldStage = row.str(C.STAGE);
      if (oldStage === AUCTION_CFG.STAGE.IN_ONECAUSE) return;
      cfCancelFollowUps(row, draftsByMsgId);
      row.set(C.STAGE, AUCTION_CFG.STAGE.IN_ONECAUSE);
      cfLog('oneCauseSync', 'MATCHED', `${g.kind} "${g.title}" (${g.id}) · matched by ${g.contactId && crmById[g.contactId] ? 'Contact_ID' : g.email ? 'email' : 'company'}`, row, {
        oldStage,
        newStage: AUCTION_CFG.STAGE.IN_ONECAUSE,
      });
      matched++;
    });

    // 1b. Item Name (Dec 17): the donated items' names, as OneCause has them.
    try {
      cfSyncItemNames(gifts, crmFor);
    } catch (e) {
      cfLog('oneCauseSync', 'WARN', 'Item Name not updated: ' + e);
    }

    // 2. Gift tracker (5_OneCause_Sync): one row per gift, updated in place. New rows are
    //    added only after every in-place update, because adding shifts rows down.
    const added = cfOcUpdateTracker(gifts, crmFor);

    // 3. Snapshot for the Dashboard.
    try {
      PropertiesService.getScriptProperties().setProperty('CF_OC_SNAPSHOT', JSON.stringify({ ...fetched.totals, at: new Date().toISOString() }));
    } catch (e) {
      cfLog('oneCauseSync', 'WARN', 'Could not save the dashboard snapshot: ' + e);
    }
    try {
      cfUpdateContactHistory(); // gifts, stages and amounts show in Contact History
    } catch (e) {
      cfLog('contactHistory', 'WARN', 'Contact History refresh after the OneCause sync failed: ' + e);
    }
    cfLog('oneCauseSync', 'RUN_DONE', `matched ${matched} CRM rows · ${added} new tracker rows · ${push.csv} ready for CSV · new contacts from OneCause: ${addedContacts}`);
    return { ...push, matched, gifts: gifts.length };
  });
  try {
    cfRefreshDashboard();
  } catch (e) {
    cfLog('dashboard', 'ERROR', String(e));
  }
  return result || { pushed: 0, csv: 0, failed: 0, matched: 0 };
}

/** Updates 5_OneCause_Sync from OneCause. Returns how many new rows were added. */
function cfOcUpdateTracker(gifts: CfOcGift[], crmFor: (g: CfOcGift) => CfRow | undefined): number {
  const S = AUCTION_CFG.SYNC_COL;
  const ST = AUCTION_CFG.SYNC_STATUS;
  const GS = AUCTION_CFG.GIFT_STAGE;
  const C = AUCTION_CFG.COL;
  const sync = new CfTable(AUCTION_CFG.SHEETS.ONECAUSE_SYNC);
  const rows = sync.rows();
  const now = new Date();
  const claimed: { [rowNumber: number]: true } = {};
  const kindOf = (r: CfRow) => (/sponsor/i.test(r.str(S.CONTRIBUTION_TYPE)) ? 'sponsorship' : /donation$/i.test(r.str(S.CONTRIBUTION_TYPE)) && !/item/i.test(r.str(S.CONTRIBUTION_TYPE)) ? 'donation' : 'item');
  const fits = (r: CfRow, g: CfOcGift) => !r.str(S.CONTRIBUTION_TYPE) || kindOf(r) === g.kind || (g.kind === 'donation' && kindOf(r) === 'sponsorship');

  const byOcId: { [id: string]: CfRow } = {};
  rows.forEach((r) => {
    const id = r.str(S.OC_ITEM_ID).toLowerCase();
    if (id) byOcId[id] = r;
  });
  const findOpen = (g: CfOcGift, crmRow?: CfRow): CfRow | undefined => {
    const cid = (g.contactId || (crmRow ? crmRow.str(C.CONTACT_ID) : '')).toUpperCase();
    const open = rows.filter((r) => !claimed[r.rowNumber] && !r.str(S.OC_ITEM_ID) && fits(r, g));
    return (
      (cid && open.filter((r) => r.str(S.CONTACT_ID).toUpperCase() === cid)[0]) ||
      (g.email && open.filter((r) => cfNormalizeEmail(r.str(S.EMAIL)) === g.email)[0]) ||
      (g.company && open.filter((r) => cfNormalizeCompany(r.str(S.COMPANY)) === g.company)[0]) ||
      undefined
    );
  };

  const toAdd: Array<{ [h: string]: CfCell }> = [];
  gifts.forEach((g) => {
    const crmRow = crmFor(g);
    const row = byOcId[g.id.toLowerCase()] || findOpen(g, crmRow);
    const stage = cfOcGiftStage(g);
    if (row) {
      claimed[row.rowNumber] = true;
      const changed: string[] = [];
      const set = (h: string, v: CfCell) => {
        if (sync.has(h) && row.str(h) !== String(v === null ? '' : v)) {
          if (h === S.GIFT_STAGE || h === S.RAISED || h === S.LOTS) changed.push(`${h} ${row.str(h) || '(blank)'} → ${v === '' || v === null ? '(blank)' : v}`);
          row.set(h, v);
        }
      };
      set(S.OC_ITEM_ID, g.id);
      if (g.supporterId) set(S.OC_SUPPORTER_ID, g.supporterId);
      if (!row.str(S.CONTACT_ID) && crmRow) set(S.CONTACT_ID, crmRow.str(C.CONTACT_ID));
      set(S.STATUS, ST.SYNCED);
      set(S.GIFT_STAGE, stage);
      set(S.ITEM_STATUS, g.kind === 'item' ? g.status : g.paid ? 'paid' : 'unpaid');
      set(S.LOTS, g.lots.join(', '));
      set(S.RAISED, g.raised ? Math.round(g.raised * 100) / 100 : '');
      if (!row.str(S.ITEM_OR_TIER) && g.title) set(S.ITEM_OR_TIER, g.title);
      if (!row.str(S.ESTIMATED_VALUE) && g.value) set(S.ESTIMATED_VALUE, g.value);
      row.set(S.LAST_SYNC, now);
      // Direction tracking (Dec 15): OneCause → sheet changes are logged per contact.
      if (changed.length && row.str(S.CONTACT_ID)) {
        cfLog('oneCauseSync', 'FROM_ONECAUSE', `"${row.str(S.ITEM_OR_TIER) || g.title}": ${changed.join('; ')}`, row);
      }
    } else {
      // A gift entered straight into OneCause (not committed by email): track it too.
      toAdd.push({
        [S.CONTACT_ID]: crmRow ? crmRow.str(C.CONTACT_ID) : '',
        [S.STATUS]: ST.SYNCED,
        [S.GIFT_STAGE]: stage,
        [S.OC_ITEM_ID]: g.id,
        [S.OC_SUPPORTER_ID]: g.supporterId,
        [S.COMPANY]: crmRow ? crmRow.str(C.COMPANY) : '',
        [S.EMAIL]: g.email,
        [S.CONTRIBUTION_TYPE]: g.kind === 'item' ? 'Item Donation' : g.kind === 'sponsorship' ? 'Sponsorship' : 'Donation',
        [S.ITEM_OR_TIER]: g.title,
        [S.ESTIMATED_VALUE]: g.value || '',
        [S.ITEM_STATUS]: g.kind === 'item' ? g.status : g.paid ? 'paid' : 'unpaid',
        [S.LOTS]: g.lots.join(', '),
        [S.RAISED]: g.raised ? Math.round(g.raised * 100) / 100 : '',
        [S.LAST_SYNC]: now,
      });
    }
  });

  // Committed rows not (yet) found in OneCause keep Gift_Stage "Committed".
  rows.forEach((r) => {
    if (claimed[r.rowNumber] || r.str(S.OC_ITEM_ID)) return;
    if (r.str(S.GIFT_STAGE) !== GS.COMMITTED) r.set(S.GIFT_STAGE, GS.COMMITTED);
  });

  toAdd.forEach((rec) => sync.append(rec));
  // Gifts entered straight into OneCause: one FROM_ONECAUSE line per linked contact.
  if (toAdd.some((rec) => rec[S.CONTACT_ID])) {
    const fresh = new CfTable(AUCTION_CFG.SHEETS.ONECAUSE_SYNC);
    toAdd.forEach((rec) => {
      if (!rec[S.CONTACT_ID]) return;
      const r = fresh.rows().filter((x) => x.str(S.OC_ITEM_ID) === String(rec[S.OC_ITEM_ID]))[0];
      if (r) cfLog('oneCauseSync', 'FROM_ONECAUSE', `"${rec[S.ITEM_OR_TIER]}" recorded from OneCause (${rec[S.GIFT_STAGE]})`, r);
    });
  }
  const orphans = toAdd.filter((rec) => !rec[S.CONTACT_ID]);
  if (orphans.length) {
    cfLog(
      'oneCauseSync',
      'NO_CRM_MATCH',
      `${orphans.length} new OneCause gift(s) match no contact by email or company: ${orphans.map((r) => `"${r[S.ITEM_OR_TIER]}" (${r[S.EMAIL] || 'no email'})`).join('; ')}. Type the right Contact_ID in that 5_OneCause_Sync row; the next sync links it and fills a missing email.`,
      undefined,
      { review: true },
    );
  }
  return toAdd.length;
}

function cfOcGiftStage(g: CfOcGift): string {
  const GS = AUCTION_CFG.GIFT_STAGE;
  if (g.kind !== 'item') return g.paid ? GS.PAID : GS.IN_ONECAUSE;
  if (g.raised > 0) return GS.SOLD;
  if (g.lots.length) return GS.LISTED;
  if (/receiv/i.test(g.status)) return GS.RECEIVED;
  return GS.IN_ONECAUSE;
}

/** Adds the gift-tracker headers to the end of 5_OneCause_Sync if missing. Never moves columns. */
function cfEnsureSyncColumns(): void {
  const sheet = cfSheet(AUCTION_CFG.SHEETS.ONECAUSE_SYNC);
  if (!sheet) return;
  const S = AUCTION_CFG.SYNC_COL;
  const want = [S.GIFT_STAGE, S.ITEM_STATUS, S.LOTS, S.RAISED, S.LAST_SYNC];
  const width = Math.max(sheet.getLastColumn(), 1);
  const H = cfHeaderRow(sheet);
  const have = sheet.getRange(H, 1, 1, width).getValues()[0].map((h) => String(h).trim());
  const missing = want.filter((h) => have.indexOf(h) === -1);
  if (!missing.length) return;
  if (sheet.getMaxColumns() < width + missing.length) sheet.insertColumnsAfter(sheet.getMaxColumns(), width + missing.length - sheet.getMaxColumns());
  sheet.getRange(H, width + 1, 1, missing.length).setValues([missing]).setFontWeight('bold');
  cfLog('oneCauseSync', 'TRACKER_COLUMNS_ADDED', `Added ${missing.join(', ')} to ${sheet.getName()}.`);
}

/** Pending → "Ready for CSV Export": the Public API cannot create item donations or sponsorships. */
function cfOcPushPending(sync: CfTable): { pushed: number; csv: number; failed: number } {
  const S = AUCTION_CFG.SYNC_COL;
  const ST = AUCTION_CFG.SYNC_STATUS;
  const pending = sync.rows().filter((r) => r.str(S.STATUS) === ST.PENDING);
  pending.forEach((row) => row.set(S.STATUS, ST.CSV));
  if (pending.length) {
    cfLog('oneCauseSync', 'READY_FOR_CSV', `${pending.length} committed row(s) marked "${ST.CSV}". The OneCause Public API is read-only; import them in OneCause.`, undefined, { review: true });
  }
  return { pushed: 0, csv: pending.length, failed: 0 };
}

/** {base}/v2/organizations/{orgId} */
function cfOcOrgUrl(): string {
  const base = (cfGetProp(AUCTION_PROPS.ONECAUSE_BASE_URL, false) || AUCTION_CFG.ONECAUSE_DEFAULT_BASE_URL).replace(/\/$/, '');
  const org = cfGetProp(AUCTION_PROPS.ONECAUSE_ORG_ID).trim();
  return `${base}/v2/organizations/${encodeURIComponent(org)}`;
}

/** ONECAUSE_EVENT_ID with the "vevt:" prefix OneCause expects in filters ('' if not set). */
function cfOcEventFilter(): string {
  const id = cfGetProp(AUCTION_PROPS.ONECAUSE_EVENT_ID, false).trim();
  if (!id) return '';
  return id.toLowerCase().indexOf('vevt:') === 0 ? id : `vevt:${id}`;
}

/**
 * GETs every page of {org}/{path}. Retries HTTP 429 up to 3 times. Throws on other errors,
 * with a plain-language hint for 401/403/404.
 */
function cfOcGetAll(path: string, params: { [k: string]: string }): any[] {
  const key = cfGetProp(AUCTION_PROPS.ONECAUSE_API_KEY).trim();
  const out: any[] = [];
  for (let page = 1; page <= 50; page++) {
    const q = Object.keys(params)
      .filter((k) => params[k] !== '')
      .map((k) => `${k}=${encodeURIComponent(params[k]).replace(/%3A/gi, ':').replace(/%2C/gi, ',')}`)
      .concat([`pageSize=1000`, `pageNumber=${page}`])
      .join('&');
    const url = `${cfOcOrgUrl()}/${path}?${q}`;
    let resp: GoogleAppsScript.URL_Fetch.HTTPResponse | null = null;
    for (let attempt = 0; attempt < 4; attempt++) {
      resp = UrlFetchApp.fetch(url, { method: 'get', headers: { Authorization: `api ${key}` }, muteHttpExceptions: true });
      if (resp.getResponseCode() !== 429) break;
      Utilities.sleep(1500 * (attempt + 1));
    }
    const code = resp!.getResponseCode();
    const text = resp!.getContentText();
    if (code < 200 || code >= 300) throw new Error(`OneCause ${path} HTTP ${code}: ${cfOcHint(code)} ${text.slice(0, 300)}`);
    const json = JSON.parse(text);
    const items = cfOcItems(json);
    out.push(...items);
    // next_page_number may sit next to the list or one level up; a full page also means "more".
    const next = cfOcFindKey(json, 'next_page_number');
    if (!items.length || next === null || (next === undefined && items.length < 1000)) break;
  }
  return out;
}

/** First value of `key` anywhere in a response object (up to 3 levels deep), else undefined. */
function cfOcFindKey(json: any, key: string, depth = 0): any {
  if (!json || typeof json !== 'object' || Array.isArray(json) || depth > 3) return undefined;
  if (key in json) return json[key];
  for (const k of Object.keys(json)) {
    const v = cfOcFindKey(json[k], key, depth + 1);
    if (v !== undefined) return v;
  }
  return undefined;
}

/** The record array in a OneCause response, whatever it is called, up to 3 levels deep. */
function cfOcItems(json: any, depth = 0): any[] {
  if (Array.isArray(json)) return json;
  if (!json || typeof json !== 'object' || depth > 3) return [];
  for (const k of ['data', 'items', 'results', 'records', 'rows', 'events']) if (Array.isArray(json[k])) return json[k];
  const firstArray = Object.keys(json).filter((k) => Array.isArray(json[k]))[0];
  if (firstArray) return json[firstArray];
  for (const k of Object.keys(json)) {
    if (json[k] && typeof json[k] === 'object') {
      const inner = cfOcItems(json[k], depth + 1);
      if (inner.length) return inner;
    }
  }
  return [];
}

/** Shape of a raw response for troubleshooting: top-level keys and the start of the body. */
function cfOcDescribe(path: string): string {
  const key = cfGetProp(AUCTION_PROPS.ONECAUSE_API_KEY).trim();
  const url = `${cfOcOrgUrl()}/${path}?pageSize=5&pageNumber=1`;
  const resp = UrlFetchApp.fetch(url, { method: 'get', headers: { Authorization: `api ${key}` }, muteHttpExceptions: true });
  const text = resp.getContentText();
  let keys = '';
  try {
    const j = JSON.parse(text);
    keys = Array.isArray(j) ? `array of ${j.length}` : Object.keys(j || {}).join(', ');
  } catch (e) {
    keys = 'not JSON';
  }
  return `${path}: HTTP ${resp.getResponseCode()} · top-level: ${keys || '(empty)'}\n${text.slice(0, 400)}`;
}

function cfOcHint(code: number): string {
  if (code === 401) return 'The API key was rejected. Keys stop working if they are regenerated or deleted, or if the OneCause user who made them is removed or changes their OneCause password.';
  if (code === 403) return 'The key is not allowed here. Check ONECAUSE_ORG_ID and that the key was made by an Admin.';
  if (code === 404) return 'Not found. Check ONECAUSE_ORG_ID (and ONECAUSE_EVENT_ID).';
  return '';
}

/** Paid/unpaid activity types that are committed gifts (not tickets, raffle, fixed price…). */
const CF_OC_SPONSOR_TYPES = ['sponsorship', 'vevt-sponsor-attachment-event-sale'];
const CF_OC_DONATION_TYPES = ['donation', 'offline donation', 'vevt-donation'];
const CF_OC_AUCTION_TYPES = ['silent auction', 'live auction'];

/** Strips OneCause ID prefixes ("supp:", "vevt:", "fundrunlot:", …) and lower-cases. */
function cfOcId(v: unknown): string {
  return String(v === null || v === undefined ? '' : v)
    .trim()
    .replace(/^[a-z0-9]+:\s*/i, '')
    .toLowerCase();
}

/** OneCause's External ID, upper-cased. Only counts as a match if that Contact_ID is in 1_Master_CRM, so any ID format works. */
function cfOcContactId(v: unknown): string {
  const s = String(v === null || v === undefined ? '' : v).trim();
  return s.length <= 40 ? s.toUpperCase() : '';
}

/**
 * This event's gifts: item donations (with lots and auction sales) plus sponsorships and
 * donations (paid, or still unpaid). Also returns event totals for the Dashboard.
 */
function cfOcFetchGifts(): { gifts: CfOcGift[]; companies: CfOcCompany[]; totals: { [k: string]: unknown } } {
  const event = cfOcEventFilter();
  if (!event) {
    throw new Error('ONECAUSE_EVENT_ID is not set. Run School Auction → Admin: Test OneCause connection to list your events and their IDs.');
  }

  // External IDs (our Contact_ID) live on OneCause supporter / company records.
  const extById: { [id: string]: string } = {};
  const companies: CfOcCompany[] = [];
  const pick = (r: any, keys: string[]) => keys.map((k) => String(r[k] || '').trim()).filter(Boolean)[0] || '';
  cfOcGetAll('supporters/individuals', {}).forEach((s) => {
    const cid = cfOcContactId(s.supporter_external_id);
    if (cid) extById[cfOcId(s.supporter_id)] = cid;
  });
  cfOcGetAll('supporters/companies', {}).forEach((s) => {
    const cid = cfOcContactId(s.external_company_id);
    if (cid) extById[cfOcId(s.identity_company_id)] = cid;
    companies.push({
      id: cfOcId(s.identity_company_id),
      name: pick(s, ['company_name', 'name', 'identity_company_name']),
      email: cfNormalizeEmail(pick(s, ['company_email', 'identity_email', 'email', 'primary_contact_email'])),
      contactId: cid,
    });
  });
  const extFor = (...ids: unknown[]) => ids.map((i) => extById[cfOcId(i)]).filter(Boolean)[0] || '';

  const paidRows = cfOcGetAll('supporters/activities-v3', { originIDs: event }).filter(
    (r) => String(r.payment_status || '').toLowerCase() !== 'refunded' && !r.refund_id,
  );
  const unpaidRows = cfOcGetAll('unpaid-items', { eventID: event });
  const type = (r: any) => String(r.purchased_item_type || '').toLowerCase();

  // Auction sales per lot (paid only: unpaid wins do not say which lot they are for).
  const salesByLot: { [lotId: string]: number } = {};
  paidRows
    .filter((r) => CF_OC_AUCTION_TYPES.indexOf(type(r)) !== -1)
    .forEach((r) => {
      // A win's lot ID is in source_id (aucl:…) when source is "lot"; purchased_item_id is the purchase.
      const lot = cfOcId(String(r.source || '').toLowerCase() === 'lot' ? r.source_id : r.source_id || r.purchased_item_id);
      if (lot) salesByLot[lot] = (salesByLot[lot] || 0) + (Number(r.activity_price_in_dollars) || 0);
    });

  // Items, with their lots; a lot shared by several items splits its sale evenly.
  const rawItems = cfOcGetAll('item-donations', { eventID: event, includeAllItems: 'true' }).filter(
    (r) => !/(reject|declin|delet|cancel)/i.test(String(r.item_status || '')),
  );
  const itemLots = rawItems.map((r) => cfOcLots(r.auction_allocations));
  const itemsPerLot: { [lotId: string]: number } = {};
  itemLots.forEach((lots) => lots.forEach((l) => (itemsPerLot[l.id] = (itemsPerLot[l.id] || 0) + 1)));

  const gifts: CfOcGift[] = rawItems.map((r, i) => {
    const lots = itemLots[i];
    const raised = lots.reduce((sum, l) => sum + (salesByLot[l.id] || 0) / (itemsPerLot[l.id] || 1), 0);
    return {
      kind: 'item',
      id: cfOcId(r.item_ID || r.item_id),
      title: String(r.item_name || ''),
      status: String(r.item_status || '').toLowerCase(),
      value: Number(r.value) || 0,
      raised,
      paid: raised > 0,
      lots: lots.map((l) => l.number || l.id.slice(0, 8)),
      supporterId: cfOcId(r.donor_supporter_id),
      contactId: extFor(r.donor_supporter_id),
      email: cfNormalizeEmail(String(r.donor_email || '')),
      company: cfNormalizeCompany(String(r.donor_company_name || '')),
      who: { company: pick(r, ['donor_company_name']), first: pick(r, ['donor_first_name', 'first_name']), last: pick(r, ['donor_last_name', 'last_name']) },
    } as CfOcGift;
  });

  // Sponsorships and donations: paid ones, plus unpaid ones not yet paid (same source_id).
  const seen: { [sourceId: string]: true } = {};
  const asGift = (r: any, paid: boolean): CfOcGift => {
    const t = type(r);
    const amount = Number(paid ? r.activity_total_amount_in_dollars || r.activity_price_in_dollars : r.activity_price_in_dollars) || 0;
    return {
      kind: CF_OC_SPONSOR_TYPES.indexOf(t) !== -1 ? 'sponsorship' : 'donation',
      id: cfOcId(r.source_id),
      title: String(r.activity_detail || r.activity_details || r.purchased_item_name || r.integration_description || r.description || ''),
      status: paid ? 'paid' : 'unpaid',
      value: amount,
      raised: paid ? amount : 0,
      paid,
      lots: [],
      supporterId: cfOcId(r.supporter_identity_company_id || r.supporter_id),
      contactId: cfOcContactId(r.external_company_id) || cfOcContactId(r.external_supporter_id) || extFor(r.supporter_identity_company_id, r.supporter_id),
      email: cfNormalizeEmail(String(r.supporter_identity_email || '')),
      company: cfNormalizeCompany(String(r.supporter_company_name || '')),
      who: { company: pick(r, ['supporter_company_name']), first: pick(r, ['supporter_first_name', 'first_name']), last: pick(r, ['supporter_last_name', 'last_name']) },
    };
  };
  const isGift = (r: any) => CF_OC_SPONSOR_TYPES.indexOf(type(r)) !== -1 || CF_OC_DONATION_TYPES.indexOf(type(r)) !== -1;
  paidRows.filter(isGift).forEach((r) => {
    const g = asGift(r, true);
    seen[g.id] = true;
    gifts.push(g);
  });
  unpaidRows.filter(isGift).forEach((r) => {
    const g = asGift(r, false);
    if (!seen[g.id]) gifts.push(g);
  });

  const sum = (list: CfOcGift[], f: (g: CfOcGift) => number) => Math.round(list.reduce((s, g) => s + f(g), 0) * 100) / 100;
  const items = gifts.filter((g) => g.kind === 'item');
  const sponsorships = gifts.filter((g) => g.kind === 'sponsorship');
  let eventInfo: any = {};
  try {
    const want = event.replace(/^vevt:/i, '').toLowerCase();
    eventInfo = cfOcGetAll('events', {}).filter((e) => cfOcId(e.event_id) === want)[0] || {};
  } catch (e) {
    eventInfo = {};
  }
  return {
    gifts,
    companies,
    totals: {
      eventName: eventInfo.event_name || '',
      eventDate: eventInfo.event_date || '',
      goal: Number(eventInfo.goal_total_donations_amount_in_dollars) || 0,
      donationsTotal: Number(eventInfo.total_donations_amount_in_dollars) || 0,
      itemCount: items.length,
      itemValue: sum(items, (g) => g.value),
      itemsListed: items.filter((g) => g.lots.length).length,
      auctionSales: sum(items, (g) => g.raised),
      sponsorshipCount: sponsorships.length,
      sponsorshipsPaid: sum(sponsorships, (g) => g.raised),
      sponsorshipsCommitted: sum(sponsorships, (g) => g.value),
    },
  };
}

/** Parses an item's auction_allocations (JSON) into lot IDs and numbers. Tolerant of field names. */
function cfOcLots(raw: unknown): Array<{ id: string; number: string }> {
  let list: any = raw;
  if (typeof raw === 'string') {
    try {
      list = JSON.parse(raw);
    } catch (e) {
      return [];
    }
  }
  if (!Array.isArray(list)) list = list && typeof list === 'object' ? [list] : [];
  return list
    .map((o: any) => ({
      id: cfOcId(o.lot_id || o.lotId || o.auction_lot_id || o.id || (o.lot && o.lot.id)),
      number: String(o.lot_number || o.lotNumber || o.number || (o.lot && o.lot.number) || ''),
    }))
    .filter((l: { id: string }) => l.id);
}

/**
 * Admin check: calls the Events list endpoint and returns a readable summary
 * (never shows the key). Used by the "Admin: Test OneCause connection" menu item.
 */
function cfOcTestConnection(): string {
  const events = cfOcGetAll('events', {});
  const want = cfOcEventFilter().replace(/^vevt:/i, '').toLowerCase();
  const lines = events.slice(0, 15).map((e) => {
    const id = String(e.event_id || '').replace(/^vevt:\s*/i, '');
    const mark = want && id.toLowerCase() === want ? '  ← ONECAUSE_EVENT_ID' : '';
    return `• ${e.event_name || '(no name)'} | ${e.event_date || ''} | ${e.site_status || ''}${e.test_event === true || e.test_event === 'TRUE' ? ' | test' : ''}\n   ${id}${mark}`;
  });
  const found = want && events.some((e) => String(e.event_id || '').replace(/^vevt:\s*/i, '').toLowerCase() === want);
  const status = !want
    ? 'ONECAUSE_EVENT_ID is not set: copy the current auction\'s ID below into Script properties.'
    : found
      ? 'ONECAUSE_EVENT_ID matches an event below.'
      : 'ONECAUSE_EVENT_ID does not match any event below: replace it with the right ID.';
  if (!events.length) {
    // Nothing readable came back: show what OneCause actually returned, for troubleshooting.
    const org = cfGetProp(AUCTION_PROPS.ONECAUSE_ORG_ID).trim();
    let detail = '';
    for (const path of ['events', 'fundraisers', 'supporters/companies']) {
      try {
        detail += '\n\n' + cfOcDescribe(path);
      } catch (e) {
        detail += `\n\n${path}: ${e}`;
      }
    }
    cfLog('menu', 'ONECAUSE_EMPTY', `Org ID ${org}.${detail}`.slice(0, 4000));
    return (
      `Connected, but OneCause returned no events for Org ID ${org}.\n` +
      `Check that ONECAUSE_ORG_ID is the Organization ID shown next to your key under OneCause → Integrations.` +
      detail
    );
  }
  return `Connected. ${events.length} event(s) in your OneCause account.\n${status}\n\n${lines.join('\n')}`;
}

/** Deletes the row's unsent outreach draft (if any) and clears Draft Link. */
function cfCancelFollowUps(row: CfRow, drafts: { [msgId: string]: GoogleAppsScript.Gmail.GmailDraft }): void {
  const msgId = cfDraftMsgId(row);
  if (!msgId) return;
  const draft = drafts[msgId];
  if (draft) {
    draft.deleteDraft();
    cfLog('oneCauseSync', 'FOLLOW_UP_CANCELLED', 'Deleted unsent draft.', row);
  }
  row.set(AUCTION_CFG.COL.DRAFT_LINK, '');
}

// ---------------------------------------------------------------------------
// New contacts from OneCause (Dec 15). One way: OneCause → 1_Master_CRM.
//  A. Anyone who gives in OneCause (item, sponsorship, donation) and matches no contact.
//  B. Businesses added in OneCause after the first run (the first run records every existing
//     business as already seen, so past years' companies don't flood the sheet).
// Identity: OneCause External ID (= Contact_ID), then email (primary or secondary), then company
// name (normalized). A match never creates a second row; it only fills blank cells.
// ---------------------------------------------------------------------------

const CF_OC_SEEN_PROP = 'CF_OC_COMPANIES_SEEN';

/** Seen OneCause company IDs, stored as short prefixes across several properties (9 KB limit each). */
function cfOcSeenCompanies(): { [idPrefix: string]: true } {
  const props = PropertiesService.getScriptProperties();
  const out: { [k: string]: true } = {};
  for (let i = 0; i < 20; i++) {
    const v = props.getProperty(`${CF_OC_SEEN_PROP}_${i}`);
    if (v === null) break;
    v.split(',').filter(Boolean).forEach((k) => (out[k] = true));
  }
  return out;
}

function cfOcSaveSeenCompanies(seen: { [k: string]: true }): void {
  const props = PropertiesService.getScriptProperties();
  const keys = Object.keys(seen);
  const chunks: string[] = [];
  let cur = '';
  keys.forEach((k) => {
    if (cur.length + k.length + 1 > 8000) {
      chunks.push(cur);
      cur = '';
    }
    cur += (cur ? ',' : '') + k;
  });
  chunks.push(cur);
  for (let i = 0; i < 20; i++) {
    if (i < chunks.length) props.setProperty(`${CF_OC_SEEN_PROP}_${i}`, chunks[i]);
    else if (props.getProperty(`${CF_OC_SEEN_PROP}_${i}`) !== null) props.deleteProperty(`${CF_OC_SEEN_PROP}_${i}`);
  }
}

/** Adds contacts for A and B. Returns how many were added. */
function cfOcAddNewContacts(gifts: CfOcGift[], companies: CfOcCompany[]): number {
  const C = AUCTION_CFG.COL;
  const crm = new CfTable(AUCTION_CFG.SHEETS.CRM);
  const ids: { [id: string]: true } = {};
  const emails: { [e: string]: true } = {};
  const cos: { [c: string]: true } = {};
  crm.rows().forEach((r) => {
    const id = r.str(C.CONTACT_ID).toUpperCase();
    if (id) ids[id] = true;
    cfRowEmails(r).forEach((e) => (emails[e] = true));
    const co = cfNormalizeCompany(r.str(C.COMPANY));
    if (co) cos[co] = true;
  });
  const known = (contactId: string, email: string, company: string) =>
    (contactId && ids[contactId.toUpperCase()]) || (email && emails[email]) || (company && cos[cfNormalizeCompany(company)]);
  const remember = (email: string, company: string) => {
    if (email) emails[email] = true;
    const co = cfNormalizeCompany(company);
    if (co) cos[co] = true;
  };
  const add = (rec: { company: string; first: string; last: string; email: string; stage: string; goal: string; source: string; why: string }) => {
    const t = new CfTable(AUCTION_CFG.SHEETS.CRM);
    const id = cfNextContactId(t);
    t.append({
      [C.CONTACT_ID]: id,
      [C.DATE_ADDED]: new Date(),
      [C.COMPANY]: rec.company || (rec.email ? rec.email.split('@')[1] : ''),
      [C.FIRST_NAME]: rec.first,
      [C.LAST_NAME]: rec.last,
      [C.PRIMARY_EMAIL]: rec.email,
      [C.ASK]: rec.goal,
      [C.PROSPECT_SOURCE]: rec.source,
      // OneCause has no owner field: new contacts go to ONECAUSE_DEFAULT_OWNER (General Admin).
      [C.OWNER]: cfRuleValue('ONECAUSE_DEFAULT_OWNER') || 'General Admin',
      [C.STAGE]: rec.stage,
      [C.EMAIL_STATUS]: CF_EMAIL_STATUS.OPTED_IN,
      [C.TOUCH_COUNT]: 0,
    });
    const added = new CfTable(AUCTION_CFG.SHEETS.CRM).rows().filter((r) => r.str(C.CONTACT_ID) === id)[0];
    cfLog('oneCauseSync', 'CONTACT_FROM_ONECAUSE', `${id} added from OneCause: ${rec.why}.`, added);
    remember(rec.email, rec.company);
    return id;
  };

  let n = 0;
  // A. Donors who match no contact.
  gifts.forEach((g) => {
    const company = (g.who && g.who.company) || '';
    if (!g.email && !company) return;
    if (known(g.contactId, g.email, company)) return;
    add({
      company,
      first: (g.who && g.who.first) || '',
      last: (g.who && g.who.last) || '',
      email: g.email,
      stage: AUCTION_CFG.STAGE.IN_ONECAUSE,
      goal: g.kind === 'item' ? 'Item Donation' : 'Sponsorship',
      source: CF_SOURCE.OC_DONOR,
      why: `${g.kind} "${g.title}" given in OneCause`,
    });
    n++;
  });

  // B. Businesses added in OneCause since the first run.
  const seen = cfOcSeenCompanies();
  const first = Object.keys(seen).length === 0;
  let newlySeen = 0;
  companies.forEach((c) => {
    const key = c.id.slice(0, 10);
    if (!c.id || seen[key]) return;
    seen[key] = true;
    newlySeen++;
    if (first) return; // baseline: everything already in OneCause counts as seen
    if (!c.name && !c.email) return;
    if (known(c.contactId, c.email, c.name)) return;
    add({ company: c.name, first: '', last: '', email: c.email, stage: AUCTION_CFG.STAGE.NEW, goal: '', source: CF_SOURCE.OC_BUSINESS, why: `business "${c.name}" added in OneCause` });
    n++;
  });
  if (newlySeen) cfOcSaveSeenCompanies(seen);
  if (first && newlySeen) {
    cfLog('oneCauseSync', 'COMPANY_BASELINE', `First run: ${newlySeen} businesses already in OneCause recorded as seen. From now on, businesses added in OneCause become contacts here.`);
  }
  return n;
}
