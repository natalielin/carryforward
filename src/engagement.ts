/**
 * engagement.ts — engagement log and propensity score (Dec 15).
 *
 * 9_Engagement: one row per engagement event per contact (newest first), rebuilt from the
 * records each time Contact History refreshes: replies by kind (6_Agent_Log), out-of-office
 * replies, link clicks (CLICKED), gifts in OneCause (5_OneCause_Sync), email-assisted gifts
 * (a gift within SCORE_ASSIST_DAYS after a click), past years given (Prior Years Donated),
 * calls and visits (Last Touch Channel), plus bounces, invalid addresses and unsubscribes.
 *
 * Engagement Score (0..SCORE_CAP) = sum of points × fading weight, where weight halves every
 * SCORE_HALF_LIFE_DAYS (past years given don't fade). Every number is a SCORE_* rule in
 * 8_Rules_Config, so the scoring framework can be changed without code. Email Status decides
 * the edges: Bounced or Invalid address → SCORE_UNREACHABLE; Unsubscribed → blank (not scored).
 * Last Engaged = the date of the latest event that earned points.
 */

const CF_ENG_SCORE_COL = 'Engagement Score';
const CF_ENG_LAST_COL = 'Last Engaged';
const CF_ENG_HEADERS = ['Date', 'Contact_ID', 'Company Name', 'Event', 'Detail', 'Points', 'Weight', 'Counted'];
const CF_ENG_BANNER = 'About this tab: one row per engagement event (replies, clicks, gifts, calls, past years given), rebuilt with Contact History. Points come from the SCORE_ rules in 8_Rules_Config; Counted = Points × Weight (older events fade). View only.';

type CfEngEvent = { date: Date; id: string; company: string; event: string; detail: string; points: number; fades: boolean };

/** A SCORE_ rule as a number (negatives allowed), or its default. */
function cfScoreRule(key: string): number {
  const raw = cfRules().raw[key.toUpperCase()];
  const n = Number(raw);
  if (raw === undefined || raw === null || String(raw).trim() === '' || isNaN(n)) {
    const d = CF_RULE_DEFAULTS.filter((r) => r[0] === key)[0];
    return d ? Number(d[1]) : 0;
  }
  return n;
}

/** All engagement events, oldest first. */
function cfBuildEngagementEvents(): CfEngEvent[] {
  const C = AUCTION_CFG.COL;
  const S = (k: string) => cfScoreRule(k);
  const events: CfEngEvent[] = [];
  const crm = new CfTable(AUCTION_CFG.SHEETS.CRM);
  const company: { [id: string]: string } = {};
  crm.rows().forEach((r) => {
    const id = r.str(C.CONTACT_ID).toUpperCase();
    if (id) company[id] = r.str(C.COMPANY);
  });
  const add = (date: Date, id: string, event: string, detail: string, points: number, fades = true) => {
    const k = id.toUpperCase();
    if (!k || !(k in company)) return; // only contacts still in the sheet
    events.push({ date, id: k, company: company[k], event, detail, points, fades });
  };

  // 1. 6_Agent_Log (by position, as cfLog writes it).
  const clicks: { [id: string]: Array<{ when: Date; campaign: string }> } = {};
  const log = cfSheet(AUCTION_CFG.SHEETS.LOG);
  if (log && log.getLastRow() >= cfDataRow(log)) {
    const L = (h: string) => CF_LOG_HEADERS.indexOf(h);
    const D = cfDataRow(log);
    log.getRange(D, 1, log.getLastRow() - D + 1, CF_LOG_HEADERS.length).getValues().forEach((v) => {
      const id = String(v[L('Contact_ID')] || '').trim();
      const when = cfAsDate(v[L('Timestamp')] as CfCell);
      if (!id || !when) return;
      const note = String(v[L('Details')] || '').split(' | ')[0].trim().slice(0, 200);
      switch (String(v[L('Action')] || '').trim()) {
        case 'COMMITTED': return add(when, id, 'Said yes', note, S('SCORE_SAID_YES'));
        case 'NEEDS_INFO': return add(when, id, 'Asked a question', note, S('SCORE_QUESTION'));
        case 'OTHER': return add(when, id, 'Replied', note, S('SCORE_OTHER_REPLY'));
        case 'OUT_OF_OFFICE': return add(when, id, 'Out-of-office reply', note, S('SCORE_OUT_OF_OFFICE'));
        case 'DECLINED': return add(when, id, 'Said no', note, S('SCORE_SAID_NO'));
        case 'CLICKED':
          (clicks[id.toUpperCase()] = clicks[id.toUpperCase()] || []).push({ when, campaign: (note.match(/^([^:]+):/) || [])[1] || '' });
          return add(when, id, 'Clicked a link', note, S('SCORE_CLICK'));
        case 'BOUNCED': return add(when, id, 'Email bounced', note, 0);
        case 'ADDRESS_INVALID': return add(when, id, 'Invalid address', note, 0);
        case 'UNSUBSCRIBE':
        case 'OPTED_OUT': return add(when, id, 'Unsubscribed', note, 0);
      }
    });
  }

  // 2. Gifts in OneCause, and email-assisted gifts.
  const assistMs = S('SCORE_ASSIST_DAYS') * 86400000;
  if (cfSheet(AUCTION_CFG.SHEETS.ONECAUSE_SYNC)) {
    const g = new CfTable(AUCTION_CFG.SHEETS.ONECAUSE_SYNC);
    g.rows().forEach((r) => {
      const id = r.str('Contact_ID');
      const stage = r.str('Gift_Stage');
      if (!id || !stage || /^committed$/i.test(stage)) return;
      const when = cfAsDate(r.get('Date_Confirmed')) || cfAsDate(r.get('Last_OneCause_Sync'));
      if (!when) return;
      const what = r.str('Item_or_Sponsor_Title') || r.str('Contribution_Type') || 'gift';
      add(when, id, 'Gift in OneCause', `${what} (${stage})`, S('SCORE_GIFT_IN_ONECAUSE'));
      const before = (clicks[id.toUpperCase()] || []).filter((c) => c.when <= when && when.getTime() - c.when.getTime() <= assistMs);
      if (before.length) {
        const last = before[before.length - 1];
        add(when, id, 'Email-assisted gift', `${last.campaign ? last.campaign + ': ' : ''}${what}, clicked ${Math.round((when.getTime() - last.when.getTime()) / 86400000)} day(s) before`, S('SCORE_ASSISTED_GIFT'));
      }
    });
  }

  // 3. CRM: past years given and the last offline touch.
  const year = Number(cfAuctionYear());
  const counted = S('SCORE_PRIOR_YEARS_COUNTED');
  crm.rows().forEach((r) => {
    const id = r.str(C.CONTACT_ID);
    if (!id) return;
    (r.str(C.PRIOR_YEARS).match(/\b20\d\d\b/g) || [])
      .map(Number)
      .filter((y, i, all) => all.indexOf(y) === i && y < year && y >= year - counted)
      .forEach((y) => add(new Date(y, 3, 30), id, `Gave in ${y}`, 'Prior Years Donated', S('SCORE_PRIOR_YEAR'), false));
    const last = cfAsDate(r.get(C.LAST_CONTACT));
    const ch = r.str(C.LAST_TOUCH_CHANNEL);
    if (last && ch && ch !== 'Email') add(last, id, 'Call or visit', ch, S('SCORE_CALL_OR_VISIT'));
  });
  return events.sort((a, b) => a.date.getTime() - b.date.getTime());
}

/** Fading weight for an event of this age. */
function cfEngWeight(e: CfEngEvent, now: Date, halfLife: number): number {
  if (!e.fades || halfLife <= 0) return 1;
  const days = Math.max(0, (now.getTime() - e.date.getTime()) / 86400000);
  return Math.pow(0.5, days / halfLife);
}

/** Scores from events: id → { score ('' = not scored), last }. */
function cfScoreContacts(events: CfEngEvent[], now: Date): { [id: string]: { sum: number; last: Date | null } } {
  const half = cfScoreRule('SCORE_HALF_LIFE_DAYS');
  const out: { [id: string]: { sum: number; last: Date | null } } = {};
  events.forEach((e) => {
    const o = (out[e.id] = out[e.id] || { sum: 0, last: null });
    o.sum += e.points * cfEngWeight(e, now, half);
    if (e.points > 0 && e.fades && (!o.last || e.date > o.last)) o.last = e.date;
  });
  return out;
}

function cfEnsureEngagementColumns(): boolean {
  const crm = new CfTable(AUCTION_CFG.SHEETS.CRM);
  if (crm.has(CF_ENG_SCORE_COL) && crm.has(CF_ENG_LAST_COL)) return false;
  const sh = crm.sheet;
  const after = crm.has(CF_HISTORY_COL) ? crm.col(CF_HISTORY_COL) + 1 : crm.headers.length;
  const notes: { [h: string]: string } = {
    [CF_ENG_SCORE_COL]: 'How engaged this contact is, 0–100 (likelihood to give). Points per event and how fast they fade are the SCORE_ rules in 8_Rules_Config; the events are in 9_Engagement. Bounced or Invalid address = SCORE_UNREACHABLE; Unsubscribed = blank. Updated with Contact History.',
    [CF_ENG_LAST_COL]: 'Date of the latest event that earned engagement points (reply, click, gift, call or visit). Updated with Contact History.',
  };
  [CF_ENG_LAST_COL, CF_ENG_SCORE_COL].forEach((h) => {
    if (crm.has(h)) return;
    sh.insertColumnAfter(after);
    const head = sh.getRange(crm.headerRow, after + 1);
    sh.getRange(crm.headerRow, after).copyTo(head, SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);
    head.setValue(h).setNote(notes[h]);
    const n = Math.max(sh.getMaxRows() - crm.headerRow, 1);
    const col = sh.getRange(crm.dataRow, after + 1, n, 1).setBackground(CF_AI_FILL);
    col.setNumberFormat(h === CF_ENG_LAST_COL ? 'MMM d, yyyy' : '0');
  });
  cfResetHeaderRowCache();
  cfLog('engagement', 'ENGAGEMENT_COLUMNS_ADDED', `Added ${CF_ENG_SCORE_COL} and ${CF_ENG_LAST_COL} to ${AUCTION_CFG.SHEETS.CRM}.`);
  return true;
}

/** Rebuilds 9_Engagement and the Engagement Score / Last Engaged columns. Returns contacts scored. */
function cfUpdateEngagement(): number {
  cfEnsureEngagementColumns();
  const C = AUCTION_CFG.COL;
  const now = new Date();
  const events = cfBuildEngagementEvents();
  const half = cfScoreRule('SCORE_HALF_LIFE_DAYS');
  const cap = cfScoreRule('SCORE_CAP');
  const scores = cfScoreContacts(events, now);

  // 9_Engagement tab, newest first.
  const ss = cfSpreadsheet();
  let tab = cfSheet(AUCTION_CFG.SHEETS.ENGAGEMENT);
  if (!tab) tab = ss.insertSheet(AUCTION_CFG.SHEETS.ENGAGEMENT);
  tab.clearContents();
  tab.getRange(1, 1).setValue(CF_ENG_BANNER);
  tab.getRange(2, 1, 1, CF_ENG_HEADERS.length).setValues([CF_ENG_HEADERS]).setFontWeight('bold');
  const rows = events
    .slice()
    .reverse()
    .map((e) => {
      const w = cfEngWeight(e, now, half);
      return [e.date, e.id, e.company, e.event, e.detail, e.points, Math.round(w * 100) / 100, Math.round(e.points * w * 10) / 10] as CfCell[];
    });
  if (rows.length) {
    tab.getRange(3, 1, rows.length, CF_ENG_HEADERS.length).setValues(rows);
    tab.getRange(3, 1, rows.length, 1).setNumberFormat('MMM d, yyyy');
  }
  tab.setFrozenRows(2);
  cfResetHeaderRowCache();

  // CRM columns.
  const crm = new CfTable(AUCTION_CFG.SHEETS.CRM);
  const list = crm.rows();
  if (!list.length) return 0;
  const first = list[0].rowNumber;
  const last = list[list.length - 1].rowNumber;
  const sCol = crm.col(CF_ENG_SCORE_COL) + 1;
  const lCol = crm.col(CF_ENG_LAST_COL) + 1;
  const sVals = crm.sheet.getRange(first, sCol, last - first + 1, 1).getValues();
  const lVals = crm.sheet.getRange(first, lCol, last - first + 1, 1).getValues();
  let n = 0;
  list.forEach((r) => {
    const i = r.rowNumber - first;
    const id = r.str(C.CONTACT_ID).toUpperCase();
    if (!id) return;
    const status = r.str(C.EMAIL_STATUS);
    const sc = scores[id];
    let score: CfCell;
    if (status === CF_EMAIL_STATUS.UNSUBSCRIBED) score = '';
    else if (status === CF_EMAIL_STATUS.BOUNCED || status === CF_EMAIL_STATUS.INVALID) score = cfScoreRule('SCORE_UNREACHABLE');
    else score = Math.max(0, Math.min(cap, Math.round(sc ? sc.sum : 0)));
    sVals[i][0] = score;
    lVals[i][0] = sc && sc.last ? sc.last : '';
    n++;
  });
  crm.sheet.getRange(first, sCol, last - first + 1, 1).setValues(sVals);
  crm.sheet.getRange(first, lCol, last - first + 1, 1).setValues(lVals);
  // Results per campaign (Campaigns tab).
  try {
    const assisted: { [c: string]: number } = {};
    events.forEach((e) => {
      const m = e.event === 'Email-assisted gift' ? e.detail.match(/^(\d{2}-\d{3,}):/) : null;
      if (m) assisted[m[1]] = (assisted[m[1]] || 0) + 1;
    });
    cfUpdateCampaignResults(assisted);
  } catch (e) {
    cfLog('campaigns', 'WARN', 'Campaign results not updated: ' + e);
  }
  const scored = list.map((r) => sVals[r.rowNumber - first][0]).filter((v) => v !== '' && v !== null) as number[];
  const avg = scored.length ? Math.round((scored.reduce((a, b) => a + Number(b), 0) / scored.length) * 10) / 10 : 0;
  // A changed scoring rule shows up as a change in the average.
  const props = PropertiesService.getScriptProperties();
  const prev = props.getProperty('CF_ENG_LAST_AVG');
  props.setProperty('CF_ENG_LAST_AVG', String(avg));
  cfLog('engagement', 'ENGAGEMENT_SCORED', `${events.length} event(s), ${scored.length} contact(s) scored, average ${avg}${prev !== null && prev !== String(avg) ? ` (was ${prev})` : ''}.`);
  return n;
}
