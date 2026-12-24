/**
 * contactHistory.ts — Contact History: one plain-English cell per contact (Dec 15).
 *
 * Admin → Run now → Update contact history rewrites the "Contact History" column in
 * 1_Master_CRM from records only (no AI): 6_Agent_Log (added, emails sent, replies, stage
 * changes, opt-outs, bounces, merges, volunteer updates), 5_OneCause_Sync (gifts, amounts),
 * the CRM's Last Touch Date / Channel (calls and visits) and Historic Notes Summary (2024–2026).
 * Newest season first. A season runs July–June and is named for the spring auction
 * (an email sent Dec 2026 belongs to 2027). Safe to run any time; nothing else changes.
 */

const CF_HISTORY_COL = 'Contact History';
const CF_HISTORY_MAX_CHARS = 5000;

/** Auction season a date belongs to: July onward counts toward next spring's auction. */
function cfSeasonOf(d: Date): number {
  return d.getMonth() >= 6 ? d.getFullYear() + 1 : d.getFullYear();
}

function cfShortDate(d: Date): string {
  return Utilities.formatDate(d, Session.getScriptTimeZone(), 'MMM d');
}

/** Adds the Contact History column after Historic Notes Summary (or at the end). Returns true if added. */
function cfEnsureContactHistoryColumn(): boolean {
  const crm = new CfTable(AUCTION_CFG.SHEETS.CRM);
  if (crm.has(CF_HISTORY_COL)) return false;
  const sh = crm.sheet;
  const C = AUCTION_CFG.COL;
  const after = crm.has(C.HISTORIC_NOTES) ? crm.col(C.HISTORIC_NOTES) + 1 : crm.headers.length; // 1-based
  sh.insertColumnAfter(after);
  const head = sh.getRange(crm.headerRow, after + 1);
  sh.getRange(crm.headerRow, after).copyTo(head, SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);
  head
    .setValue(CF_HISTORY_COL)
    .setNote(
      'Plain-English history of this contact, newest season first: when added, emails sent, replies, gifts and amounts, calls and visits, opt-outs, plus 2024–2026 notes. Written by Admin → Run now → Update contact history from 6_Agent_Log, 5_OneCause_Sync and this sheet (no AI). Edits here are overwritten on the next update; add notes elsewhere.',
    );
  const n = Math.max(sh.getMaxRows() - crm.headerRow, 1);
  sh.getRange(crm.dataRow, after + 1, n, 1).setBackground(CF_AI_FILL).setWrap(false);
  cfResetHeaderRowCache();
  cfLog('contactHistory', 'HISTORY_COLUMN_ADDED', `Added ${CF_HISTORY_COL} to ${AUCTION_CFG.SHEETS.CRM}.`);
  return true;
}

type CfSeasonFacts = {
  added?: Date;
  sent: number;
  lastSent?: Date;
  replies: string[];
  milestones: string[];
  gifts: string[];
  offline?: string;
};

/** Builds the history text for every contact. Returns Contact_ID (upper case) → text. */
function cfBuildContactHistories(): { [id: string]: string } {
  const C = AUCTION_CFG.COL;
  const seasons: { [id: string]: { [season: number]: CfSeasonFacts } } = {};
  const facts = (id: string, d: Date): CfSeasonFacts => {
    const k = id.toUpperCase();
    const s = cfSeasonOf(d);
    seasons[k] = seasons[k] || {};
    seasons[k][s] = seasons[k][s] || { sent: 0, replies: [], milestones: [], gifts: [] };
    return seasons[k][s];
  };
  const push = (list: string[], line: string) => {
    if (list.indexOf(line) === -1) list.push(line);
  };

  // Seasons before the log started (Dec 2026 → 2027) are kept as written: the old sheet's notes.
  let firstLogSeason = cfSeasonOf(new Date());

  // 1. 6_Agent_Log, read oldest first so lines run in time order within a season.
  const log = cfSheet(AUCTION_CFG.SHEETS.LOG);
  if (log && log.getLastRow() >= cfDataRow(log)) {
    // Read by position (CF_LOG_HEADERS order), as cfLog writes it.
    const L = (h: string) => CF_LOG_HEADERS.indexOf(h);
    const D = cfDataRow(log);
    const values = log.getRange(D, 1, log.getLastRow() - D + 1, CF_LOG_HEADERS.length).getValues().reverse();
    values.forEach((v) => {
      const id = String(v[L('Contact_ID')] || '').trim();
      const when = cfAsDate(v[L('Timestamp')] as CfCell);
      if (when) firstLogSeason = Math.min(firstLogSeason, cfSeasonOf(when));
      if (!id || !when) return;
      const ev = String(v[L('Action')] || '').trim();
      const note = String(v[L('Details')] || '').trim();
      const newStage = String(v[L('New Stage')] || '').trim();
      const f = facts(id, when);
      const day = cfShortDate(when);
      const short = (s: string) => {
        const x = s.split(' | ')[0].replace(/\s+/g, ' ').trim();
        return x.length > 300 ? x.slice(0, 297) + '…' : x;
      };
      switch (ev) {
        case 'CONTACT_ID_ASSIGNED':
        case 'VOLUNTEER_ADDED':
        case 'CONTACT_FROM_ONECAUSE':
          if (!f.added) f.added = when;
          if (ev === 'VOLUNTEER_ADDED') push(f.milestones, `Added by a volunteer ${day}`);
          if (ev === 'CONTACT_FROM_ONECAUSE') push(f.milestones, `From OneCause: added as a contact ${day}`);
          return;
        case 'TOUCH_SENT':
          f.sent++;
          f.lastSent = when;
          return;
        case 'COMMITTED':
          push(f.replies, `Said yes ${day}${note ? ` (${short(note)})` : ''}`);
          return;
        case 'DECLINED':
          push(f.replies, `Said no ${day}${note ? ` (${short(note)})` : ''}`);
          return;
        case 'NEEDS_INFO':
          push(f.replies, `Asked a question ${day}${note ? ` (${short(note)})` : ''}`);
          return;
        case 'OTHER':
          push(f.replies, `Replied ${day}${note ? ` (${short(note)})` : ''}`);
          return;
        case 'UNSUBSCRIBE':
        case 'OPTED_OUT':
          push(f.milestones, `Unsubscribed ${day}`);
          return;
        case 'OPTED_IN':
          push(f.milestones, `Opted in ${day}`);
          return;
        case 'BOUNCED':
          push(f.milestones, `Email bounced ${day}`);
          return;
        case 'THANKS_DRAFTED':
          push(f.milestones, `Thank-you drafted ${day}`);
          return;
        case 'VOLUNTEER_UPDATE':
          push(f.milestones, `Volunteer update ${day}${note ? ` (${short(note)})` : ''}`);
          return;
        // Which way data moved between OneCause and this sheet (Dec 15).
        case 'MATCHED': {
          const title = (note.match(/"([^"]+)"/) || [])[1];
          push(f.milestones, `From OneCause: gift found${title ? ` (${title})` : ''}, stage set to In OneCause ${day}`);
          return;
        }
        case 'EMAIL_FROM_ONECAUSE':
          push(f.milestones, `From OneCause: email filled in ${day}`);
          return;
        case 'FROM_ONECAUSE':
          push(f.milestones, `From OneCause: ${short(note)} ${day}`);
          return;
        case 'SENT_TO_ONECAUSE':
          push(f.milestones, `To OneCause: ${short(note)} ${day}`);
          return;
        case 'MERGED':
          push(f.milestones, `Merged with a duplicate ${day}`);
          return;
      }
      if (['On Hold', 'Max Touches Reached', 'In OneCause'].indexOf(newStage) !== -1) {
        push(f.milestones, `${newStage === 'In OneCause' ? 'Gift entered in OneCause' : newStage} ${day}`);
      }
    });
  }

  // 2. Gift tracker.
  if (cfSheet(AUCTION_CFG.SHEETS.ONECAUSE_SYNC)) {
    const g = new CfTable(AUCTION_CFG.SHEETS.ONECAUSE_SYNC);
    g.rows().forEach((r) => {
      const id = r.str('Contact_ID');
      if (!id) return;
      const when = cfAsDate(r.get('Date_Confirmed')) || cfAsDate(r.get('Last_OneCause_Sync')) || new Date();
      const what = r.str('Item_or_Sponsor_Title') || r.str('Contribution_Type') || 'a gift';
      const stage = r.str('Gift_Stage');
      const raised = Number(String(r.get('Amount_Raised') ?? '').replace(/[$,\s]/g, ''));
      const amount = raised > 0 ? `, raised $${Math.round(raised).toLocaleString('en-US')}` : '';
      push(facts(id, when).gifts, `Gift: ${what}${stage ? ` (${stage}${amount})` : amount}`);
    });
  }

  // 3. CRM: offline touches, then assemble with Historic Notes.
  const crm = new CfTable(AUCTION_CFG.SHEETS.CRM);
  const out: { [id: string]: string } = {};
  crm.rows().forEach((r) => {
    const id = r.str(C.CONTACT_ID);
    if (!id) return;
    const last = cfAsDate(r.get(C.LAST_CONTACT));
    const channel = r.str(C.LAST_TOUCH_CHANNEL);
    if (last && channel && channel !== 'Email') facts(id, last).offline = `Last ${channel.toLowerCase()} touch ${cfShortDate(last)}`;
    const added = cfAsDate(r.get(C.DATE_ADDED));
    if (added) {
      const f = facts(id, added);
      if (!f.added || added < f.added) f.added = added;
    }

    const mine = seasons[id.toUpperCase()] || {};
    const lines: string[] = [];
    Object.keys(mine)
      .map(Number)
      .sort((a, b) => b - a)
      .forEach((s) => {
        const f = mine[s];
        const parts: string[] = [];
        if (f.added) parts.push(`Added ${cfShortDate(f.added)}`);
        if (f.sent) parts.push(`Emailed ${f.sent === 1 ? 'once' : `${f.sent} times`}${f.lastSent ? ` (last ${cfShortDate(f.lastSent)})` : ''}`);
        f.replies.forEach((x) => parts.push(x));
        f.gifts.forEach((x) => parts.push(x));
        f.milestones.forEach((x) => parts.push(x));
        if (f.offline) parts.push(f.offline);
        if (parts.length) lines.push(`${s}: ${parts.join('. ')}.`);
      });
    // Earlier seasons are kept as written (they have no records to rebuild from): lines already
    // in Contact History, plus Historic Notes Summary while that old column still exists.
    const kept: string[] = [];
    const seen: { [k: string]: true } = {};
    const keep = (chunk: string) => {
      const x = chunk.trim();
      if (!x) return;
      const y = x.match(/^(20\d\d)\s*:/);
      if (y && Number(y[1]) >= firstLogSeason) return; // rebuilt from records above
      const line = /[.!?…)]$/.test(x) ? x : x + '.';
      const k = line.replace(/\s+/g, ' ').toLowerCase();
      if (seen[k]) return;
      seen[k] = true;
      kept.push(line);
    };
    const split = (text: string) => text.split(/\n+|\s*\|\|?\s*(?=20\d\d\s*:)/);
    if (crm.has(CF_HISTORY_COL)) split(r.str(CF_HISTORY_COL)).forEach(keep);
    if (crm.has(C.HISTORIC_NOTES)) split(r.str(C.HISTORIC_NOTES)).forEach(keep);
    // Newest year first; undated lines stay after their year.
    const yearOf = (x: string) => Number((x.match(/^(20\d\d)\s*:/) || [])[1] || 0);
    let lastYear = 9999;
    kept
      .map((x, i) => {
        const y = yearOf(x);
        if (y) lastYear = y;
        return { x, y: y || lastYear, i };
      })
      .sort((p, q) => q.y - p.y || p.i - q.i)
      .forEach((o) => lines.push(o.x));
    if (!lines.length) return;
    let text = lines.join('\n');
    if (text.length > CF_HISTORY_MAX_CHARS) text = text.slice(0, CF_HISTORY_MAX_CHARS - 1) + '…';
    out[id.toUpperCase()] = text;
  });
  return out;
}

/** Rewrites the Contact History column for every contact. Returns how many cells changed. */
function cfUpdateContactHistory(): number {
  cfEnsureContactHistoryColumn();
  const texts = cfBuildContactHistories();
  const crm = new CfTable(AUCTION_CFG.SHEETS.CRM);
  const C = AUCTION_CFG.COL;
  const rows = crm.rows();
  if (!rows.length) return 0;
  const sh = crm.sheet;
  const col = crm.col(CF_HISTORY_COL) + 1;
  const first = rows[0].rowNumber;
  const lastRow = rows[rows.length - 1].rowNumber;
  const range = sh.getRange(first, col, lastRow - first + 1, 1);
  const current = range.getValues();
  let changed = 0;
  const byRow: { [n: number]: string } = {};
  rows.forEach((r) => {
    const id = r.str(C.CONTACT_ID).toUpperCase();
    byRow[r.rowNumber] = id ? texts[id] || '' : String(current[r.rowNumber - first][0] || '');
  });
  const next = current.map((v, i) => {
    const want = byRow[first + i] !== undefined ? byRow[first + i] : String(v[0] || '');
    if (want !== String(v[0] || '')) changed++;
    return [want];
  });
  range.setValues(next);
  cfLog('contactHistory', 'CONTACT_HISTORY_UPDATED', `Updated ${changed} of ${rows.length} contact(s).`);
  // Engagement events and scores come from the same records, so refresh them together.
  try {
    cfUpdateEngagement();
  } catch (e) {
    cfLog('engagement', 'WARN', 'Engagement scores not updated: ' + e);
  }
  return changed;
}

function menuUpdateContactHistory(): void {
  const n = cfWithLock('contactHistory', () => cfUpdateContactHistory());
  cfToast(`Contact History, engagement log and scores updated (${n || 0} history change(s)). See ${CF_HISTORY_COL}, Engagement Score and 9_Engagement.`);
}

// ---------------------------------------------------------------------------
// Dec 15: AI Latest Summary + Historic Notes Summary + Contact History were not MECE.
// Contact History is now the one notes column. Run by Apply sheet updates; safe to run again.
// 1. Back up both old columns to the Notes_Backup tab (Contact_ID, Company, both texts).
// 2. Rebuild Contact History (it copies the 2024–2026 notes in as permanent lines).
// 3. Check every contact with old notes now has Contact History; only then delete the columns.
// Reply summaries are not lost: each one is in 6_Agent_Log, which Contact History reads.
// ---------------------------------------------------------------------------
function cfConsolidateNoteColumns(): string {
  const C = AUCTION_CFG.COL;
  let crm = new CfTable(AUCTION_CFG.SHEETS.CRM);
  const old = [C.AI_SUMMARY, C.HISTORIC_NOTES].filter((h) => crm.has(h));
  if (!old.length) return 'already one column (Contact History)';
  cfEnsureContactHistoryColumn();
  crm = new CfTable(AUCTION_CFG.SHEETS.CRM);

  // 1. Backup.
  const backup: CfCell[][] = [];
  crm.rows().forEach((r) => {
    const vals = old.map((h) => r.str(h));
    if (vals.some(Boolean)) backup.push([r.str(C.CONTACT_ID), r.str(C.COMPANY)].concat(vals));
  });
  const ss = cfSpreadsheet();
  let tab = ss.getSheetByName('Notes_Backup');
  if (!tab) {
    tab = ss.insertSheet('Notes_Backup');
    const head = ['Contact_ID', 'Company Name'].concat(old);
    tab.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight('bold');
    if (backup.length) tab.getRange(2, 1, backup.length, head.length).setValues(backup);
    tab.setFrozenRows(1);
  }

  // 2. Rebuild while the old columns still exist.
  cfUpdateContactHistory();

  // 3. Verify, then delete.
  crm = new CfTable(AUCTION_CFG.SHEETS.CRM);
  const missing = crm
    .rows()
    .filter((r) => crm.has(C.HISTORIC_NOTES) && r.str(C.HISTORIC_NOTES) && !r.str(CF_HISTORY_COL))
    .map((r) => r.str(C.CONTACT_ID) || `row ${r.rowNumber}`);
  if (missing.length) {
    cfLog('contactHistory', 'ERROR', `Not consolidated: ${missing.length} contact(s) have Historic Notes but an empty Contact History (${missing.slice(0, 10).join(', ')}). Old columns kept.`, undefined, { review: true });
    return `stopped: ${missing.length} contact(s) would lose notes; old columns kept`;
  }
  old
    .map((h) => crm.col(h) + 1)
    .sort((a, b) => b - a) // right to left so positions don't shift
    .forEach((col) => crm.sheet.deleteColumn(col));
  cfResetHeaderRowCache();
  cfLog('contactHistory', 'NOTES_CONSOLIDATED', `${old.join(' and ')} merged into ${CF_HISTORY_COL} and deleted. ${backup.length} contact(s) backed up in Notes_Backup.`, undefined, { review: true });
  return `${old.join(' + ')} merged into ${CF_HISTORY_COL}; ${backup.length} backed up in Notes_Backup`;
}
