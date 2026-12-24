/**
 * sendHistory.ts — the 7_Send_History tab: one row per outreach email sent, newest first,
 * for debugging and a season record. Rebuilt in full from 6_Agent_Log after every reply scan
 * and dashboard refresh (so it can never drift from the log). Visible to everyone; protected
 * so only auction@example.org (which rebuilds it) and the owner can edit.
 *
 * Outcomes are credited to the send they follow: a reply, commitment, bounce or opt-out logged
 * after a send and before the contact's next send belongs to that send. Template = the
 * contact's latest DRAFT_CREATED template before the send (same rule as the A/B results).
 * Opened / Clicked fill in once open and click tracking (T1) is switched on.
 */

const CF_HISTORY_SHEET = '7_Send_History';
const CF_HISTORY_HEADERS = [
  'Sent At', 'Contact_ID', 'Company Name', 'Recipient', 'Owner', 'Template', 'Touch #', 'Type',
  'Gmail', 'Delivery', 'Opened (est.)', 'Clicked', 'Replied', 'Reply Type', 'Committed', 'Unsubscribed',
];
const CF_HISTORY_NOTES: { [h: string]: string } = {
  'Sent At': 'When Gmail sent it. Source: TOUCH_SENT in 6_Agent_Log (found by the 15-minute sent-email check).',
  Template: 'Email template of the draft that was sent (latest DRAFT_CREATED before the send). Click to open its row in 3_Templates_and_Tests.',
  Type: '1:1 = a draft a volunteer reviewed and sent. Bulk B-001 = sent by that batch in 4_Send_Batches.',
  Gmail: 'Opens the email thread in auction@example.org (sign in as auction@example.org).',
  Delivery: 'Sent, or Bounced when a delivery-failure notice came back (BOUNCED in 6_Agent_Log).',
  'Opened (est.)': 'Filled once open tracking is switched on. Estimated: some mail apps open images automatically.',
  Clicked: 'Filled once click tracking is switched on.',
  Replied: 'Date of the first reply after this send (out-of-office replies left out).',
  'Reply Type': 'How the sheet read the reply: COMMITTED, NEEDS_INFO, DECLINED, UNSUBSCRIBE or OTHER.',
  Committed: 'Date the contact said yes after this send.',
  Unsubscribed: 'Date the contact asked to be removed, or Email Status was set to Unsubscribed, after this send.',
};

function cfRefreshSendHistory(): number {
  const ss = SpreadsheetApp.getActive();
  const logSheet = cfSheet(AUCTION_CFG.SHEETS.LOG);
  let sh = cfSheet(CF_HISTORY_SHEET);
  if (!sh) {
    const after = cfSheet(AUCTION_CFG.SHEETS.RULES);
    sh = ss.insertSheet(CF_HISTORY_SHEET, after ? after.getIndex() : ss.getNumSheets());
  }
  const C = AUCTION_CFG.COL;
  const tz = Session.getScriptTimeZone();

  // CRM lookups (company, owner, email) by Contact_ID
  const crm: { [id: string]: CfRow } = {};
  new CfTable(AUCTION_CFG.SHEETS.CRM).rows().forEach((r) => {
    const id = r.str(C.CONTACT_ID).toUpperCase();
    if (id) crm[id] = r;
  });
  // Template rows (for links)
  const tplSheet = cfSheet(AUCTION_CFG.SHEETS.TEMPLATES);
  const tplRow: { [id: string]: number } = {};
  if (tplSheet && tplSheet.getLastRow() >= cfDataRow(tplSheet)) {
    const TD = cfDataRow(tplSheet);
    tplSheet.getRange(TD, 1, tplSheet.getLastRow() - TD + 1, 1).getDisplayValues().forEach((v, i) => {
      const id = String(v[0]).trim();
      if (id) tplRow[id] = i + TD;
    });
  }
  // Dec 16: old log lines name a template by its old ID (now its Name); show "Name (ID)".
  const tplByRef: { [ref: string]: string } = {};
  try {
    cfLoadTemplates().forEach((t) => {
      tplByRef[t.id] = t.id;
      if (t.name) tplByRef[t.name] = t.id;
    });
  } catch (e) {
    // labels fall back to what was logged
  }
  const tplLabels: { [id: string]: string } = {};
  try {
    cfLoadTemplates().forEach((t) => (tplLabels[t.id] = cfTemplateLabel(t)));
  } catch (e) {
    // same
  }
  const LD = logSheet ? cfDataRow(logSheet) : 2;

  type Ev = { ts: Date; run: string; action: string; thread: string; note: string };
  const byContact: { [id: string]: Ev[] } = {};
  if (logSheet && logSheet.getLastRow() >= LD) {
    logSheet
      .getRange(LD, 1, logSheet.getLastRow() - LD + 1, 10)
      .getValues()
      .forEach((v) => {
        const id = String(v[2]).trim().toUpperCase();
        if (!id || !(v[0] instanceof Date)) return;
        (byContact[id] = byContact[id] || []).push({ ts: v[0] as Date, run: String(v[1]), action: String(v[5]).trim(), thread: String(v[4]).trim(), note: String(v[9]) });
      });
  }
  // OPTED_OUT lines from crmEdit carry the Contact_ID in the details text.
  if (logSheet && logSheet.getLastRow() >= LD) {
    logSheet
      .getRange(LD, 1, logSheet.getLastRow() - LD + 1, 10)
      .getValues()
      .forEach((v) => {
        if (String(v[5]).trim() !== 'OPTED_OUT' || !(v[0] instanceof Date)) return;
        const m = String(v[9]).match(/\b(CF-\d+|TEST-\d+)\b/i);
        if (m) (byContact[m[1].toUpperCase()] = byContact[m[1].toUpperCase()] || []).push({ ts: v[0] as Date, run: String(v[1]), action: 'OPTED_OUT', thread: '', note: String(v[9]) });
      });
  }

  const REPLY = ['COMMITTED', 'NEEDS_INFO', 'DECLINED', 'UNSUBSCRIBE', 'OTHER'];
  const day = (d: Date | null) => (d ? Utilities.formatDate(d, tz, 'MMM d, yyyy') : '');
  const pick = (note: string, key: string) => {
    const m = note.match(new RegExp(`\\| ${key} (\\S+)`));
    return m ? m[1] : '';
  };
  const rows: CfCell[][] = [];
  Object.keys(byContact).forEach((id) => {
    const evs = byContact[id].sort((a, b) => a.ts.getTime() - b.ts.getTime());
    let drafted = '';
    type Send = { ts: Date; template: string; batch: string; touch: string; thread: string; to: string; bounced: Date | null; replied: Date | null; replyType: string; committed: Date | null; unsub: Date | null; opened: Date | null; clicked: Date | null };
    const sends: Send[] = [];
    let cur: Send | null = null;
    evs.forEach((e) => {
      if (e.action === 'DRAFT_CREATED') {
        const m = e.note.match(/template: (.+?) \/ Touch_Number/);
        drafted = m ? m[1].trim() : '';
      } else if (e.action === 'TOUCH_SENT') {
        const t = e.note.match(/Touch (\d+) sent/);
        cur = { ts: e.ts, template: pick(e.note, 'template') || drafted, batch: pick(e.note, 'batch'), touch: t ? t[1] : '', thread: pick(e.note, 'thread') || e.thread, to: pick(e.note, 'to'), bounced: null, replied: null, replyType: '', committed: null, unsub: null, opened: null, clicked: null };
        sends.push(cur);
      } else if (cur) {
        const s: Send = cur;
        if (e.action === 'BOUNCED' && !s.bounced) s.bounced = e.ts;
        else if (e.action === 'OPENED' && !s.opened) s.opened = e.ts;
        else if (e.action === 'CLICKED' && !s.clicked) s.clicked = e.ts;
        else if (e.action === 'OPTED_OUT' && !s.unsub) s.unsub = e.ts;
        else if (/^REPLYWATCHER-/i.test(e.run) && REPLY.indexOf(e.action) !== -1) {
          if (!s.replied) {
            s.replied = e.ts;
            s.replyType = e.action;
          }
          if (e.action === 'COMMITTED' && !s.committed) s.committed = e.ts;
          if (e.action === 'UNSUBSCRIBE' && !s.unsub) s.unsub = e.ts;
        }
      }
    });
    const r = crm[id];
    sends.forEach((s) => {
      const tid = tplByRef[s.template] || s.template;
      const tplCell = s.template
        ? tplRow[tid] && tplSheet
          ? `=HYPERLINK("#gid=${tplSheet.getSheetId()}&range=A${tplRow[tid]}",${cfQ(tplLabels[tid] || s.template)})`
          : tplLabels[tid] || s.template
        : '';
      rows.push([
        s.ts,
        id,
        r ? r.str(C.COMPANY) : '',
        s.to || (r ? r.str(C.PRIMARY_EMAIL) : ''),
        r ? r.str(C.OWNER) : '',
        tplCell,
        s.touch,
        s.batch ? `Bulk ${s.batch}` : '1:1',
        s.thread ? `=HYPERLINK("https://mail.google.com/mail/u/0/#all/${s.thread}","Open thread")` : '',
        s.bounced ? 'Bounced' : 'Sent',
        day(s.opened),
        day(s.clicked),
        day(s.replied),
        s.replyType,
        day(s.committed),
        day(s.unsub),
      ]);
    });
  });
  rows.sort((a, b) => (b[0] as Date).getTime() - (a[0] as Date).getTime());

  // Write
  sh.clear();
  const W = CF_HISTORY_HEADERS.length;
  // Row 1: banner. Row 2: headers. Data from row 3.
  cfWriteBanner(sh, CF_TAB_BANNERS['7_Send_History'] || '', W);
  const head = sh.getRange(2, 1, 1, W).setValues([CF_HISTORY_HEADERS]).setFontWeight('bold').setBackground('#F1F3F4');
  CF_HISTORY_HEADERS.forEach((h, i) => {
    if (CF_HISTORY_NOTES[h]) head.getCell(1, i + 1).setNote(CF_HISTORY_NOTES[h]);
  });
  if (rows.length) {
    sh.getRange(3, 1, rows.length, W).setValues(rows);
    sh.getRange(3, 1, rows.length, 1).setNumberFormat('MMM d, yyyy h:mm am/pm');
  } else {
    sh.getRange(3, 1).setValue('No emails sent yet. Rows appear here within 15 minutes of each send.').setFontColor('#6B6B6B');
  }
  sh.setFrozenRows(2);
  cfResetHeaderRowCache();
  sh.setFrozenColumns(2);
  try {
    if (!sh.getProtections(SpreadsheetApp.ProtectionType.SHEET).length) {
      const p = sh.protect().setDescription('Rebuilt automatically from 6_Agent_Log. View only.');
      p.addEditor(Session.getEffectiveUser());
      p.removeEditors(p.getEditors().filter((u) => u.getEmail() !== Session.getEffectiveUser().getEmail()));
      if (p.canDomainEdit()) p.setDomainEdit(false);
    }
  } catch (e) {
    cfLog('sendHistory', 'WARN', 'Could not protect 7_Send_History: ' + e);
  }
  return rows.length;
}
