/**
 * batches.ts — 4_Send_Batches: bulk sends (Broadcast and Nurture templates), option B in the spec.
 *
 * One row per batch. A person fills Template_ID and the segment columns (blank = any); the
 * on-edit trigger (runs as auction@example.org) previews right away: recipient count, a sample and
 * Status. Ticking Launch starts it (only Admins have access to the sheet, so there is no separate
 * approval step). A 10-minute trigger
 * sends BATCH_SENDS_PER_RUN emails per run from auction@example.org, re-checking every recipient
 * at send time. Unticking Launch pauses. Every send logs TOUCH_SENT with "| batch <id>".
 */

const CF_BATCH_SHEET = '4_Send_Batches';

const CF_BATCH_COL = {
  ID: 'Batch_ID',
  NAME: 'Batch_Name',
  TEMPLATE: 'Template_ID',
  STAGES: 'Stages',
  GOALS: 'Goals',
  CATEGORIES: 'Categories',
  EXCLUDE_CATEGORIES: 'Exclude_Categories',
  OWNERS: 'Owners',
  PRIOR_YEARS: 'Prior_Years_Any',
  NO_REPLY_FROM: 'No_Reply_From_Batch',
  /** Dec 15: an Audience from Campaign_Lists (its CRM filter applies with the others). */
  AUDIENCE: 'Audience',
  /** Dec 15: campaign ID for this send's links; created on the first send if blank. */
  CAMPAIGN: 'Campaign_ID',
  STATUS: 'Status',
  RECIPIENTS: 'Recipients',
  SENT: 'Sent',
  SKIPPED: 'Skipped',
  LAUNCH: 'Launch',
  SAMPLE: 'Sample',
  LAST_RUN: 'Last_Run',
  IDS: 'Recipient_IDs',
  NEXT: 'Next_Index',
} as const;

const CF_BATCH_HEADERS = Object.keys(CF_BATCH_COL).map((k) => (CF_BATCH_COL as any)[k] as string);

const CF_BATCH_NOTES: { [h: string]: string } = {
  Template_ID: 'A Broadcast or Nurture template from 3_Templates_and_Tests.',
  Stages: 'Comma-separated Outreach Stage values. Blank = any stage that may still be emailed.',
  Goals: 'Comma-separated Goal values (Item Donation, Sponsorship, Both). Blank = any.',
  Categories: 'Comma-separated Category values. Blank = any.',
  Exclude_Categories: 'Comma-separated Category values to leave out, e.g. Family/Individual.',
  Owners: 'Comma-separated owner names. Blank = any.',
  Prior_Years_Any: 'Comma-separated years; the contact must have donated in at least one. "any" = gave in any prior year. Blank = everyone. Example: 2024, 2025',
  No_Reply_From_Batch: 'For follow-ups: only people this Batch_ID emailed who have not replied since. Other filters still apply.',
  Audience: 'Optional: an Audience from the Campaign_Lists tab (e.g. Past donors, High propensity). Its "Matches (CRM)" filter applies together with the other filters.',
  Campaign_ID: 'Campaign ID for the links in this send (see the Campaigns tab). Blank = created on the first send. Paste an ID from Admin → Run now → Create a campaign link to use that campaign.',
  Status: 'Filled in by the tool: Needs template · Ready · Sending · Paused · Done · Stopped · Blocked (unsubscribe link not set up).',
  Recipients: 'Contacts in the frozen list (set when the batch is previewed; frozen once sending starts).',
  Skipped: 'Recipients skipped at send time (opted out, bounced, replied, already at the limit, etc.). See 6_Agent_Log.',
  Launch: 'Tick to start sending, untick to pause.',
  Sample: 'The email as the first recipient will get it (footer included).',
};

function cfBatchSheet(create = true): GoogleAppsScript.Spreadsheet.Sheet | null {
  let sh = cfSheet(CF_BATCH_SHEET);
  if (sh || !create) return sh;
  sh = cfSpreadsheet().insertSheet(CF_BATCH_SHEET);
  cfWriteBanner(sh, CF_TAB_BANNERS.Send_Batches, 8);
  const W = CF_BATCH_HEADERS.length;
  const head = sh.getRange(2, 1, 1, W).setValues([CF_BATCH_HEADERS]).setFontWeight('bold').setBackground('#F1F3F4');
  CF_BATCH_HEADERS.forEach((h, i) => {
    if (CF_BATCH_NOTES[h]) head.getCell(1, i + 1).setNote(CF_BATCH_NOTES[h]);
  });
  sh.setFrozenRows(2);
  sh.setFrozenColumns(2);
  const col = (h: string) => CF_BATCH_HEADERS.indexOf(h) + 1;
  const n = sh.getMaxRows() - 2;
  sh.getRange(3, col(CF_BATCH_COL.LAUNCH), n, 1).insertCheckboxes();
  [CF_BATCH_COL.STATUS, CF_BATCH_COL.RECIPIENTS, CF_BATCH_COL.SENT, CF_BATCH_COL.SKIPPED, CF_BATCH_COL.SAMPLE, CF_BATCH_COL.LAST_RUN].forEach((h) =>
    sh!.getRange(3, col(h), n, 1).setBackground(CF_AI_FILL),
  );
  sh.hideColumns(col(CF_BATCH_COL.IDS), 2);
  cfResetHeaderRowCache();
  cfLog('batches', 'BATCH_TAB_CREATED', `Created ${CF_BATCH_SHEET}.`);
  return sh;
}

/** Menu: 6. Start a bulk send — adds a batch row with an ID and selects its Template_ID cell. */
function menuNewBatch(): void {
  const sh = cfBatchSheet()!;
  const t = new CfTable(CF_BATCH_SHEET);
  const max = t
    .rows()
    .map((r) => Number((r.str(CF_BATCH_COL.ID).match(/(\d+)$/) || ['', '0'])[1]))
    .reduce((a, b) => Math.max(a, b), 0);
  const id = 'B-' + ('00' + (max + 1)).slice(-3);
  t.append({ [CF_BATCH_COL.ID]: id, [CF_BATCH_COL.STATUS]: 'Needs template', [CF_BATCH_COL.LAUNCH]: false });
  sh.activate();
  sh.getRange(t.dataRow, t.col(CF_BATCH_COL.TEMPLATE) + 1).activate();
  cfToast(`Batch ${id} added. Pick a Template_ID, fill the filters, and the preview appears in a few seconds.`);
}

// ---------------------------------------------------------------------------
// Segment and eligibility
// ---------------------------------------------------------------------------

const cfList = (s: string) =>
  String(s || '')
    .split(/\s*[,;\n]\s*/)
    .map((x) => x.trim().toLowerCase())
    .filter(Boolean);

/** Log facts the batch checks need, read once per run. */
type CfBatchLog = {
  lastReply: { [id: string]: number };
  batchSends30: { [id: string]: number };
  sentByBatch: { [batchId: string]: { [id: string]: number } };
};

function cfReadBatchLog(): CfBatchLog {
  const out: CfBatchLog = { lastReply: {}, batchSends30: {}, sentByBatch: {} };
  const sh = cfSheet(AUCTION_CFG.SHEETS.LOG);
  if (!sh) return out;
  const D = cfDataRow(sh);
  if (sh.getLastRow() < D) return out;
  const since30 = Date.now() - 30 * 864e5;
  const REPLY = ['COMMITTED', 'NEEDS_INFO', 'DECLINED', 'UNSUBSCRIBE', 'OTHER'];
  sh.getRange(D, 1, sh.getLastRow() - D + 1, 10)
    .getValues()
    .forEach((v) => {
      if (!(v[0] instanceof Date)) return;
      const ts = (v[0] as Date).getTime();
      const id = String(v[2]).trim().toUpperCase();
      const action = String(v[5]).trim();
      if (!id) return;
      if (/^REPLYWATCHER-/i.test(String(v[1])) && REPLY.indexOf(action) !== -1) out.lastReply[id] = Math.max(out.lastReply[id] || 0, ts);
      if (action === 'TOUCH_SENT') {
        const m = String(v[9]).match(/\| batch (\S+)/);
        if (m) {
          if (ts >= since30) out.batchSends30[id] = (out.batchSends30[id] || 0) + 1;
          const b = (out.sentByBatch[m[1]] = out.sentByBatch[m[1]] || {});
          b[id] = Math.max(b[id] || 0, ts);
        }
      }
    });
  return out;
}

/** Why this contact can't get this bulk email now ('' = OK). Used at preview and again at send. */
function cfBatchBlock(row: CfRow, tpl: CfTemplate, rules: CfRules, blog: CfBatchLog, now: Date): string {
  const id = row.str(AUCTION_CFG.COL.CONTACT_ID).toUpperCase();
  if (!id) return 'no Contact_ID';
  const testPrefix = cfRuleValue('DRAFT_TEST_ONLY_PREFIX').toUpperCase();
  if (testPrefix && id.indexOf(testPrefix) !== 0) return `test mode (only ${testPrefix} rows)`;
  if (!cfRowEmails(row).length) return 'no email';
  // Same address check as drafts: a typo or dead domain is marked Invalid address and skipped.
  if (cfAddressOk(cfRowEmails(row)[0]) === false) {
    cfSetEmailStatus(row, CF_EMAIL_STATUS.INVALID, 'ADDRESS_INVALID', `${cfRowEmails(row)[0]}: malformed, or its domain has no mail server (bulk send check).`);
    return 'invalid address';
  }
  if (cfIsHardStopped(row)) return 'opted out, bad address or finished stage';
  if (cfIsHighTouch(row)) return 'sponsor (1:1 only)';
  if (row.str(AUCTION_CFG.COL.STAGE) === AUCTION_CFG.STAGE.ON_HOLD) return 'On Hold';
  if (cfDraftMsgId(row)) return 'has an unsent 1:1 draft';
  const last = cfAsDate(row.get(AUCTION_CFG.COL.LAST_CONTACT));
  if (last && cfDaysBetween(last, now) < rules.COOLDOWN_DAYS) return `emailed in the last ${rules.COOLDOWN_DAYS} days`;
  const skipDays = Number(cfRuleValue('BATCH_SKIP_REPLIED_DAYS') || 14);
  const replied = blog.lastReply[id];
  if (replied && now.getTime() - replied < skipDays * 864e5) return `replied in the last ${skipDays} days`;
  const cap = Number(cfRuleValue('BROADCAST_CAP_30_DAYS') || 2);
  if (cap > 0 && (blog.batchSends30[id] || 0) >= cap) return `already got ${cap} bulk emails in 30 days`;
  if (/^\d+$/.test(tpl.touch) && cfTouchCount(row) >= rules.MAX_TOUCHES) return 'at MAX_TOUCHES';
  return '';
}

/** Contacts matching the batch filters (before the per-contact checks). */
function cfBatchSegment(b: CfRow, crm: CfTable, blog: CfBatchLog): CfRow[] {
  const C = AUCTION_CFG.COL;
  const B = CF_BATCH_COL;
  const seg: CfSegment = {
    stages: b.str(B.STAGES),
    goals: b.str(B.GOALS),
    categories: b.str(B.CATEGORIES),
    excludeCategories: b.str(B.EXCLUDE_CATEGORIES),
    owners: b.str(B.OWNERS),
    priorYears: b.str(B.PRIOR_YEARS),
    audience: b.table.has(B.AUDIENCE) ? b.str(B.AUDIENCE) : '',
  };
  const from = b.str(B.NO_REPLY_FROM);
  const fromSent = from ? blog.sentByBatch[from] || {} : null;
  return crm.rows().filter((r) => {
    const id = r.str(C.CONTACT_ID).toUpperCase();
    if (!id) return false;
    if (!cfRowMatchesSegment(r, seg)) return false;
    if (fromSent) {
      const sentAt = fromSent[id];
      if (!sentAt) return false;
      if ((blog.lastReply[id] || 0) > sentAt) return false;
    }
    return true;
  });
}

// ---------------------------------------------------------------------------
// Preview, launch and status (on edit, runs as auction@example.org)
// ---------------------------------------------------------------------------

/** Installable on-edit trigger for 4_Send_Batches. */
function onBatchEdit(e: GoogleAppsScript.Events.SheetsOnEdit): void {
  const sh = e.range.getSheet();
  if (cfTabBase(sh.getName()) !== cfTabBase(CF_BATCH_SHEET)) return;
  const H = cfHeaderRow(sh);
  if (e.range.getLastRow() <= H) return;
  cfWithLock('batches', () => {
    const t = new CfTable(CF_BATCH_SHEET);
    t.rows()
      .filter((r) => r.rowNumber >= e.range.getRow() && r.rowNumber <= e.range.getLastRow())
      .forEach((b) => cfRefreshBatch(b));
  });
}

/** Recomputes a batch's preview and status. Freezes the list once sending starts. */
function cfRefreshBatch(b: CfRow): void {
  const B = CF_BATCH_COL;
  const status = b.str(B.STATUS);
  const started = Number(b.get(B.NEXT) || 0) > 0 || status === 'Done' || status === 'Stopped';
  if (status === 'Done' || status === 'Stopped') return;
  const tpl = cfBatchTemplate(b);
  if (typeof tpl === 'string') {
    b.set(B.STATUS, tpl);
    return;
  }
  const launch = cfTruthy(b.get(B.LAUNCH));
  if (!started) {
    // Not started: rebuild the frozen list from the filters.
    const crm = new CfTable(AUCTION_CFG.SHEETS.CRM);
    const blog = cfReadBatchLog();
    const rules = cfRules();
    const now = new Date();
    const ok = cfBatchSegment(b, crm, blog).filter((r) => !cfBatchBlock(r, tpl, rules, blog, now));
    b.set(B.IDS, ok.map((r) => r.str(AUCTION_CFG.COL.CONTACT_ID)).join(','));
    b.set(B.RECIPIENTS, ok.length);
    b.set(B.SAMPLE, ok.length ? cfBatchMessage(tpl, ok[0]).preview : 'No one matches these filters right now.');
  }
  const next = !launch
    ? started
      ? 'Paused'
      : Number(b.get(B.RECIPIENTS) || 0)
        ? 'Ready: tick Launch to start'
        : 'Ready (no recipients)'
    : !started && !Number(b.get(B.RECIPIENTS) || 0)
      ? 'Ready (no recipients)'
      : !cfUnsubscribeUrl() && !cfRuleValue('DRAFT_TEST_ONLY_PREFIX')
        ? 'Blocked: unsubscribe link not set up'
        : 'Sending';
  if (next !== status) {
    b.set(B.STATUS, next);
    cfLog('batches', 'BATCH_STATUS', `${b.str(B.ID)}: ${status || '(new)'} → ${next} · ${b.get(B.RECIPIENTS) || 0} recipients · template ${tpl.id}`);
  }
}

/** The batch's template, or a Status message explaining why it can't be used. */
function cfBatchTemplate(b: CfRow): CfTemplate | string {
  const id = b.str(CF_BATCH_COL.TEMPLATE);
  if (!id) return 'Needs template';
  const tpl = cfFindTemplate(cfLoadTemplates(), id);
  if (!tpl) return `Template ${id} not found or not Active`;
  if (tpl.cls !== CF_CLASS.BROADCAST && tpl.cls !== CF_CLASS.NURTURE) return `Template ${id} is ${tpl.cls || 'unlabeled'}; bulk needs Broadcast or Nurture`;
  return tpl;
}

// ---------------------------------------------------------------------------
// Sending (10-minute trigger, runs as auction@example.org)
// ---------------------------------------------------------------------------

/** Sends the next slice of every batch in Sending. */
function runSendBatches(): number {
  const sent =
    cfWithLock('batches', () => {
      if (!cfBatchSheet(false)) return 0;
      cfAssertRunningAsInbox();
      const t = new CfTable(CF_BATCH_SHEET);
      const B = CF_BATCH_COL;
      let budget = Number(cfRuleValue('BATCH_SENDS_PER_RUN') || 20);
      let total = 0;
      t.rows().forEach((b) => {
        if (!b.str(B.ID)) return;
        cfRefreshBatch(b);
        if (b.str(B.STATUS) !== 'Sending' || budget <= 0) return;
        const n = cfSendBatchSlice(b, budget);
        budget -= n;
        total += n;
      });
      return total;
    }) || 0;
  return sent;
}

function cfSendBatchSlice(b: CfRow, budget: number): number {
  const B = CF_BATCH_COL;
  const C = AUCTION_CFG.COL;
  const tpl = cfBatchTemplate(b) as CfTemplate;
  const ids = b.str(B.IDS).split(',').filter(Boolean);
  let i = Number(b.get(B.NEXT) || 0);
  const crm = new CfTable(AUCTION_CFG.SHEETS.CRM);
  const byId: { [id: string]: CfRow } = {};
  crm.rows().forEach((r) => (byId[r.str(C.CONTACT_ID).toUpperCase()] = r));
  const blog = cfReadBatchLog();
  const rules = cfRules();
  let sent = 0;
  let skipped = Number(b.get(B.SKIPPED) || 0);
  // One campaign ID per bulk send, so its clicks and gifts roll up in the Campaigns tab.
  let campaignId = '';
  try {
    campaignId = cfCampaignForBatch(b, tpl);
  } catch (e) {
    cfLog('batches', 'WARN', `${b.str(B.ID)}: no campaign ID (${e}); links use the template's campaign.`);
  }
  while (i < ids.length && sent < budget) {
    const id = ids[i++].toUpperCase();
    const row = byId[id];
    const why = row ? cfBatchBlock(row, tpl, rules, blog, new Date()) : 'contact no longer in 1_Master_CRM';
    if (why) {
      skipped++;
      cfLog('batches', 'BATCH_SKIPPED', `${b.str(B.ID)}: ${id} skipped: ${why}.`, row);
      continue;
    }
    try {
      cfSendBatchEmail(b.str(B.ID), tpl, row, campaignId);
      sent++;
      blog.batchSends30[id] = (blog.batchSends30[id] || 0) + 1;
    } catch (e) {
      skipped++;
      cfLog('batches', 'ERROR', `${b.str(B.ID)}: send to ${id} failed: ${e}`, row, { review: true });
    }
  }
  b.set(B.NEXT, i);
  b.set(B.SENT, Number(b.get(B.SENT) || 0) + sent);
  b.set(B.SKIPPED, skipped);
  b.set(B.LAST_RUN, new Date());
  if (i >= ids.length) {
    b.set(B.STATUS, 'Done');
    b.set(B.LAUNCH, false);
    cfLog('batches', 'BATCH_DONE', `${b.str(B.ID)}: ${b.get(B.SENT)} sent, ${skipped} skipped.`);
  }
  return sent;
}

/** Subject, body (with footer) and the unsubscribe link for one recipient. */
function cfBatchMessage(tpl: CfTemplate, row: CfRow, register = false, campaignId = ''): { subject: string; body: string; unsubUrl: string; preview: string } {
  const rec = row.toRecord();
  const unsubUrl = cfUnsubscribeLink(row.str(AUCTION_CFG.COL.CONTACT_ID));
  const links = cfJourneyLinkTags();
  const all = Object.assign({}, rec, links, { Unsubscribe_URL: unsubUrl || `reply with "unsubscribe"` });
  const fill = (s: string) => cfFillTemplate(s, all);
  const footer = cfRuleValue('BATCH_FOOTER').replace(/\\n/g, '\n');
  const subject = fill(tpl.subject);
  const body = cfPrepareLinks(fill(tpl.body), row.str(AUCTION_CFG.COL.CONTACT_ID), tpl.id, register, true, campaignId) + (footer ? '\n\n--\n' + fill(footer) : '');
  return { subject, body, unsubUrl, preview: `To: ${cfRowEmails(row)[0]}\nSubject: ${subject}\n\n${body}`.slice(0, 4000) };
}

/** Link merge tags ({{Donation_Form_URL}} …) from 8_Rules_Config, as in journeys.ts. */
function cfJourneyLinkTags(): { [tag: string]: CfCell } {
  const out: { [tag: string]: CfCell } = {};
  Object.keys(CF_LINK_RULES).forEach((tag) => (out[tag] = cfRuleValue(CF_LINK_RULES[tag])));
  return out;
}

/** RFC 2822 message with one-click unsubscribe headers, base64url for the Gmail API. */
function cfBuildMime(to: string, fromName: string, subject: string, body: string, unsubUrl: string): string {
  const enc = (s: string) => Utilities.base64Encode(s, Utilities.Charset.UTF_8);
  const unsub = [unsubUrl ? `<${unsubUrl}>` : '', `<mailto:${AUCTION_CFG.INBOX}?subject=unsubscribe>`].filter(Boolean).join(', ');
  const lines = [
    `From: "${fromName.replace(/"/g, '')}" <${AUCTION_CFG.INBOX}>`,
    `To: ${to}`,
    `Subject: =?UTF-8?B?${enc(subject)}?=`,
    'MIME-Version: 1.0',
    'Content-Type: text/plain; charset=UTF-8',
    'Content-Transfer-Encoding: base64',
    `List-Unsubscribe: ${unsub}`,
  ];
  if (unsubUrl) lines.push('List-Unsubscribe-Post: List-Unsubscribe=One-Click');
  const b64 = enc(body).replace(/(.{76})/g, '$1\r\n');
  return lines.join('\r\n') + '\r\n\r\n' + b64;
}

function cfSendBatchEmail(batchId: string, tpl: CfTemplate, row: CfRow, campaignId = ''): void {
  const C = AUCTION_CFG.COL;
  const to = cfRowEmails(row)[0];
  const m = cfBatchMessage(tpl, row, true, campaignId);
  const mime = cfBuildMime(to, cfRuleValue('BATCH_FROM_NAME') || 'School PTA Auction', m.subject, m.body, m.unsubUrl);
  const res = Gmail.Users!.Messages!.send({ raw: Utilities.base64EncodeWebSafe(mime, Utilities.Charset.UTF_8) }, 'me');
  const outreach = /^\d+$/.test(tpl.touch);
  const touch = outreach ? cfTouchCount(row) + 1 : cfTouchCount(row);
  cfLog(
    'batches',
    'TOUCH_SENT',
    `${outreach ? `Touch ${touch}` : 'Bulk email'} sent ${new Date().toISOString()}: "${m.subject}" | thread ${res.threadId} | msg ${res.id} | to ${to} | batch ${batchId} | template ${tpl.id}`,
    row,
  );
  // The email is out; bookkeeping problems are logged but never count it as unsent.
  try {
    const put = (h: string, v: CfCell) => row.table.has(h) && row.set(h, v);
    if (outreach) put(C.TOUCH_COUNT, touch);
    put(C.LAST_CONTACT, new Date());
    put(C.LAST_TOUCH_CHANNEL, 'Email');
    put(C.THREAD_ID, String(res.threadId || ''));
    const stage = row.str(C.STAGE);
    if (outreach && (AUCTION_CFG.QUEUEABLE_STAGES as readonly string[]).indexOf(stage) !== -1 && stage !== AUCTION_CFG.STAGE.SENT) {
      row.set(C.STAGE, AUCTION_CFG.STAGE.SENT);
      cfLog('batches', 'STAGE', `Bulk email sent (${batchId}).`, row, { oldStage: stage, newStage: AUCTION_CFG.STAGE.SENT });
    }
  } catch (e) {
    cfLog('batches', 'ERROR', `${batchId}: sent, but updating 1_Master_CRM failed: ${e}`, row, { review: true });
  }
}

/** Adds batch columns introduced after the tab was created (Audience, Campaign_ID). */
function cfEnsureBatchColumns(): string {
  const sh = cfSheet(CF_BATCH_SHEET);
  if (!sh) return 'no bulk send tab yet';
  const hr = cfHeaderRow(sh);
  const have = sh.getRange(hr, 1, 1, sh.getLastColumn()).getValues()[0].map((x) => String(x).trim());
  const missing = [CF_BATCH_COL.AUDIENCE, CF_BATCH_COL.CAMPAIGN].filter((h) => have.indexOf(h) === -1);
  if (!missing.length) return 'already there';
  // Put them right after No_Reply_From_Batch so filters stay together.
  let at = have.indexOf(CF_BATCH_COL.NO_REPLY_FROM) + 1;
  if (at <= 0) at = have.length;
  missing.forEach((h, k) => {
    sh.insertColumnAfter(at + k);
    const cell = sh.getRange(hr, at + k + 1);
    sh.getRange(hr, at + k).copyTo(cell, SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);
    cell.setValue(h).setNote(CF_BATCH_NOTES[h] || '');
  });
  try {
    const col = have.indexOf(CF_BATCH_COL.NO_REPLY_FROM) + 2;
    const labels = (cfCampaignLists()['Audience'] || []).map((x) => x.label);
    if (labels.length && col > 1) sh.getRange(hr + 1, col, Math.max(sh.getMaxRows() - hr, 1), 1).setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(labels, true).setAllowInvalid(true).build());
  } catch (e) {
    // dropdown is optional
  }
  cfResetHeaderRowCache();
  cfLog('batches', 'BATCH_COLUMNS_ADDED', `Added ${missing.join(', ')} to ${CF_BATCH_SHEET}.`);
  return `added ${missing.join(', ')}`;
}
