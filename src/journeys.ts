/**
 * journeys.ts — donor journey and learning features (spec: Carryforward Donor, Purchaser and
 * Learning Journeys).
 *
 * D1 Commitment handoff: when a reply is newly Committed, draft a thank-you reply in the same
 *    Gmail thread from a template whose Touch_Number is "Committed" (Item Donation: OneCause
 *    item donation form link; Sponsorship: payment link, owners CC'd). Drafts only; test mode,
 *    opt-out and once-per-contact rules apply.
 * L1 Template results: Sent / Reply / Committed counts per template, attributed from 6_Agent_Log
 *    (each send is credited to the contact's latest DRAFT_CREATED template; a contact's first
 *    reply and first commitment are credited to the template of the last email sent before it).
 */

/** Touch_Number values for journey emails. They never match outreach touches (1–4, ALL). */
const CF_JOURNEY = { COMMITTED: 'COMMITTED', LISTED: 'LISTED' } as const;

/** Rule keys (8_Rules_Config) for links used in journey templates. */
const CF_LINK_RULES: { [mergeTag: string]: string } = {
  Donation_Form_URL: 'ITEM_DONATION_FORM_URL',
  Sponsorship_Payment_URL: 'SPONSORSHIP_PAYMENT_URL',
  /** Dec 16: usable in any email, e.g. a first ask that links to the auction. */
  Auction_Site_URL: 'AUCTION_SITE_URL',
};

/** First active template for this Goal with the given journey Touch_Number. */
function cfPickJourneyTemplate(list: CfTemplate[], goal: string, step: string): CfTemplate | undefined {
  const g = goal.toLowerCase() === 'both' ? 'item donation' : goal.toLowerCase();
  return list.filter((t) => t.touch === step && t.ask.toLowerCase() === g)[0];
}

/**
 * D1: drafts the thank-you for a new commitment. Never throws (the reply scan must go on);
 * every outcome is logged.
 */
function cfDraftCommitThanks(row: CfRow, msg: GoogleAppsScript.Gmail.GmailMessage | null, a: CfReplyAnalysis): void {
  const C = AUCTION_CFG.COL;
  try {
    const id = row.str(C.CONTACT_ID);
    const testPrefix = cfRuleValue('DRAFT_TEST_ONLY_PREFIX').toUpperCase();
    if (testPrefix && id.toUpperCase().indexOf(testPrefix) !== 0) {
      cfLog('journeys', 'THANKS_SKIPPED', `Test mode: thank-you drafts only for Contact_IDs starting "${testPrefix}".`, row);
      return;
    }
    if ((row.table.has(C.OPT_OUT) && cfTruthy(row.get(C.OPT_OUT))) || cfEmailBlocked(row.str(C.EMAIL_STATUS))) {
      cfLog('journeys', 'THANKS_SKIPPED', `Email Status is "${row.str(C.EMAIL_STATUS) || 'Unsubscribed'}".`, row);
      return;
    }
    const kind = cfContributionType(row.str(C.ASK), a.item_or_tier);
    const tpl = cfPickJourneyTemplate(cfLoadTemplates(), kind, CF_JOURNEY.COMMITTED);
    if (!tpl) {
      cfLog('journeys', 'THANKS_SKIPPED', `No active ${kind} template with Touch_Number "Committed" in ${AUCTION_CFG.SHEETS.TEMPLATES}.`, row, { review: true });
      return;
    }
    const rec = row.toRecord();
    rec['Committed_Item'] = a.item_or_tier || (kind === 'Sponsorship' ? 'sponsoring our auction' : 'your generous donation');
    const missing: string[] = [];
    Object.keys(CF_LINK_RULES).forEach((tag) => {
      const value = cfRuleValue(CF_LINK_RULES[tag]);
      rec[tag] = value;
      if (!value && new RegExp(`\\{\\{\\s*${tag}\\s*\\}\\}`, 'i').test(tpl.subject + tpl.body)) missing.push(CF_LINK_RULES[tag]);
    });
    if (missing.length) {
      cfLog('journeys', 'THANKS_SKIPPED', `Set ${missing.join(' and ')} in ${AUCTION_CFG.SHEETS.RULES}; template ${tpl.id} needs it.`, row, { review: true });
      return;
    }
    // createDraftReply accepts a subject option even though the type definitions omit it.
    const options: { subject: string; cc?: string } = { subject: cfFillTemplate(tpl.subject, rec) };
    let note = `template: ${tpl.id} / Touch_Number ${tpl.touch}`;
    if (kind === 'Sponsorship' && cfRules().CC_OWNER_ON_HIGH_TOUCH) {
      try {
        const to = msg ? cfNormalizeEmail(msg.getFrom()) : cfRowEmails(row)[0] || '';
        const ccs = cfResolveOwnerEmails(row, cfRules()).emails.filter((cc) => cc !== to && cc !== AUCTION_CFG.INBOX);
        if (ccs.length) {
          options.cc = ccs.join(',');
          note += ` · CC owner ${ccs.join(', ')}`;
        }
      } catch (e) {
        note += ' · no CC (owner lookup failed)';
      }
    }
    if (msg) {
      msg.createDraftReply(cfPrepareLinks(cfFillTemplate(tpl.body, rec), row.str(C.CONTACT_ID), tpl.id), options as GoogleAppsScript.Gmail.GmailAdvancedOptions);
      cfLog('journeys', 'THANKS_DRAFTED', `Thank-you drafted in the reply thread · ${note}`, row, { review: true });
    } else {
      // A yes recorded by a person (no email thread): a new draft to the contact.
      const to = cfRowEmails(row)[0];
      if (!to) {
        cfLog('journeys', 'THANKS_SKIPPED', 'No email address yet: send the OneCause donation form link by hand, or add the email and set the stage again.', row, { review: true });
        return;
      }
      GmailApp.createDraft(to, options.subject, cfPrepareLinks(cfFillTemplate(tpl.body, rec), row.str(C.CONTACT_ID), tpl.id), options.cc ? { cc: options.cc } : {});
      cfLog('journeys', 'THANKS_DRAFTED', `Thank-you drafted as a new email to ${to} · ${note}`, row, { review: true });
    }
  } catch (e) {
    cfLog('journeys', 'ERROR', `Thank-you draft failed: ${e}`, row, { review: true });
  }
}

/** Template counts attributed from the log: { templateId: { sent, replied, committed } }. */
function cfTemplateResults(): { [templateId: string]: { sent: number; replied: number; committed: number } } {
  const out: { [id: string]: { sent: number; replied: number; committed: number } } = {};
  const sheet = cfSheet(AUCTION_CFG.SHEETS.LOG);
  if (!sheet || sheet.getLastRow() < cfDataRow(sheet)) return out;
  const LD = cfDataRow(sheet);
  const REPLY_EVENTS = ['COMMITTED', 'NEEDS_INFO', 'DECLINED', 'UNSUBSCRIBE', 'OTHER'];
  type Ev = { ts: number; action: string; runId: string; note: string };
  const byContact: { [id: string]: Ev[] } = {};
  sheet
    .getRange(LD, 1, sheet.getLastRow() - LD + 1, 10)
    .getValues()
    .forEach((v) => {
      const id = String(v[2]).trim();
      if (!id || !(v[0] instanceof Date)) return;
      (byContact[id] = byContact[id] || []).push({ ts: (v[0] as Date).getTime(), runId: String(v[1]), action: String(v[5]).trim(), note: String(v[9]) });
    });
  const bump = (id: string, k: 'sent' | 'replied' | 'committed') => {
    if (!id) return;
    out[id] = out[id] || { sent: 0, replied: 0, committed: 0 };
    out[id][k]++;
  };
  Object.keys(byContact).forEach((cid) => {
    const evs = byContact[cid].sort((x, y) => x.ts - y.ts);
    let drafted = '';
    let lastSent = '';
    let replied = false;
    let committed = false;
    evs.forEach((e) => {
      if (e.action === 'DRAFT_CREATED') {
        const m = e.note.match(/template: (.+?) \/ Touch_Number/);
        drafted = m ? m[1].trim() : '';
      } else if (e.action === 'TOUCH_SENT') {
        // Bulk sends name their template in the line itself (batches.ts).
        const bt = e.note.match(/\| template (\S+)/);
        const tid = bt ? bt[1] : drafted;
        bump(tid, 'sent');
        lastSent = tid;
      } else if (/^REPLYWATCHER-/i.test(e.runId) && REPLY_EVENTS.indexOf(e.action) !== -1 && lastSent) {
        if (!replied) bump(lastSent, 'replied');
        replied = true;
        if (e.action === 'COMMITTED' && !committed) {
          bump(lastSent, 'committed');
          committed = true;
        }
      }
    });
  });
  // Older log lines name templates by their old ID (now Name): count them under the new ID.
  try {
    const T = AUCTION_CFG.TEMPLATE_COL;
    const tab = new CfTable(AUCTION_CFG.SHEETS.TEMPLATES);
    if (tab.has(T.NAME)) {
      const toId: { [k: string]: string } = {};
      tab.rows().forEach((r) => {
        if (r.str(T.ID) && r.str(T.NAME)) toId[r.str(T.NAME).toLowerCase()] = r.str(T.ID);
      });
      Object.keys(out).forEach((k) => {
        const id = toId[k.toLowerCase()];
        if (!id || id === k) return;
        const x = (out[id] = out[id] || { sent: 0, replied: 0, committed: 0 });
        x.sent += out[k].sent;
        x.replied += out[k].replied;
        x.committed += out[k].committed;
        delete out[k];
      });
    }
  } catch (e) {
    // keys stay as logged
  }
  return out;
}

/** L1: writes Sent_Count, Reply_Count and Committed_Count in 3_Templates_and_Tests. */
function cfRefreshTemplateResults(): void {
  const t = new CfTable(AUCTION_CFG.SHEETS.TEMPLATES);
  const T = AUCTION_CFG.TEMPLATE_COL;
  const cols = ['Sent_Count', 'Reply_Count', 'Committed_Count'];
  if (!cols.every((h) => t.has(h))) return;
  const rows = t.rows();
  if (!rows.length) return;
  const results = cfTemplateResults();
  const first = rows[0].rowNumber;
  const values = rows.map((r) => {
    const x = results[r.str(T.ID)] || { sent: 0, replied: 0, committed: 0 };
    return [x.sent, x.replied, x.committed];
  });
  // The three columns are next to each other in the sheet; write them in one call when they are.
  const c0 = t.col('Sent_Count');
  if (t.col('Reply_Count') === c0 + 1 && t.col('Committed_Count') === c0 + 2) {
    t.sheet.getRange(first, c0 + 1, values.length, 3).setValues(values);
  } else {
    cols.forEach((h, i) => t.sheet.getRange(first, t.col(h) + 1, values.length, 1).setValues(values.map((v) => [v[i]])));
  }
}

/**
 * A yes recorded without an email reply (stage set to Committed by hand, or a volunteer form):
 * adds the Pending gift row to 5_OneCause_Sync (once per contact) and drafts the thank-you with
 * the donation form link when the contact has an email. Never throws.
 */
function cfStartGiftFromCrm(contactId: string, offered: string, module: string): void {
  try {
    const C = AUCTION_CFG.COL;
    const crm = new CfTable(AUCTION_CFG.SHEETS.CRM);
    const row = crm.rows().filter((r) => r.str(C.CONTACT_ID).toUpperCase() === contactId.toUpperCase())[0];
    if (!row) return;
    cfEnsureSyncColumns();
    const sync = new CfTable(AUCTION_CFG.SHEETS.ONECAUSE_SYNC);
    const S = AUCTION_CFG.SYNC_COL;
    if (sync.rows().some((r) => r.str(S.CONTACT_ID).toUpperCase() === contactId.toUpperCase())) {
      cfLog(module, 'GIFT_EXISTS', 'Already in 5_OneCause_Sync; no new gift row.', row);
      return;
    }
    const a = { intent: 'COMMITTED', summary: 'Yes recorded by a volunteer', item_or_tier: offered, estimated_value: 0, suggested_reply: '' } as unknown as CfReplyAnalysis;
    cfCopyToOneCauseSync(row, a);
    cfLog(module, 'COMMITTED', `Yes recorded by a person${offered ? ` (${offered})` : ''}; gift added to 5_OneCause_Sync as Pending.`, row, { newStage: AUCTION_CFG.STAGE.COMMITTED, review: true });
    cfDraftCommitThanks(row, null, a);
  } catch (e) {
    cfLog(module, 'ERROR', `Could not start the gift for ${contactId}: ${e}`, undefined, { review: true });
  }
}
