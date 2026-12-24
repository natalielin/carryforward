/**
 * replyWatcher.ts — menu item 5 and the 15-minute trigger.
 *
 * First counts sent outreach drafts (sentTracker.ts), then
 * finds new inbox threads, matches them to 1_Master_CRM by Gmail Thread ID or sender email
 * (Primary or Secondary Email),
 * skips any message already recorded in Last Processed Msg ID, classifies the reply with the LLM,
 * then updates the stage, summary, reply draft, 5_OneCause_Sync and 6_Agent_Log.
 */

type CfReplyAnalysis = {
  intent: 'COMMITTED' | 'NEEDS_INFO' | 'DECLINED' | 'UNSUBSCRIBE' | 'OUT_OF_OFFICE' | 'OTHER';
  item_or_tier: string;
  estimated_value: number;
  summary: string;
  suggested_reply: string;
};

const CF_REPLY_SCHEMA = {
  type: 'object',
  properties: {
    intent: { type: 'string', enum: ['COMMITTED', 'NEEDS_INFO', 'DECLINED', 'UNSUBSCRIBE', 'OUT_OF_OFFICE', 'OTHER'] },
    item_or_tier: { type: 'string', description: 'Donated item or sponsorship tier, or empty string.' },
    estimated_value: { type: 'number', description: 'Estimated USD value, or 0 if unknown.' },
    summary: { type: 'string', description: 'One or two sentences on what the donor said.' },
    suggested_reply: { type: 'string', description: 'Short reply for a volunteer to review; empty if none needed.' },
  },
  required: ['intent', 'item_or_tier', 'estimated_value', 'summary', 'suggested_reply'],
};

/** Intent → new Outreach Stage. OUT_OF_OFFICE and OTHER leave the stage unchanged. */
function cfStageForIntent(intent: string): string | undefined {
  if (intent === 'COMMITTED') return AUCTION_CFG.STAGE.COMMITTED;
  if (intent === 'DECLINED') return AUCTION_CFG.STAGE.DECLINED;
  if (intent === 'NEEDS_INFO') return AUCTION_CFG.STAGE.IN_CONVERSATION;
  return undefined;
}

const CF_MAX_THREADS_PER_RUN = 30;

function scanGmailReplies(): { replies: number; touches: number } {
  const processed = cfWithLock('replyWatcher', () => {
    cfAssertRunningAsInbox();
    const crm = new CfTable(AUCTION_CFG.SHEETS.CRM);
    const touches = cfTrackSentOutreach(crm);
    const C = AUCTION_CFG.COL;
    const rows = crm.rows();
    const byThread: { [id: string]: CfRow } = {};
    const byEmail: { [email: string]: CfRow } = {};
    rows.forEach((r) => {
      const t = r.str(C.THREAD_ID);
      if (t) byThread[t] = r;
      cfRowEmails(r).forEach((e) => (byEmail[e] = r));
    });

    const label = GmailApp.getUserLabelByName(AUCTION_CFG.GMAIL_PROCESSED_LABEL) || GmailApp.createLabel(AUCTION_CFG.GMAIL_PROCESSED_LABEL);
    const threads = GmailApp.search(AUCTION_CFG.REPLY_SEARCH, 0, CF_MAX_THREADS_PER_RUN);
    let count = 0;

    threads.forEach((thread) => {
      // Latest message that did not come from our own inbox.
      const msgs = thread.getMessages();
      let msg: GoogleAppsScript.Gmail.GmailMessage | undefined;
      for (let i = msgs.length - 1; i >= 0; i--) {
        if (cfNormalizeEmail(msgs[i].getFrom()) !== AUCTION_CFG.INBOX) {
          msg = msgs[i];
          break;
        }
      }
      if (!msg) return;

      // Delivery failure: mark the address Bounced and stop follow-ups (no AI).
      if (cfIsBounce(msg)) {
        const failed = cfFailedRecipient(msg);
        const bRow = byEmail[failed] || byThread[thread.getId()];
        if (bRow && bRow.str(C.LAST_MSG_ID) !== msg.getId()) {
          cfSetEmailStatus(bRow, CF_EMAIL_STATUS.BOUNCED, 'BOUNCED', `${failed || 'address'} bounced: ${msg.getSubject()} | thread ${thread.getId()}`);
          bRow.set(C.LAST_MSG_ID, msg.getId());
          count++;
        }
        thread.addLabel(label);
        return;
      }

      const row = byThread[thread.getId()] || byEmail[cfNormalizeEmail(msg.getFrom())];
      if (!row) return; // not a CRM contact: leave unlabeled for humans

      // Strict idempotency: never analyze the same message twice.
      if (row.str(C.LAST_MSG_ID) === msg.getId()) {
        thread.addLabel(label);
        return;
      }

      try {
        const a = cfAnalyzeReply(row, msg);
        cfApplyAnalysis(crm, row, thread, msg, a);
        row.set(C.LAST_MSG_ID, msg.getId());
        if (!row.str(C.THREAD_ID)) row.set(C.THREAD_ID, thread.getId());
        thread.addLabel(label);
        count++;
      } catch (e) {
        cfLog('replyWatcher', 'ERROR', String(e), row);
      }
    });
    return { replies: count, touches };
  });
  // Contact History shows replies and sends, so refresh it whenever this scan found any.
  if (processed && (processed.replies || processed.touches)) {
    try {
      cfWithLock('contactHistory', () => cfUpdateContactHistory());
    } catch (e) {
      cfLog('contactHistory', 'WARN', 'Contact History refresh after the reply scan failed: ' + e);
    }
  }
  try {
    cfRefreshDashboard();
  } catch (e) {
    cfLog('dashboard', 'ERROR', String(e));
  }
  return processed || { replies: 0, touches: 0 };
}

function cfAnalyzeReply(row: CfRow, msg: GoogleAppsScript.Gmail.GmailMessage): CfReplyAnalysis {
  const body = msg.getPlainBody().slice(0, 8000);
  return cfLlmJson<CfReplyAnalysis>(
    'You triage replies to school PTA auction donation and sponsorship requests. ' +
      'Classify the donor\'s intent from the newest message only (ignore quoted earlier text). ' +
      'COMMITTED only when they clearly agree to donate or sponsor. Never invent amounts. ' +
      'UNSUBSCRIBE when they ask to stop receiving emails or be removed from the list (a plain no to this year\'s ask is DECLINED). ' +
      'suggested_reply should be short, warm and for a volunteer to review before sending.',
    `Donor: ${cfContactName(row)} (${row.str(AUCTION_CFG.COL.COMPANY)})\n` +
      `Our ask: ${row.str(AUCTION_CFG.COL.ASK)}\n` +
      `Subject: ${msg.getSubject()}\n\nMessage:\n${body}`,
    CF_REPLY_SCHEMA,
  );
}

function cfApplyAnalysis(
  crm: CfTable,
  row: CfRow,
  thread: GoogleAppsScript.Gmail.GmailThread,
  msg: GoogleAppsScript.Gmail.GmailMessage,
  a: CfReplyAnalysis,
): void {
  const C = AUCTION_CFG.COL;
  const newStage = cfStageForIntent(a.intent);
  const oldStage = row.str(C.STAGE);
  // Never move a row backwards out of a final stage (e.g. In OneCause → In Conversation).
  const locked = oldStage === AUCTION_CFG.STAGE.IN_ONECAUSE || oldStage === AUCTION_CFG.STAGE.COMMITTED;
  if (newStage && !(locked && newStage !== AUCTION_CFG.STAGE.COMMITTED)) row.set(C.STAGE, newStage);

  const stamp = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
  const line = `[${stamp}] ${a.intent}: ${a.summary}${a.item_or_tier ? ` (${a.item_or_tier}` + (a.estimated_value ? `, ~$${a.estimated_value})` : ')') : ''}`;
  // Until Apply sheet updates consolidates it into Contact History, keep the old column current.
  if (row.table.has(C.AI_SUMMARY)) {
    const prev = row.str(C.AI_SUMMARY);
    row.set(C.AI_SUMMARY, prev ? `${prev}\n${line}` : line);
    cfStyleCell(row.table, row.rowNumber, C.AI_SUMMARY, 'ai');
  }

  if (a.intent === 'UNSUBSCRIBE') {
    if (row.table.has(C.OPT_OUT)) row.set(C.OPT_OUT, true);
    if (row.table.has(C.EMAIL_STATUS)) row.set(C.EMAIL_STATUS, CF_EMAIL_STATUS.UNSUBSCRIBED);
  }
  if (a.intent === 'NEEDS_INFO' && a.suggested_reply) {
    msg.createDraftReply(a.suggested_reply);
  }
  if (a.intent === 'COMMITTED' && oldStage !== AUCTION_CFG.STAGE.COMMITTED && oldStage !== AUCTION_CFG.STAGE.IN_ONECAUSE) {
    cfCopyToOneCauseSync(row, a);
    cfDraftCommitThanks(row, msg, a); // D1: thank-you with the donation form / payment link
  }
  const item = a.item_or_tier ? ` (${a.item_or_tier}${a.estimated_value ? `, ~$${a.estimated_value}` : ''})` : '';
  cfLog('replyWatcher', a.intent, `${a.summary}${item} | thread ${thread.getId()}`, row, {
    oldStage,
    newStage: row.str(C.STAGE),
    review: a.intent === 'COMMITTED' || a.intent === 'NEEDS_INFO',
  });
}

/** Copies the CRM row into 5_OneCause_Sync (matching headers) with Sync_Status = "Pending". */
function cfCopyToOneCauseSync(row: CfRow, a: CfReplyAnalysis): void {
  cfEnsureSyncColumns();
  const sync = new CfTable(AUCTION_CFG.SHEETS.ONECAUSE_SYNC);
  const C = AUCTION_CFG.COL;
  const S = AUCTION_CFG.SYNC_COL;
  // Written by 5_OneCause_Sync's own header names (they differ from 1_Master_CRM's).
  sync.append({
    [S.CONTACT_ID]: row.str(C.CONTACT_ID),
    [S.STATUS]: AUCTION_CFG.SYNC_STATUS.PENDING,
    [S.GIFT_STAGE]: AUCTION_CFG.GIFT_STAGE.COMMITTED,
    [S.COMPANY]: row.str(C.COMPANY),
    [S.ADDRESS]: row.str(C.FULL_ADDRESS),
    [S.FIRST_NAME]: row.str(C.FIRST_NAME),
    [S.LAST_NAME]: row.str(C.LAST_NAME),
    [S.EMAIL]: cfRowEmails(row)[0] || '',
    [S.PHONE]: row.str(C.PHONE),
    [S.CONTRIBUTION_TYPE]: cfContributionType(row.str(C.ASK), a.item_or_tier),
    [S.ITEM_OR_TIER]: a.item_or_tier,
    [S.ESTIMATED_VALUE]: a.estimated_value || '',
    [S.COMMITTED_AT]: new Date(),
  });
}

/** "Sponsorship" or "Item Donation" for the sync tab (an Ask of "Both" is decided by what was offered). */
function cfContributionType(ask: string, offered: string): string {
  const a = ask.toLowerCase();
  if (a === 'sponsorship') return 'Sponsorship';
  if (a === 'item donation') return 'Item Donation';
  return /sponsor|tier|gold|silver|platinum|bronze|diamond/i.test(offered) ? 'Sponsorship' : 'Item Donation';
}
