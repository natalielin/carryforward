/**
 * sentTracker.ts — counts a touch only when an outreach email is actually SENT.
 *
 * draftGenerator.ts leaves Touch Count alone and writes the draft into Draft Link.
 * Here, for each row with a Draft Link whose draft is no longer in Gmail Drafts:
 *  - sent  → Touch Count +1 per sent email, Last Contact Date = send time,
 *            Stage "Sent (Awaiting Reply)"
 *  - deleted unsent → no touch; Stage goes back to "New" / "Sent (Awaiting Reply)"
 * Either way Draft Link is cleared, so each draft is counted at most once.
 *
 * Runs at the start of every reply scan (15-minute trigger) and before bulk queuing.
 */

/** Lock-free core; callers already hold the script lock. Returns the number of touches counted. */
function cfTrackSentOutreach(crm: CfTable): number {
  const C = AUCTION_CFG.COL;
  const rows = crm.rows().filter((r) => cfDraftMsgId(r));
  if (!rows.length) return 0;

  const rules = cfRules();
  const drafts = cfDraftIndex();
  const ours = cfOwnAddresses();
  let touches = 0;

  rows.forEach((row) => {
    if (drafts[cfDraftMsgId(row)]) return; // still sitting in Drafts: not a touch
    const oldStage = row.str(C.STAGE);
    try {
      // Never look back past the outreach window: Last Contact may be a backfilled 2025/2026 date.
      const windowStart = cfAddDays(new Date(), -rules.MAX_WINDOW_DAYS);
      const lastContact = cfAsDate(row.get(C.LAST_CONTACT));
      const since = lastContact && lastContact > windowStart ? lastContact : windowStart;
      const sent = cfFindSentOutreach(row, ours, since, rules);
      if (sent.length) {
        let count = cfTouchCount(row);
        sent.forEach((m) => {
          count++;
          // thread / msg / to feed 7_Send_History (sendHistory.ts).
          cfLog('sentTracker', 'TOUCH_SENT', `Touch ${count} sent ${m.getDate().toISOString()}: "${m.getSubject()}" | thread ${m.getThread().getId()} | msg ${m.getId()} | to ${cfNormalizeEmail(m.getTo())}`, row);
        });
        const last = sent[sent.length - 1];
        const sentAt = new Date(last.getDate().getTime());
        row.set(C.TOUCH_COUNT, count);
        row.set(C.LAST_CONTACT, sentAt);
        if (row.table.has(C.LAST_TOUCH_CHANNEL)) row.set(C.LAST_TOUCH_CHANNEL, 'Email');
        row.set(C.THREAD_ID, last.getThread().getId());
        if (oldStage === AUCTION_CFG.STAGE.DRAFT_READY) {
          row.set(C.STAGE, AUCTION_CFG.STAGE.SENT);
          cfLog('sentTracker', 'STAGE', 'Draft sent.', row, { oldStage, newStage: AUCTION_CFG.STAGE.SENT });
        }
        touches += sent.length;
      } else {
        if (oldStage === AUCTION_CFG.STAGE.DRAFT_READY) {
          row.set(C.STAGE, cfTouchCount(row) > 0 ? AUCTION_CFG.STAGE.SENT : AUCTION_CFG.STAGE.NEW);
        }
        cfLog('sentTracker', 'DRAFT_DISCARDED', 'Draft was deleted without being sent; no touch counted.', row, {
          oldStage,
          newStage: row.str(C.STAGE),
        });
      }
      row.set(C.DRAFT_LINK, '');
    } catch (e) {
      cfLog('sentTracker', 'ERROR', String(e), row);
    }
  });
  return touches;
}

/** Menu / manual entry point. */
function trackSentOutreach(): number {
  return (
    cfWithLock('sentTracker', () => {
      cfAssertRunningAsInbox();
      return cfTrackSentOutreach(new CfTable(AUCTION_CFG.SHEETS.CRM));
    }) || 0
  );
}

/**
 * Sent emails from our inbox to this contact newer than Last Contact Date, oldest first.
 * Looks in the row's Gmail Thread ID first (a sent draft keeps its thread), then searches Sent.
 */
function cfFindSentOutreach(
  row: CfRow,
  ours: string[],
  since: Date | null,
  rules: CfRules,
): GoogleAppsScript.Gmail.GmailMessage[] {
  const isNewSent = (m: GoogleAppsScript.Gmail.GmailMessage) =>
    !m.isDraft() &&
    ours.indexOf(cfNormalizeEmail(m.getFrom())) !== -1 &&
    (!since || m.getDate().getTime() > since.getTime());

  const found: { [id: string]: GoogleAppsScript.Gmail.GmailMessage } = {};
  const threadId = row.str(AUCTION_CFG.COL.THREAD_ID);
  if (threadId) {
    let thread: GoogleAppsScript.Gmail.GmailThread | null = null;
    try {
      thread = GmailApp.getThreadById(threadId);
    } catch (e) {
      thread = null; // thread deleted along with an unsent draft
    }
    if (thread) thread.getMessages().filter(isNewSent).forEach((m) => (found[m.getId()] = m));
  }

  const emails = cfRowEmails(row);
  if (!Object.keys(found).length && emails.length) {
    const after = since ? `after:${Math.floor(since.getTime() / 1000)}` : `newer_than:${rules.MAX_WINDOW_DAYS}d`;
    const query = `in:sent {${emails.map((e) => 'to:' + e).join(' ')}} ${after}`;
    GmailApp.search(query, 0, 20).forEach((t) =>
      t
        .getMessages()
        .filter(isNewSent)
        .filter((m) => {
          const rcpt = (m.getTo() + ',' + m.getCc()).toLowerCase();
          return emails.some((e) => rcpt.indexOf(e) !== -1);
        })
        .forEach((m) => (found[m.getId()] = m)),
    );
  }

  return Object.keys(found)
    .map((id) => found[id])
    .sort((a, b) => a.getDate().getTime() - b.getDate().getTime());
}

/** Addresses that count as "us" when deciding whether a message was sent by the agent's inbox. */
function cfOwnAddresses(): string[] {
  const me = cfNormalizeEmail(Session.getEffectiveUser().getEmail() || '');
  return [AUCTION_CFG.INBOX, me].filter((e, i, all) => e && all.indexOf(e) === i);
}

/** Map of Gmail message ID → draft, so Draft Link URLs can be resolved. */
function cfDraftIndex(): { [msgId: string]: GoogleAppsScript.Gmail.GmailDraft } {
  const idx: { [msgId: string]: GoogleAppsScript.Gmail.GmailDraft } = {};
  GmailApp.getDrafts().forEach((d) => {
    idx[d.getMessageId()] = d;
  });
  return idx;
}
