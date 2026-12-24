/**
 * inboxHealth.ts — protects deliverability (step 1 of email health).
 *  - Address check before drafting: malformed emails and domains with no mail server are
 *    skipped; the row's Email Status becomes "Invalid address" (logged ADDRESS_INVALID).
 *  - Bounce detection: delivery-failure notices in auction@example.org mark Email Status
 *    "Bounced" and stop follow-ups (logged BOUNCED). No AI involved.
 *  - Opt-outs: a reply asking to be removed (AI intent UNSUBSCRIBE), the unsubscribe link, or a
 *    person picking "Unsubscribed" sets Email Status "Unsubscribed" (logged UNSUBSCRIBE / OPTED_OUT).
 * Email Status is the only opt-out column (Email Opt Out was merged into it Dec 15). Any value
 * stops all emails (cfIsHardStopped). A person can clear it to override (logged, flagged);
 * editing Primary Email clears Bounced / Invalid address.
 */

const CF_EMAIL_STATUS = {
  /** The person asked to hear from us. The only value that does not stop email. */
  OPTED_IN: 'Opted in',
  BOUNCED: 'Bounced',
  INVALID: 'Invalid address',
  UNSUBSCRIBED: 'Unsubscribed',
} as const;

/** True when Email Status stops all email (any value except blank and Opted in). */
function cfEmailBlocked(status: string): boolean {
  const s = String(status || '').trim();
  return !!s && s !== CF_EMAIL_STATUS.OPTED_IN;
}

/** Header note for Email Status: how the automatic checks work and how to override. */
const CF_EMAIL_STATUS_NOTE =
  'Can we email this person? Blank or Opted in = yes. New contacts start as Opted in (gray = the tool\'s default); pick it yourself when someone signs up or asks to be kept posted (white). Any other value stops every email (drafts, follow-ups, bulk sends) and replaces Opted in.\n\n' +
  'Filled in automatically:\n' +
  '• Invalid address: checked right before each draft and each bulk email, and for everyone by Admin → Troubleshoot → Check all email addresses. The address must be well-formed and its domain must accept mail.\n' +
  '• Bounced: a "delivery failed" notice arrived in auction@example.org (checked every 15 minutes).\n' +
  '• Unsubscribed: the person asked to be removed (reply or unsubscribe link).\n\n' +
  'To stop emailing someone yourself, pick Unsubscribed.\n' +
  'Override: clear the cell to allow email again. Not recommended for Bounced (the address failed) or Unsubscribed (the person asked us to stop); overrides are logged in 6_Agent_Log. Typing a corrected Primary Email clears Bounced and Invalid address automatically.\n' +
  'Gray = set by the tool; white = set by a person.';

/** Adds the Email Status column right after Email Opt Out if it is missing. */
function cfEnsureEmailStatusColumn(crm: CfTable): void {
  const C = AUCTION_CFG.COL;
  if (crm.has(C.EMAIL_STATUS)) return;
  const after = crm.has(C.OPT_OUT) ? crm.col(C.OPT_OUT) + 1 : crm.sheet.getLastColumn();
  crm.sheet.insertColumnAfter(after);
  crm.sheet
    .getRange(crm.headerRow, after + 1)
    .setValue(C.EMAIL_STATUS)
    .setNote(CF_EMAIL_STATUS_NOTE);
  cfLog('inboxHealth', 'COLUMN_ADDED', `Added "${C.EMAIL_STATUS}" to ${AUCTION_CFG.SHEETS.CRM}.`);
}

/** true = can receive mail, false = cannot, null = unknown (check failed; allow). Cached 6 hours. */
function cfAddressOk(email: string): boolean | null {
  if (!cfIsEmail(email)) return false;
  const domain = email.split('@')[1].toLowerCase();
  const cache = CacheService.getScriptCache();
  const hit = cache ? cache.get('mx:' + domain) : null;
  if (hit) return hit === '1';
  try {
    const res = UrlFetchApp.fetch(`https://dns.google/resolve?name=${encodeURIComponent(domain)}&type=MX`, { muteHttpExceptions: true });
    if (res.getResponseCode() !== 200) return null;
    const j = JSON.parse(res.getContentText());
    // Status 3 = domain does not exist. No MX answers: fall back to an A record (RFC 5321).
    let ok = j.Status === 0 && Array.isArray(j.Answer) && j.Answer.some((a: any) => a.type === 15);
    if (!ok && j.Status === 0) {
      const a = JSON.parse(UrlFetchApp.fetch(`https://dns.google/resolve?name=${encodeURIComponent(domain)}&type=A`, { muteHttpExceptions: true }).getContentText());
      ok = a.Status === 0 && Array.isArray(a.Answer) && a.Answer.length > 0;
    }
    if (cache) cache.put('mx:' + domain, ok ? '1' : '0', 6 * 3600);
    return ok;
  } catch (e) {
    return null;
  }
}

/** Delivery-failure notice ("Mail Delivery Subsystem", "Undeliverable", …)? */
function cfIsBounce(msg: GoogleAppsScript.Gmail.GmailMessage): boolean {
  const from = String(msg.getFrom()).toLowerCase();
  const subject = String(msg.getSubject()).toLowerCase();
  return /mailer-daemon|postmaster|mail delivery (subsystem|system)/.test(from) ||
    /delivery status notification \(failure\)|undeliverable|undelivered mail|mail delivery failed|address not found|returned to sender/.test(subject);
}

/** The address that failed: X-Failed-Recipients header, else the first address in the notice. */
function cfFailedRecipient(msg: GoogleAppsScript.Gmail.GmailMessage): string {
  let h = '';
  try {
    h = String(msg.getHeader('X-Failed-Recipients') || '');
  } catch (e) {
    h = '';
  }
  const pick = (s: string) => {
    const m = s.match(/[A-Za-z0-9._%+'-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}/g) || [];
    return m.map((x) => x.toLowerCase()).filter((x) => x !== AUCTION_CFG.INBOX && !/mailer-daemon|postmaster|googlemail\.com$/.test(x))[0] || '';
  };
  return pick(h) || pick(msg.getPlainBody().slice(0, 4000));
}

/** Marks a contact's address with an Email Status and logs it. */
function cfSetEmailStatus(row: CfRow, status: string, action: string, detail: string): void {
  const C = AUCTION_CFG.COL;
  if (row.table.has(C.EMAIL_STATUS)) {
    row.set(C.EMAIL_STATUS, status);
    cfStyleCell(row.table, row.rowNumber, C.EMAIL_STATUS, 'ai');
  }
  cfLog('inboxHealth', action, detail, row, { review: action === 'BOUNCED' || action === 'ADDRESS_INVALID' });
}

/**
 * Dec 15: Email Opt Out and Email Status become one column. Ticked opt-outs become
 * "Unsubscribed" (white: a person chose it), then Email Opt Out is deleted. Email Status gets
 * a dropdown and the explanatory note. Safe to run again.
 */
function cfMergeOptOutIntoStatus(): string {
  const C = AUCTION_CFG.COL;
  let crm = new CfTable(AUCTION_CFG.SHEETS.CRM);
  cfEnsureEmailStatusColumn(crm);
  crm = new CfTable(AUCTION_CFG.SHEETS.CRM);
  const out: string[] = [];
  if (crm.has(C.OPT_OUT)) {
    let moved = 0;
    crm.rows().forEach((r) => {
      if (cfTruthy(r.get(C.OPT_OUT)) && !r.str(C.EMAIL_STATUS)) {
        r.set(C.EMAIL_STATUS, CF_EMAIL_STATUS.UNSUBSCRIBED);
        cfStyleCell(crm, r.rowNumber, C.EMAIL_STATUS, 'human');
        moved++;
      }
    });
    crm.sheet.deleteColumn(crm.col(C.OPT_OUT) + 1);
    cfResetHeaderRowCache();
    out.push(`${moved} opt-out(s) moved to Email Status, Email Opt Out deleted`);
    cfLog('inboxHealth', 'OPT_OUT_MERGED', `Email Opt Out merged into Email Status: ${moved} contact(s) now "Unsubscribed".`);
  }
  crm = new CfTable(AUCTION_CFG.SHEETS.CRM);
  const col = crm.col(C.EMAIL_STATUS) + 1;
  const n = Math.max(crm.sheet.getMaxRows() - crm.headerRow, 1);
  const values = [CF_EMAIL_STATUS.OPTED_IN, CF_EMAIL_STATUS.UNSUBSCRIBED, CF_EMAIL_STATUS.BOUNCED, CF_EMAIL_STATUS.INVALID];
  crm.sheet.getRange(crm.dataRow, col, n, 1).setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(values, true).setAllowInvalid(false).build());
  crm.sheet.getRange(crm.headerRow, col).setNote(CF_EMAIL_STATUS_NOTE);
  out.push('dropdown and note set');
  return out.join('; ');
}

/** Admin → Troubleshoot → Check all email addresses. Marks addresses that can't receive mail. */
function menuCheckAllEmails(): void {
  const C = AUCTION_CFG.COL;
  const started = Date.now();
  const res =
    cfWithLock('inboxHealth', () => {
      const crm = new CfTable(AUCTION_CFG.SHEETS.CRM);
      let checked = 0;
      let invalid = 0;
      let left = 0;
      crm.rows().forEach((r) => {
        const email = r.str(C.PRIMARY_EMAIL);
        if (!email || cfEmailBlocked(r.str(C.EMAIL_STATUS))) return;
        if (Date.now() - started > 5 * 60 * 1000) {
          left++; // stay inside Google's 6-minute limit; results are cached, so a re-run is quick
          return;
        }
        checked++;
        if (cfAddressOk(cfNormalizeEmail(email) || email) === false) {
          cfSetEmailStatus(r, CF_EMAIL_STATUS.INVALID, 'ADDRESS_INVALID', `${email}: malformed, or its domain has no mail server (Check all email addresses).`);
          invalid++;
        }
      });
      cfLog('inboxHealth', 'ADDRESS_CHECK_RUN', `Checked ${checked} address(es): ${invalid} marked Invalid address${left ? `; ${left} not reached, run again` : ''}.`);
      return { checked, invalid, left };
    }) || { checked: 0, invalid: 0, left: 0 };
  SpreadsheetApp.getUi().alert(
    'Email address check',
    `Checked ${res.checked} address(es). ${res.invalid} can't receive mail and are now marked "Invalid address" in Email Status.` +
      (res.left ? `\n\n${res.left} weren't reached in time: run this again to finish.` : '') +
      '\n\nThis check catches typos and dead domains. It can\'t tell whether a mailbox exists at a working domain; bounces after sending catch those.',
    SpreadsheetApp.getUi().ButtonSet.OK,
  );
}
