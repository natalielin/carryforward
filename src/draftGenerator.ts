/**
 * draftGenerator.ts — drafts for Queued contacts: on demand (menu 4. Start drafting now / Queue and draft
 * now) and on the DRAFT_SCHEDULE in 8_Rules_Config (Off by default), via cfDraftRunner.
 *
 * For each row with Stage "Queued" that passes the 8_Rules_Config checks
 * (opt-out/hard stops, MAX_TOUCHES, MAX_WINDOW_DAYS, COOLDOWN_DAYS) and DAILY_DRAFT_CAP:
 *  - pick the template from 3_Templates_and_Tests by Ask + A_B Variant + Touch_Number (templates.ts)
 *  - fill a blank/"Unassigned" owner from CATEGORY_OWNER_<Category> in 8_Rules_Config
 *  - for 1:1 High-Touch rows, have the LLM rewrite only the opening paragraph and
 *    CC the Owner when CC_OWNER_ON_HIGH_TOUCH is TRUE. The CC email is looked up
 *    live from OWNER_EMAIL_<Owner>; if none, the draft is made without CC and a note is logged
 *  - create a Gmail DRAFT (never sends; a volunteer reviews and sends every email)
 *  - set Stage "Draft Ready", write Draft Link + Gmail Thread ID, log it
 * DRAFT_TEST_ONLY_PREFIX (8_Rules_Config) set → only rows whose Contact_ID starts with it.
 * A blank A_B Variant is filled at first draft with the Ask's least-used variant (balanced test).
 * Touch Count is NOT changed here: sentTracker.ts counts the touch once the draft is sent.
 */

const CF_MAX_DRAFTS_PER_RUN = 40; // stays well inside the 6-minute Apps Script limit

/** Queued contacts skipped by test mode in the last run (for the menu message). */
let CF_DRAFT_TEST_WAITING = 0;

function generateDraftsForQueuedRows(): number {
  const made = cfWithLock('draftGenerator', () => {
    cfAssertRunningAsInbox();
    const crm = new CfTable(AUCTION_CFG.SHEETS.CRM);
    const templates = cfLoadTemplates();
    const rules = cfRules();
    const log = cfReadLogIndex();
    const C = AUCTION_CFG.COL;
    const now = new Date();
    let count = 0;
    // Test mode: DRAFT_TEST_ONLY_PREFIX in 8_Rules_Config (e.g. "TEST-") limits drafting to
    // rows whose Contact_ID starts with it. Clear the value to draft for everyone.
    const testPrefix = cfRuleValue('DRAFT_TEST_ONLY_PREFIX').toUpperCase();

    cfEnsureEmailStatusColumn(crm);
    const allRows = crm.rows();
    if (testPrefix) {
      // Say how many real Queued contacts are waiting, so "0 drafts" is never a mystery.
      const waiting = allRows.filter((r) => r.str(C.STAGE) === AUCTION_CFG.STAGE.QUEUED && r.str(C.CONTACT_ID).toUpperCase().indexOf(testPrefix) !== 0).length;
      CF_DRAFT_TEST_WAITING = waiting;
      cfLog('draftGenerator', 'TEST_MODE', `Test mode: only drafting rows whose Contact_ID starts with "${testPrefix}". ${waiting} other Queued contact(s) are waiting; clear DRAFT_TEST_ONLY_PREFIX in 8_Rules_Config to draft them.`, undefined, { review: waiting > 0 });
    }
    const variantCounts = cfVariantCounts(allRows);
    const previewOverrides = cfTemplatePreviewOverrides(crm, templates);

    for (const row of allRows) {
      if (row.str(C.STAGE) !== AUCTION_CFG.STAGE.QUEUED) continue;
      if (testPrefix && row.str(C.CONTACT_ID).toUpperCase().indexOf(testPrefix) !== 0) continue;
      if (log.draftsToday + count >= rules.DAILY_DRAFT_CAP) {
        cfLog('draftGenerator', 'DAILY_CAP_REACHED', `DAILY_DRAFT_CAP (${rules.DAILY_DRAFT_CAP}) reached; remaining Queued rows wait until tomorrow.`);
        break;
      }
      if (count >= CF_MAX_DRAFTS_PER_RUN) break;

      const block = cfOutreachBlock(row, rules, log, now);
      if (block === 'cap' || block === 'window') {
        cfMarkMaxTouches('draftGenerator', row, block, rules);
        continue;
      }
      if (block) continue; // opted out / hard stop, or still in cooldown (drafted on a later run)

      if (cfDraftMsgId(row)) {
        cfLog('draftGenerator', 'SKIPPED', 'Earlier draft not yet sent or deleted; waiting for the sent-email check.', row);
        continue;
      }
      const to = cfRowEmails(row)[0];
      if (!to) {
        cfLog('draftGenerator', 'SKIPPED', 'No valid Primary or Secondary Email.', row);
        continue;
      }
      // Deliverability: never draft to an address that can't receive mail.
      if (cfAddressOk(to) === false) {
        cfSetEmailStatus(row, CF_EMAIL_STATUS.INVALID, 'ADDRESS_INVALID', `${to}: malformed, or its domain has no mail server. Fix Primary Email to try again.`);
        continue;
      }

      cfApplyCategoryOwner('draftGenerator', row, rules);

      cfAssignVariant(row, templates, variantCounts);
      const touch = cfTouchCount(row) + 1;
      // Explicit template choice: a Template_ID typed/picked over the Active_Template_Preview
      // formula wins; otherwise A_B Variant (A, B or a Template_ID) decides.
      const previewPick = previewOverrides[row.rowNumber] || '';
      const resolved = cfResolveTemplate(templates, row.str(C.ASK), previewPick || row.str(C.AB_VARIANT), touch, row);
      if (previewPick) resolved.note += ` · picked in ${C.TEMPLATE_PREVIEW}`;
      if (resolved.error) {
        cfLog('draftGenerator', 'SKIPPED', resolved.error, row, { review: true });
        continue;
      }
      const tpl = resolved.tpl;
      if (!tpl) {
        cfLog('draftGenerator', 'SKIPPED', `No template for Ask "${row.str(C.ASK)}" / variant "${row.str(C.AB_VARIANT)}" (touch ${touch} or ALL; follow-ups never reuse the first ask).`, row);
        continue;
      }

      try {
        // Dec 16: link tags ({{Donation_Form_URL}}, {{Auction_Site_URL}} …) work in every draft, not only thank-yous.
        const rec = Object.assign({}, cfJourneyLinkTags(), row.toRecord());
        const subject = cfFillTemplate(tpl.subject, rec);
        let body = cfFillTemplate(tpl.body, rec);
        body = cfPrepareLinks(body, row.str(C.CONTACT_ID), tpl.id || `${tpl.ask} ${tpl.variant || ''} touch ${tpl.touch}`);
        let note = `Touch ${touch} · template: ${tpl.id || tpl.ask + ' / ' + (tpl.variant || '(any variant)')} / Touch_Number ${tpl.touch}${resolved.note}`;
        const options: GoogleAppsScript.Gmail.GmailAdvancedOptions = {};
        if (cfIsHighTouch(row)) {
          body = cfTailorOpening(body, row);
          note += ' · opening tailored by AI — volunteer review required';
          if (rules.CC_OWNER_ON_HIGH_TOUCH) {
            // Owner may be a multi-select ("Alex Kim, Sam Rivera"): CC each owner
            // that has an OWNER_EMAIL_<Name> row in the rules tab.
            let ccs: string[] = [];
            const reasons: string[] = [];
            try {
              const r = cfResolveOwnerEmails(row, rules);
              ccs = r.emails;
              reasons.push(...r.reasons);
            } catch (e) {
              reasons.push(`owner lookup failed: ${e}`); // never block the draft over a CC
            }
            ccs = ccs.filter((cc) => {
              if (cc === to) reasons.push(`${cc} is the recipient`);
              else if (cc === AUCTION_CFG.INBOX) reasons.push(`${cc} is the sending inbox`);
              else return true;
              return false;
            });
            if (ccs.length) {
              options.cc = ccs.join(',');
              note += ` · CC owner ${ccs.join(', ')}`;
            } else {
              note += ' · no CC';
            }
            if (reasons.length) {
              cfLog('draftGenerator', 'CC_SKIPPED', `${ccs.length ? 'Some owners not CC’d' : 'Draft staged without CC'}: ${reasons.join('; ')}.`, row);
            }
          }
        }

        const draft = GmailApp.createDraft(to, subject, body, options);
        const msg = draft.getMessage();
        row.set(C.DRAFT_LINK, `https://mail.google.com/mail/u/0/#drafts?compose=${msg.getId()}`);
        row.set(C.THREAD_ID, msg.getThread().getId());
        row.set(C.STAGE, AUCTION_CFG.STAGE.DRAFT_READY);
        cfLog('draftGenerator', 'DRAFT_CREATED', note, row, {
          oldStage: AUCTION_CFG.STAGE.QUEUED,
          newStage: AUCTION_CFG.STAGE.DRAFT_READY,
          review: true,
        });
        count++;
      } catch (e) {
        cfLog('draftGenerator', 'ERROR', String(e), row);
      }
    }
    return count;
  });
  return made || 0;
}

/** Rewrites only the first paragraph using Contact History (Historic Notes Summary before Dec 15); falls back to the template on error. */
function cfTailorOpening(body: string, row: CfRow): string {
  const t = row.table;
  const notes = t.has(AUCTION_CFG.COL.CONTACT_HISTORY) ? row.str(AUCTION_CFG.COL.CONTACT_HISTORY) : t.has(AUCTION_CFG.COL.HISTORIC_NOTES) ? row.str(AUCTION_CFG.COL.HISTORIC_NOTES) : '';
  if (!notes) return body;
  const parts = body.split(/\n\s*\n/);
  const [opening, ...rest] = parts;
  try {
    const newOpening = cfLlmText(
      'You write warm, brief opening paragraphs for school PTA auction donor emails. ' +
        'Write 2–3 sentences in plain language. Reference the relationship history naturally. ' +
        'Do not invent facts, amounts or promises. Return only the paragraph, no greeting line, no sign-off.',
      `Contact: ${cfContactName(row)} (${row.str(AUCTION_CFG.COL.COMPANY)})\n` +
        `Ask: ${row.str(AUCTION_CFG.COL.ASK)}\n` +
        `Relationship history:\n${notes}\n\n` +
        `Current template opening paragraph to replace:\n${opening}`,
    );
    return newOpening ? [newOpening, ...rest].join('\n\n') : body;
  } catch (e) {
    cfLog('draftGenerator', 'LLM_FALLBACK', String(e), row);
    return body;
  }
}

/** Drafts and reply scanning must run as the shared inbox account. */
function cfAssertRunningAsInbox(): void {
  const me = (Session.getEffectiveUser().getEmail() || '').toLowerCase();
  if (me && me !== AUCTION_CFG.INBOX) {
    throw new Error(`Run this while signed in as ${AUCTION_CFG.INBOX} (currently ${me}) so drafts land in the shared inbox.`);
  }
}

/**
 * Row number → Template_ID for rows where Active_Template_Preview holds a typed value (not its
 * formula) that names a template in 3_Templates_and_Tests. Formula cells are previews only.
 */
function cfTemplatePreviewOverrides(crm: CfTable, templates: CfTemplate[]): { [rowNumber: number]: string } {
  const out: { [rowNumber: number]: string } = {};
  const header = AUCTION_CFG.COL.TEMPLATE_PREVIEW;
  const lastRow = crm.sheet.getLastRow();
  if (!crm.has(header) || lastRow < crm.dataRow) return out;

  const range = crm.sheet.getRange(crm.dataRow, crm.col(header) + 1, lastRow - crm.dataRow + 1, 1);
  const formulas = range.getFormulas();
  const values = range.getValues();
  values.forEach((v, i) => {
    if (formulas[i][0]) return;
    const hit = cfFindTemplate(templates, String(v[0]));
    if (hit) out[i + crm.dataRow] = hit.id;
  });
  return out;
}

/** Ask (lower case) → variant → how many CRM rows already use it. */
function cfVariantCounts(rows: CfRow[]): { [ask: string]: { [variant: string]: number } } {
  const counts: { [ask: string]: { [variant: string]: number } } = {};
  rows.forEach((r) => {
    const v = r.str(AUCTION_CFG.COL.AB_VARIANT).toUpperCase();
    if (!v) return;
    const a = r.str(AUCTION_CFG.COL.ASK).toLowerCase();
    counts[a] = counts[a] || {};
    counts[a][v] = (counts[a][v] || 0) + 1;
  });
  return counts;
}

/**
 * Blank A_B Variant → the least-used variant among this Ask's templates (ties go to A), written
 * to the CRM and logged. Leaves it blank if the Ask's templates have no variants.
 */
function cfAssignVariant(row: CfRow, templates: CfTemplate[], counts: { [ask: string]: { [variant: string]: number } }): void {
  const C = AUCTION_CFG.COL;
  if (row.str(C.AB_VARIANT)) return;
  const ask = row.str(C.ASK).toLowerCase();
  const lookupAsk = ask === 'both' ? 'item donation' : ask; // same rule as Active_Template_Preview
  const variants = templates
    .filter((t) => t.ask.toLowerCase() === lookupAsk && t.variant && t.variant.toUpperCase() !== 'ALL')
    .map((t) => t.variant.toUpperCase())
    .filter((v, i, all) => all.indexOf(v) === i)
    .sort();
  if (!variants.length) return;
  const c = (counts[ask] = counts[ask] || {});
  const pick = variants.reduce((best, v) => ((c[v] || 0) < (c[best] || 0) ? v : best), variants[0]);
  c[pick] = (c[pick] || 0) + 1;
  row.set(C.AB_VARIANT, pick);
  cfLog('draftGenerator', 'VARIANT_ASSIGNED', `A_B Variant ${pick} (options for ${row.str(C.ASK)}: ${variants.join(', ')})`, row);
}

// ---------------------------------------------------------------------------
// On demand + schedule (Dec 15). Drafts must be written from auction@example.org, so a request from
// anyone else is stored and picked up within a minute by cfDraftRunner (a 1-minute trigger
// installed by auction@). The same runner applies DRAFT_SCHEDULE.
// ---------------------------------------------------------------------------

const CF_DRAFT_REQUEST_PROP = 'CF_DRAFT_REQUEST';
const CF_DRAFT_LAST_SCHEDULED_PROP = 'CF_DRAFT_LAST_SCHEDULED';

/** Runs now when signed in as auction@ (returns drafts made), else queues a request (returns -1). */
function cfRequestDraftsNow(): number {
  const me = cfNormalizeEmail(Session.getEffectiveUser().getEmail() || '');
  if (me === AUCTION_CFG.INBOX) {
    const n = generateDraftsForQueuedRows();
    // More than one run's worth waiting: let the runner continue next minute.
    if (n >= CF_MAX_DRAFTS_PER_RUN) PropertiesService.getScriptProperties().setProperty(CF_DRAFT_REQUEST_PROP, `${new Date().toISOString()} ${me} (continue)`);
    return n;
  }
  PropertiesService.getScriptProperties().setProperty(CF_DRAFT_REQUEST_PROP, `${new Date().toISOString()} ${me || 'someone'}`);
  cfLog('draftGenerator', 'DRAFTS_REQUESTED', `Create drafts requested by ${me || 'someone'}; auction@example.org makes them within a minute.`);
  return -1;
}

/** Which schedule slot "now" falls in ('' = not due). Hourly → per hour; Daily/Weekdays → per day after the hour. */
function cfDraftScheduleSlot(schedule: string, hour: number, now: Date): string {
  const tz = Session.getScriptTimeZone();
  const s = schedule.trim().toLowerCase();
  const day = Utilities.formatDate(now, tz, 'yyyy-MM-dd');
  const h = Number(Utilities.formatDate(now, tz, 'H'));
  const dow = Number(Utilities.formatDate(now, tz, 'u')); // 1 = Monday … 7 = Sunday
  if (s === 'hourly') return `${day} ${h}`;
  if (s === 'daily' && h >= hour) return day;
  if (s === 'weekdays' && h >= hour && dow <= 5) return day;
  return '';
}

/** 1-minute trigger (installed by auction@): handles requests, then the schedule. Cheap when idle. */
function cfDraftRunner(): void {
  const props = PropertiesService.getScriptProperties();
  const req = props.getProperty(CF_DRAFT_REQUEST_PROP);
  if (req) {
    props.deleteProperty(CF_DRAFT_REQUEST_PROP);
    const n = generateDraftsForQueuedRows();
    if (n >= CF_MAX_DRAFTS_PER_RUN) props.setProperty(CF_DRAFT_REQUEST_PROP, req); // keep going next minute
    cfLog('draftGenerator', 'DRAFTS_ON_DEMAND', `Made ${n} draft(s) on request (${req}).`);
    return;
  }
  const schedule = cfRuleValue('DRAFT_SCHEDULE') || 'Off';
  const hour = Math.min(23, Math.max(0, Number(cfRuleValue('DRAFT_SCHEDULE_HOUR') || 8)));
  const slot = cfDraftScheduleSlot(schedule, hour, new Date());
  if (!slot || props.getProperty(CF_DRAFT_LAST_SCHEDULED_PROP) === `${schedule}|${slot}`) return;
  props.setProperty(CF_DRAFT_LAST_SCHEDULED_PROP, `${schedule}|${slot}`);
  const n = generateDraftsForQueuedRows();
  if (n >= CF_MAX_DRAFTS_PER_RUN) props.setProperty(CF_DRAFT_REQUEST_PROP, `${new Date().toISOString()} schedule (continue)`);
  cfLog('draftGenerator', 'DRAFTS_SCHEDULED', `${schedule} run: made ${n} draft(s).`);
}
