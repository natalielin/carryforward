/**
 * contacts.ts — contact housekeeping shared by the CRM, volunteer intake and Import:
 * Date Added, possible-duplicate checks, AI name clean-up, segment filters, and
 * Admin → Setup → Apply sheet updates (one step after each code update).
 */

/** AI "don't know" answers that must never reach a name cell ("<unknown>", "n/a" …). */
function cfCleanAiName(s: string): string {
  const v = String(s || '').trim();
  return /^[<\[(]?\s*(unknown|n\/?a|none|null|undefined|not sure|-+|\?+)\s*[>\])]?$/i.test(v) ? '' : v;
}

// ---------------------------------------------------------------------------
// Date Added
// ---------------------------------------------------------------------------

/** Adds Date Added right after Contact_ID if missing. Returns true when it was added. */
function cfEnsureDateAddedColumn(): boolean {
  const crm = new CfTable(AUCTION_CFG.SHEETS.CRM);
  const C = AUCTION_CFG.COL;
  if (crm.has(C.DATE_ADDED) || !crm.has(C.CONTACT_ID)) return false;
  const sh = crm.sheet;
  const at = crm.col(C.CONTACT_ID) + 1; // 1-based Contact_ID column
  sh.insertColumnAfter(at);
  const head = sh.getRange(crm.headerRow, at + 1);
  sh.getRange(crm.headerRow, at).copyTo(head, SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);
  head.setValue(C.DATE_ADDED).setNote('When this contact was added to the sheet (Add a contact, a new row, Import or a volunteer form). Filled in automatically. Blank = added before Dec 9, 2026.');
  const n = Math.max(sh.getMaxRows() - crm.headerRow, 1);
  sh.getRange(crm.dataRow, at + 1, n, 1).setNumberFormat('MMM d, yyyy').setBackground(CF_AI_FILL);
  cfResetHeaderRowCache();
  cfLog('contacts', 'DATE_ADDED_COLUMN', `Added ${C.DATE_ADDED} after ${C.CONTACT_ID} in ${AUCTION_CFG.SHEETS.CRM}.`);
  return true;
}

/** Fills blank Date Added from the log's CONTACT_ID_ASSIGNED / VOLUNTEER_ADDED lines. */
function cfBackfillDateAdded(): number {
  const crm = new CfTable(AUCTION_CFG.SHEETS.CRM);
  const C = AUCTION_CFG.COL;
  if (!crm.has(C.DATE_ADDED)) return 0;
  const log = cfSheet(AUCTION_CFG.SHEETS.LOG);
  if (!log) return 0;
  const D = cfDataRow(log);
  if (log.getLastRow() < D) return 0;
  const when: { [id: string]: Date } = {};
  log.getRange(D, 1, log.getLastRow() - D + 1, 10)
    .getValues()
    .forEach((v) => {
      if (!(v[0] instanceof Date)) return;
      const act = String(v[5]);
      if (act !== 'CONTACT_ID_ASSIGNED' && act !== 'VOLUNTEER_ADDED') return;
      const m = String(v[9]).match(/\b(CF-\d+)\b/) || String(v[2]).match(/\b(CF-\d+)\b/);
      if (m) when[m[1]] = v[0] as Date;
    });
  let n = 0;
  crm.rows().forEach((r) => {
    const d = when[r.str(C.CONTACT_ID).toUpperCase()];
    if (d && !r.get(C.DATE_ADDED)) {
      r.set(C.DATE_ADDED, d);
      n++;
    }
  });
  if (n) cfLog('contacts', 'DATE_ADDED_BACKFILLED', `Filled Date Added for ${n} contacts from 6_Agent_Log.`);
  return n;
}

function cfStampDateAdded(row: CfRow): void {
  const C = AUCTION_CFG.COL;
  if (row.table.has(C.DATE_ADDED) && !row.get(C.DATE_ADDED)) {
    row.set(C.DATE_ADDED, new Date());
    cfStyleCell(row.table, row.rowNumber, C.DATE_ADDED, 'ai');
  }
}

// ---------------------------------------------------------------------------
// Possible duplicates (flagged, never merged)
// ---------------------------------------------------------------------------

type CfDupHit = { row: CfRow; why: string };

/** Another contact with the same email (primary or secondary) or the same company name. */
function cfFindDuplicate(crm: CfTable, email: string, company: string, excludeRow = 0): CfDupHit | null {
  const C = AUCTION_CFG.COL;
  const e = cfNormalizeEmail(email);
  const co = cfNormalizeCompany(company);
  let byCompany: CfDupHit | null = null;
  for (const r of crm.rows()) {
    if (r.rowNumber === excludeRow || !r.str(C.CONTACT_ID)) continue;
    if (e && cfRowEmails(r).indexOf(e) !== -1) return { row: r, why: `same email ${e}` };
    if (!byCompany && co && co.length > 2 && cfNormalizeCompany(r.str(C.COMPANY)) === co) byCompany = { row: r, why: 'same company name' };
  }
  return byCompany;
}

/** Notes the possible duplicate on the new row's Company Name cell and logs it for review. */
function cfFlagDuplicate(row: CfRow, hit: CfDupHit): void {
  const C = AUCTION_CFG.COL;
  const other = hit.row.str(C.CONTACT_ID);
  try {
    row.table.sheet
      .getRange(row.rowNumber, row.table.col(C.COMPANY) + 1)
      .setNote(`Possible duplicate of ${other} (${hit.row.str(C.COMPANY)}, row ${hit.row.rowNumber}): ${hit.why}. Keep both, or delete one row. Admin → Troubleshoot → Find possible duplicates lists all.`);
  } catch (e) {
    // note is a convenience; the log line below is the record
  }
  cfLog('contacts', 'POSSIBLE_DUPLICATE', `${row.str(C.CONTACT_ID)} may duplicate ${other}: ${hit.why}.`, row, { review: true });
}

/** Every pair of contacts sharing an email or a company name. */
function cfAllDuplicates(): Array<{ a: CfRow; b: CfRow; why: string }> {
  const C = AUCTION_CFG.COL;
  const crm = new CfTable(AUCTION_CFG.SHEETS.CRM);
  const seenEmail: { [e: string]: CfRow } = {};
  const seenCo: { [c: string]: CfRow } = {};
  const out: Array<{ a: CfRow; b: CfRow; why: string }> = [];
  crm.rows().forEach((r) => {
    if (!r.str(C.CONTACT_ID)) return;
    let hit = false;
    cfRowEmails(r).forEach((e) => {
      if (hit) return;
      if (seenEmail[e] && seenEmail[e] !== r) {
        out.push({ a: seenEmail[e], b: r, why: `same email ${e}` });
        hit = true;
      } else seenEmail[e] = r;
    });
    const co = cfNormalizeCompany(r.str(C.COMPANY));
    if (!hit && co && co.length > 2) {
      if (seenCo[co]) out.push({ a: seenCo[co], b: r, why: 'same company name' });
      else seenCo[co] = r;
    }
  });
  return out;
}

/** Admin → Troubleshoot → Find possible duplicates: a list with links to both rows. */
function menuFindDuplicates(): void {
  const C = AUCTION_CFG.COL;
  const pairs = cfAllDuplicates();
  const sh = cfSheet(AUCTION_CFG.SHEETS.CRM)!;
  const gid = sh.getSheetId();
  const esc = (s: string) => s.replace(/[&<>"]/g, (ch) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' } as any)[ch]);
  const link = (r: CfRow) =>
    `<a target="_top" href="#gid=${gid}&range=A${r.rowNumber}" onclick="google.script.host.close()">${esc(r.str(C.CONTACT_ID))}</a> ${esc(r.str(C.COMPANY))}`;
  const rows = pairs.map((p) => `<tr><td>${link(p.a)}</td><td>${link(p.b)}</td><td>${esc(p.why)}</td></tr>`).join('');
  const html = pairs.length
    ? `<p style="font:13px Arial">${pairs.length} possible duplicate pair(s). Nothing was changed: keep both, or delete one row by hand.</p><table style="font:12px Arial;border-collapse:collapse" border="1" cellpadding="4"><tr><th>Contact</th><th>Possible duplicate</th><th>Why</th></tr>${rows}</table>`
    : '<p style="font:13px Arial">No possible duplicates found (same email or same company name).</p>';
  SpreadsheetApp.getUi().showModalDialog(HtmlService.createHtmlOutput(html).setWidth(720).setHeight(480), 'Possible duplicates');
}

// ---------------------------------------------------------------------------
// Segment filters (menu 3 queue and 4_Send_Batches)
// ---------------------------------------------------------------------------

type CfSegment = {
  stages?: string;
  goals?: string;
  categories?: string;
  excludeCategories?: string;
  owners?: string;
  /** Comma-separated years, or "any" = gave in any prior year. */
  priorYears?: string;
  /** Only contacts whose Date Added is within this many hours (blank/0 = any). */
  addedWithinHours?: number | string;
  /** An Audience label from Campaign_Lists; its Matches (CRM) filter applies (campaigns.ts). */
  audience?: string;
};

function cfRowMatchesSegment(r: CfRow, seg: CfSegment): boolean {
  const C = AUCTION_CFG.COL;
  const L = (s?: string) => cfList(s || '');
  const stages = L(seg.stages);
  const goals = L(seg.goals);
  const cats = L(seg.categories);
  const notCats = L(seg.excludeCategories);
  const owners = L(seg.owners);
  const years = L(seg.priorYears);
  const cat = r.str(C.CATEGORY).toLowerCase();
  const hours = Number(seg.addedWithinHours || 0);
  if (hours > 0) {
    const added = cfAsDate(r.get(C.DATE_ADDED));
    if (!added || Date.now() - added.getTime() > hours * 3600 * 1000) return false;
  }
  if (stages.length && stages.indexOf(r.str(C.STAGE).toLowerCase()) === -1) return false;
  if (seg.audience && !cfAudienceMatches(r, cfListMatches('Audience', seg.audience))) return false;
  if (goals.length && goals.indexOf(r.str(C.ASK).toLowerCase()) === -1) return false;
  // "(no category)" in the list matches contacts with a blank Category.
  if (cats.length && cats.indexOf(cat) === -1 && !(cat === '' && cats.indexOf('(no category)') !== -1)) return false;
  if (notCats.length && notCats.indexOf(cat) !== -1) return false;
  if (owners.length) {
    const mine = cfList(r.str(C.OWNER).replace(/[\/&]/g, ','));
    if (!mine.some((o) => owners.indexOf(o) !== -1)) return false;
  }
  if (years.length) {
    const had = cfList(r.str(C.PRIOR_YEARS));
    if (years.indexOf('any') !== -1) {
      if (!had.length) return false;
    } else if (!had.some((y) => years.indexOf(y) !== -1)) return false;
  }
  return true;
}

// ---------------------------------------------------------------------------
// On Hold stage: dropdown value and color
// ---------------------------------------------------------------------------

/** Adds "On Hold" to the Outreach Stage dropdown list and gives it a gray stage color. */
function cfEnsureOnHoldStage(): string {
  const C = AUCTION_CFG.COL;
  const crm = new CfTable(AUCTION_CFG.SHEETS.CRM);
  if (!crm.has(C.STAGE)) return 'no Outreach Stage column';
  const sh = crm.sheet;
  const stageCol = crm.col(C.STAGE) + 1;
  const cell = sh.getRange(crm.dataRow, stageCol);
  const rule = cell.getDataValidation();
  let how = '';
  if (rule && rule.getCriteriaType() === SpreadsheetApp.DataValidationCriteria.VALUE_IN_RANGE) {
    // List comes from a range (8_Rules_Config Dropdown_Stage): add the value under the last one.
    const src = rule.getCriteriaValues()[0] as GoogleAppsScript.Spreadsheet.Range;
    const vals = src.getValues().map((v) => String(v[0]).trim());
    if (vals.indexOf(AUCTION_CFG.STAGE.ON_HOLD) === -1) {
      const lastFilled = vals.reduce((acc, v, i) => (v ? i : acc), -1);
      if (lastFilled + 1 < vals.length) {
        src.getCell(lastFilled + 2, 1).setValue(AUCTION_CFG.STAGE.ON_HOLD);
      } else {
        // Range is full: write below it and widen every Outreach Stage dropdown to include it.
        const srcSheet = src.getSheet();
        srcSheet.getRange(src.getRow() + src.getNumRows(), src.getColumn()).setValue(AUCTION_CFG.STAGE.ON_HOLD);
        const wider = srcSheet.getRange(src.getRow(), src.getColumn(), src.getNumRows() + 1, 1);
        const n = sh.getMaxRows() - crm.headerRow;
        sh.getRange(crm.dataRow, stageCol, n, 1).setDataValidation(rule.copy().requireValueInRange(wider, true).build());
      }
      how = 'added to the Dropdown_Stage list';
    } else how = 'already in the dropdown';
  } else if (rule && rule.getCriteriaType() === SpreadsheetApp.DataValidationCriteria.VALUE_IN_LIST) {
    const list = (rule.getCriteriaValues()[0] as string[]).slice();
    if (list.indexOf(AUCTION_CFG.STAGE.ON_HOLD) === -1) {
      list.push(AUCTION_CFG.STAGE.ON_HOLD);
      const n = sh.getMaxRows() - crm.headerRow;
      sh.getRange(crm.dataRow, stageCol, n, 1).setDataValidation(rule.copy().requireValueInList(list, true).build());
      how = 'added to the dropdown';
    } else how = 'already in the dropdown';
  } else how = 'no dropdown found on Outreach Stage; type On Hold by hand';

  // Stage color: light gray fill, dark gray text (matches "parked").
  const rules = sh.getConditionalFormatRules();
  const has = rules.some((r) => {
    const b = r.getBooleanCondition();
    return !!b && b.getCriteriaType() === SpreadsheetApp.BooleanCriteria.TEXT_EQUAL_TO && String(b.getCriteriaValues()[0]) === AUCTION_CFG.STAGE.ON_HOLD;
  });
  if (!has) {
    const n = sh.getMaxRows() - crm.headerRow;
    rules.push(
      SpreadsheetApp.newConditionalFormatRule()
        .whenTextEqualTo(AUCTION_CFG.STAGE.ON_HOLD)
        .setBackground('#E8EAED')
        .setFontColor('#5F6368')
        .setRanges([sh.getRange(crm.dataRow, stageCol, n, 1)])
        .build(),
    );
    sh.setConditionalFormatRules(rules);
  }
  cfLog('contacts', 'ON_HOLD_STAGE', `On Hold: ${how}${has ? '' : '; color added'}.`);
  return how;
}

// ---------------------------------------------------------------------------
// Admin → Setup → Apply sheet updates
// ---------------------------------------------------------------------------

/** Every one-time sheet change a code update needs. Safe to run again. */
function cfApplySheetUpdates(): string[] {
  const done: string[] = [];
  const step = (label: string, fn: () => unknown) => {
    try {
      const r = fn();
      done.push(`${label}: ${r === true ? 'added' : r === false ? 'already there' : r}`);
    } catch (e) {
      done.push(`${label}: failed (${e})`);
      cfLog('contacts', 'ERROR', `Apply sheet updates, ${label}: ${e}`, undefined, { review: true });
    }
    cfResetHeaderRowCache();
  };
  step('Tab banners', () => `${cfEnsureBanners()} added`);
  step('Date Added column', () => cfEnsureDateAddedColumn());
  step('Date Added backfill', () => `${cfBackfillDateAdded()} filled from the log`);
  step('On Hold stage', () => cfEnsureOnHoldStage());
  step('Template Class / Trigger / Delivery', () => {
    cfEnsureRegistryColumns();
    return 'checked';
  });
  step('Approval columns removed (only Admins use the sheet)', () => cfRemoveApprovalColumns());
  step('Name review banner', () => cfEnsureNameReviewHelp());
  step('Email Opt Out merged into Email Status', () => cfMergeOptOutIntoStatus());
  step('Year-free headers, templates and rules', () => cfRemoveYearReferences());
  step('Contact History column', () => cfEnsureContactHistoryColumn());
  step('Item Name column (from OneCause)', () => (cfEnsureItemNameColumn() ? 'added before Lot URL' : 'already there'));
  step('Template IDs (em1-/emb-) and names', () => cfAssignTemplateIds());
  step('Campaign lists', () => {
    cfCampaignListsSheet();
    cfCampaignsSheet();
    return 'ready';
  });
  step('Bulk send Audience and Campaign_ID columns', () => cfEnsureBatchColumns());
  step('Notes columns consolidated into Contact History', () => cfConsolidateNoteColumns());
  step('Prospect Source cleanup', () => cfNormalizeProspectSources());
  step('Owner for contacts from OneCause', () => cfBackfillOneCauseOwners());
  step('Prospect Source dropdown', () => {
    cfRenameProspectSourceChoice();
    return cfEnsureProspectSourceDropdown();
  });
  return done;
}

function menuApplySheetUpdates(): void {
  const done = cfApplySheetUpdates();
  SpreadsheetApp.getUi().alert('Sheet updates', done.join('\n'), SpreadsheetApp.getUi().ButtonSet.OK);
}

/**
 * Dec 14: only Admins have access, so bulk sends need no approval. Deletes the old
 * Bulk_Approved (3_Templates_and_Tests) and Admin_Approved (4_Send_Batches) columns and the
 * "Carryforward: …" range protections that guarded them. Safe to run again.
 */
function cfRemoveApprovalColumns(): string {
  const done: string[] = [];
  const drop = (tab: string, header: string) => {
    const sh = cfSheet(tab);
    if (!sh) return;
    const H = cfHeaderRow(sh);
    const i = sh.getRange(H, 1, 1, Math.max(sh.getLastColumn(), 1)).getValues()[0].map((h) => String(h).trim()).indexOf(header);
    if (i === -1) return;
    sh.deleteColumn(i + 1);
    done.push(`${header} deleted`);
  };
  cfSpreadsheet()
    .getSheets()
    .forEach((sh) =>
      sh
        .getProtections(SpreadsheetApp.ProtectionType.RANGE)
        .filter((p) => /^Carryforward: /.test(p.getDescription()))
        .forEach((p) => {
          p.remove();
          done.push('protection removed');
        }),
    );
  drop(AUCTION_CFG.SHEETS.TEMPLATES, 'Bulk_Approved');
  drop(CF_BATCH_SHEET, 'Admin_Approved');
  cfResetHeaderRowCache();
  return done.length ? done.join(', ') : 'nothing to remove';
}

// ---------------------------------------------------------------------------
// Merging contacts that share an email (Dec 15). Rules approved by the project owner:
//  - Trigger: the same email (primary or secondary). Same company alone stays a flag.
//  - Survivor: the oldest contact (earliest Date Added, else lowest Contact_ID). The other row
//    is removed; its Contact_ID is noted on the survivor and references are re-pointed.
//  - Most current: the most recently added (Date Added) or touched (Last Touch Date) record's
//    non-blank values win; blanks never erase.
//  - Exceptions: Stage = furthest along; Email Status = a blocking value always wins;
//    Touch Count = higher; Last Touch Date = later; notes and Prior Years combined.
//  - Undo: the removed row's full contents are logged (MERGED, Review = Yes).
// ---------------------------------------------------------------------------

const CF_STAGE_RANK: string[] = ['', 'New', 'On Hold', 'Queued', 'Draft Ready', 'Sent (Awaiting Reply)', 'In Conversation', 'Max Touches Reached', 'Declined', 'Committed', 'In OneCause'];

function cfContactNumber(id: string): number {
  const m = String(id).match(/(\d+)$/);
  return m ? parseInt(m[1], 10) : 1e9;
}

/** Recency of a contact row: later Date Added, else later Last Touch Date, else higher Contact_ID. */
function cfRowRecency(r: CfRow): number {
  const C = AUCTION_CFG.COL;
  const added = cfAsDate(r.get(C.DATE_ADDED));
  const touched = cfAsDate(r.get(C.LAST_CONTACT));
  return Math.max(added ? added.getTime() : 0, touched ? touched.getTime() : 0) || cfContactNumber(r.str(C.CONTACT_ID));
}

/** Merges every other row sharing an email with `row` into the oldest one. Returns the surviving Contact_ID. */
function cfMergeByEmail(contactId: string, module: string): string {
  const C = AUCTION_CFG.COL;
  let survivorId = contactId;
  for (let guard = 0; guard < 10; guard++) {
    const crm = new CfTable(AUCTION_CFG.SHEETS.CRM);
    const rows = crm.rows();
    const me = rows.filter((r) => r.str(C.CONTACT_ID).toUpperCase() === survivorId.toUpperCase())[0];
    if (!me) return survivorId;
    const mine = cfRowEmails(me);
    if (!mine.length) return survivorId;
    const other = rows.filter((r) => r !== me && r.str(C.CONTACT_ID) && cfRowEmails(r).some((e) => mine.indexOf(e) !== -1))[0];
    if (!other) return survivorId;
    const pair = [me, other];
    const addedAt = (r: CfRow) => {
      const d = cfAsDate(r.get(C.DATE_ADDED));
      return d ? d.getTime() : 0;
    };
    pair.sort((a, b) => (addedAt(a) || 9e15) - (addedAt(b) || 9e15) || cfContactNumber(a.str(C.CONTACT_ID)) - cfContactNumber(b.str(C.CONTACT_ID)));
    const keep = pair[0];
    const drop = pair[1];
    cfMergeRows(crm, keep, drop, module);
    survivorId = keep.str(C.CONTACT_ID);
  }
  return survivorId;
}

function cfMergeRows(crm: CfTable, keep: CfRow, drop: CfRow, module: string): void {
  const C = AUCTION_CFG.COL;
  const sh = crm.sheet;
  const newer = cfRowRecency(drop) >= cfRowRecency(keep) ? drop : keep;
  const older = newer === keep ? drop : keep;
  const keepFormulas = sh.getRange(keep.rowNumber, 1, 1, crm.headers.length).getFormulas()[0];
  const fixed: string[] = [C.CONTACT_ID, C.DATE_ADDED, C.DRAFT_LINK];
  const changed: string[] = [];
  const put = (h: string, v: CfCell) => {
    if (!crm.has(h)) return;
    const cur = keep.get(h);
    if (String(cur === null ? '' : cur) === String(v === null ? '' : v)) return;
    keep.set(h, v);
    changed.push(h);
  };
  const blank = (v: CfCell) => v === null || v === undefined || String(v).trim() === '';

  crm.headers.forEach((h, i) => {
    if (!h || keepFormulas[i] || fixed.indexOf(h) !== -1) return;
    const canon = Object.keys(C).map((k) => (C as any)[k] as string).filter((c) => crm.has(c) && crm.col(c) === i)[0] || h;
    const a = older.get(canon);
    const b = newer.get(canon);
    if (canon === C.STAGE) {
      const ra = CF_STAGE_RANK.indexOf(String(a || '')), rb = CF_STAGE_RANK.indexOf(String(b || ''));
      put(canon, rb >= ra ? b : a);
    } else if (canon === C.EMAIL_STATUS) {
      const blocked = [a, b].map((x) => String(x || '')).filter((x) => cfEmailBlocked(x));
      put(canon, blocked.length ? (cfEmailBlocked(String(b || '')) ? b : a) : !blank(b) ? b : a);
    } else if (canon === C.TOUCH_COUNT) {
      put(canon, Math.max(Number(a) || 0, Number(b) || 0));
    } else if (canon === C.LAST_CONTACT) {
      const da = cfAsDate(a), db = cfAsDate(b);
      put(canon, da && db ? (db > da ? b : a) : db ? b : a);
    } else if (canon === C.AI_SUMMARY || canon === C.HISTORIC_NOTES || canon === C.CONTACT_HISTORY) {
      const parts = [a, b].map((x) => String(x || '').trim()).filter((x, j, all) => x && all.indexOf(x) === j);
      put(canon, parts.join('\n'));
    } else if (canon === C.PRIOR_YEARS) {
      const years = cfList(`${a || ''},${b || ''}`).filter((y, j, all) => all.indexOf(y) === j).sort();
      put(canon, years.join(', '));
    } else if (canon === C.SECONDARY_EMAIL) {
      // Keep the other row's address if it differs from the surviving primary.
      const prim = cfNormalizeEmail(String(newer.get(C.PRIMARY_EMAIL) || older.get(C.PRIMARY_EMAIL) || ''));
      const extra = [b, a, older.get(C.PRIMARY_EMAIL), newer.get(C.PRIMARY_EMAIL)].map((x) => cfNormalizeEmail(String(x || ''))).filter((x) => x && x !== prim)[0];
      put(canon, extra || (blank(b) ? a : b));
    } else {
      put(canon, blank(b) ? a : b);
    }
  });
  // An unsent draft on the removed row stays reachable from the survivor when it has none.
  if (crm.has(C.DRAFT_LINK) && !keep.str(C.DRAFT_LINK) && drop.str(C.DRAFT_LINK)) put(C.DRAFT_LINK, drop.get(C.DRAFT_LINK));

  const keepId = keep.str(C.CONTACT_ID);
  const dropId = drop.str(C.CONTACT_ID);
  const record: { [h: string]: CfCell } = drop.toRecord();
  try {
    const cell = sh.getRange(keep.rowNumber, crm.col(C.COMPANY) + 1);
    const stamp = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'MMM d, yyyy');
    const note = `${stamp}: merged ${dropId} into this contact (same email).`;
    cell.setNote(cell.getNote() ? `${cell.getNote()}\n${note}` : note);
  } catch (e) {
    // the log keeps the record
  }
  cfRepointContactId(dropId, keepId);
  sh.deleteRow(drop.rowNumber);
  cfLog(module, 'MERGED', `${dropId} merged into ${keepId} (same email). Changed on ${keepId}: ${changed.join(', ') || 'nothing'}. Removed row: ${JSON.stringify(record)}`.slice(0, 5000), keep, { review: true });
}

/** Points gift tracker, bulk-send and name-review references from one Contact_ID to another. */
function cfRepointContactId(fromId: string, toId: string): void {
  const up = fromId.toUpperCase();
  [AUCTION_CFG.SHEETS.ONECAUSE_SYNC, CF_NAME.REVIEW_SHEET].forEach((tab) => {
    if (!cfSheet(tab)) return;
    const t = new CfTable(tab);
    if (!t.has('Contact_ID')) return;
    t.rows().forEach((r) => {
      if (r.str('Contact_ID').toUpperCase() === up) r.set('Contact_ID', toId);
    });
  });
  if (cfSheet(CF_BATCH_SHEET)) {
    const b = new CfTable(CF_BATCH_SHEET);
    if (b.has(CF_BATCH_COL.IDS)) {
      b.rows().forEach((r) => {
        const ids = r.str(CF_BATCH_COL.IDS);
        if (!ids) return;
        const next = ids.split(',').map((x) => (x.trim().toUpperCase() === up ? toId : x)).filter((x, i, all) => all.indexOf(x) === i).join(',');
        if (next !== ids) r.set(CF_BATCH_COL.IDS, next);
      });
    }
  }
}

/** Admin → Troubleshoot → Merge contacts with the same email (preview first). */
function menuMergeDuplicateEmails(): void {
  const C = AUCTION_CFG.COL;
  const ui = SpreadsheetApp.getUi();
  const pairs = cfAllDuplicates().filter((p) => /^same email/.test(p.why));
  if (!pairs.length) {
    ui.alert('No contacts share an email.');
    return;
  }
  const list = pairs.slice(0, 25).map((p) => `${p.a.str(C.CONTACT_ID)} ${p.a.str(C.COMPANY)}  +  ${p.b.str(C.CONTACT_ID)} ${p.b.str(C.COMPANY)}  (${p.why})`).join('\n');
  const ok = ui.alert(
    'Merge contacts with the same email?',
    `${pairs.length} pair(s):\n${list}${pairs.length > 25 ? '\n…' : ''}\n\nThe oldest contact is kept; the newest non-blank details win; Stage, Email Status, touches and notes follow the merge rules. Each removed row is saved in 6_Agent_Log.`,
    ui.ButtonSet.YES_NO,
  );
  if (ok !== ui.Button.YES) return;
  let n = 0;
  cfWithLock('contacts', () => {
    pairs.forEach((p) => {
      const before = new CfTable(AUCTION_CFG.SHEETS.CRM).rows().length;
      cfMergeByEmail(p.b.str(C.CONTACT_ID), 'contacts');
      n += before - new CfTable(AUCTION_CFG.SHEETS.CRM).rows().length;
    });
  });
  cfToast(`Merged ${n} contact(s). Details are in 6_Agent_Log (MERGED).`);
}

// ---------------------------------------------------------------------------
// Dec 15: the sheet works past 2027. Renames year-stamped headers, swaps the auction year in
// email templates for {{Auction_Year}} (AUCTION_YEAR in 8_Rules_Config) and fixes rule notes.
// Safe to run again. Code reads both the old and new headers (CF_HEADER_ALIASES).
// ---------------------------------------------------------------------------
const CF_YEAR_HEADER_RENAMES: Array<[string, string]> = [
  ['2027 Legacy Owner', 'Owner'],
  ['2027 Stage', 'Outreach Stage'],
  ['2026_Auction_Stats', 'Last Auction Stats'],
  ['2026 Auction Stats', 'Last Auction Stats'],
  ['2027 Product LP URL', 'Lot URL'],
  ['2027 Bid Activity', 'Bid Activity'],
];

const CF_YEAR_HEADER_NOTES: { [h: string]: string } = {
  Owner: 'Volunteer(s) who own this contact this season. Pick from the list (OWNER_EMAIL_<Name> rows in 8_Rules_Config).',
  'Outreach Stage': 'Where this contact is in the current season: New → Queued → Draft Ready → Sent (Awaiting Reply) → In Conversation → Committed → In OneCause; or On Hold, Declined, Max Touches Reached.',
  'Last Auction Stats': 'How their item did at the last auction (e.g. $425 sold | 12 bids). Fills {{Prior_Auction_Stats}}.',
  'Lot URL': 'Link to their listing in the current OneCause auction. Fills {{Live_Lot_URL}}.',
  'Bid Activity': 'Bids on their listing in the current auction (e.g. 9 bids | high $310). Fills {{Live_Momentum}}.',
};

function cfRemoveYearReferences(): string {
  const out: string[] = [];
  // 1. CRM headers.
  const crm = cfSheet(AUCTION_CFG.SHEETS.CRM);
  if (crm) {
    const hr = cfHeaderRow(crm);
    const width = crm.getLastColumn();
    const headers = crm.getRange(hr, 1, 1, width).getValues()[0].map((h) => String(h).trim());
    let n = 0;
    CF_YEAR_HEADER_RENAMES.forEach(([from, to]) => {
      const i = headers.indexOf(from);
      if (i === -1 || headers.indexOf(to) !== -1) return;
      const cell = crm.getRange(hr, i + 1);
      cell.setValue(to);
      if (CF_YEAR_HEADER_NOTES[to]) cell.setNote(CF_YEAR_HEADER_NOTES[to]);
      headers[i] = to;
      n++;
    });
    out.push(`${n} header(s) renamed`);
  }
  // 2. Templates: the current auction year becomes {{Auction_Year}}.
  const year = cfAuctionYear();
  const tpl = cfSheet(AUCTION_CFG.SHEETS.TEMPLATES);
  if (tpl) {
    const t = new CfTable(AUCTION_CFG.SHEETS.TEMPLATES);
    let n = 0;
    t.rows().forEach((r) => {
      ['Subject_Template', 'Body_Template'].forEach((h) => {
        if (!t.has(h)) return;
        const v = r.str(h);
        const next = v.replace(new RegExp(`\\b${year}\\b`, 'g'), '{{Auction_Year}}');
        if (next !== v) {
          r.set(h, next);
          n++;
        }
      });
    });
    out.push(`${n} template cell(s) now use {{Auction_Year}}`);
  }
  // 3. Rule notes that named a year.
  const rules = cfSheet(AUCTION_CFG.SHEETS.RULES);
  if (rules) {
    const fixes: Array<[RegExp, string]> = [
      [/for the 20\d\d auction/g, 'for the current auction'],
      [/2027 Legacy Owner/g, 'Owner'],
      [/2027 Stage/g, 'Outreach Stage'],
    ];
    let n = 0;
    rules.getRange(1, 1, Math.max(1, rules.getLastRow()), Math.max(4, rules.getLastColumn())).getValues().forEach((row, i) => {
      const d = String(row[3] || '');
      let next = d;
      fixes.forEach(([re, to]) => (next = next.replace(re, to)));
      if (next !== d) {
        rules.getRange(i + 1, 4).setValue(next);
        n++;
      }
    });
    out.push(`${n} rule note(s) updated`);
  }
  cfLog('contacts', 'YEAR_REFERENCES_REMOVED', out.join('; '));
  return out.join('; ');
}

// ---------------------------------------------------------------------------
// Prospect Source (Dec 15): standard values in a dropdown that only warns, so free text is
// still allowed. One-time cleanup maps the old values; links and volunteer names move to a
// note on the cell. Safe to run again: already-clean values are left alone.
// ---------------------------------------------------------------------------
/** Dec 16: "OneCause business" → "OneCause prospect" in the PROSPECT_SOURCES rule, once. */
function cfRenameProspectSourceChoice(): void {
  const raw = cfRuleValue('PROSPECT_SOURCES');
  if (raw && /onecause business/i.test(raw)) cfSetRule('PROSPECT_SOURCES', raw.replace(/onecause business/gi, CF_SOURCE.OC_BUSINESS), String(CF_RULE_DEFAULTS.filter((r) => r[0] === 'PROSPECT_SOURCES')[0][2]));
}

function cfProspectSourceChoices(): string[] {
  const raw = String(cfRules().raw['PROSPECT_SOURCES'] ?? '').trim();
  const fallback = String(CF_RULE_DEFAULTS.filter((r) => r[0] === 'PROSPECT_SOURCES')[0][1]);
  return (raw || fallback).split(/\s*,\s*/).map((x) => x.trim()).filter(Boolean);
}

/** Maps one old value to [new value, note to add] or null if it's already fine. */
function cfMapProspectSource(v: string): [string, string] | null {
  const t = v.trim();
  if (!t) return null;
  let m: RegExpMatchArray | null;
  if (/^20\d\d[-–]\d\d historic donor$/i.test(t)) return [CF_SOURCE.PAST_DONOR, ''];
  if (/^20\d\d[-–]\d\d historic prospect$/i.test(t)) return [CF_SOURCE.PAST_PROSPECT, ''];
  if ((m = t.match(/^new prospect\s*\((.*)\)\s*$/i))) {
    const detail = m[1].trim();
    return ['ChatGPT', detail && !/^20\d\d list$/i.test(detail) ? `Found at: ${detail}` : ''];
  }
  if ((m = t.match(/^volunteer:\s*(.*)$/i))) return [CF_SOURCE.VOLUNTEER, m[1].trim() ? `Referred by ${m[1].trim()}.` : ''];
  if (/^onecause( \(business\)| business)$/i.test(t)) return [CF_SOURCE.OC_BUSINESS, ''];
  if (/^onecause$/i.test(t)) return [CF_SOURCE.OC_DONOR, ''];
  if (/^alumni$/i.test(t)) return [CF_SOURCE.ALUMNI, ''];
  // Same as a standard choice apart from case or spaces → the standard spelling.
  const std = cfProspectSourceChoices().filter((c) => c.toLowerCase() === t.toLowerCase())[0];
  if (std && std !== v) return [std, ''];
  return null;
}

function cfNormalizeProspectSources(): string {
  const crm = new CfTable(AUCTION_CFG.SHEETS.CRM);
  const C = AUCTION_CFG.COL;
  if (!crm.has(C.PROSPECT_SOURCE)) return 'no Prospect Source column';
  const rows = crm.rows();
  if (!rows.length) return '0 changed';
  const first = rows[0].rowNumber;
  const last = rows[rows.length - 1].rowNumber;
  const range = crm.sheet.getRange(first, crm.col(C.PROSPECT_SOURCE) + 1, last - first + 1, 1);
  const values = range.getValues();
  const notes = range.getNotes();
  const counts: { [to: string]: number } = {};
  let n = 0;
  const idByRow: { [n: number]: string } = {};
  rows.forEach((r) => (idByRow[r.rowNumber] = r.str(C.CONTACT_ID)));
  values.forEach((v, i) => {
    const id = idByRow[first + i] || '';
    if (/^TEST-/i.test(id)) return; // test rows keep their test notes
    const mapped = cfMapProspectSource(String(v[0] ?? ''));
    if (!mapped) return;
    v[0] = mapped[0];
    if (mapped[1] && String(notes[i][0] || '').indexOf(mapped[1]) === -1) notes[i][0] = notes[i][0] ? `${notes[i][0]}\n${mapped[1]}` : mapped[1];
    counts[mapped[0]] = (counts[mapped[0]] || 0) + 1;
    n++;
  });
  if (!n) return '0 changed';
  range.setValues(values);
  range.setNotes(notes);
  const summary = Object.keys(counts).map((k) => `${counts[k]} → ${k}`).join(', ');
  cfLog('contacts', 'PROSPECT_SOURCE_NORMALIZED', `${n} contact(s): ${summary}. Links and volunteer names moved to a note on the cell.`);
  return `${n} changed (${summary})`;
}

function cfEnsureProspectSourceDropdown(): string {
  const crm = new CfTable(AUCTION_CFG.SHEETS.CRM);
  const C = AUCTION_CFG.COL;
  if (!crm.has(C.PROSPECT_SOURCE)) return 'no Prospect Source column';
  const choices = cfProspectSourceChoices();
  const col = crm.col(C.PROSPECT_SOURCE) + 1;
  const n = Math.max(crm.sheet.getMaxRows() - crm.headerRow, 1);
  const rule = SpreadsheetApp.newDataValidation().requireValueInList(choices, true).setAllowInvalid(true).build();
  crm.sheet.getRange(crm.dataRow, col, n, 1).setDataValidation(rule);
  crm.sheet
    .getRange(crm.headerRow, col)
    .setNote(
      `How we found this contact. Pick one (${choices.join(', ')}) or type your own, e.g. ChatGPT; a typed value shows a small warning but is kept. A note on the cell may hold details (where they were found, who referred them). Choices are in PROSPECT_SOURCES in 8_Rules_Config.`,
    );
  return `${choices.length} choices`;
}

/** Dec 16: contacts added from OneCause before ONECAUSE_DEFAULT_OWNER existed get that owner. */
function cfBackfillOneCauseOwners(): string {
  const C = AUCTION_CFG.COL;
  const crm = new CfTable(AUCTION_CFG.SHEETS.CRM);
  if (!crm.has(C.OWNER) || !crm.has(C.PROSPECT_SOURCE)) return 'columns missing';
  const owner = cfRuleValue('ONECAUSE_DEFAULT_OWNER') || 'General Admin';
  let n = 0;
  crm.rows().forEach((r) => {
    if (!/^onecause (donor|prospect)$/i.test(r.str(C.PROSPECT_SOURCE))) return;
    if (r.str(C.OWNER) && r.str(C.OWNER).toLowerCase() !== 'unassigned') return;
    r.set(C.OWNER, owner);
    n++;
  });
  if (n) cfLog('contacts', 'ONECAUSE_OWNER_SET', `${n} contact(s) added from OneCause had no Owner; set to ${owner}.`);
  return `${n} set to ${owner}`;
}
