/**
 * templates.ts — 3_Templates_and_Tests: Ask | A_B Variant | Touch_Number | Subject | Body
 *
 * Touch_Number is 1, 2, 3, 4 or ALL. The touch being drafted is Touch Count + 1.
 * Pick order for touch N (Ask always has to match):
 *   1. Touch_Number N, same A_B Variant   2. Touch_Number N, blank variant
 *   3. ALL, same variant                   4. ALL, blank variant
 *   5. Touch_Number 1, same variant        6. Touch_Number 1, blank variant
 * A blank Touch_Number counts as 1.
 *
 * The first time the column is missing, it is added, existing templates are set to 1, and
 * follow-up copy for touches 2, 3 and 4 is seeded once per Ask (edit or delete it freely;
 * seeding never runs again once the column exists).
 */

type CfTemplate = {
  id: string;
  /** Descriptive name (Dec 16); id is the short em1-/emb- code. */
  name: string;
  /** Audience from Campaign_Lists the template is written for; blank = anyone. */
  segment: string;
  ask: string;
  variant: string;
  touch: string;
  subject: string;
  body: string;
  /** Message registry (blank on old sheets until cfEnsureRegistryColumns runs). */
  cls: string;
  trigger: string;
  delivery: string;
};

/** Message classes (spec: option B). Broadcast and Nurture batches get the unsubscribe footer. */
const CF_CLASS = { PERSONAL: 'Personal', NURTURE: 'Nurture', TRANSACTIONAL: 'Transactional', BROADCAST: 'Broadcast' } as const;
const CF_TRIGGERS = ['Queued', 'No reply', 'Committed', 'Listed', 'Sold/Paid', 'Manual batch'];

function cfLoadTemplates(): CfTemplate[] {
  cfEnsureTouchColumn();
  cfEnsureRegistryColumns();
  const t = new CfTable(AUCTION_CFG.SHEETS.TEMPLATES);
  const T = AUCTION_CFG.TEMPLATE_COL;
  return t
    .rows()
    .filter((r) => !t.has(T.ACTIVE) || r.str(T.ACTIVE).toUpperCase() !== 'FALSE')
    .map((r) => ({
      id: r.str(T.ID),
      name: t.has(T.NAME) ? r.str(T.NAME) : '',
      segment: t.has(T.SEGMENT) ? r.str(T.SEGMENT) : '',
      ask: r.str(T.ASK),
      variant: r.str(T.AB_VARIANT),
      touch: r.str(T.TOUCH_NUMBER).toUpperCase() || '1',
      subject: r.str(T.SUBJECT),
      body: r.str(T.BODY),
      cls: t.has(T.CLASS) ? r.str(T.CLASS) : '',
      trigger: t.has(T.TRIGGER) ? r.str(T.TRIGGER) : '',
      delivery: t.has(T.DELIVERY) ? r.str(T.DELIVERY) || 'Draft' : 'Draft',
    }))
    .filter((x) => x.ask && x.body);
}

/** The template's Audience filter, or '' when it is for anyone (blank or not a known Audience). */
function cfTemplateSegmentExpr(t: CfTemplate): string {
  if (!t.segment) return '';
  try {
    return cfListMatches('Audience', t.segment);
  } catch (e) {
    return '';
  }
}

/**
 * Template for a contact. Dec 16: a template written for an Audience (Segment, e.g. Past donors)
 * beats a general one when the contact is in it; then the A/B variant decides. A follow-up never
 * falls back to the first ask: with no template for that touch (or ALL) the contact is skipped.
 */
function cfPickTemplate(list: CfTemplate[], ask: string, variant: string, touch: number, row?: CfRow): CfTemplate | undefined {
  // "Both" uses the Item Donation templates, matching the sheet's Active_Template_Preview formula.
  const a = ask.toLowerCase() === 'both' && !list.some((t) => t.ask.toLowerCase() === 'both') ? 'item donation' : ask.toLowerCase();
  const v = variant.toLowerCase();
  const forAsk = list.filter((t) => t.ask.toLowerCase() === a);
  // A template whose Variant is blank or "ALL" fits any variant (used only if no exact match).
  const anyVariant = (t: CfTemplate) => !t.variant || t.variant.toUpperCase() === 'ALL';
  const segOf = (t: CfTemplate) => {
    const expr = cfTemplateSegmentExpr(t);
    if (!expr) return 'any';
    return row && cfAudienceMatches(row, expr) ? 'match' : 'no';
  };
  const usable = forAsk.filter((t) => segOf(t) !== 'no');
  for (const want of [String(touch), 'ALL']) {
    const atTouch = usable.filter((t) => t.touch === want);
    const specific = atTouch.filter((t) => segOf(t) === 'match');
    const general = atTouch.filter((t) => segOf(t) === 'any');
    const hit =
      specific.find((t) => t.variant.toLowerCase() === v) ||
      specific.find(anyVariant) ||
      general.find((t) => t.variant.toLowerCase() === v) ||
      general.find(anyVariant);
    if (hit) return hit;
  }
  return undefined;
}

/**
 * Column K (A_B Variant) holds either a variant (A, B) or a Template_ID to force that template.
 * A Template_ID is used as-is when its Touch_Number fits this touch; for other touches the same
 * variant's template for that touch is used, so follow-ups still advance. Returns the template
 * plus a note for the log, or an error when the forced template is for a different Ask.
 */
function cfResolveTemplate(
  list: CfTemplate[],
  ask: string,
  variantCell: string,
  touch: number,
  row?: CfRow,
): { tpl?: CfTemplate; note: string; error?: string } {
  const forced = cfFindTemplate(list, variantCell);
  if (!forced) return { tpl: cfPickTemplate(list, ask, variantCell, touch, row), note: '' };
  const rowAsk = ask.toLowerCase() === 'both' ? 'item donation' : ask.toLowerCase();
  if (forced.ask.toLowerCase() !== rowAsk) {
    return { note: '', error: `A_B Variant names ${forced.id} (an ${forced.ask} template) but this row's Ask is ${ask}. Change A_B Variant to A, B or a ${ask} template.` };
  }
  if (forced.touch === String(touch) || forced.touch === 'ALL') {
    return { tpl: forced, note: ` · forced by A_B Variant = ${forced.id}` };
  }
  const v = forced.variant.toUpperCase() === 'ALL' ? '' : forced.variant;
  return { tpl: cfPickTemplate(list, ask, v, touch, row), note: ` · ${forced.id} is for touch ${forced.touch}; used variant ${v || '(any)'} for touch ${touch}` };
}

/**
 * Replaces placeholders with CRM values. Accepts the CRM header ({{First Name}}) or the
 * template-tab style ({{First_Name}}), ignoring case. Two computed placeholders:
 *   {{Owner_Name}}         → Owner
 *   {{Auction_Year}}       → AUCTION_YEAR in 8_Rules_Config
 *   {{Prior_Contribution}} → e.g. "a Platinum contribution (2025, 2026)", else "your past support"
 * Unknown placeholders become blank.
 */
/** Merge tags whose names differ from the CRM header, or need a fallback when blank. */
const CF_MERGE_ALIASES: { [normTag: string]: { headers: string[]; fallback: string } } = {
  'first name': { headers: ['First Name', 'First_Name'], fallback: 'Friend' },
  'prior years': { headers: ['Prior Years Donated'], fallback: 'past years' },
  'ask type': { headers: ['Ask', 'Goal'], fallback: '' },
  'goal type': { headers: ['Goal', 'Ask'], fallback: '' },
  'prior auction stats': { headers: ['Last Auction Stats', '2026_Auction_Stats', '2026 Auction Stats'], fallback: 'strong community support' },
  'live lot url': { headers: ['Lot URL', '2027 Product LP URL', '2027_Lot_URL', '2027 Lot URL'], fallback: '' },
  'live momentum': { headers: ['Bid Activity', '2027 Bid Activity', '2027_Live_Momentum', '2027 Live Momentum'], fallback: '' },
};

function cfFillTemplate(text: string, rec: { [h: string]: CfCell }): string {
  const norm = (s: string) => s.toLowerCase().replace(/[_\s]+/g, ' ').trim();
  const byNorm: { [k: string]: CfCell } = {};
  Object.keys(rec).forEach((h) => (byNorm[norm(h)] = rec[h]));
  const str = (v: CfCell | undefined) =>
    v === null || v === undefined
      ? ''
      : v instanceof Date
        ? Utilities.formatDate(v, Session.getScriptTimeZone(), 'MMM d, yyyy')
        : String(v).trim();
  return text.replace(/\{\{\s*([^}]+?)\s*\}\}/g, (_m, name: string) => {
    const key = norm(name);
    if (key === 'auction year') return cfAuctionYear();
    if (key === 'owner name') {
      const owners = str(rec[AUCTION_CFG.COL.OWNER])
        .split(/\s*[,;\/&]\s*/)
        .filter((o) => o && CF_UNOWNED.indexOf(o.toLowerCase()) === -1);
      return owners.length ? owners.join(' & ') : 'The School Auction Team';
    }
    // Gemini spec tag names → live CRM headers, with a fallback when the cell is blank.
    const alias = CF_MERGE_ALIASES[key];
    if (alias) {
      const v = alias.headers.map((h) => str(byNorm[norm(h)])).filter(Boolean)[0];
      return v || alias.fallback;
    }
    if (key === 'prior contribution') {
      const raw = str(byNorm[norm(AUCTION_CFG.COL.HIGHEST_TIER)] ?? byNorm[norm('Highest Historic Tier_Value')]);
      const n = Number(raw.replace(/[$,\s]/g, ''));
      const tier = raw && !isNaN(n) && n > 0 ? '$' + Math.round(n).toLocaleString('en-US') : raw;
      const years = str(rec[AUCTION_CFG.COL.PRIOR_YEARS]);
      if (tier && years) return `a ${tier} contribution (${years})`;
      if (tier) return `a ${tier} contribution`;
      if (years) return `your ${years} contribution`;
      return 'your past support';
    }
    return str(name in rec ? rec[name] : byNorm[key]);
  });
}

/** Adds Touch_Number (and seeds follow-up copy) the first time it is missing. */
function cfEnsureTouchColumn(): void {
  const t = new CfTable(AUCTION_CFG.SHEETS.TEMPLATES);
  const T = AUCTION_CFG.TEMPLATE_COL;
  if (t.has(T.TOUCH_NUMBER)) return;

  const sheet = t.sheet;
  const col = sheet.getLastColumn() + 1;
  sheet.getRange(t.headerRow, col).setValue(T.TOUCH_NUMBER).setFontWeight('bold');
  const existing = t.rows();
  if (existing.length) {
    sheet.getRange(t.dataRow, col, existing.length, 1).setValues(existing.map(() => ['1']));
  }

  const withCol = new CfTable(AUCTION_CFG.SHEETS.TEMPLATES);
  const asks = existing.map((r) => r.str(T.ASK)).filter((a, i, all) => a && all.indexOf(a) === i);
  const seedAsks = asks.length ? asks : ['Item Donation', 'Sponsorship', 'Both'];
  let seeded = 0;
  seedAsks.forEach((ask) => {
    cfFollowUpCopy(ask).forEach((c) => {
      withCol.append({ [T.ASK]: ask, [T.AB_VARIANT]: '', [T.TOUCH_NUMBER]: c.touch, [T.SUBJECT]: c.subject, [T.BODY]: c.body }, false);
      seeded++;
    });
  });
  cfLog('templates', 'TOUCH_COLUMN_ADDED', `Added ${T.TOUCH_NUMBER}; set ${existing.length} existing templates to 1; seeded ${seeded} follow-up templates for: ${seedAsks.join(', ')}.`);
}

/** Seed copy for touches 2–4. Placeholders are CRM headers. */
function cfFollowUpCopy(ask: string): Array<{ touch: string; subject: string; body: string }> {
  const a = ask.toLowerCase();
  const what =
    a.indexOf('sponsor') !== -1
      ? 'sponsoring this year’s auction'
      : a === 'both'
        ? 'donating an item or experience, or sponsoring this year’s auction'
        : 'donating an item or experience to this year’s auction';
  const sign = 'Thank you,\nSchool PTA Auction Committee';
  return [
    {
      touch: '2',
      subject: 'Following up: School PTA Auction',
      body:
        `Hi {{First Name}},\n\n` +
        `Just bringing this back to the top of your inbox in case it got buried. We’d love to have {{Company Name}} be part of the school PTA auction by ${what}.\n\n` +
        `A quick reply with any questions is all it takes to get started. And if the timing isn’t right this year, just let us know and we won’t keep following up.\n\n` +
        sign,
    },
    {
      touch: '3',
      subject: 'school auction catalog closing soon',
      body:
        `Hi {{First Name}},\n\n` +
        `We’re getting close to our deadline for the school PTA auction catalog, and we wanted to check in once more before it closes. If {{Company Name}} would like to be included by ${what}, just reply here and we’ll take care of the details.\n\n` +
        `Every contribution goes straight to supporting our students.\n\n` +
        sign,
    },
    {
      touch: '4',
      subject: 'Last note before the school auction catalog closes',
      body:
        `Hi {{First Name}},\n\n` +
        `This is our last note before the school PTA auction catalog closes. If {{Company Name}} would still like to take part by ${what}, reply to this email and we’ll make sure you’re included.\n\n` +
        `Either way, thank you for considering it. We won’t follow up again this season.\n\n` +
        sign,
    },
  ];
}

/** Default Class and Trigger for an existing template, from its Touch_Number. */
function cfDefaultClass(touch: string): { cls: string; trigger: string } {
  const t = touch.toUpperCase();
  if (t === CF_JOURNEY.COMMITTED) return { cls: CF_CLASS.TRANSACTIONAL, trigger: 'Committed' };
  if (t === CF_JOURNEY.LISTED) return { cls: CF_CLASS.TRANSACTIONAL, trigger: 'Listed' };
  if (t === '1' || t === '') return { cls: CF_CLASS.PERSONAL, trigger: 'Queued' };
  return { cls: CF_CLASS.NURTURE, trigger: 'No reply' };
}

/**
 * Adds Class, Trigger, Delivery and Bulk_Approved to 3_Templates_and_Tests the first time they
 * are missing, fills defaults for existing templates (Delivery = Draft, not approved) and adds
 * dropdowns. Never changes values once the columns exist.
 */
function cfEnsureRegistryColumns(): void {
  const t = new CfTable(AUCTION_CFG.SHEETS.TEMPLATES);
  const T = AUCTION_CFG.TEMPLATE_COL;
  const want = [T.CLASS, T.TRIGGER, T.DELIVERY].filter((h) => !t.has(h));
  if (!want.length) return;
  const sheet = t.sheet;
  const start = sheet.getLastColumn() + 1;
  sheet.getRange(t.headerRow, start, 1, want.length).setValues([want]).setFontWeight('bold');
  const rows = t.rows();
  const n = Math.max(sheet.getMaxRows() - t.headerRow, 1);
  want.forEach((h, i) => {
    const col = start + i;
    const range = sheet.getRange(t.dataRow, col, n, 1);
    if (h === T.CLASS) range.setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(Object.keys(CF_CLASS).map((k) => (CF_CLASS as any)[k]), true).setAllowInvalid(false).build());
    if (h === T.TRIGGER) range.setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(CF_TRIGGERS, true).setAllowInvalid(true).build());
    if (h === T.DELIVERY) range.setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(['Draft', 'Send'], true).setAllowInvalid(false).build());
    if (rows.length) {
      const vals = rows.map((r) => {
        const d = cfDefaultClass(t.has(T.TOUCH_NUMBER) ? r.str(T.TOUCH_NUMBER) : '1');
        if (h === T.CLASS) return [d.cls];
        if (h === T.TRIGGER) return [d.trigger];
        return ['Draft'];
      });
      sheet.getRange(t.dataRow, col, rows.length, 1).setValues(vals);
    }
  });
  cfLog('templates', 'REGISTRY_COLUMNS_ADDED', `Added ${want.join(', ')}; existing templates set from Touch_Number (Delivery = Draft, not Bulk_Approved).`);
}

/** AUCTION_YEAR from 8_Rules_Config (e.g. "2027"); falls back to the default. */
function cfAuctionYear(): string {
  const raw = String(cfRules().raw['AUCTION_YEAR'] ?? '').trim();
  return /^\d{4}$/.test(raw) ? raw : String(CF_RULE_DEFAULTS.filter((r) => r[0] === 'AUCTION_YEAR')[0][1]);
}

// ---------------------------------------------------------------------------
// Template IDs (Dec 16). Template_ID is a short permanent code: em1-001 for templates used in
// 1:1 drafts, emb-001 for bulk sends (Trigger "Manual batch" or Class Broadcast), following the
// Medium codes in Campaign_Lists. The descriptive name lives in Name; Created and Last_Changed
// are stamped automatically. The CRM's Email Template column shows "Name (em1-001)".
// ---------------------------------------------------------------------------
const CF_TEMPLATE_ID_RE = /^em[1b]-\d{3,}$/i;

function cfTemplatePrefix(cls: string, trigger: string): string {
  return /manual batch/i.test(trigger) || /broadcast/i.test(cls) ? 'emb' : 'em1';
}

/** "Name (em1-001)", or the ID alone when there is no name. */
function cfTemplateLabel(t: { id: string; name: string }): string {
  return t.name ? `${t.name} (${t.id})` : t.id;
}

/** The template a cell refers to: "Name (em1-001)", "em1-001", or a name (old values). */
function cfFindTemplate(list: CfTemplate[], ref: string): CfTemplate | undefined {
  const raw = String(ref || '').trim();
  if (!raw || /^(a|b|all)$/i.test(raw)) return undefined;
  const inParens = (raw.match(/\(([a-z0-9]+-\d{3,})\)\s*$/i) || [])[1];
  const id = (inParens || raw).toLowerCase();
  return list.filter((t) => t.id && t.id.toLowerCase() === id)[0] || list.filter((t) => t.name && t.name.toLowerCase() === raw.toLowerCase())[0];
}

/** Next free ID for a prefix, given the IDs already used. */
function cfNextTemplateId(prefix: string, used: string[]): string {
  let max = 0;
  used.forEach((u) => {
    const m = String(u).match(new RegExp(`^${prefix}-(\\d+)$`, 'i'));
    if (m) max = Math.max(max, Number(m[1]));
  });
  return `${prefix}-${String(max + 1).padStart(3, '0')}`;
}

/** Adds Name (after Template_ID), Created and Last_Changed when missing. */
function cfEnsureTemplateIdColumns(): boolean {
  const T = AUCTION_CFG.TEMPLATE_COL;
  let t = new CfTable(AUCTION_CFG.SHEETS.TEMPLATES);
  let added = false;
  if (!t.has(T.NAME)) {
    const at = t.col(T.ID) + 1;
    t.sheet.insertColumnAfter(at);
    t.sheet.getRange(t.headerRow, at).copyTo(t.sheet.getRange(t.headerRow, at + 1), SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);
    t.sheet.getRange(t.headerRow, at + 1).setValue(T.NAME).setNote('Descriptive name of the template. Edit it freely: results and links follow the Template_ID, which never changes.');
    cfResetHeaderRowCache();
    added = true;
  }
  t = new CfTable(AUCTION_CFG.SHEETS.TEMPLATES);
  [T.CREATED, T.LAST_CHANGED].forEach((h) => {
    if (t.has(h)) return;
    const c = t.sheet.getLastColumn() + 1;
    t.sheet.getRange(t.headerRow, c).setValue(h).setFontWeight('bold').setNote(h === T.CREATED ? 'When the template was added (filled automatically).' : 'When Subject, Body or Name last changed (filled automatically).');
    added = true;
    cfResetHeaderRowCache();
    t = new CfTable(AUCTION_CFG.SHEETS.TEMPLATES);
  });
  try {
    t.sheet.getRange(t.headerRow, t.col(T.ID) + 1).setNote('Permanent short ID: em1-### = used in 1:1 drafts, emb-### = bulk sends (codes from Campaign_Lists). Assigned automatically; never edit it.');
  } catch (e) {
    // note is optional
  }
  return added;
}

/**
 * Gives every template a permanent em1-/emb- ID, moving the old ID (its descriptive name) to
 * Name, and updates everything that referred to the old name: Email Template cells in
 * 1_Master_CRM, Template_ID in 4_Send_Batches, and Origin in Campaigns. Safe to run again.
 */
function cfAssignTemplateIds(): string {
  cfEnsureTemplateIdColumns();
  const T = AUCTION_CFG.TEMPLATE_COL;
  const tab = new CfTable(AUCTION_CFG.SHEETS.TEMPLATES);
  const rows = tab.rows().filter((r) => r.str(T.ID) || r.str(T.SUBJECT) || r.str(T.BODY));
  const used = rows.map((r) => r.str(T.ID)).filter((x) => CF_TEMPLATE_ID_RE.test(x));
  const map: { [oldLower: string]: { id: string; name: string } } = {};
  const now = new Date();
  let assigned = 0;
  rows.forEach((r) => {
    const cur = r.str(T.ID);
    if (!CF_TEMPLATE_ID_RE.test(cur)) {
      const id = cfNextTemplateId(cfTemplatePrefix(r.str(T.CLASS), r.str(T.TRIGGER)), used);
      used.push(id);
      const name = r.str(T.NAME) || cur;
      if (!r.str(T.NAME) && cur) r.set(T.NAME, cur);
      r.set(T.ID, id);
      if (cur) map[cur.toLowerCase()] = { id, name };
      assigned++;
    }
    if (tab.has(T.CREATED) && !r.str(T.CREATED)) r.set(T.CREATED, now);
    if (tab.has(T.LAST_CHANGED) && !r.str(T.LAST_CHANGED)) r.set(T.LAST_CHANGED, now);
  });
  // Every template by ID, for relabeling CRM cells that already use an ID.
  const byId: { [idLower: string]: { id: string; name: string } } = {};
  new CfTable(AUCTION_CFG.SHEETS.TEMPLATES).rows().forEach((r) => {
    if (r.str(T.ID)) byId[r.str(T.ID).toLowerCase()] = { id: r.str(T.ID), name: r.str(T.NAME) };
  });
  const out: string[] = [`${assigned} template ID(s) assigned`];
  // 1_Master_CRM Email Template: old name or bare ID → "Name (ID)".
  const C = AUCTION_CFG.COL;
  const crm = new CfTable(AUCTION_CFG.SHEETS.CRM);
  if (crm.has(C.AB_VARIANT)) {
    const list = crm.rows();
    if (list.length) {
      const first = list[0].rowNumber;
      const range = crm.sheet.getRange(first, crm.col(C.AB_VARIANT) + 1, list[list.length - 1].rowNumber - first + 1, 1);
      const v = range.getValues();
      let n = 0;
      v.forEach((cell) => {
        const s = String(cell[0] || '').trim();
        if (!s || /^(a|b|all)$/i.test(s) || /\([a-z0-9]+-\d{3,}\)\s*$/i.test(s)) return;
        const hit = map[s.toLowerCase()] || byId[s.toLowerCase()];
        if (hit) {
          cell[0] = cfTemplateLabel(hit);
          n++;
        }
      });
      if (n) range.setValues(v);
      out.push(`${n} Email Template cell(s) relabeled`);
    }
  }
  // 4_Send_Batches Template_ID: old name → ID.
  if (cfSheet(CF_BATCH_SHEET)) {
    const b = new CfTable(CF_BATCH_SHEET);
    let n = 0;
    if (b.has(CF_BATCH_COL.TEMPLATE)) {
      b.rows().forEach((r) => {
        const hit = map[r.str(CF_BATCH_COL.TEMPLATE).toLowerCase()];
        if (hit) {
          r.set(CF_BATCH_COL.TEMPLATE, hit.id);
          n++;
        }
      });
    }
    out.push(`${n} bulk send(s) updated`);
  }
  // Campaigns Origin "Template: <old name>" → "Template: <ID>".
  const camp = cfSheet(CF_CAMPAIGNS_TAB);
  if (camp && camp.getLastRow() >= 2) {
    const H = camp.getRange(1, 1, 1, camp.getLastColumn()).getValues()[0].map(String);
    const oc = H.indexOf('Origin') + 1;
    if (oc > 0) {
      const r = camp.getRange(2, oc, camp.getLastRow() - 1, 1);
      const v = r.getValues();
      let n = 0;
      v.forEach((cell) => {
        const m = String(cell[0]).match(/^Template: (.+)$/);
        const hit = m ? map[m[1].trim().toLowerCase()] : null;
        if (hit) {
          cell[0] = `Template: ${hit.id}`;
          n++;
        }
      });
      if (n) r.setValues(v);
      out.push(`${n} campaign(s) relinked`);
      CF_TEMPLATE_CAMPAIGN_CACHE = null;
    }
  }
  try {
    cfRefreshTemplateDropdown();
  } catch (e) {
    out.push(`dropdown not refreshed (${e})`);
  }
  if (assigned) cfLog('templates', 'TEMPLATE_IDS_ASSIGNED', `${out.join('; ')}. ${Object.keys(map).map((k) => `${map[k].name} → ${map[k].id}`).join('; ')}`.slice(0, 4000));
  return out.join('; ');
}

/** 1_Master_CRM Email Template dropdown: A, B and "Name (ID)" for each active template. */
function cfRefreshTemplateDropdown(): void {
  const C = AUCTION_CFG.COL;
  const crm = new CfTable(AUCTION_CFG.SHEETS.CRM);
  if (!crm.has(C.AB_VARIANT)) return;
  const labels = ['A', 'B'].concat(cfLoadTemplates().filter((t) => t.id).map(cfTemplateLabel));
  const n = Math.max(crm.sheet.getMaxRows() - crm.headerRow, 1);
  crm.sheet
    .getRange(crm.dataRow, crm.col(C.AB_VARIANT) + 1, n, 1)
    .setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(labels, true).setAllowInvalid(true).build());
}

/** Edits in 3_Templates_and_Tests (from the spreadsheet onEdit trigger): stamp Last_Changed, give new rows an ID. */
function cfOnTemplatesEdit(range: GoogleAppsScript.Spreadsheet.Range): void {
  const T = AUCTION_CFG.TEMPLATE_COL;
  const tab = new CfTable(AUCTION_CFG.SHEETS.TEMPLATES);
  if (!tab.has(T.LAST_CHANGED)) return;
  const c1 = range.getColumn();
  const c2 = range.getLastColumn();
  const watched = [T.SUBJECT, T.BODY, T.NAME].filter((h) => tab.has(h)).map((h) => tab.col(h) + 1);
  if (!watched.some((c) => c >= c1 && c <= c2)) return;
  const used = tab.rows().map((r) => r.str(T.ID)).filter((x) => CF_TEMPLATE_ID_RE.test(x));
  let newId = false;
  tab.rows().forEach((r) => {
    if (r.rowNumber < range.getRow() || r.rowNumber > range.getLastRow()) return;
    if (!r.str(T.SUBJECT) && !r.str(T.BODY) && !r.str(T.NAME)) return;
    r.set(T.LAST_CHANGED, new Date());
    if (!CF_TEMPLATE_ID_RE.test(r.str(T.ID))) {
      if (r.str(T.ID) && !r.str(T.NAME)) r.set(T.NAME, r.str(T.ID));
      const id = cfNextTemplateId(cfTemplatePrefix(r.str(T.CLASS), r.str(T.TRIGGER)), used);
      used.push(id);
      r.set(T.ID, id);
      if (tab.has(T.CREATED) && !r.str(T.CREATED)) r.set(T.CREATED, new Date());
      newId = true;
    }
  });
  if (newId) cfRefreshTemplateDropdown();
}
