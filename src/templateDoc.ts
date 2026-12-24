/**
 * templateDoc.ts — Admin → Run now → Import templates from the doc (Dec 15).
 *
 * Reads the "Carryforward: Email Templates" Google Doc (TEMPLATES_DOC_URL in 8_Rules_Config).
 * Each template there is a heading (its Template_ID), a settings table (Status, Goal_Type,
 * Variant, Touch_Number, Class, Trigger, Delivery), a "Subject:" line and a "Body:" section.
 * Templates whose Status is Approved or Live are checked (merge tags, field values) and, after
 * a preview the admin confirms, written to 3_Templates_and_Tests by Template_ID. Approved ones
 * are then marked Live in the doc. Drafts, examples and templates with problems are skipped.
 * The parser (cfParseTemplateDoc) works on plain blocks so it can be tested without Docs.
 */

const CF_TEMPLATE_DOC_DEFAULT = 'https://docs.google.com/document/d/YOUR_TEMPLATES_DOC_ID/edit';
const CF_TEMPLATE_IMPORT_STATUSES = ['approved', 'live'];
const CF_TEMPLATE_FIELDS = ['Status', 'Goal_Type', 'Segment', 'Variant', 'Touch_Number', 'Class', 'Trigger', 'Delivery'];

type CfDocBlock =
  | { kind: 'heading'; level: number; text: string; ref?: number }
  | { kind: 'para'; text: string }
  | { kind: 'table'; rows: string[][]; ref?: number };

type CfDocTemplate = {
  /** em1-/emb- ID from the heading "em1-001 · Name"; '' for a new template. */
  id: string;
  /** Descriptive name (the heading without its ID). */
  name: string;
  headingRef?: number;
  fields: { [k: string]: string };
  subject: string;
  body: string;
  tableRef?: number;
  statusCol: number;
};

/** Plain blocks → templates. Paragraph soft line breaks should already be "\n". */
function cfParseTemplateDoc(blocks: CfDocBlock[]): CfDocTemplate[] {
  const out: CfDocTemplate[] = [];
  // The standard sign-off can sit in any tab, so collect it first.
  const signoff: string[] = [];
  let inSign = false;
  blocks.forEach((b) => {
    if (b.kind === 'heading') inSign = /^standard sign-?off/i.test(b.text.trim());
    else if (inSign && b.kind === 'para' && b.text.trim()) signoff.push(b.text.replace(/\s+$/, '').trim());
  });
  let inSignoff = false;
  let cur: (CfDocTemplate & { bodyParts: string[]; inBody: boolean }) | null = null;
  const finish = () => {
    if (!cur) return;
    cur.body = cur.bodyParts.join('\n\n').trim();
    const { bodyParts, inBody, ...t } = cur;
    out.push(t);
    cur = null;
  };
  blocks.forEach((b, i) => {
    if (b.kind === 'heading') {
      finish();
      inSignoff = /^standard sign-?off/i.test(b.text.trim());
      const next = blocks[i + 1];
      if (next && next.kind === 'table' && next.rows.length >= 2) {
        const head = next.rows[0].map((x) => x.trim());
        if (head.indexOf('Status') !== -1 && head.indexOf('Goal_Type') !== -1) {
          const fields: { [k: string]: string } = {};
          head.forEach((h, c) => (fields[h] = (next.rows[1][c] || '').trim()));
          const h = b.text.trim();
          const m = h.match(/^(em[1b]-\d{3,})\s*[·•|:\-–—]\s*(.+)$/i) || h.match(/^(em[1b]-\d{3,})$/i);
          cur = { id: m ? m[1].toLowerCase() : '', name: m ? (m[2] || '').trim() : h, headingRef: b.ref, fields, subject: '', body: '', tableRef: next.ref, statusCol: head.indexOf('Status'), bodyParts: [], inBody: false };
        }
      }
      return;
    }
    if (b.kind === 'table') return;
    const text = b.text.replace(/\s+$/, '');
    if (inSignoff) return;
    if (!cur) return;
    const t = text.trim();
    const subj = t.match(/^subject:\s*(.*)$/i);
    if (subj && !cur.inBody) {
      cur.subject = subj[1].trim();
      return;
    }
    if (/^body:\s*$/i.test(t)) {
      cur.inBody = true;
      return;
    }
    if (!cur.inBody || !t) return;
    if (/^\+\s*standard sign-?off$/i.test(t)) {
      // The intro sentence of that section is not part of the sign-off.
      cur.bodyParts.push(signoff.filter((s) => !/^every ask and follow-up/i.test(s)).join('\n\n'));
      return;
    }
    cur.bodyParts.push(text);
  });
  finish();
  return out;
}

/** Normalized merge tags the drafts can fill: built-ins plus every CRM header. */
function cfKnownMergeTags(crmHeaders: string[]): { [norm: string]: true } {
  const norm = (s: string) => s.toLowerCase().replace(/[_\s]+/g, ' ').trim();
  const known: { [k: string]: true } = {};
  Object.keys(CF_MERGE_ALIASES).forEach((k) => (known[k] = true));
  ['auction year', 'owner name', 'prior contribution', 'committed item', 'donation form url', 'sponsorship payment url', 'auction site url', 'unsubscribe url', 'company name', 'last name']
    .forEach((k) => (known[k] = true));
  crmHeaders.forEach((h) => {
    if (h) known[norm(h)] = true;
    (CF_HEADER_ALIASES[h] || []).forEach((a) => (known[norm(a)] = true));
  });
  Object.keys(CF_HEADER_ALIASES).forEach((h) => (known[norm(h)] = true));
  return known;
}

/** Problems that would make a template go out wrong. Empty = fine. */
function cfTemplateProblems(t: CfDocTemplate, known: { [norm: string]: true }): string[] {
  const p: string[] = [];
  const norm = (s: string) => s.toLowerCase().replace(/[_\s]+/g, ' ').trim();
  const text = `${t.subject}\n${t.body}`;
  (text.match(/\{\{([^{}]*)\}\}/g) || []).forEach((m) => {
    const k = norm(m.slice(2, -2));
    if (!known[k] && p.indexOf(`unknown tag ${m}`) === -1) p.push(`unknown tag ${m}`);
  });
  const single = text.replace(/\{\{[^{}]*\}\}/g, '').match(/\{[^{}\n]{1,40}\}|\{\{[^}\n]{1,40}$|\{\{[^}\n]{1,40}\}(?!\})/gm);
  if (single) p.push(`check the braces in ${single.slice(0, 2).join(', ')} (tags need two on each side)`);
  if (/\b20[2-3]\d\b/.test(text)) p.push('a year is typed in; use {{Auction_Year}}');
  if (!t.subject) p.push('no Subject');
  if (!t.body) p.push('no Body');
  const f = t.fields;
  const oneOf = (field: string, ok: string[]) => {
    if (ok.map((x) => x.toLowerCase()).indexOf(String(f[field] || '').toLowerCase()) === -1) p.push(`${field} "${f[field] || ''}" should be ${ok.join(', ')}`);
  };
  oneOf('Goal_Type', ['Item Donation', 'Sponsorship']);
  oneOf('Variant', ['A', 'B', 'ALL']);
  if (!/^([1-9]|committed|listed|all|batch)$/i.test(f['Touch_Number'] || '')) p.push(`Touch_Number "${f['Touch_Number'] || ''}" should be 1–4, Committed, Listed or Batch`);
  if (f['Segment'] && !/^(everyone|anyone)$/i.test(f['Segment'])) {
    let known = false;
    try {
      known = !!(cfCampaignLists()['Audience'] || []).filter((x) => x.label.toLowerCase() === String(f['Segment']).toLowerCase())[0];
    } catch (e) {
      known = true; // lists unavailable: don't block
    }
    if (!known) p.push(`Segment "${f['Segment']}" is not an Audience in Campaign_Lists (e.g. Past donors, New supporters); leave it blank for anyone`);
  }
  oneOf('Class', ['Personal', 'Nurture', 'Transactional', 'Broadcast']);
  oneOf('Trigger', ['Queued', 'No reply', 'Committed', 'Listed', 'Sold/Paid', 'Manual batch']);
  oneOf('Delivery', ['Draft', 'Send']);
  if (/[<>]/.test(t.name) || /[<>]/.test(t.id)) p.push('the heading still has <placeholders>');
  if (!t.name) p.push('no name in the heading (write it after the ID, e.g. "em1-004 · Past donor ask")');
  return p;
}

function cfTemplateDocId(): string {
  const raw = String(cfRules().raw['TEMPLATES_DOC_URL'] ?? '').trim() || CF_TEMPLATE_DOC_DEFAULT;
  const m = raw.match(/\/d\/([\w-]{20,})/) || raw.match(/^([\w-]{20,})$/);
  if (!m) throw new Error(`TEMPLATES_DOC_URL "${raw}" is not a Google Doc link.`);
  return m[1];
}

/** Google Doc body → plain blocks (tables keep an index so Status can be written back). */
function cfReadTemplateDoc(doc: GoogleAppsScript.Document.Document): { blocks: CfDocBlock[]; tables: GoogleAppsScript.Document.Table[]; headings: GoogleAppsScript.Document.Paragraph[] } {
  // Dec 16: every tab (and child tab) is read, in order; one template per tab is the usual layout.
  const bodies: GoogleAppsScript.Document.Body[] = [];
  try {
    const walk = (tabs: any[]) =>
      (tabs || []).forEach((tab: any) => {
        if (String(tab.getType()) === String((DocumentApp as any).TabType.DOCUMENT_TAB)) bodies.push(tab.asDocumentTab().getBody());
        walk(tab.getChildTabs());
      });
    walk((doc as any).getTabs());
  } catch (e) {
    // older runtime without tabs
  }
  if (!bodies.length) bodies.push(doc.getBody());
  const blocks: CfDocBlock[] = [];
  const tables: GoogleAppsScript.Document.Table[] = [];
  const headings: GoogleAppsScript.Document.Paragraph[] = [];
  const H = DocumentApp.ParagraphHeading;
  const level: { [k: string]: number } = { [String(H.HEADING1)]: 1, [String(H.HEADING2)]: 2, [String(H.HEADING3)]: 3, [String(H.HEADING4)]: 4, [String(H.HEADING5)]: 5, [String(H.HEADING6)]: 6, [String(H.TITLE)]: 1 };
  const clean = (s: string) => s.replace(/[\u000b\r]/g, '\n');
  bodies.forEach((body, bi) => {
  // A tab boundary ends the template before it.
  if (bi) blocks.push({ kind: 'heading', level: 9, text: '' });
  for (let i = 0; i < body.getNumChildren(); i++) {
    const el = body.getChild(i);
    const type = el.getType();
    if (type === DocumentApp.ElementType.PARAGRAPH || type === DocumentApp.ElementType.LIST_ITEM) {
      const para = type === DocumentApp.ElementType.PARAGRAPH ? el.asParagraph() : null;
      const lvl = para ? level[String(para.getHeading())] : undefined;
      const text = clean(type === DocumentApp.ElementType.PARAGRAPH ? el.asParagraph().getText() : el.asListItem().getText());
      if (lvl && para) {
        headings.push(para);
        blocks.push({ kind: 'heading', level: lvl, text, ref: headings.length - 1 });
      } else if (lvl) blocks.push({ kind: 'heading', level: lvl, text });
      else blocks.push({ kind: 'para', text });
    } else if (type === DocumentApp.ElementType.TABLE) {
      const t = el.asTable();
      const rows: string[][] = [];
      for (let r = 0; r < t.getNumRows(); r++) {
        const row = t.getRow(r);
        const cells: string[] = [];
        for (let c = 0; c < row.getNumCells(); c++) cells.push(clean(row.getCell(c).getText()));
        rows.push(cells);
      }
      tables.push(t);
      blocks.push({ kind: 'table', rows, ref: tables.length - 1 });
    }
  }
  });
  return { blocks, tables, headings };
}

function menuImportTemplatesFromDoc(): void {
  const ui = SpreadsheetApp.getUi();
  let doc: GoogleAppsScript.Document.Document;
  try {
    doc = DocumentApp.openById(cfTemplateDocId());
  } catch (e) {
    ui.alert('Can\'t open the templates doc', `${e}\n\nCheck TEMPLATES_DOC_URL in 8_Rules_Config, and that this Google account can edit the doc.`, ui.ButtonSet.OK);
    return;
  }
  const { blocks, tables, headings } = cfReadTemplateDoc(doc);
  const all = cfParseTemplateDoc(blocks);
  const crm = new CfTable(AUCTION_CFG.SHEETS.CRM);
  const known = cfKnownMergeTags(crm.headers);
  const plan = cfPlanTemplateImport(all, known);

  const lines: string[] = [];
  if (plan.create.length) lines.push(`New (${plan.create.length}): ${plan.create.map((t) => t.id).join('; ')}`);
  if (plan.update.length) lines.push(`Updated (${plan.update.length}): ${plan.update.map((u) => `${u.t.id} (${u.changes.join(', ')})`).join('; ')}`);
  if (plan.same.length) lines.push(`Unchanged: ${plan.same.length}`);
  if (plan.skipped.length) lines.push(`Not ready (Status not Approved or Live): ${plan.skipped.length}`);
  if (plan.problems.length) lines.push(`Not imported, needs a fix:\n${plan.problems.map((x) => `• ${x.t.id}: ${x.problems.join('; ')}`).join('\n')}`);
  if (!plan.create.length && !plan.update.length) {
    ui.alert('Nothing to import', lines.join('\n\n') || 'No templates found in the doc.', ui.ButtonSet.OK);
    return;
  }
  if (ui.alert('Import templates from the doc?', `${lines.join('\n\n')}\n\nImport the new and updated templates into 3_Templates_and_Tests? Approved ones are marked Live in the doc.`, ui.ButtonSet.YES_NO) !== ui.Button.YES) return;
  const n = cfApplyTemplateImport(plan);
  // Headings carry the ID ("em1-004 · Name") so later edits match even if the name changes.
  plan.create.concat(plan.update.map((u) => u.t)).forEach((t) => {
    if (t.headingRef === undefined) return;
    try {
      const want = `${t.id} · ${t.name}`;
      if (headings[t.headingRef].getText().trim() !== want) headings[t.headingRef].setText(want);
    } catch (e) {
      cfLog('templateDoc', 'WARN', `Could not add the ID to the heading of "${t.name}": ${e}`);
    }
  });
  try {
    cfRefreshTemplateDropdown();
  } catch (e) {
    // the dropdown refreshes on the next Apply sheet updates
  }
  // Approved → Live in the doc.
  plan.create.concat(plan.update.map((u) => u.t)).forEach((t) => {
    if (t.tableRef === undefined || t.statusCol < 0 || String(t.fields['Status']).toLowerCase() !== 'approved') return;
    try {
      tables[t.tableRef].getRow(1).getCell(t.statusCol).setText('Live');
    } catch (e) {
      cfLog('templateDoc', 'WARN', `Imported "${t.id}" but could not mark it Live in the doc: ${e}`);
    }
  });
  cfToast(`Imported ${n} template(s) from the doc. They're used for the next drafts.`);
}

type CfTemplatePlan = {
  create: CfDocTemplate[];
  update: Array<{ t: CfDocTemplate; changes: string[] }>;
  same: CfDocTemplate[];
  skipped: CfDocTemplate[];
  problems: Array<{ t: CfDocTemplate; problems: string[] }>;
};

/** Sorts doc templates into new / updated / unchanged / not ready / problems against the sheet. */
function cfPlanTemplateImport(all: CfDocTemplate[], known: { [norm: string]: true }): CfTemplatePlan {
  const T = AUCTION_CFG.TEMPLATE_COL;
  const tab = new CfTable(AUCTION_CFG.SHEETS.TEMPLATES);
  const byId: { [id: string]: CfRow } = {};
  const byName: { [name: string]: CfRow } = {};
  tab.rows().forEach((r) => {
    if (r.str(T.ID)) byId[r.str(T.ID).toLowerCase()] = r;
    if (tab.has(T.NAME) && r.str(T.NAME)) byName[r.str(T.NAME).toLowerCase()] = r;
  });
  const plan: CfTemplatePlan = { create: [], update: [], same: [], skipped: [], problems: [] };
  const seen: { [id: string]: true } = {};
  all.forEach((t) => {
    if (CF_TEMPLATE_IMPORT_STATUSES.indexOf(String(t.fields['Status'] || '').toLowerCase()) === -1) {
      plan.skipped.push(t);
      return;
    }
    const problems = cfTemplateProblems(t, known);
    const key = (t.id || t.name).toLowerCase();
    if (seen[key]) problems.push('the same template appears twice in the doc');
    seen[key] = true;
    if (problems.length) {
      plan.problems.push({ t, problems });
      return;
    }
    const row = (t.id && byId[t.id]) || byName[t.name.toLowerCase()];
    if (row && !t.id) t.id = row.str(T.ID); // matched by name: keep its ID
    if (!row) {
      plan.create.push(t);
      return;
    }
    const changes: string[] = [];
    const cmp = (label: string, col: string, v: string) => {
      if (tab.has(col) && row.str(col) !== v.trim()) changes.push(label);
    };
    cmp('Name', T.NAME, t.name);
    cmp('Subject', T.SUBJECT, t.subject);
    cmp('Body', T.BODY, t.body);
    cmp('Goal_Type', T.ASK, t.fields['Goal_Type']);
    if (tab.has(T.SEGMENT)) cmp('Segment', T.SEGMENT, t.fields['Segment'] || '');
    cmp('Variant', T.AB_VARIANT, t.fields['Variant']);
    cmp('Touch_Number', T.TOUCH_NUMBER, t.fields['Touch_Number']);
    cmp('Class', T.CLASS, t.fields['Class']);
    cmp('Trigger', T.TRIGGER, t.fields['Trigger']);
    cmp('Delivery', T.DELIVERY, t.fields['Delivery']);
    if (tab.has(T.ACTIVE) && row.str(T.ACTIVE).toUpperCase() === 'FALSE') changes.push('turned back on');
    if (changes.length) plan.update.push({ t, changes });
    else plan.same.push(t);
  });
  return plan;
}

/** Writes the plan's new and updated templates. Returns how many were written. */
function cfApplyTemplateImport(plan: CfTemplatePlan): number {
  const T = AUCTION_CFG.TEMPLATE_COL;
  const tab = new CfTable(AUCTION_CFG.SHEETS.TEMPLATES);
  const values = (t: CfDocTemplate): { [h: string]: CfCell } => ({
    [T.ID]: t.id,
    [T.NAME]: t.name,
    [T.LAST_CHANGED]: new Date(),
    [T.ASK]: t.fields['Goal_Type'],
    [T.AB_VARIANT]: t.fields['Variant'].toUpperCase(),
    [T.TOUCH_NUMBER]: t.fields['Touch_Number'],
    [T.SUBJECT]: t.subject,
    [T.BODY]: t.body,
    [T.ACTIVE]: 'TRUE',
    [T.CLASS]: t.fields['Class'],
    [T.TRIGGER]: t.fields['Trigger'],
    [T.DELIVERY]: t.fields['Delivery'],
    ...(tab.has(T.SEGMENT) ? { [T.SEGMENT]: t.fields['Segment'] || '' } : {}),
  });
  let n = 0;
  plan.update.forEach(({ t, changes }) => {
    const row = tab.rows().filter((r) => r.str(T.ID).toLowerCase() === t.id.toLowerCase())[0];
    if (!row) return;
    const v = values(t);
    Object.keys(v).forEach((h) => {
      if (tab.has(h) && row.str(h) !== String(v[h])) row.set(h, v[h]);
    });
    cfLog('templateDoc', 'TEMPLATE_UPDATED', `"${cfTemplateLabel(t)}" updated from the templates doc: ${changes.join(', ')}.`);
    n++;
  });
  const used = tab.rows().map((r) => r.str(T.ID)).filter((x) => CF_TEMPLATE_ID_RE.test(x));
  plan.create.forEach((t) => {
    if (!t.id || !CF_TEMPLATE_ID_RE.test(t.id) || used.indexOf(t.id) !== -1) t.id = cfNextTemplateId(cfTemplatePrefix(t.fields['Class'], t.fields['Trigger']), used);
    used.push(t.id);
    const v = values(t);
    v[T.CREATED] = new Date();
    if (tab.has('Segment')) v['Segment'] = 'From the templates doc';
    tab.append(v);
    cfLog('templateDoc', 'TEMPLATE_ADDED', `"${cfTemplateLabel(t)}" added from the templates doc.`);
    n++;
  });
  return n;
}
