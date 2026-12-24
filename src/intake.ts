/**
 * intake.ts — two ways for volunteers who don't use 1_Master_CRM to add or update contacts.
 *
 *  A. Google Form ("no spreadsheet needed"): Admin → Setup → Create volunteer intake form.
 *     Each answer is processed within seconds (onVolunteerFormSubmit trigger).
 *  B. Short intake sheet ("I'd rather use a spreadsheet"): Admin → Setup → Create volunteer
 *     intake sheet makes a separate small Google Sheet; share it with volunteers. New rows are
 *     imported every hour (importVolunteerIntakeSheet), and each row's Status says what happened.
 *
 * Both go through cfProcessIntake: match an existing contact by email, then company (never a
 * second row for the same person), else add a new contact (Contact_ID, Date Added, Prospect
 * Source "Volunteer: <name>"). "They said yes" starts the gift (5_OneCause_Sync + thank-you draft).
 * Neither option gives volunteers access to 1_Master_CRM.
 */

const CF_INTAKE = {
  OUTCOMES: {
    SUGGEST: 'Just suggesting them (no contact yet)',
    TALKED: 'I reached out or talked with them',
    YES: 'They said yes',
    NO: 'They said no',
    HOLD: 'Not now (put on hold)',
  },
  GIVING: ['Item or experience', 'Sponsorship', 'Not sure'],
  SHEET_TAB: 'Add contacts',
  SHEET_HEADERS: ['Your Name', 'Business / Organization', 'Contact First Name', 'Contact Last Name', 'Contact Email', 'Contact Phone', 'What happened', 'They might give', 'What they offered', 'Notes', 'Status (filled in for you)'],
  PROP_FORM: 'VOLUNTEER_FORM_ID',
  PROP_SHEET: 'VOLUNTEER_SHEET_ID',
} as const;

type CfIntake = {
  volunteer: string;
  company: string;
  first: string;
  last: string;
  email: string;
  phone: string;
  outcome: string;
  giving: string;
  offered: string;
  notes: string;
  source: 'Form' | 'Intake sheet';
};

/** Next free CF-#### Contact_ID. Callers hold the script lock. */
function cfNextContactId(crm: CfTable): string {
  let max = 0;
  crm.rows().forEach((r) => {
    const m = r.str(AUCTION_CFG.COL.CONTACT_ID).match(/^CF-(\d+)$/i);
    if (m) max = Math.max(max, parseInt(m[1], 10));
  });
  return 'CF-' + String(max + 1).padStart(4, '0');
}

/** Stage an intake outcome moves a contact to ('' = leave as is). Never moves a finished stage back. */
function cfIntakeStage(outcome: string, current: string): string {
  const O = CF_INTAKE.OUTCOMES;
  const ST = AUCTION_CFG.STAGE;
  const final = [ST.COMMITTED, ST.IN_ONECAUSE] as string[];
  if (final.indexOf(current) !== -1) return '';
  if (outcome === O.YES) return ST.COMMITTED;
  if (outcome === O.NO) return ST.DECLINED;
  if (outcome === O.HOLD) return ST.ON_HOLD;
  if (outcome === O.TALKED) return current === ST.DECLINED ? '' : ST.IN_CONVERSATION;
  return current ? '' : ST.NEW;
}

function cfIntakeGoal(giving: string): string {
  if (/sponsor/i.test(giving)) return 'Sponsorship';
  if (/item|experience/i.test(giving)) return 'Item Donation';
  return '';
}

/** Adds or updates one contact. Returns a short result for the Status column / log. */
function cfProcessIntake(x: CfIntake): string {
  const C = AUCTION_CFG.COL;
  const company = x.company.trim();
  const email = cfNormalizeEmail(x.email || '');
  if (!company && !email) return 'Skipped: add a business name or an email';
  if ((x.email || '').trim() && !cfIsEmail(email)) return `Skipped: "${x.email}" is not an email address; fix it and add the row again`;
  const crm = new CfTable(AUCTION_CFG.SHEETS.CRM);
  const hit = cfFindDuplicate(crm, email, company);
  const stamp = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'MMM d, yyyy');
  const noteLine = `${stamp} · ${x.volunteer || 'A volunteer'} (${x.source}): ${x.outcome}${x.offered ? ` · offered: ${x.offered}` : ''}${x.notes ? ` · ${x.notes}` : ''}`;
  const touched = x.outcome !== CF_INTAKE.OUTCOMES.SUGGEST;
  let row: CfRow;
  let result: string;

  if (hit) {
    // Existing contact: fill blanks only, move the stage forward, keep everyone's edits.
    row = hit.row;
    const fill = (h: string, v: string) => {
      if (v && row.table.has(h) && !row.str(h)) {
        row.set(h, v);
        cfStyleCell(row.table, row.rowNumber, h, 'human');
      }
    };
    fill(C.PRIMARY_EMAIL, email);
    fill(C.FIRST_NAME, x.first.trim());
    fill(C.LAST_NAME, x.last.trim());
    fill(C.PHONE, x.phone.trim());
    fill(C.ASK, cfIntakeGoal(x.giving));
    result = `Updated ${row.str(C.CONTACT_ID)} (already in the list: ${hit.why})`;
  } else {
    const id = cfNextContactId(crm);
    const owners = Object.keys(cfRules().ownerRows);
    const ownerMatch = owners.filter((o) => o === x.volunteer.trim().toLowerCase())[0];
    crm.append({
      [C.CONTACT_ID]: id,
      [C.DATE_ADDED]: new Date(),
      [C.COMPANY]: company || email.split('@')[1] || '',
      [C.FIRST_NAME]: x.first.trim(),
      [C.LAST_NAME]: x.last.trim(),
      [C.PRIMARY_EMAIL]: email,
      [C.PHONE]: x.phone.trim(),
      [C.ASK]: cfIntakeGoal(x.giving),
      [C.OWNER]: ownerMatch ? x.volunteer.trim() : '',
      [C.PROSPECT_SOURCE]: CF_SOURCE.VOLUNTEER,
      [C.OPT_OUT]: false,
      [C.EMAIL_STATUS]: CF_EMAIL_STATUS.OPTED_IN, // default for new contacts (gray)
      [C.STAGE]: AUCTION_CFG.STAGE.NEW,
      [C.TOUCH_COUNT]: 0,
    });
    const fresh = new CfTable(AUCTION_CFG.SHEETS.CRM);
    row = fresh.rows().filter((r) => r.str(C.CONTACT_ID) === id)[0];
    try {
      cfRepairTopRows(fresh.sheet); // column formulas (e.g. Active_Template_Preview) for the new row
    } catch (e) {
      cfLog('intake', 'WARN', 'New row added, but formulas were not copied: ' + e, row);
    }
    if (row) cfStyleCell(fresh, row.rowNumber, C.EMAIL_STATUS, 'ai');
    if (row && fresh.has(C.PROSPECT_SOURCE)) {
      fresh.sheet.getRange(row.rowNumber, fresh.col(C.PROSPECT_SOURCE) + 1).setNote(`Referred by ${x.volunteer.trim() || 'a volunteer'} (${x.source}).`);
    }
    result = `Added ${id}`;
    cfLog('intake', 'VOLUNTEER_ADDED', `${id} added by ${x.volunteer || 'a volunteer'} via ${x.source}.`, row);
  }

  // Stage, last touch, and the volunteer's note (as a note on Company Name; it isn't an AI value).
  const oldStage = row.str(C.STAGE);
  const next = cfIntakeStage(x.outcome, oldStage);
  if (next && next !== oldStage) row.set(C.STAGE, next);
  if (touched) {
    if (row.table.has(C.LAST_CONTACT)) row.set(C.LAST_CONTACT, new Date());
    if (row.table.has(C.LAST_TOUCH_CHANNEL)) row.set(C.LAST_TOUCH_CHANNEL, 'Other');
  }
  try {
    const cell = row.table.sheet.getRange(row.rowNumber, row.table.col(C.COMPANY) + 1);
    const prev = cell.getNote();
    cell.setNote(prev ? `${prev}\n${noteLine}` : noteLine);
  } catch (e) {
    // the log line below keeps the note
  }
  cfLog('intake', 'VOLUNTEER_UPDATE', noteLine, row, { oldStage, newStage: row.str(C.STAGE), review: x.outcome === CF_INTAKE.OUTCOMES.YES });
  if (next === AUCTION_CFG.STAGE.COMMITTED) {
    cfStartGiftFromCrm(row.str(C.CONTACT_ID), x.offered, 'intake');
    result += ' · gift started in 5_OneCause_Sync';
  }
  return result;
}

// ---------------------------------------------------------------------------
// A. Google Form
// ---------------------------------------------------------------------------

/** Admin → Setup → Create volunteer intake form. Run as auction@example.org. */
function menuCreateVolunteerForm(): void {
  const props = PropertiesService.getScriptProperties();
  const existing = props.getProperty(CF_INTAKE.PROP_FORM);
  if (existing) {
    try {
      const f = FormApp.openById(existing);
      SpreadsheetApp.getUi().alert('Volunteer form', `The form already exists.\n\nShare this link with volunteers:\n${f.getPublishedUrl()}\n\nEdit it here:\n${f.getEditUrl()}`, SpreadsheetApp.getUi().ButtonSet.OK);
      return;
    } catch (e) {
      // deleted: make a new one
    }
  }
  const O = CF_INTAKE.OUTCOMES;
  const form = FormApp.create('School Auction: add or update a contact')
    .setDescription('Tell us about a business or person you contacted or want to suggest for the school PTA auction. Takes 1 minute. You do not need the auction spreadsheet.')
    .setCollectEmail(false)
    .setAllowResponseEdits(false);
  form.addTextItem().setTitle('Your name').setRequired(true);
  form.addTextItem().setTitle('Business or organization').setHelpText('The business, or the family name for a family.').setRequired(true);
  form.addTextItem().setTitle('Contact first name');
  form.addTextItem().setTitle('Contact last name');
  form.addTextItem().setTitle('Contact email').setHelpText('Leave blank if you don’t have it.');
  form.addTextItem().setTitle('Contact phone');
  form.addMultipleChoiceItem().setTitle('What happened?').setChoiceValues([O.SUGGEST, O.TALKED, O.YES, O.NO, O.HOLD]).setRequired(true);
  form.addMultipleChoiceItem().setTitle('They might give').setChoiceValues(CF_INTAKE.GIVING as unknown as string[]);
  form.addParagraphTextItem().setTitle('What they offered').setHelpText('For a yes: the item, experience or sponsorship, and its value if known.');
  form.addParagraphTextItem().setTitle('Notes');
  form.setDestination(FormApp.DestinationType.SPREADSHEET, cfSpreadsheet().getId());
  props.setProperty(CF_INTAKE.PROP_FORM, form.getId());
  ScriptApp.getProjectTriggers()
    .filter((t) => t.getHandlerFunction() === 'onVolunteerFormSubmit')
    .forEach((t) => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('onVolunteerFormSubmit').forSpreadsheet(cfSpreadsheet()).onFormSubmit().create();
  cfSetRule('VOLUNTEER_FORM_URL', form.getPublishedUrl(), 'Link to share with volunteers who don’t use the spreadsheet (Google Form).');
  cfLog('intake', 'FORM_CREATED', `Volunteer form created: ${form.getPublishedUrl()}`);
  SpreadsheetApp.getUi().alert('Volunteer form created', `Share this link with volunteers:\n${form.getPublishedUrl()}\n\nAnswers land in a new "Form Responses" tab and are added to 1_Master_CRM within seconds. The link is also saved as VOLUNTEER_FORM_URL in 8_Rules_Config.`, SpreadsheetApp.getUi().ButtonSet.OK);
}

/** Installable onFormSubmit trigger (runs as auction@example.org). */
function onVolunteerFormSubmit(e: GoogleAppsScript.Events.SheetsOnFormSubmit): void {
  const v = (e && e.namedValues) || {};
  const get = (k: string) => String((v[k] || [''])[0] || '').trim();
  if (!get('Business or organization') && !get('Your name')) return; // not our form
  const x: CfIntake = {
    volunteer: get('Your name'),
    company: get('Business or organization'),
    first: get('Contact first name'),
    last: get('Contact last name'),
    email: get('Contact email'),
    phone: get('Contact phone'),
    outcome: get('What happened?'),
    giving: get('They might give'),
    offered: get('What they offered'),
    notes: get('Notes'),
    source: 'Form',
  };
  const res = cfWithLock('intake', () => cfProcessIntake(x)) || 'Skipped: busy, will not retry';
  try {
    const sh = e.range.getSheet();
    const lastCol = sh.getLastColumn();
    // "Carryforward status" is the column's earlier name; forms already set up keep it.
    if (!/^(Hub|Carryforward) status$/.test(String(sh.getRange(1, lastCol).getValue()))) {
      sh.getRange(1, lastCol + 1).setValue('Hub status').setFontWeight('bold');
      sh.getRange(e.range.getRow(), lastCol + 1).setValue(res);
    } else {
      sh.getRange(e.range.getRow(), lastCol).setValue(res);
    }
  } catch (err) {
    cfLog('intake', 'WARN', 'Could not write the status next to the form answer: ' + err);
  }
}

// ---------------------------------------------------------------------------
// B. Short intake sheet
// ---------------------------------------------------------------------------

/** Admin → Setup → Create volunteer intake sheet. Run as auction@example.org, then share the file. */
function menuCreateVolunteerSheet(): void {
  const props = PropertiesService.getScriptProperties();
  const existing = props.getProperty(CF_INTAKE.PROP_SHEET);
  if (existing) {
    try {
      const f = SpreadsheetApp.openById(existing);
      SpreadsheetApp.getUi().alert('Volunteer intake sheet', `It already exists:\n${f.getUrl()}\n\nShare it (Editor) with volunteers who prefer a spreadsheet.`, SpreadsheetApp.getUi().ButtonSet.OK);
      return;
    } catch (e) {
      // deleted: make a new one
    }
  }
  const book = SpreadsheetApp.create('School Auction: volunteer contacts');
  const sh = book.getSheets()[0].setName(CF_INTAKE.SHEET_TAB);
  const H = CF_INTAKE.SHEET_HEADERS as unknown as string[];
  sh.getRange(1, 1)
    .setValue('About this tab: one row per business or person you contacted or want to suggest. Fill the white columns; the last column tells you when it reached the auction list (within the hour). Don’t edit old rows; add a new row for an update.')
    .setFontStyle('italic')
    .setFontColor('#5F6368')
    .setWrap(true);
  sh.getRange(1, 1, 1, 6).merge();
  sh.setRowHeight(1, 48);
  sh.getRange(2, 1, 1, H.length).setValues([H]).setFontWeight('bold').setBackground('#FEF3C7');
  sh.getRange(2, H.length).setBackground('#F3F4F6');
  sh.setFrozenRows(2);
  const n = sh.getMaxRows() - 2;
  const O = CF_INTAKE.OUTCOMES;
  sh.getRange(3, H.indexOf('What happened') + 1, n, 1).setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList([O.SUGGEST, O.TALKED, O.YES, O.NO, O.HOLD], true).build());
  sh.getRange(3, H.indexOf('They might give') + 1, n, 1).setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(CF_INTAKE.GIVING as unknown as string[], true).build());
  sh.getRange(3, H.length, n, 1).setBackground('#F3F4F6');
  sh.setColumnWidths(1, H.length, 150);
  const p = sh.getRange(3, H.length, n, 1).protect().setDescription('Filled in by Carryforward');
  p.setWarningOnly(true);
  props.setProperty(CF_INTAKE.PROP_SHEET, book.getId());
  cfSetRule('VOLUNTEER_SHEET_URL', book.getUrl(), 'Short intake spreadsheet for volunteers who prefer a sheet. Share it (Editor) with them; rows import hourly.');
  cfLog('intake', 'SHEET_CREATED', `Volunteer intake sheet created: ${book.getUrl()}`);
  SpreadsheetApp.getUi().alert('Volunteer intake sheet created', `${book.getUrl()}\n\nShare it (Editor) with volunteers who prefer a spreadsheet. New rows are added to 1_Master_CRM every hour (or Admin → Run now → Import volunteer intake sheet). The link is saved as VOLUNTEER_SHEET_URL in 8_Rules_Config.`, SpreadsheetApp.getUi().ButtonSet.OK);
}

/** Hourly trigger + Admin → Run now. Imports rows whose Status is blank. */
function importVolunteerIntakeSheet(): number {
  const id = PropertiesService.getScriptProperties().getProperty(CF_INTAKE.PROP_SHEET);
  if (!id) return 0;
  return (
    cfWithLock('intake', () => {
      const sh = SpreadsheetApp.openById(id).getSheetByName(CF_INTAKE.SHEET_TAB);
      if (!sh || sh.getLastRow() < 3) return 0;
      const H = CF_INTAKE.SHEET_HEADERS as unknown as string[];
      const vals = sh.getRange(3, 1, sh.getLastRow() - 2, H.length).getValues();
      const statusCol = H.length;
      let n = 0;
      vals.forEach((v, i) => {
        const s = (k: string) => String(v[H.indexOf(k)] === null ? '' : v[H.indexOf(k)]).trim();
        if (s('Status (filled in for you)')) return;
        if (!s('Business / Organization') && !s('Contact Email')) return; // empty row
        const res = cfProcessIntake({
          volunteer: s('Your Name'),
          company: s('Business / Organization'),
          first: s('Contact First Name'),
          last: s('Contact Last Name'),
          email: s('Contact Email'),
          phone: s('Contact Phone'),
          outcome: s('What happened') || CF_INTAKE.OUTCOMES.SUGGEST,
          giving: s('They might give'),
          offered: s('What they offered'),
          notes: s('Notes'),
          source: 'Intake sheet',
        });
        sh.getRange(i + 3, statusCol).setValue(`${res} · ${Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'MMM d h:mm a')}`);
        n++;
      });
      if (n) cfLog('intake', 'SHEET_IMPORTED', `Imported ${n} row(s) from the volunteer intake sheet.`);
      return n;
    }) || 0
  );
}

function menuImportVolunteerSheet(): void {
  cfToast(`Imported ${importVolunteerIntakeSheet()} row(s) from the volunteer intake sheet.`);
}

/** Writes (or adds) one 8_Rules_Config value. */
function cfSetRule(key: string, value: string, description: string): void {
  const layout = cfRulesLayout();
  if (!layout) return;
  const D = layout.headerRow + 1;
  if (layout.lastKeyRow >= D) {
    const keys = layout.sheet.getRange(D, layout.keyCol, layout.lastKeyRow - D + 1, 1).getValues();
    for (let i = 0; i < keys.length; i++) {
      if (String(keys[i][0]).trim().toUpperCase() === key.toUpperCase()) {
        layout.sheet.getRange(D + i, layout.valCol).setValue(value);
        CF_RULES_CACHE = null;
        return;
      }
    }
  }
  cfAppendRule(layout, key, value, description);
  CF_RULES_CACHE = null;
}
