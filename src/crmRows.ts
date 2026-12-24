/**
 * crmRows.ts — new contact rows at the top of 1_Master_CRM.
 *
 * Rows inserted above row 2 copy the header's look and sit outside the dropdown ranges.
 *  - onCrmChange (installable onChange trigger): after any row insert, repairs top rows that
 *    have no Outreach Stage dropdown by copying formatting, dropdowns and column formulas from
 *    the first proper contact row below them.
 *  - menuAddContact (menu "Add a contact"): inserts a ready-to-fill row 2 and selects Company Name.
 * Contact_ID and defaults are filled by onCrmEdit once Company Name or Primary Email is typed.
 */

const CF_ROW_REPAIR_SCAN = 50; // top rows checked after an insert

function onCrmChange(e: GoogleAppsScript.Events.SheetsOnChange): void {
  try {
    if (!e || String(e.changeType) !== 'INSERT_ROW') return;
    const sheet = cfSheet(AUCTION_CFG.SHEETS.CRM);
    if (!sheet) return;
    const fixed = cfRepairTopRows(sheet);
    if (fixed) cfLog('crmRows', 'NEW_ROWS_FORMATTED', `Formatted ${fixed} new row(s) at the top of ${AUCTION_CFG.SHEETS.CRM}.`);
  } catch (err) {
    cfLog('crmRows', 'ERROR', String(err));
  }
}

function menuAddContact(): void {
  const sheet = cfSheet(AUCTION_CFG.SHEETS.CRM);
  if (!sheet) {
    SpreadsheetApp.getUi().alert(`${AUCTION_CFG.SHEETS.CRM} was not found.`);
    return;
  }
  const D = cfDataRow(sheet);
  sheet.insertRowsBefore(D, 1);
  cfRepairTopRows(sheet);
  const company = new CfTable(AUCTION_CFG.SHEETS.CRM).col(AUCTION_CFG.COL.COMPANY) + 1;
  sheet.activate();
  sheet.getRange(D, company > 0 ? company : 1).activate();
  cfToast('New row added at the top. Type the Company Name or Primary Email; the Contact_ID and defaults fill in.');
}

/** Copies formatting, dropdowns and formulas onto top rows that lack the Stage dropdown. Returns rows fixed. */
function cfRepairTopRows(sheet: GoogleAppsScript.Spreadsheet.Sheet): number {
  const last = sheet.getLastRow();
  const maxRows = sheet.getMaxRows();
  const scan = Math.min(CF_ROW_REPAIR_SCAN, maxRows - cfDataRow(sheet) + 1);
  if (scan < 1) return 0;
  const table = new CfTable(AUCTION_CFG.SHEETS.CRM);
  const C = AUCTION_CFG.COL;
  if (!table.has(C.STAGE)) return 0;
  const stageCol = table.col(C.STAGE) + 1;
  const D = cfDataRow(sheet);
  const rules = sheet.getRange(D, stageCol, scan, 1).getDataValidations().map((r) => r[0]);

  // Source = first row in the scan window that has the Stage dropdown (a proper contact row).
  const srcOffset = rules.findIndex((r) => r !== null);
  if (srcOffset <= 0) return 0; // row 2 is already fine, or no template row in sight
  const bad: number[] = [];
  for (let i = 0; i < srcOffset; i++) bad.push(i + D);
  if (!bad.length || last < 1) return 0;

  const width = sheet.getMaxColumns();
  const source = sheet.getRange(srcOffset + D, 1, 1, width);
  const target = sheet.getRange(D, 1, bad.length, width);
  source.copyTo(target, SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);
  source.copyTo(target, SpreadsheetApp.CopyPasteType.PASTE_DATA_VALIDATION, false);

  // Per-row column formulas (not values) follow the row below.
  const formulas = source.getFormulasR1C1()[0];
  const current = target.getValues();
  formulas.forEach((f, c) => {
    if (!f) return;
    for (let r = 0; r < bad.length; r++) if (current[r][c] === '') sheet.getRange(D + r, c + 1).setFormulaR1C1(f);
  });

  // Blank name cells wait for a person: white, not the gray/bold copied from the row below.
  [C.FIRST_NAME, C.LAST_NAME].forEach((h) => {
    if (table.has(h)) cfStyleRange(sheet.getRange(D, table.col(h) + 1, bad.length, 1), 'human');
  });
  return bad.length;
}
