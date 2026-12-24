/**
 * ocExport.ts — option B: one file the OneCause lead uploads, instead of retyping gifts.
 *
 * Admin → Run now → Make OneCause import file: lists every 5_OneCause_Sync row whose
 * Sync_Status is "Ready for CSV Export" on the OneCause_Import tab, laid out for upload.
 * The OneCause lead downloads that tab as CSV (File → Download → .csv), checks it, uploads it in
 * OneCause, then runs Admin → Run now → Mark OneCause import as uploaded. Those rows become
 * "Uploaded to OneCause"; the nightly sync then finds the gifts and marks them Synced.
 *
 * Nothing is written to OneCause by the tool. Never exported: payment details. External ID is
 * left blank (volunteers use it for sponsorship status, and OneCause requires it unique).
 * CF_OC_EXPORT_COLUMNS is the one place to change once we have OneCause's import template.
 */

const CF_OC_EXPORT_TAB = 'OneCause_Import';

/** [column in the upload file, where the value comes from in 5_OneCause_Sync]. Placeholder layout until OneCause's template arrives. */
const CF_OC_EXPORT_COLUMNS: Array<[string, string]> = [
  ['Item Name', 'Item_or_Sponsor_Title'],
  ['Item Type', 'Contribution_Type'],
  ['Fair Market Value', 'Estimated_Value'],
  ['Donor Company', 'Company Name'],
  ['Donor First Name', 'Contact First Name'],
  ['Donor Last Name', 'Contact Last Name'],
  ['Donor Email', 'Contact Email'],
  ['Donor Phone', 'Contact Phone'],
  ['Donor Address', 'Company Address'],
  ['Donor City', 'Company City'],
  ['Donor State', 'Company State'],
  ['Donor Zip', 'Company Zip'],
  ['Date Committed', 'Date_Confirmed'],
];
/** Extra columns for the reviewer; delete them before upload if OneCause's template has no such columns. */
const CF_OC_EXPORT_CHECK = 'Check before upload';
const CF_OC_EXPORT_ID = 'Carryforward Contact_ID';
const CF_OC_UPLOADED = 'Uploaded to OneCause';

function cfOcReadyRows(): CfRow[] {
  cfEnsureSyncColumns();
  const sync = new CfTable(AUCTION_CFG.SHEETS.ONECAUSE_SYNC);
  // TEST- rows never go into the real OneCause.
  return sync.rows().filter((r) => r.str(AUCTION_CFG.SYNC_COL.STATUS) === AUCTION_CFG.SYNC_STATUS.CSV && !/^TEST-/i.test(r.str(AUCTION_CFG.SYNC_COL.CONTACT_ID)));
}

/** Admin → Run now → Make OneCause import file. */
function menuBuildOneCauseImport(): void {
  const rows = cfOcReadyRows();
  const ss = cfSpreadsheet();
  const sh = cfSheet(CF_OC_EXPORT_TAB) || ss.insertSheet(CF_OC_EXPORT_TAB);
  sh.clear();
  const headers = CF_OC_EXPORT_COLUMNS.map((c) => c[0]).concat([CF_OC_EXPORT_CHECK, CF_OC_EXPORT_ID]);
  // Row 1 = headers (no banner: the tab is downloaded as the upload file).
  sh.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold').setBackground('#F1F3F4');
  sh.getRange(1, 1).setNote(
    'Upload file for OneCause, rebuilt by Admin → Run now → Make OneCause import file. Check each row, then File → Download → Comma-separated values (.csv) while this tab is open, and upload it in OneCause. Afterwards run Admin → Run now → Mark OneCause import as uploaded. Delete the last two columns from the CSV if OneCause’s template has no such columns.',
  );
  const S = AUCTION_CFG.SYNC_COL;
  const out = rows.map((r) => {
    const vals = CF_OC_EXPORT_COLUMNS.map((c) => {
      const v = r.get(c[1]);
      return v instanceof Date ? Utilities.formatDate(v, Session.getScriptTimeZone(), 'yyyy-MM-dd') : v === null ? '' : v;
    });
    const missing: string[] = [];
    if (!r.str(S.ITEM_OR_TIER)) missing.push('item name');
    if (!r.str(S.ESTIMATED_VALUE)) missing.push('value');
    if (!r.str(S.EMAIL)) missing.push('donor email');
    return vals.concat([missing.length ? `Missing: ${missing.join(', ')}` : 'OK', r.str(S.CONTACT_ID)]);
  });
  if (out.length) sh.getRange(2, 1, out.length, headers.length).setValues(out as CfCell[][]);
  sh.setFrozenRows(1);
  sh.autoResizeColumns(1, headers.length);
  sh.activate();
  cfLog('ocExport', 'IMPORT_FILE_BUILT', `${out.length} gift(s) on ${CF_OC_EXPORT_TAB}, ${out.filter((o) => o[o.length - 2] !== 'OK').length} with missing details.`);
  SpreadsheetApp.getUi().alert(
    'OneCause import file',
    out.length
      ? `${out.length} gift(s) are on the ${CF_OC_EXPORT_TAB} tab.\n\n1. Fix anything marked "Missing" in 5_OneCause_Sync, then run this again.\n2. File → Download → Comma-separated values (.csv).\n3. Upload the file in OneCause.\n4. Run Admin → Run now → Mark OneCause import as uploaded.`
      : 'No gifts are waiting ("Ready for CSV Export" in 5_OneCause_Sync).',
    SpreadsheetApp.getUi().ButtonSet.OK,
  );
}

/** Admin → Run now → Mark OneCause import as uploaded. */
function menuMarkOneCauseUploaded(): void {
  const ui = SpreadsheetApp.getUi();
  const sh = cfSheet(CF_OC_EXPORT_TAB);
  if (!sh || sh.getLastRow() < 2) {
    ui.alert('Nothing to mark: make the OneCause import file first.');
    return;
  }
  const idCol = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(String).indexOf(CF_OC_EXPORT_ID) + 1;
  const ids = sh.getRange(2, idCol, sh.getLastRow() - 1, 1).getValues().map((v) => String(v[0]).trim().toUpperCase()).filter(Boolean);
  if (ui.alert('Mark as uploaded?', `Mark the ${ids.length} gift(s) on ${CF_OC_EXPORT_TAB} as uploaded to OneCause? Only do this after the upload worked.`, ui.ButtonSet.YES_NO) !== ui.Button.YES) return;
  const S = AUCTION_CFG.SYNC_COL;
  let n = 0;
  cfOcReadyRows().forEach((r) => {
    if (ids.indexOf(r.str(S.CONTACT_ID).toUpperCase()) === -1) return;
    r.set(S.STATUS, CF_OC_UPLOADED);
    // Direction tracking (Dec 15): sheet → OneCause, per contact.
    cfLog('ocExport', 'SENT_TO_ONECAUSE', `"${r.str(S.ITEM_OR_TIER) || r.str(S.CONTRIBUTION_TYPE) || 'gift'}" uploaded to OneCause in the import file`, r);
    n++;
  });
  sh.clear();
  sh.getRange(1, 1).setValue(`Uploaded ${n} gift(s) on ${Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'MMM d, yyyy h:mm a')}. Rebuild this tab for the next batch.`);
  cfLog('ocExport', 'IMPORT_UPLOADED', `${n} gift(s) marked "${CF_OC_UPLOADED}". The nightly sync marks them Synced once found in OneCause.`, undefined, { review: n !== ids.length });
  cfToast(`Marked ${n} gift(s) as uploaded. The nightly sync confirms them.`);
}
