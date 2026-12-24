/**
 * donationValue.ts — "Last Donation Value" in 1_Master_CRM: the dollar amount of the most
 * recent year in Contact History (Historic Notes Summary before Dec 15) that states one ("2026: … | 2025: … | 2024: …").
 * Blank when no year states an amount (tier words like "Gold" alone are not converted).
 * Used by the legacy import (Code.js) for new rows and by the Admin backfill below.
 */

/** Parses "$1,200", "$1.2K", "$10k", "4 x $80", "($10k)" … Returns the segment total, or 0. */
function cfAmountsIn(text: string): number {
  let total = 0;
  const re = /(?:(\d{1,3})\s*[x×]\s*)?\$\s?(\d{1,3}(?:,\d{3})+|\d+)(?:\.(\d+))?\s*([kK])?\b/g;
  let m: RegExpExecArray | null;
  while ((m = re.exec(text))) {
    let v = Number(m[2].replace(/,/g, '') + (m[3] ? '.' + m[3] : ''));
    if (m[4]) v *= 1000;
    if (m[1]) v *= Number(m[1]);
    if (v > 0 && v < 1000000) total += v;
  }
  return Math.round(total);
}

/** { value, year, source } for the most recent year that states a dollar amount; value 0 if none. */
function cfLastDonation(notes: string): { value: number; year: string; source: string } {
  const segs: Array<{ year: number; text: string }> = [];
  let lastYear = 0;
  String(notes || '')
    .split(/\s*\|\|?\s*|\n+/)
    .forEach((raw) => {
      const s = raw.trim();
      if (!s) return;
      const y = s.match(/^(20\d{2})\s*:\s*/);
      if (y) lastYear = Number(y[1]);
      // "Notes:" and untagged pieces belong to the year before them (0 if none).
      segs.push({ year: y ? Number(y[1]) : lastYear, text: y ? s.slice(y[0].length) : s.replace(/^Notes:\s*/i, '') });
    });
  segs.sort((a, b) => b.year - a.year); // stable: keeps the original order within a year
  for (const seg of segs) {
    const v = cfAmountsIn(seg.text);
    if (v) return { value: v, year: seg.year ? String(seg.year) : '', source: seg.text.slice(0, 120) };
  }
  return { value: 0, year: '', source: '' };
}

/**
 * Admin: rebuilds Last Donation Value for every CRM row from Contact History.
 * Step 1 writes a preview tab (old vs new, with the note it came from). Step 2, after you
 * confirm, writes the changed values and logs each one in the Agent Log.
 */
function rebuildLastDonationValue(): void {
  const ui = SpreadsheetApp.getUi();
  const C = AUCTION_CFG.COL;
  const crm = new CfTable(AUCTION_CFG.SHEETS.CRM);
  // Dec 15: notes live in Contact History (Historic Notes Summary before the consolidation).
  const NOTES = crm.has(C.CONTACT_HISTORY) ? C.CONTACT_HISTORY : C.HISTORIC_NOTES;
  if (!crm.has(C.HIGHEST_TIER) || !crm.has(NOTES)) {
    ui.alert(`1_Master_CRM needs "${C.HIGHEST_TIER}" and "${C.CONTACT_HISTORY}" columns.`);
    return;
  }
  const rows = crm.rows();
  const changes: Array<{ row: CfRow; oldV: string; newV: number | ''; year: string; source: string }> = [];
  rows.forEach((r) => {
    const d = cfLastDonation(r.str(NOTES));
    const newV: number | '' = d.value || '';
    const oldV = r.str(C.HIGHEST_TIER);
    if (String(newV) !== oldV) changes.push({ row: r, oldV, newV, year: d.year, source: d.source });
  });

  const ss = cfSpreadsheet();
  const name = 'Preview_Last_Donation_Value';
  const old = ss.getSheetByName(name);
  if (old) ss.deleteSheet(old);
  const sh = ss.insertSheet(name);
  const out: CfCell[][] = [['Contact_ID', 'Company Name', 'Current value', 'New value', 'From year', 'From note']];
  changes.forEach((c) => out.push([c.row.str(C.CONTACT_ID), c.row.str(C.COMPANY), c.oldV, c.newV, c.year, c.source]));
  sh.getRange(1, 1, out.length, 6).setValues(out);
  sh.getRange(1, 1, 1, 6).setFontWeight('bold');
  if (out.length > 1) sh.getRange(2, 4, out.length - 1, 1).setNumberFormat('$#,##0');
  sh.setFrozenRows(1);
  sh.autoResizeColumns(1, 5);
  ss.setActiveSheet(sh);

  const filled = changes.filter((c) => c.newV !== '').length;
  const answer = ui.alert(
    'Last Donation Value — preview',
    `${changes.length} of ${rows.length} rows would change (${filled} get an amount, ${changes.length - filled} become blank).\n\n` +
      `Review the "${name}" tab. Apply these values now?\n(No = keep the preview tab and change nothing.)`,
    ui.ButtonSet.YES_NO,
  );
  if (answer !== ui.Button.YES) return;

  changes.forEach((c) => {
    c.row.set(C.HIGHEST_TIER, c.newV);
    cfStyleCell(crm, c.row.rowNumber, C.HIGHEST_TIER, 'ai');
  });
  const col = crm.col(C.HIGHEST_TIER) + 1;
  if (crm.sheet.getLastRow() >= crm.dataRow) crm.sheet.getRange(crm.dataRow, col, crm.sheet.getLastRow() - crm.dataRow + 1, 1).setNumberFormat('$#,##0');
  cfLog('donationValue', 'LAST_DONATION_VALUE_REBUILT', `${changes.length} rows updated (${filled} with an amount). Old values are in ${name}.`);
  ui.alert(`Done: ${changes.length} rows updated. The "${name}" tab keeps the old values; delete it when you're satisfied.`);
}
