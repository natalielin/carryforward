/**
 * itemName.ts — Item Name column in 1_Master_CRM (Dec 17).
 *
 * Named and filled to match OneCause: "Item Name" is the item_name field of the contact's item
 * donations in this season's OneCause event. The nightly OneCause sync fills it (several items
 * joined with "; ") and OneCause wins when the two differ, with the old value logged. Before an
 * item is in OneCause, anyone can type it in. Usable in emails as {{Item_Name}}.
 */
const CF_ITEM_NAME_COL = 'Item Name';

/** Adds Item Name before Lot URL (or at the end). Returns true when added. */
function cfEnsureItemNameColumn(): boolean {
  const crm = new CfTable(AUCTION_CFG.SHEETS.CRM);
  if (crm.has(CF_ITEM_NAME_COL)) return false;
  const sh = crm.sheet;
  const lot = crm.has('Lot URL') ? crm.col('Lot URL') + 1 : 0; // 1-based
  let at: number;
  if (lot > 1) {
    sh.insertColumnBefore(lot);
    at = lot;
    sh.getRange(crm.headerRow, lot + 1).copyTo(sh.getRange(crm.headerRow, at), SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);
  } else {
    at = crm.headers.length + 1;
    sh.insertColumnAfter(crm.headers.length);
    sh.getRange(crm.headerRow, at - 1).copyTo(sh.getRange(crm.headerRow, at), SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);
  }
  sh.getRange(crm.headerRow, at)
    .setValue(CF_ITEM_NAME_COL)
    .setNote(
      'The donated item, named as in OneCause (Item Name on the item donation). Filled by the nightly OneCause sync (gray); several items are joined with "; ". Type it in before the item is in OneCause; once OneCause has it, OneCause\'s name replaces yours (the old value is logged). Use {{Item_Name}} in emails.',
    );
  cfResetHeaderRowCache();
  cfLog('itemName', 'COLUMN_ADDED', `Added ${CF_ITEM_NAME_COL} to ${AUCTION_CFG.SHEETS.CRM}.`);
  return true;
}

/**
 * Writes OneCause item names into Item Name for each contact (called by the OneCause sync).
 * Returns how many cells changed.
 */
function cfSyncItemNames(gifts: CfOcGift[], crmFor: (g: CfOcGift) => CfRow | undefined): number {
  const byRow: { [rowNumber: number]: { row: CfRow; names: string[] } } = {};
  gifts.forEach((g) => {
    if (g.kind !== 'item' || !String(g.title || '').trim()) return;
    const row = crmFor(g);
    if (!row || !row.table.has(CF_ITEM_NAME_COL)) return;
    const x = (byRow[row.rowNumber] = byRow[row.rowNumber] || { row, names: [] });
    const name = String(g.title).trim();
    if (x.names.map((n) => n.toLowerCase()).indexOf(name.toLowerCase()) === -1) x.names.push(name);
  });
  let n = 0;
  Object.keys(byRow).forEach((k) => {
    const { row, names } = byRow[Number(k)];
    const want = names.join('; ');
    const was = row.str(CF_ITEM_NAME_COL);
    if (was === want) return;
    row.set(CF_ITEM_NAME_COL, want);
    cfStyleCell(row.table, row.rowNumber, CF_ITEM_NAME_COL, 'ai');
    cfLog('oneCauseSync', 'FROM_ONECAUSE', `Item Name set from OneCause: "${want}"${was ? ` (was "${was}")` : ''}.`, row);
    n++;
  });
  return n;
}
