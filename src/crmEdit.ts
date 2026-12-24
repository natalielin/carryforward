/**
 * crmEdit.ts — installable onEdit trigger for 1_Master_CRM (installed by installCfTriggers).
 *
 * Columns are found by header name, never by letter, so it works whatever the column order.
 * Optional columns (Comms Track, Next Follow_Up Date) are only written when they exist.
 * Script writes never re-fire onEdit, so nothing here can loop. Handles pasted multi-row edits.
 *
 *  1. Company Name or Primary Email edited on a row whose Contact_ID is blank →
 *     next CF-#### ID, and (only where blank) Opt_Out FALSE, Outreach Stage "New",
 *     A_B Variant A/B (alternating by ID, like Code.js), Touch Count 0. The
 *     Active_Template_Preview formula is restored from a neighbouring row if the cell has none.
 *  2. Ask edited → Comms Track "1:1 High-Touch" for Sponsorship, else "Bulk Eligible"
 *     (only when Comms Track is blank or still one of those two auto values).
 *  3. Outreach Stage changed to "Sent (Awaiting Reply)" → Last Contact Date = now and
 *     Next Follow_Up Date = now + COOLDOWN_DAYS (8_Rules_Config).
 */

function onCrmEdit(e: GoogleAppsScript.Events.SheetsOnEdit): void {
  try {
    const range = e && e.range;
    if (!range) return;
    const sheet = range.getSheet();
    // The same spreadsheet trigger also stamps template edits (templates.ts).
    if (cfTabBase(sheet.getName()) === cfTabBase(AUCTION_CFG.SHEETS.TEMPLATES)) {
      cfOnTemplatesEdit(range);
      return;
    }
    if (cfTabBase(sheet.getName()) !== cfTabBase(AUCTION_CFG.SHEETS.CRM)) return;
    const H = cfHeaderRow(sheet);
    const firstRow = Math.max(range.getRow(), H + 1);
    const lastRow = range.getLastRow();
    if (lastRow < H + 1) return;

    const C = AUCTION_CFG.COL;
    const width = Math.max(sheet.getLastColumn(), 1);
    const headers = sheet.getRange(H, 1, 1, width).getValues()[0].map((h) => String(h).trim());
    const col = (h: string) => cfHeaderIndex(headers, h) + 1; // 1-based, 0 = absent (aliases count)
    const c1 = range.getColumn();
    const c2 = range.getLastColumn();
    const touched = (h: string) => {
      const c = col(h);
      return c > 0 && c >= c1 && c <= c2;
    };

    // Cell convention: gray = AI/tool, white = person, gray + bold = person approved AI.
    // Typing over a machine-filled cell makes it a person's value: white.
    [C.FIRST_NAME, C.LAST_NAME, C.HIGHEST_TIER, C.HISTORIC_NOTES, C.AI_SUMMARY].forEach((h) => {
      if (touched(h)) cfStyleRange(sheet.getRange(firstRow, col(h), lastRow - firstRow + 1, 1), 'human');
    });

    const idEdit = touched(C.COMPANY) || touched(C.PRIMARY_EMAIL);
    const askEdit = touched(C.ASK) && col(C.COMMS_TRACK) > 0;
    const stageEdit = touched(C.STAGE);
    const optEdit = touched(C.OPT_OUT);
    const statusEdit = touched(C.EMAIL_STATUS);
    const emailEdit = touched(C.PRIMARY_EMAIL);
    if (!idEdit && !askEdit && !stageEdit && !optEdit && !statusEdit) return;

    const n = lastRow - firstRow + 1;
    const rows = sheet.getRange(firstRow, 1, n, width).getValues();
    const get = (r: number, h: string) => (col(h) ? rows[r][col(h) - 1] : '');
    const str = (r: number, h: string) => String(get(r, h) === null ? '' : get(r, h)).trim();
    const put = (r: number, h: string, v: CfCell) => {
      if (!col(h)) return;
      rows[r][col(h) - 1] = v;
      sheet.getRange(firstRow + r, col(h)).setValue(v);
    };

    if (optEdit) {
      for (let r = 0; r < n; r++) {
        if (!cfTruthy(rows[r][col(C.OPT_OUT) - 1])) continue;
        if (col(C.EMAIL_STATUS)) put(r, C.EMAIL_STATUS, CF_EMAIL_STATUS.UNSUBSCRIBED);
        cfLog('crmEdit', 'OPTED_OUT', `Email Opt Out checked by a person (row ${firstRow + r}, ${str(r, C.CONTACT_ID) || str(r, C.COMPANY)}).`);
      }
    }
    // Email Status set or cleared by a person: white cell, logged; clearing Bounced/Unsubscribed is flagged.
    if (statusEdit) {
      const single = n === 1 && c1 === c2;
      const old = single && e.oldValue !== undefined ? String(e.oldValue).trim() : '';
      cfStyleRange(sheet.getRange(firstRow, col(C.EMAIL_STATUS), n, 1), 'human');
      for (let r = 0; r < n; r++) {
        const now = str(r, C.EMAIL_STATUS);
        const who = `row ${firstRow + r}, ${str(r, C.CONTACT_ID) || str(r, C.COMPANY)}`;
        if (now === CF_EMAIL_STATUS.OPTED_IN && old !== now) {
          cfLog('crmEdit', 'OPTED_IN', `Email Status set to Opted in by a person (${who}).`);
        } else if (now === CF_EMAIL_STATUS.UNSUBSCRIBED && old !== now) {
          cfLog('crmEdit', 'OPTED_OUT', `Email Status set to Unsubscribed by a person (${who}).`);
        } else if (!now && old && old !== CF_EMAIL_STATUS.OPTED_IN) {
          const risky = old === CF_EMAIL_STATUS.BOUNCED || old === CF_EMAIL_STATUS.UNSUBSCRIBED;
          cfLog('crmEdit', 'STATUS_OVERRIDE', `Email Status "${old}" cleared by a person (${who}); emails allowed again.${risky ? ' Not recommended: the address failed or the person asked to stop.' : ''}`, undefined, { review: risky });
        }
      }
    }
    // A new address gets a fresh start: clear Bounced / Invalid address (not Unsubscribed).
    if (emailEdit && col(C.EMAIL_STATUS)) {
      for (let r = 0; r < n; r++) {
        const st = str(r, C.EMAIL_STATUS);
        if (st === CF_EMAIL_STATUS.BOUNCED || st === CF_EMAIL_STATUS.INVALID) put(r, C.EMAIL_STATUS, '');
      }
    }
    // An existing contact's email changed to one another contact already has → merge them.
    if (emailEdit && !idEdit) {
      const ids: string[] = [];
      for (let r = 0; r < n; r++) if (str(r, C.CONTACT_ID) && str(r, C.PRIMARY_EMAIL)) ids.push(str(r, C.CONTACT_ID));
      ids.forEach((id) => {
        try {
          cfMergeByEmail(id, 'crmEdit');
        } catch (e) {
          cfLog('crmEdit', 'WARN', `Merge check failed for ${id}: ${e}`);
        }
      });
    }
    if (idEdit && col(C.CONTACT_ID)) {
      const needId: number[] = [];
      for (let r = 0; r < n; r++) {
        if (!str(r, C.CONTACT_ID) && (str(r, C.COMPANY) || str(r, C.PRIMARY_EMAIL))) needId.push(r);
      }
      if (needId.length) {
        cfAssignNewContactIds(sheet, col, needId.map((r) => firstRow + r), firstRow, put, str);
        // Same email as another contact → merged automatically (merge rules in contacts.ts).
        // Same company name only → flagged (note + log), never merged.
        try {
          const crm = new CfTable(AUCTION_CFG.SHEETS.CRM);
          const fresh = crm.rows().filter((x) => needId.some((r) => firstRow + r === x.rowNumber));
          const toMerge: string[] = [];
          fresh.forEach((x) => {
            const hit = cfFindDuplicate(crm, x.str(C.PRIMARY_EMAIL), x.str(C.COMPANY), x.rowNumber);
            if (!hit) return;
            if (/^same email/.test(hit.why)) toMerge.push(x.str(C.CONTACT_ID));
            else cfFlagDuplicate(x, hit);
          });
          toMerge.forEach((id) => cfMergeByEmail(id, 'crmEdit'));
        } catch (e) {
          cfLog('crmEdit', 'WARN', 'Duplicate check failed: ' + e);
        }
      }
    }

    if (askEdit) {
      const auto = [AUCTION_CFG.HIGH_TOUCH_TRACK, AUCTION_CFG.BULK_TRACK] as string[];
      for (let r = 0; r < n; r++) {
        const ask = str(r, C.ASK);
        if (!ask) continue;
        const current = str(r, C.COMMS_TRACK);
        if (current && auto.indexOf(current) === -1) continue; // hand-set custom track: keep it
        const track = ask.toLowerCase() === 'sponsorship' ? AUCTION_CFG.HIGH_TOUCH_TRACK : AUCTION_CFG.BULK_TRACK;
        if (track !== current) put(r, C.COMMS_TRACK, track);
      }
    }

    if (stageEdit) {
      // Single-cell edit: only stamp on a real change. Multi-cell paste has no oldValue.
      const single = n === 1 && c1 === c2;
      const old = single && e.oldValue !== undefined ? String(e.oldValue).trim() : null;
      const now = new Date();
      let followUp: Date | null = null;
      // A yes recorded by hand (met in person, phone): start the gift the same way an email yes does.
      for (let r = 0; r < n; r++) {
        if (str(r, C.STAGE) !== AUCTION_CFG.STAGE.COMMITTED || old === AUCTION_CFG.STAGE.COMMITTED) continue;
        const id = str(r, C.CONTACT_ID);
        if (id) cfStartGiftFromCrm(id, '', 'crmEdit');
      }
      for (let r = 0; r < n; r++) {
        if (str(r, C.STAGE) !== AUCTION_CFG.STAGE.SENT) continue;
        if (old === AUCTION_CFG.STAGE.SENT) continue;
        put(r, C.LAST_CONTACT, now);
        put(r, C.LAST_TOUCH_CHANNEL, 'Email');
        if (col(C.NEXT_FOLLOW_UP)) {
          if (!followUp) followUp = cfAddDays(now, cfRules().COOLDOWN_DAYS);
          put(r, C.NEXT_FOLLOW_UP, followUp);
        }
      }
    }
  } catch (err) {
    cfLog('crmEdit', 'ERROR', String((err as Error).stack || err));
  }
}

/**
 * Gives each listed row the next CF-#### Contact_ID (max existing + 1, under the script lock so
 * two quick edits never get the same number) and fills the new-row defaults where blank.
 */
function cfAssignNewContactIds(
  sheet: GoogleAppsScript.Spreadsheet.Sheet,
  col: (h: string) => number,
  sheetRows: number[],
  firstRow: number,
  put: (r: number, h: string, v: CfCell) => void,
  str: (r: number, h: string) => string,
): void {
  const C = AUCTION_CFG.COL;
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) {
    cfLog('crmEdit', 'SKIPPED', `Could not get the lock to assign Contact_IDs for rows ${sheetRows.join(', ')}; fill them in by hand or re-edit the row.`);
    return;
  }
  try {
    const last = sheet.getLastRow();
    const D = cfDataRow(sheet);
    let max = 0;
    sheet
      .getRange(D, col(C.CONTACT_ID), Math.max(last - D + 1, 1), 1)
      .getValues()
      .forEach((v) => {
        const m = String(v[0]).trim().match(/^CF-(\d+)$/i);
        if (m) max = Math.max(max, parseInt(m[1], 10));
      });

    sheetRows.forEach((rowNum) => {
      const r = rowNum - firstRow;
      // Re-check: another edit may have filled it while we waited for the lock.
      if (String(sheet.getRange(rowNum, col(C.CONTACT_ID)).getValue()).trim()) return;
      max++;
      const id = 'CF-' + String(max).padStart(4, '0');
      put(r, C.CONTACT_ID, id);
      if (!str(r, C.OPT_OUT)) put(r, C.OPT_OUT, false);
      if (!str(r, C.STAGE)) put(r, C.STAGE, AUCTION_CFG.STAGE.NEW);
      if (!str(r, C.AB_VARIANT)) put(r, C.AB_VARIANT, max % 2 === 0 ? 'A' : 'B');
      if (!str(r, C.TOUCH_COUNT)) put(r, C.TOUCH_COUNT, 0);
      if (col(C.DATE_ADDED) && !str(r, C.DATE_ADDED)) put(r, C.DATE_ADDED, new Date());
      // New contacts start as Opted in (gray = the tool's default, not a person's confirmation).
      if (col(C.EMAIL_STATUS) && !str(r, C.EMAIL_STATUS)) {
        put(r, C.EMAIL_STATUS, CF_EMAIL_STATUS.OPTED_IN);
        cfStyleRange(sheet.getRange(rowNum, col(C.EMAIL_STATUS)), 'ai');
      }
      cfRestorePreviewFormula(sheet, col(C.TEMPLATE_PREVIEW), rowNum);
      cfLog('crmEdit', 'CONTACT_ID_ASSIGNED', `${id} assigned to row ${rowNum} (${str(r, C.COMPANY) || str(r, C.PRIMARY_EMAIL)}).`, undefined, {
        newStage: str(r, C.STAGE),
      });
    });
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }
}

/**
 * If the row's Active_Template_Preview cell has no formula and is blank, copies the formula
 * (relative, R1C1) from the nearest row below or above that has one. A typed Template_ID is
 * an explicit choice and is left alone.
 */
function cfRestorePreviewFormula(sheet: GoogleAppsScript.Spreadsheet.Sheet, c: number, rowNum: number): void {
  if (!c) return;
  const cell = sheet.getRange(rowNum, c);
  if (cell.getFormula() || String(cell.getValue()).trim()) return;
  const last = sheet.getLastRow();
  for (const other of [rowNum + 1, rowNum - 1, rowNum + 2, rowNum - 2]) {
    if (other < 2 || other > last) continue;
    const f = sheet.getRange(other, c).getFormulaR1C1();
    if (f) {
      cell.setFormulaR1C1(f);
      return;
    }
  }
}
