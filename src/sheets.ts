/**
 * sheets.ts — header-based sheet access and the 6_Agent_Log writer.
 * Rows are addressed by header name, so column order in the sheet can change freely.
 */

type CfCell = string | number | boolean | Date | null;

/**
 * Other names a column may carry in the sheet (canonical name → alternatives). Lets the code
 * survive header renames done by hand or by other tools. Add a line here when a header is renamed.
 */
const CF_HEADER_ALIASES: { [canonical: string]: string[] } = {
  // Dec 15: year-free headers so the sheet works past 2027 (cfRenameYearHeaders renames the live tab).
  Owner: ['2027 Legacy Owner'],
  'Outreach Stage': ['2027 Stage'],
  'Last Auction Stats': ['2026_Auction_Stats', '2026 Auction Stats'],
  'Lot URL': ['2027 Product LP URL', '2027_Lot_URL', '2027 Lot URL'],
  'Bid Activity': ['2027 Bid Activity', '2027_Live_Momentum', '2027 Live Momentum'],
  Ask: ['Goal'],
  Opt_Out: ['Email Opt Out'],
  Ask_Type: ['Goal_Type'],
  'Last Touch Date': ['Last Contact Date'],
  'Email Template': ['A_B Variant'],
  'Last Donation Value': ['Highest Historic Tier_Value'],
  // 2_Name_Review headers renamed Dec 9 (nameParser.ts cfEnsureNameReviewHelp renames the live tab).
  'FINAL First Name (edit if wrong)': ['Final First Name'],
  'FINAL Last Name (edit if wrong)': ['Final Last Name'],
  'Tool check: First Name in CRM': ['First Name in CRM'],
  'Tool check: Last Name in CRM': ['Last Name in CRM'],
};

/** 0-based index of a header in a header row, trying its aliases too; -1 if absent. */
function cfHeaderIndex(headers: string[], name: string): number {
  const names = [name].concat(CF_HEADER_ALIASES[name] || []);
  for (const n of names) {
    const i = headers.indexOf(n);
    if (i !== -1) return i;
  }
  return -1;
}

/**
 * Tabs may have a one-line banner above the headers ("About this tab: …", tabBanners.ts).
 * The header row is then 2 and data starts at row 3; otherwise headers are row 1, data row 2.
 * Detected per tab (cached per run), so code works with or without banners.
 */
const CF_BANNER_PREFIX = 'About this tab';
let CF_HEADER_ROW_CACHE: { [sheetId: number]: number } = {};

function cfHeaderRow(sheet: GoogleAppsScript.Spreadsheet.Sheet): number {
  const id = sheet.getSheetId();
  if (CF_HEADER_ROW_CACHE[id]) return CF_HEADER_ROW_CACHE[id];
  const a1 = sheet.getLastRow() ? String(sheet.getRange(1, 1).getValue() || '').trim() : '';
  const row = a1.toLowerCase().indexOf(CF_BANNER_PREFIX.toLowerCase()) === 0 ? 2 : 1;
  CF_HEADER_ROW_CACHE[id] = row;
  return row;
}

/** First data row (the row right under the headers). */
function cfDataRow(sheet: GoogleAppsScript.Spreadsheet.Sheet): number {
  return cfHeaderRow(sheet) + 1;
}

function cfResetHeaderRowCache(): void {
  CF_HEADER_ROW_CACHE = {};
}

class CfTable {
  readonly sheet: GoogleAppsScript.Spreadsheet.Sheet;
  readonly headers: string[];
  readonly headerRow: number;
  readonly dataRow: number;
  private readonly index: { [header: string]: number } = {};

  constructor(sheetName: string) {
    const sheet = cfSheet(sheetName);
    if (!sheet) throw new Error(`Sheet "${sheetName}" not found.`);
    this.sheet = sheet;
    this.headerRow = cfHeaderRow(sheet);
    this.dataRow = this.headerRow + 1;
    const lastCol = Math.max(sheet.getLastColumn(), 1);
    this.headers = sheet.getRange(this.headerRow, 1, 1, lastCol).getValues()[0].map((h) => String(h).trim());
    this.headers.forEach((h, i) => {
      if (h) this.index[h] = i;
    });
    Object.keys(CF_HEADER_ALIASES).forEach((name) => {
      if (name in this.index) return;
      const i = cfHeaderIndex(this.headers, name);
      if (i !== -1) this.index[name] = i;
    });
  }

  has(header: string): boolean {
    return header in this.index;
  }

  col(header: string): number {
    const i = this.index[header];
    if (i === undefined) throw new Error(`Column "${header}" not found in "${this.sheet.getName()}".`);
    return i;
  }

  /** All data rows (from the row under the headers down). */
  rows(): CfRow[] {
    const lastRow = this.sheet.getLastRow();
    if (lastRow < this.dataRow) return [];
    const values = this.sheet.getRange(this.dataRow, 1, lastRow - this.dataRow + 1, this.headers.length).getValues();
    return values.map((v, i) => new CfRow(this, i + this.dataRow, v as CfCell[]));
  }

  /**
   * Adds a row given as { header: value }; unknown headers are ignored. Newest rows go at the
   * top (row 2) by default; pass atTop = false to add at the bottom (e.g. template rows).
   */
  append(record: { [header: string]: CfCell }, atTop = true): void {
    // Keys may be canonical names (e.g. Opt_Out for "Email Opt Out"): resolve them like col().
    const out: CfCell[] = this.headers.map(() => '');
    Object.keys(record).forEach((k) => {
      if (this.has(k)) out[this.col(k)] = record[k];
    });
    if (!atTop) {
      this.sheet.appendRow(out);
      return;
    }
    cfInsertTopRows(this.sheet, 1);
    this.sheet.getRange(this.dataRow, 1, 1, out.length).setValues([out]);
  }
}

class CfRow {
  constructor(
    readonly table: CfTable,
    readonly rowNumber: number,
    private readonly values: CfCell[],
  ) {}

  get(header: string): CfCell {
    if (!this.table.has(header)) return null;
    return this.values[this.table.col(header)];
  }

  str(header: string): string {
    const v = this.get(header);
    return v === null || v === undefined ? '' : String(v).trim();
  }

  /** Writes one cell immediately and keeps the in-memory copy in sync. */
  set(header: string, value: CfCell): void {
    const c = this.table.col(header);
    this.values[c] = value;
    this.table.sheet.getRange(this.rowNumber, c + 1).setValue(value);
  }

  /** Header → value map for copying the row or filling template placeholders. */
  toRecord(): { [header: string]: CfCell } {
    const rec: { [header: string]: CfCell } = {};
    this.table.headers.forEach((h, i) => {
      if (h) rec[h] = this.values[i];
    });
    return rec;
  }
}

/**
 * A tab by name. If the exact name is missing, matches the same name with a different number
 * prefix ("5_Rules_Config" finds "8_Rules_Config"), so renumbering tabs never breaks the scripts.
 */
function cfSheet(name: string): GoogleAppsScript.Spreadsheet.Sheet | null {
  const ss = cfSpreadsheet();
  const exact = ss.getSheetByName(name);
  if (exact) return exact;
  const base = cfTabBase(name);
  return ss.getSheets().filter((s) => cfTabBase(s.getName()) === base)[0] || null;
}

/** "8_Rules_Config" → "rules_config". */
function cfTabBase(name: string): string {
  // "6_Agent_Log" → "agent_log"; decorations like "<<Read_Me>>" are ignored too.
  return String(name).trim().replace(/^[^A-Za-z0-9]+|[^A-Za-z0-9]+$/g, '').replace(/^\d+_/, '').toLowerCase();
}

/**
 * Inserts n empty rows right under the header (newest entries on top) and gives them the
 * formatting and dropdowns of the first existing data row (not the header's).
 */
function cfInsertTopRows(sheet: GoogleAppsScript.Spreadsheet.Sheet, n: number): void {
  const H = cfHeaderRow(sheet);
  const hadData = sheet.getLastRow() >= H + 1;
  sheet.insertRowsAfter(H, n);
  const width = sheet.getMaxColumns();
  const target = sheet.getRange(H + 1, 1, n, width);
  if (hadData) {
    const source = sheet.getRange(H + 1 + n, 1, 1, width);
    source.copyTo(target, SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);
    source.copyTo(target, SpreadsheetApp.CopyPasteType.PASTE_DATA_VALIDATION, false);
  } else {
    target.setFontWeight('normal').setBackground(null);
  }
}

function cfSpreadsheet(): GoogleAppsScript.Spreadsheet.Spreadsheet {
  // Bound script: use the active spreadsheet; time-driven triggers fall back to the ID.
  return SpreadsheetApp.getActiveSpreadsheet() || SpreadsheetApp.openById(AUCTION_CFG.SPREADSHEET_ID);
}

function cfTruthy(v: CfCell): boolean {
  if (v === true) return true;
  const s = String(v === null || v === undefined ? '' : v).trim().toLowerCase();
  return s === 'true' || s === 'yes' || s === 'y' || s === '1';
}

function cfNormalizeEmail(s: string): string {
  const m = String(s || '').match(/[^\s<>"]+@[^\s<>"]+/);
  return m ? m[0].toLowerCase() : '';
}

function cfNormalizeCompany(s: string): string {
  return String(s || '')
    .toLowerCase()
    .replace(/&/g, ' and ')
    .replace(/\b(inc|llc|ltd|co|corp|corporation|company|the)\b\.?/g, ' ')
    .replace(/[^a-z0-9]+/g, ' ')
    .trim();
}

/**
 * 6_Agent_Log uses the same 11 columns Code.js writes (by position), so both share one log:
 * Timestamp | Run_ID | Contact_ID | Company Name | Gmail Thread ID | Action | Old Stage | New Stage | Confidence | Details | Needs Human Review
 */
const CF_LOG_HEADERS = [
  'Timestamp', 'Run_ID', 'Contact_ID', 'Company Name', 'Gmail Thread ID', 'Action',
  'Old Stage', 'New Stage', 'Confidence', 'Details', 'Needs Human Review',
];

/** Evaluated once per Apps Script execution, so every log line of one run shares a Run_ID. */
const CF_RUN_STARTED = new Date();

type CfLogExtra = { oldStage?: string; newStage?: string; confidence?: number; review?: boolean };

function cfLog(module: string, action: string, details: string, row?: CfRow, extra: CfLogExtra = {}): void {
  const sheet = cfSheet(AUCTION_CFG.SHEETS.LOG);
  if (!sheet) return;
  if (sheet.getLastRow() === 0) sheet.appendRow(CF_LOG_HEADERS);
  const C = AUCTION_CFG.COL;
  // Newest log line on top (row 2).
  cfInsertTopRows(sheet, 1);
  sheet.getRange(cfDataRow(sheet), 1, 1, CF_LOG_HEADERS.length).setValues([[
    new Date(),
    `${module.toUpperCase()}-${Utilities.formatDate(CF_RUN_STARTED, Session.getScriptTimeZone(), 'yyyyMMdd-HHmmss')}`,
    row ? cfRowKey(row) : '',
    row ? row.str(C.COMPANY) : '',
    row ? row.str(C.THREAD_ID) : '',
    action,
    extra.oldStage === undefined ? '' : extra.oldStage,
    extra.newStage === undefined ? '' : extra.newStage,
    extra.confidence === undefined ? '' : extra.confidence,
    String(details).slice(0, 5000),
    extra.review ? 'Yes' : 'No',
  ]]);
}

/** Contact_ID, or "row N" when it is blank. Used as the log key for touch history. */
function cfRowKey(row: CfRow): string {
  return row.str(AUCTION_CFG.COL.CONTACT_ID) || `row ${row.rowNumber}`;
}

type CfLogIndex = { firstTouch: { [rowKey: string]: Date }; draftsToday: number };

/**
 * Reads 6_Agent_Log once: the first TOUCH_SENT per contact (for MAX_WINDOW_DAYS) and the
 * number of DRAFT_CREATED lines today (for DAILY_DRAFT_CAP). No extra CRM columns needed.
 */
function cfReadLogIndex(): CfLogIndex {
  const out: CfLogIndex = { firstTouch: {}, draftsToday: 0 };
  const sheet = cfSheet(AUCTION_CFG.SHEETS.LOG);
  if (!sheet || sheet.getLastRow() < cfDataRow(sheet)) return out;
  const tz = Session.getScriptTimeZone();
  const today = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');
  const D = cfDataRow(sheet);
  sheet
    .getRange(D, 1, sheet.getLastRow() - D + 1, 6)
    .getValues()
    .forEach((v) => {
      const ts = v[0];
      if (!(ts instanceof Date)) return;
      const key = String(v[2]).trim();
      const action = String(v[5]).trim();
      if (action === 'TOUCH_SENT' && key) {
        if (!out.firstTouch[key] || ts < out.firstTouch[key]) out.firstTouch[key] = ts;
      } else if (action === 'DRAFT_CREATED' && Utilities.formatDate(ts, tz, 'yyyy-MM-dd') === today) {
        out.draftsToday++;
      }
    });
  return out;
}

/**
 * Cell → Date, or null. A bare year ("2026", backfilled from the legacy sheet when no exact
 * date was known) is not a usable date for cooldowns or sent-mail lookups, so it returns null.
 */
function cfAsDate(v: CfCell): Date | null {
  if (v === null || v === undefined || v === '') return null;
  if (/^\d{4}$/.test(String(v).trim())) return null;
  const d = v instanceof Date ? v : new Date(String(v));
  return isNaN(d.getTime()) ? null : d;
}

function cfDaysBetween(from: Date, to: Date): number {
  return (to.getTime() - from.getTime()) / 86400000;
}

function cfAddDays(d: Date, days: number): Date {
  return new Date(d.getTime() + days * 86400000);
}

/** Gmail message ID of the outreach draft in Draft Link, or ''. */
function cfDraftMsgId(row: CfRow): string {
  const m = row.str(AUCTION_CFG.COL.DRAFT_LINK).match(/compose=([A-Za-z0-9]+)/);
  return m ? m[1] : '';
}

/** Runs fn under a script lock so manual runs and triggers never overlap. */
function cfWithLock<T>(name: string, fn: () => T): T | undefined {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) {
    cfLog(name, 'SKIPPED', 'Another run is in progress.');
    return undefined;
  }
  try {
    return fn();
  } catch (e) {
    cfLog(name, 'ERROR', String((e as Error).stack || e));
    throw e;
  } finally {
    lock.releaseLock();
  }
}

/**
 * Who wrote a name: 'ai' = filled by the name tool (gray cell), 'human' = typed or confirmed by a
 * person (white cell). Used in 1_Master_CRM First/Last Name and in 2_Name_Review.
 */
const CF_AI_FILL = '#F3F4F6';
const CF_HUMAN_FILL = '#FFFFFF';

/**
 * Who filled a cell: 'ai' = gray; 'human' = white; 'approved' = gray + bold (a person reviewed
 * and kept the AI's value). Formatting never reaches email drafts: they are built from plain values.
 */
type CfCellSource = 'ai' | 'human' | 'approved';

function cfStyleRange(range: GoogleAppsScript.Spreadsheet.Range, by: CfCellSource): void {
  range
    .setBackground(by === 'human' ? CF_HUMAN_FILL : CF_AI_FILL)
    .setFontColor('#000000')
    .setFontStyle('normal')
    .setFontWeight(by === 'approved' ? 'bold' : 'normal');
}

/** Styles one cell of a row by header (no-op if the column is missing). */
function cfStyleCell(table: CfTable, rowNumber: number, header: string, by: CfCellSource): void {
  if (!table.has(header)) return;
  cfStyleRange(table.sheet.getRange(rowNumber, table.col(header) + 1), by);
}
