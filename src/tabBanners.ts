/**
 * tabBanners.ts — the one-line "About this tab" banner in row 1 of each data tab.
 *
 * Headers sit in row 2 and data starts in row 3 once a banner exists. All code finds the
 * header row with cfHeaderRow() (sheets.ts), so tabs work with or without a banner.
 * Texts are written to read true whether the tab is empty or full.
 * Dashboard and Read_Me get no banner (they explain themselves).
 */
const CF_TAB_BANNERS: { [tabBase: string]: string } = {
  Master_CRM:
    'About this tab: every donor and prospect, newest on top. Add people with School Auction → 1. Add a contact; set Outreach Stage to Queued to get a draft, or On Hold to park someone. Gray cells were filled by AI.',
  Name_Review:
    "About this tab: names the AI wasn't sure about (empty means nothing to check). Look at the email, fix the FINAL First/Last Name if wrong (that's what goes to 1_Master_CRM), then pick an Action. Status turns green when 1_Master_CRM is updated.",
  Templates_and_Tests:
    'About this tab: one row per email template. Edit Subject and Body (merge tags are in Read_Me); Sent, Reply and Committed fill in on their own.',
  OneCause_Sync:
    "About this tab: the gift tracker. A row appears within 15 minutes of a donor saying yes; the nightly sync moves it through the OneCause stages. Don't edit Gift_Stage by hand.",
  Agent_Log: 'About this tab: every automated action, newest on top. Read only; Review = Yes marks lines worth a look.',
  Rules_Config: 'About this tab: settings for limits, owners, roles, links and dropdown lists. Admins edit the Value column; changes apply on the next run.',
  Send_History:
    'About this tab: every email sent and what happened next, rebuilt from 6_Agent_Log on each dashboard refresh. View only; click Template or Gmail to open the source.',
  Send_Batches:
    'About this tab: one row per bulk email (Broadcast or Nurture template). Use School Auction → 6. Start a bulk send, pick a template and filters, check the Sample, then tick Launch. Untick to pause.',
  Historic_Archive: 'About this tab: raw 2024–2026 records from the old sheet. Reference only; nothing here is emailed.',
};
// Keyed by full name too, for sendHistory.ts.
CF_TAB_BANNERS['7_Send_History'] = CF_TAB_BANNERS.Send_History;

/** Writes the banner into row 1 (row must already be free) and styles it. */
function cfWriteBanner(sheet: GoogleAppsScript.Spreadsheet.Sheet, text: string, width: number): void {
  if (!text) return;
  const frozenCols = sheet.getFrozenColumns();
  // Merging across the frozen-column edge errors, so stay inside the frozen area when there is one.
  const span = Math.max(1, frozenCols > 0 ? frozenCols : Math.min(Math.max(width, 1), 8));
  // Unmerge the whole row first: a merge can grow past the span when a column is inserted inside it.
  sheet.getRange(1, 1, 1, Math.max(sheet.getMaxColumns(), 1)).breakApart();
  const row = sheet.getRange(1, 1, 1, Math.max(span, 1));
  if (span > 1) row.merge();
  sheet.getRange(1, 1, 1, Math.max(sheet.getMaxColumns(), 1)).setBackground('#F8F9FA');
  sheet
    .getRange(1, 1)
    .setValue(text)
    .setFontStyle('italic')
    .setFontWeight('normal')
    .setFontColor('#5F6368')
    .setFontSize(10)
    .setWrap(true)
    .setVerticalAlignment('middle');
}

/** Admin → Setup → Add or refresh tab banners. Safe to run again. */
function cfEnsureBanners(): number {
  let added = 0;
  SpreadsheetApp.getActive()
    .getSheets()
    .forEach((sh) => {
      const base = cfTabBase(sh.getName());
      const key = Object.keys(CF_TAB_BANNERS).filter((k) => k.toLowerCase() === base)[0];
      const text = key ? CF_TAB_BANNERS[key] : '';
      if (!text || base === 'send_history') return; // history writes its own banner on rebuild
      cfResetHeaderRowCache();
      const hasBanner = cfHeaderRow(sh) === 2;
      if (!hasBanner) {
        const frozen = sh.getFrozenRows();
        sh.insertRowBefore(1);
        sh.setFrozenRows(Math.max(frozen, 1) + 1);
        added++;
      }
      cfWriteBanner(sh, text, sh.getLastColumn());
    });
  cfResetHeaderRowCache();
  try {
    cfRefreshSendHistory();
  } catch (e) {
    cfLog('tabBanners', 'WARN', 'Send history not rebuilt: ' + e);
  }
  return added;
}

function menuEnsureBanners(): void {
  const n = cfEnsureBanners();
  SpreadsheetApp.getActive().toast(n ? `Added ${n} tab banner(s).` : 'Banners refreshed.', 'School Auction', 5);
}
