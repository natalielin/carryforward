/**
 * menu.ts — the only onOpen() in the project, the "School Auction" menu, and trigger setup.
 *
 * syncFromLegacySheet() lives unchanged in Code.js; it is only declared here so
 * TypeScript knows it exists. Apps Script shares one global scope across files, so
 * Code.js must never define its own onOpen() (scripts/build.mjs fails the build if it does).
 */
declare function syncFromLegacySheet(): unknown;

function onOpen(): void {
  const ui = SpreadsheetApp.getUi();
  ui.createMenu('School Auction')
    // Volunteer tasks, in workflow order.
    .addItem('1. Add a contact', 'menuAddContact')
    .addItem('2. Suggest names for new contacts', 'menuSuggestNames')
    .addItem('3. Queue contacts (pick who)', 'menuQueueDialog')
    .addItem('4. Start drafting now (every Queued contact)', 'menuGenerateDrafts')
    .addItem('5. Check for new replies now', 'menuScanReplies')
    .addItem('6. Start a bulk send', 'menuNewBatch')
    .addSeparator()
    .addSubMenu(
      ui
        .createMenu('Admin')
        // Normally automatic; run now to skip the wait.
        .addSubMenu(
          ui
            .createMenu('Run now')
            .addItem('Sync with OneCause (normally nightly)', 'menuSyncOneCause')
            .addItem('Refresh dashboard (normally after each reply check)', 'refreshDashboard')
            .addItem('Update contact history and engagement scores', 'menuUpdateContactHistory')
            .addItem('Import templates from the doc', 'menuImportTemplatesFromDoc')
            .addItem('Create a campaign link (UTM + QR)', 'menuCampaignBuilder')
            .addItem('Import volunteer intake sheet (normally hourly)', 'menuImportVolunteerSheet')
            .addItem('Make OneCause import file', 'menuBuildOneCauseImport')
            .addItem('Mark OneCause import as uploaded', 'menuMarkOneCauseUploaded'),
        )
        .addSubMenu(
          ui
            .createMenu('Setup')
            .addItem('Install automatic triggers', 'installCfTriggers')
            .addItem('Add or refresh tab banners', 'menuEnsureBanners')
            .addItem('Apply sheet updates (after a code update)', 'menuApplySheetUpdates')
            .addItem('Create volunteer intake form', 'menuCreateVolunteerForm')
            .addItem('Create volunteer intake sheet', 'menuCreateVolunteerSheet')
            .addItem('Import from legacy sheet', 'menuRunMigration')
            .addItem('Rebuild Last Donation Value (preview first)', 'rebuildLastDonationValue')
            .addItem('Show current rules', 'menuShowRules'),
        )
        .addSubMenu(
          ui
            .createMenu('Troubleshoot')
            .addItem('Test AI connection', 'menuTestAi')
            .addItem('Test OneCause connection', 'menuTestOneCause')
            .addItem('Find possible duplicates', 'menuFindDuplicates')
            .addItem('Merge contacts with the same email (preview first)', 'menuMergeDuplicateEmails')
            .addItem('Check all email addresses', 'menuCheckAllEmails')
            .addItem('Save OneCause sample records (creates a tab with donor details)', 'saveOneCauseSamples'),
        ),
    )
    .addSeparator()
    .addItem('How to use this sheet', 'menuOpenReadMe')
    .addToUi();
}

/** Opens the Read_Me tab. */
function menuOpenReadMe(): void {
  const sheet = cfSheet('Read_Me');
  if (sheet) sheet.activate();
  else SpreadsheetApp.getUi().alert('The Read_Me tab was not found.');
}

function menuRunMigration(): void {
  if (typeof syncFromLegacySheet !== 'function') {
    SpreadsheetApp.getUi().alert('syncFromLegacySheet() was not found. Make sure Code.js is pushed with the project.');
    return;
  }
  // Same lock as the triggers: Code.js rewrites the whole 1_Master_CRM range at once,
  // so it must never run while drafts or reply scans are writing single cells.
  const ran = cfWithLock('migration', () => {
    syncFromLegacySheet();
    return true;
  });
  if (!ran) {
    cfToast('Another School Auction job is running. Try the migration again in a minute.');
    return;
  }
  cfLog('menu', 'MIGRATION_RUN', 'syncFromLegacySheet() completed.');
  cfToast('Migration from legacy sheet finished.');
}

function menuQueueBulkOutreach(): void {
  const r = queueEligibleBulkOutreach();
  cfToast(`Queued ${r.queued} rows. ${r.capped} rows reached the ${cfRules().MAX_TOUCHES}-touch cap or the ${cfRules().MAX_WINDOW_DAYS}-day window.`);
}

function menuGenerateDrafts(): void {
  const n = cfRequestDraftsNow();
  if (n < 0) {
    cfToast(`Requested. Drafts for every Queued contact appear within a minute in the Drafts folder of ${AUCTION_CFG.INBOX} and in each row's Draft Link.`);
    return;
  }
  const waiting = CF_DRAFT_TEST_WAITING;
  if (waiting) {
    SpreadsheetApp.getUi().alert(
      'Test mode is on',
      `Created ${n} draft(s), for TEST- contacts only. ${waiting} other Queued contact(s) were NOT drafted.\n\nTo draft them, clear DRAFT_TEST_ONLY_PREFIX in 8_Rules_Config, then run this again. Drafts appear in the Drafts folder of ${AUCTION_CFG.INBOX} (not the inbox) and in each row's Draft Link.`,
      SpreadsheetApp.getUi().ButtonSet.OK,
    );
    return;
  }
  if (n === 0) {
    SpreadsheetApp.getUi().alert(
      'No drafts made',
      'No contact could be drafted. Either none is Queued (use menu 3 to queue contacts first), today\'s DAILY_DRAFT_CAP was reached, or the Queued contacts are stopped (Email Status, touch limit or cooldown). 6_Agent_Log shows the reason for each.',
      SpreadsheetApp.getUi().ButtonSet.OK,
    );
    return;
  }
  const more = n >= CF_MAX_DRAFTS_PER_RUN ? ` The rest are being drafted ${CF_MAX_DRAFTS_PER_RUN} at a time, about one batch a minute.` : '';
  cfToast(`Created ${n} Gmail draft(s). They're in the Drafts folder of ${AUCTION_CFG.INBOX} and in each row's Draft Link.${more}`);
}

function menuScanReplies(): void {
  const r = scanGmailReplies();
  cfToast(`Counted ${r.touches} sent emails as touches. Processed ${r.replies} new replies. See 6_Agent_Log.`);
}

function menuSyncOneCause(): void {
  const r = syncWithOneCause();
  cfToast(
    `OneCause: ${r.csv} committed row(s) now "Ready for CSV Export". ` +
      `${r.matched} CRM row(s) set to "In OneCause". ${r.gifts || 0} gift(s) tracked in 5_OneCause_Sync; Dashboard refreshed.`,
  );
}

function menuSuggestNames(): void {
  const r = suggestNamesFromEmails();
  cfToast(
    `Names: ${r.named} filled, ${r.defaulted} set to "[Company] Team", ${r.flagged} sent to ${CF_NAME.REVIEW_SHEET} for review.`,
  );
}

/** Checks the AI key and model with one tiny call. Never shows the key itself. */
function menuTestAi(): void {
  const ui = SpreadsheetApp.getUi();
  let found: { key: string; name: string };
  try {
    found = cfLlmKey();
  } catch (e) {
    ui.alert('AI connection: no key', String((e as Error).message), ui.ButtonSet.OK);
    return;
  }
  const masked = `${found.key.slice(0, 7)}…${found.key.slice(-4)}`;
  try {
    const reply = cfLlmText('Reply with exactly: OK', 'Connection test', 10);
    cfLog('menu', 'AI_TEST_OK', `Key in Script Property ${found.name}; model replied "${reply}".`);
    ui.alert('AI connection works', `Key found in Script Property ${found.name} (${masked}).\nModel ${AUCTION_CFG.LLM_MODELS.anthropic} replied: ${reply}`, ui.ButtonSet.OK);
  } catch (e) {
    const msg = String((e as Error).message);
    const hint = /HTTP 401/.test(msg)
      ? 'The key was rejected. Create a new key in the Anthropic Console and paste it into the Script Property.'
      : /credit balance|billing/i.test(msg)
        ? 'The key works but the Anthropic account has no credits. Add credits in the Anthropic Console → Billing.'
        : /HTTP 404|model/i.test(msg)
          ? 'The model name was not found for this key.'
          : 'See the error below.';
    cfLog('menu', 'AI_TEST_FAILED', `${found.name}: ${msg.slice(0, 300)}`);
    ui.alert('AI connection failed', `Key found in Script Property ${found.name} (${masked}).\n${hint}\n\n${msg.slice(0, 400)}`, ui.ButtonSet.OK);
  }
}

/** Lists OneCause events to confirm the key and Org ID work and to find ONECAUSE_EVENT_ID. */
function menuTestOneCause(): void {
  const ui = SpreadsheetApp.getUi();
  try {
    const summary = cfOcTestConnection();
    cfLog('menu', 'ONECAUSE_TEST_OK', summary.split('\n')[0]);
    ui.alert('OneCause connection works', summary, ui.ButtonSet.OK);
  } catch (e) {
    const msg = String((e as Error).message);
    cfLog('menu', 'ONECAUSE_TEST_FAILED', msg.slice(0, 400));
    ui.alert('OneCause connection failed', msg.slice(0, 900), ui.ButtonSet.OK);
  }
}

function menuShowRules(): void {
  const r = cfRules();
  const owners = Object.keys(r.ownerRows).map((n) => `${n}${r.ownerEmails[n] ? '' : ' (blank)'}`);
  const routes = Object.keys(r.categoryOwners).map((c) => `${c} → ${r.categoryOwners[c]}`);
  SpreadsheetApp.getUi().alert(
    'School Auction rules (edit in 8_Rules_Config)',
    [
      `COOLDOWN_DAYS: ${r.COOLDOWN_DAYS}`,
      `MAX_TOUCHES: ${r.MAX_TOUCHES}`,
      `MAX_WINDOW_DAYS: ${r.MAX_WINDOW_DAYS}`,
      `DAILY_DRAFT_CAP: ${r.DAILY_DRAFT_CAP}`,
      `CC_OWNER_ON_HIGH_TOUCH: ${r.CC_OWNER_ON_HIGH_TOUCH ? 'TRUE' : 'FALSE'}`,
      `Owner emails: ${owners.length ? owners.join(', ') : 'none'}`,
      `Category owners: ${routes.length ? routes.join('; ') : 'none'}`,
    ].join('\n'),
    SpreadsheetApp.getUi().ButtonSet.OK,
  );
}

function cfToast(message: string): void {
  cfSpreadsheet().toast(message, 'School Auction', 8);
}

/**
 * Replaces this project's triggers. Run it once while signed in as auction@example.org,
 * because triggers run as the person who installs them.
 */
function installCfTriggers(): void {
  cfRules(); // creates 8_Rules_Config if it is missing
  const handlers = ['generateDraftsForQueuedRows', 'cfDraftRunner', 'scanGmailReplies', 'syncWithOneCause', 'onNameReviewEdit', 'onCrmEdit', 'onCrmChange', 'runSendBatches', 'onBatchEdit', 'importVolunteerIntakeSheet', 'syncFromLegacySheet'];
  ScriptApp.getProjectTriggers()
    .filter((t) => handlers.indexOf(t.getHandlerFunction()) !== -1)
    .forEach((t) => ScriptApp.deleteTrigger(t));

  // Drafts: on demand + DRAFT_SCHEDULE (Off by default) — one cheap check a minute (draftGenerator.ts).
  ScriptApp.newTrigger('cfDraftRunner').timeBased().everyMinutes(1).create();
  // Also counts sent drafts as touches (sentTracker.ts).
  ScriptApp.newTrigger('scanGmailReplies').timeBased().everyMinutes(15).create();
  // Hour is in the project time zone (America/New_York in appsscript.json); runs between 2:00 and 3:00 AM.
  ScriptApp.newTrigger('syncWithOneCause').timeBased().atHour(2).everyDays(1).create();
  // Pushes 2_Name_Review decisions to 1_Master_CRM as soon as an Action is picked.
  ScriptApp.newTrigger('onNameReviewEdit').forSpreadsheet(cfSpreadsheet()).onEdit().create();
  // 1_Master_CRM: new-row Contact_ID + defaults, Ask → Comms Track, Sent stage → contact dates (crmEdit.ts).
  ScriptApp.newTrigger('onCrmEdit').forSpreadsheet(cfSpreadsheet()).onEdit().create();
  // 1_Master_CRM: rows inserted above row 2 get contact-row formatting, dropdowns and formulas (crmRows.ts).
  ScriptApp.newTrigger('onCrmChange').forSpreadsheet(cfSpreadsheet()).onChange().create();
  // 4_Send_Batches: preview on edit; paced sending every 10 minutes (batches.ts).
  ScriptApp.newTrigger('onBatchEdit').forSpreadsheet(cfSpreadsheet()).onEdit().create();
  ScriptApp.newTrigger('runSendBatches').timeBased().everyMinutes(10).create();
  // Volunteer intake sheet (intake.ts) hourly; old Outreach sheet → this sheet nightly at 3 AM (one way).
  ScriptApp.newTrigger('importVolunteerIntakeSheet').timeBased().everyHours(1).create();
  ScriptApp.newTrigger('syncFromLegacySheet').timeBased().atHour(3).everyDays(1).create();

  cfLog('menu', 'TRIGGERS_INSTALLED', `As ${Session.getEffectiveUser().getEmail()}`);
  cfToast('Triggers installed: drafts on demand or on DRAFT_SCHEDULE, sent emails + replies every 15 min, OneCause nightly at 2 AM, name review + CRM row setup on edit, new top rows formatted, bulk batches every 10 min, volunteer sheet hourly, old Outreach sheet nightly at 3 AM.');
}
