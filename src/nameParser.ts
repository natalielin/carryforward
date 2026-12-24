/**
 * nameParser.ts — menu item 2: suggest First/Last Name from Primary Email, with a review tab.
 *
 * For each 1_Master_CRM row where First Name is "Team" or blank and Primary Email is valid:
 *  1. Split the part before @ on . _ - (ignore +tags).
 *  2. Spot shared mailboxes (info@, events@…) and location mailboxes (tribeca@…).
 *  3. Look up first names in an embedded list; split run-together names (michellegrzan).
 *  4. Skip the domain check for free email (gmail.com…).
 *  5. Company always comes from Company Name (column B); the email domain only checks it.
 *  6. Ask Claude Haiku only when the rules are unsure (fixed JSON answer).
 *  7. Confidence ≥ 0.85 → write First Name (and Last Name if blank). Lower → write
 *     "[Company Name] Team" and add a row to 2_Name_Review. Everything is logged.
 *  8. In 2_Name_Review a volunteer edits Final First/Last Name and picks an Action;
 *     onNameReviewEdit() then pushes the decision to 1_Master_CRM by Contact_ID.
 * Net-new only: rows up to NAME_TOOL_EXISTING_UP_TO in 8_Rules_Config are never touched.
 * Safe to re-run: rows already named, defaulted, or waiting in review are skipped.
 */

const CF_NAME = {
  REVIEW_SHEET: '2_Name_Review', // keep in step with AUCTION_CFG.SHEETS.NAME_REVIEW
  MIN_CONFIDENCE: 0.85,
  MAX_AI_CALLS_PER_RUN: 60,
  PLACEHOLDER_FIRST: ['', 'team'],
  /**
   * 2_Name_Review headers. Header colours: gray = filled by the tool; yellow = volunteer edits.
   * Cell colours: gray = written by the tool or AI; white = typed or picked by a person;
   * gray + bold = AI value a person reviewed and approved.
   */
  COL: {
    // What the reviewer needs, left to right (key order = column order on a new tab).
    CONTACT_ID: 'Contact_ID',
    COMPANY: 'Company Name',
    EMAIL: 'Primary Email',
    WHY: 'Why it needs review',
    /** The name that goes to 1_Master_CRM. Starts as the AI's suggestion; the reviewer edits it. */
    FINAL_FIRST: 'FINAL First Name (edit if wrong)',
    FINAL_LAST: 'FINAL Last Name (edit if wrong)',
    ACTION: 'Action',
    STATUS: 'Status',
    // Tool-only columns (grouped and collapsed at the right).
    /** What 1_Master_CRM held when flagged (usually "[Company] Team"). Used only to avoid overwriting a name typed directly in the CRM. */
    FIRST_NOW: 'Tool check: First Name in CRM',
    LAST_NOW: 'Tool check: Last Name in CRM',
  },
  /** Columns removed Dec 9 (not needed to decide; the log keeps the timing). Deleted by Apply sheet updates. */
  REMOVED_COLS: ['Confidence', 'Flagged At', 'Reviewed At', 'Reviewed By'],
  /**
   * Action dropdown = what the reviewer did. Final First/Last Name starts as the tool's best
   * guess (or the company default); the first two actions write the Final columns as shown.
   */
  ACTIONS: {
    ACCEPTED: 'Accepted the suggestion',
    EDITED: 'Edited the name',
    COMPANY: 'Use company default',
    RESEARCH: 'Needs research',
  },
  STATUS: {
    OPEN: 'Open',
    PUSHED: 'Pushed to CRM',
    RESEARCH: 'Open – needs research',
  },
} as const;

type CfNameType = 'person' | 'role' | 'location' | 'unknown';

type CfNameGuess = {
  first: string;
  last: string;
  type: CfNameType;
  confidence: number;
  source: 'rules' | 'ai';
  reasons: string[];
};

// ---------------------------------------------------------------------------
// Menu entry points
// ---------------------------------------------------------------------------

function suggestNamesFromEmails(): { named: number; defaulted: number; flagged: number } {
  const result = cfWithLock('nameParser', () => {
    const crm = new CfTable(AUCTION_CFG.SHEETS.CRM);
    const review = cfEnsureNameReviewSheet();
    const C = AUCTION_CFG.COL;
    const N = CF_NAME.COL;

    const inReview: { [id: string]: true } = {};
    review.rows().forEach((r) => {
      if (r.str(N.STATUS) !== CF_NAME.STATUS.PUSHED) inReview[r.str(N.CONTACT_ID)] = true;
    });

    let named = 0;
    let defaulted = 0;
    let flagged = 0;
    let aiCalls = 0;
    const isNew = cfNameToolIsNewRow(crm);

    crm.rows().forEach((row) => {
      if ((CF_NAME.PLACEHOLDER_FIRST as readonly string[]).indexOf(row.str(C.FIRST_NAME).toLowerCase()) === -1) return;
      const email = row.str(C.PRIMARY_EMAIL).toLowerCase();
      if (!cfIsEmail(email)) return;
      const id = row.str(C.CONTACT_ID);
      if (!id || inReview[id]) return;
      if (!isNew(id)) return; // existed before the tool went live: never edited

      const company = cfCleanCompany(row.str(C.COMPANY));
      let guess = cfParseEmailName(email, company);

      // 6. AI only when the rules are unsure about a possible person.
      if (guess.confidence < CF_NAME.MIN_CONFIDENCE && guess.type !== 'role' && guess.type !== 'location') {
        if (aiCalls >= CF_NAME.MAX_AI_CALLS_PER_RUN) return; // picked up on the next run
        aiCalls++;
        try {
          guess = cfMergeAiGuess(guess, cfAskAiForName(email, company));
        } catch (e) {
          cfLog('nameParser', 'AI_ERROR', `${email}: ${e}`, row);
          return; // left untouched; retried next run
        }
      }

      // Last Name already holds something that looks misplaced ("Melissa", "Peachy Team").
      const lastNow = row.str(C.LAST_NAME);
      if (guess.type === 'person' && lastNow && (/\bteam\b/i.test(lastNow) || lastNow.toLowerCase() === guess.first.toLowerCase())) {
        guess.confidence = Math.min(guess.confidence, 0.8);
        guess.reasons.push(`Last Name column holds "${lastNow}", which looks misplaced`);
      }

      const firstBefore = row.str(C.FIRST_NAME);
      const high = guess.confidence >= CF_NAME.MIN_CONFIDENCE;

      if (high && guess.type === 'person' && guess.first) {
        row.set(C.FIRST_NAME, guess.first);
        cfStyleCell(crm, row.rowNumber, C.FIRST_NAME, 'ai');
        if (guess.last && !lastNow) {
          row.set(C.LAST_NAME, guess.last);
          cfStyleCell(crm, row.rowNumber, C.LAST_NAME, 'ai');
        }
        cfLog('nameParser', 'NAME_SET', `${email} → ${guess.first} ${guess.last}`.trim() + ` (${guess.source}, ${guess.confidence.toFixed(2)})`, row, { confidence: guess.confidence });
        named++;
        return;
      }

      const fallback = company ? `${company} Team` : '';
      if (high && fallback) {
        // Shared or location mailbox, company confirmed: greet the business by name.
        row.set(C.FIRST_NAME, fallback);
        cfStyleCell(crm, row.rowNumber, C.FIRST_NAME, 'ai');
        cfLog('nameParser', 'NAME_SET', `${email} → "${fallback}" (${guess.type} mailbox, ${guess.confidence.toFixed(2)})`, row, { confidence: guess.confidence });
        defaulted++;
        return;
      }

      // Low confidence: write the company default now, send to review.
      if (fallback) {
        row.set(C.FIRST_NAME, fallback);
        cfStyleCell(crm, row.rowNumber, C.FIRST_NAME, 'ai');
      }
      else guess.reasons.push('Company Name is blank, so no default could be set');
      review.append({
        [N.CONTACT_ID]: id,
        [N.COMPANY]: row.str(C.COMPANY),
        [N.EMAIL]: email,
        [N.FIRST_NOW]: fallback || firstBefore,
        [N.LAST_NOW]: lastNow,
        [N.WHY]: guess.reasons.join('; ') || 'Low confidence',
        [N.FINAL_FIRST]: guess.type === 'person' && guess.first ? guess.first : fallback,
        [N.FINAL_LAST]: guess.type === 'person' ? guess.last : '',
        [N.ACTION]: '',
        [N.STATUS]: CF_NAME.STATUS.OPEN,
      });
      // New review row is row 2 (newest on top). Everything on it was written by the tool (gray);
      // only Action waits for a person (white).
      cfStyleRange(review.sheet.getRange(review.dataRow, 1, 1, review.headers.length), 'ai');
      cfStyleCell(review, review.dataRow, N.ACTION, 'human');
      cfLog('nameParser', 'NAME_FLAGGED', `${email}: ${guess.reasons.join('; ')} · default "${fallback}"`, row, {
        confidence: guess.confidence,
        review: true,
      });
      flagged++;
    });

    cfLog('nameParser', 'RUN_DONE', `named ${named}, company default ${defaulted}, flagged ${flagged}, AI calls ${aiCalls}`);
    return { named, defaulted, flagged };
  });
  return result || { named: 0, defaulted: 0, flagged: 0 };
}

/**
 * Installable onEdit trigger (installed by installCfTriggers). When an Action is picked in
 * 2_Name_Review, applies that row's decision to 1_Master_CRM. Edits elsewhere return at once.
 */
function onNameReviewEdit(e: GoogleAppsScript.Events.SheetsOnEdit): void {
  const sheet = e.range.getSheet();
  if (cfTabBase(sheet.getName()) !== cfTabBase(CF_NAME.REVIEW_SHEET)) return;
  const review = new CfTable(CF_NAME.REVIEW_SHEET);
  const first = Math.max(review.dataRow, e.range.getRow());
  if (e.range.getLastRow() < first) return; // banner or header edit
  const height = e.range.getLastRow() - first + 1;
  // Typing in Final First/Last Name makes those cells human-entered (white).
  [CF_NAME.COL.FINAL_FIRST, CF_NAME.COL.FINAL_LAST].forEach((h) => {
    if (!review.has(h)) return;
    const c = review.col(h) + 1;
    if (c >= e.range.getColumn() && c <= e.range.getLastColumn()) cfStyleRange(sheet.getRange(first, c, height, 1), 'human');
  });
  const actionCol = review.col(CF_NAME.COL.ACTION) + 1;
  if (e.range.getColumn() > actionCol || e.range.getLastColumn() < actionCol) return;
  cfStyleRange(sheet.getRange(first, actionCol, height, 1), 'human');

  const last = e.range.getLastRow();
  const who = (e.user && e.user.getEmail()) || Session.getActiveUser().getEmail() || '';
  cfWithLock('nameReview', () => {
    const crm = new CfTable(AUCTION_CFG.SHEETS.CRM);
    review
      .rows()
      .filter((r) => r.rowNumber >= first && r.rowNumber <= last)
      .forEach((r) => cfApplyNameDecision(r, crm, who));
  });
}


/** Applies one review row. Returns true when 1_Master_CRM was updated. */
function cfApplyNameDecision(r: CfRow, crm: CfTable, who: string): boolean {
  const N = CF_NAME.COL;
  const A = CF_NAME.ACTIONS;
  const C = AUCTION_CFG.COL;
  const action = r.str(N.ACTION);
  if (!action) return false;
  const stamp = () => {
    cfStyleCell(r.table, r.rowNumber, N.STATUS, 'ai');
  };
  const fail = (msg: string) => {
    r.set(N.STATUS, `Not pushed: ${msg}`);
    stamp();
    return false;
  };

  if (action === A.RESEARCH) {
    r.set(N.STATUS, CF_NAME.STATUS.RESEARCH);
    stamp();
    return false;
  }

  let newFirst = cfCleanAiName(r.str(N.FINAL_FIRST));
  let newLast = cfCleanAiName(r.str(N.FINAL_LAST));
  if (action === A.COMPANY) {
    const company = cfCleanCompany(r.str(N.COMPANY));
    if (!company) return fail('Company Name is blank');
    newFirst = `${company} Team`;
    newLast = '';
  } else if (action === A.ACCEPTED || action === A.EDITED) {
    if (!newFirst) return fail('FINAL First Name is blank');
    // "C" or "A." would greet the donor as "Hi C,": ask for the full name instead.
    if (/^[a-z]\.?$/i.test(newFirst)) return fail(`"${newFirst}" is only an initial; type the full first name or pick Use company default`);
  } else {
    return fail(`unknown Action "${action}"`);
  }

  const id = r.str(N.CONTACT_ID);
  const row = crm.rows().filter((x) => x.str(C.CONTACT_ID) === id)[0];
  if (!row) return fail(`Contact_ID ${id} not found in ${AUCTION_CFG.SHEETS.CRM}`);

  // Never overwrite a name someone changed directly in the CRM after this row was flagged.
  if (row.str(C.FIRST_NAME) !== r.str(N.FIRST_NOW)) {
    return fail(`someone changed First Name in 1_Master_CRM to "${row.str(C.FIRST_NAME)}" after this row was flagged; it was left as is. Pick Needs research, or fix 1_Master_CRM directly`);
  }
  const oldFirst = row.str(C.FIRST_NAME);
  row.set(C.FIRST_NAME, newFirst);
  // Edited = a person's own name (white); accepted or company default = AI value a person approved (gray + bold).
  const by: CfCellSource = action === A.EDITED ? 'human' : 'approved';
  cfStyleCell(crm, row.rowNumber, C.FIRST_NAME, by);
  // Last Name: write when given and the CRM value is still what was there when flagged.
  if (newLast && row.str(C.LAST_NAME) === r.str(N.LAST_NOW)) {
    row.set(C.LAST_NAME, newLast);
    cfStyleCell(crm, row.rowNumber, C.LAST_NAME, by);
  }

  r.set(N.FIRST_NOW, row.str(C.FIRST_NAME));
  r.set(N.LAST_NOW, row.str(C.LAST_NAME));
  r.set(N.STATUS, CF_NAME.STATUS.PUSHED);
  stamp();
  // Tool-written cells stay gray. Final names: white when a person edited them; gray + bold when
  // a person approved the AI's suggestion.
  [N.FIRST_NOW, N.LAST_NOW, N.STATUS].forEach((h) => cfStyleCell(r.table, r.rowNumber, h, 'ai'));
  [N.FINAL_FIRST, N.FINAL_LAST].forEach((h) => cfStyleCell(r.table, r.rowNumber, h, by));
  cfLog('nameReview', 'NAME_REVIEW_APPLIED', `${action}: "${oldFirst}" → "${newFirst}"${newLast ? ` / last "${newLast}"` : ''} by ${who || 'unknown'}`, row);
  return true;
}

/**
 * Net-new only. Rows up to NAME_TOOL_EXISTING_UP_TO (8_Rules_Config, e.g. CF-0802) existed
 * before the tool went live and are never edited. A higher CF-#### number, or any other non-blank
 * Contact_ID (e.g. TEST-0001), is new. If the rule is missing, it is created from the current
 * highest Contact_ID, so the first run edits nothing that already exists.
 */
function cfNameToolIsNewRow(crm: CfTable): (contactId: string) => boolean {
  const KEY = 'NAME_TOOL_EXISTING_UP_TO';
  const num = (id: string) => {
    const m = String(id).trim().toUpperCase().match(/^CF-(\d+)$/);
    return m ? parseInt(m[1], 10) : null;
  };
  let cutoff = num(cfRuleValue(KEY));
  if (cutoff === null) {
    cutoff = 0;
    crm.rows().forEach((r) => {
      const n = num(r.str(AUCTION_CFG.COL.CONTACT_ID));
      if (n !== null && n > cutoff!) cutoff = n;
    });
    const value = 'CF-' + String(cutoff).padStart(4, '0');
    const layout = cfRulesLayout();
    if (layout) {
      cfAppendRule(layout, KEY, value, 'The name tool (menu 2) never edits rows up to this Contact_ID. Only newer CF-#### IDs or other IDs (e.g. TEST-0001) are processed.');
    }
    cfLog('nameParser', 'BASELINE_SET', `${KEY} = ${value}: existing rows are never edited by the name tool.`);
  }
  const limit = cutoff;
  return (contactId: string) => {
    const n = num(contactId);
    return n === null ? !!String(contactId).trim() : n > limit;
  };
}

/** Creates 2_Name_Review with headers, dropdown and colours if it is missing. */
function cfEnsureNameReviewSheet(): CfTable {
  const ss = cfSpreadsheet();
  let sheet = cfSheet(CF_NAME.REVIEW_SHEET);
  if (!sheet) {
    sheet = ss.insertSheet(CF_NAME.REVIEW_SHEET);
    const headers = Object.keys(CF_NAME.COL).map((k) => (CF_NAME.COL as { [k: string]: string })[k]);
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold').setBackground('#F3F4F6');
    sheet.setFrozenRows(1);
    const col = (h: string) => headers.indexOf(h) + 1;
    const editable = [CF_NAME.COL.FINAL_FIRST, CF_NAME.COL.FINAL_LAST, CF_NAME.COL.ACTION];
    editable.forEach((h) => sheet!.getRange(1, col(h)).setBackground('#FEF3C7'));
    const actions = Object.keys(CF_NAME.ACTIONS).map((k) => (CF_NAME.ACTIONS as { [k: string]: string })[k]);
    sheet
      .getRange(2, col(CF_NAME.COL.ACTION), sheet.getMaxRows() - 1, 1)
      .setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(actions, true).setAllowInvalid(false).build());
    sheet.getRange(1, col(CF_NAME.COL.WHY)).setNote(
      'Fix the FINAL First/Last Name if needed, then pick an Action. The FINAL name is written to 1_Master_CRM automatically.',
    );
    cfLog('nameParser', 'REVIEW_TAB_CREATED', `Created ${CF_NAME.REVIEW_SHEET}.`);
  }
  return new CfTable(CF_NAME.REVIEW_SHEET);
}

// ---------------------------------------------------------------------------
// Rules (no Apps Script calls below this line except cfAskAiForName)
// ---------------------------------------------------------------------------

/** Steps 1–5: best guess from rules alone. */
function cfParseEmailName(email: string, company: string): CfNameGuess {
  const [rawLocal, domain = ''] = email.toLowerCase().split('@');
  const local = rawLocal.split('+')[0];
  const tokens = local.split(/[._-]+/).map((t) => t.replace(/\d+/g, '')).filter(Boolean);
  const joined = tokens.join('');
  const free = CF_FREE_MAIL.indexOf(domain) !== -1;
  const reasons: string[] = [];
  const g = (type: CfNameType, confidence: number, first = '', last = ''): CfNameGuess => ({
    first: cfTitleName(first),
    last: cfTitleName(last),
    type,
    confidence,
    source: 'rules',
    reasons,
  });

  // Step 5: does Company Name agree with the email domain? (Skipped for free email.)
  let companyPenalty = 0;
  if (!company) {
    reasons.push('Company Name is blank');
  } else if (!free && !cfCompanyMatchesDomain(company, domain)) {
    companyPenalty = 0.25;
    reasons.push(`Company Name "${company}" doesn't match email domain ${domain}; check column B`);
  }

  // Step 2: shared or location mailbox.
  const firstsForRole = cfNameSet('first');
  const isRole =
    tokens.some((t) => cfNameSet('role')[t]) ||
    CF_ROLE_ANYWHERE.some((w) => joined.indexOf(w) !== -1) ||
    // Prefix rule never fires on a real first name ("presley", "bookerT" stay people).
    (!firstsForRole[tokens[0] || ''] && CF_ROLE_PREFIXES.some((p) => joined.indexOf(p) === 0));
  if (isRole) {
    if (free) reasons.push('Shared mailbox on free email; company not confirmed by domain');
    return g('role', free ? 0.85 : 0.95 - companyPenalty);
  }
  if (tokens.length && tokens.every((t) => cfNameSet('place')[t] || cfIsPlaceWord(t))) {
    reasons.push('Mailbox is named after a location or branch');
    return g('location', 0.9 - companyPenalty);
  }

  // Step 3: names.
  const firsts = cfNameSet('first');
  if (tokens.length >= 2) {
    const [a, b] = tokens;
    if (firsts[a] && b.length >= 2 && !cfNameSet('role')[b]) return g('person', 0.92, a, tokens.slice(1).join('-'));
    if (a.length === 1 && b.length >= 3) {
      reasons.push(`Only an initial ("${a}") for the first name`);
      return g('person', 0.5, '', b);
    }
    reasons.push('Name pattern not recognized');
    return g('unknown', 0.4);
  }

  const t = tokens[0] || '';
  const brandish = cfSquash(company) === t || cfDomainRoot(domain) === t;
  if (firsts[t]) {
    if (brandish) {
      reasons.push(`"${t}" is also the company or domain name`);
      return g('person', 0.6, t);
    }
    return g('person', 0.88, t);
  }
  // Run-together name: longest known first name at the start, 3+ letters left over.
  for (let n = Math.min(t.length - 3, 12); n >= 3; n--) {
    if (firsts[t.slice(0, n)]) {
      const rest = t.slice(n);
      if (CF_BUSINESS_WORDS.some((w) => rest.indexOf(w) !== -1)) {
        reasons.push(`"${t}" looks like a business handle, not a name`);
        return g('unknown', 0.35);
      }
      reasons.push(`Read "${t}" as ${t.slice(0, n)} + ${rest}`);
      return g('person', 0.75, t.slice(0, n), rest);
    }
  }
  // Initial + surname (jfleming).
  if (t.length >= 5 && !firsts[t]) reasons.push(`"${t}" may be an initial plus a last name`);
  else reasons.push(`"${t}" is not a known first name`);
  return g('unknown', 0.3);
}

/** Step 6: one Claude Haiku call (via llm.ts) with a fixed answer format. */
function cfAskAiForName(email: string, company: string): { first_name: string; last_name: string; type: CfNameType; confidence: number } {
  return cfLlmJson(
    'You read the part of an email address before the @ and decide whose mailbox it is. ' +
      'type: person (an individual), role (shared inbox like info, events), location (a branch, e.g. tribeca), unknown. ' +
      'Only give a name when the address itself spells it. Never take a name from the company. ' +
      'If only an initial is present, leave first_name empty. confidence is 0 to 1.',
    `Email: ${email}\nCompany on file: ${company || '(blank)'}`,
    {
      type: 'object',
      properties: {
        first_name: { type: 'string' },
        last_name: { type: 'string' },
        type: { type: 'string', enum: ['person', 'role', 'location', 'unknown'] },
        confidence: { type: 'number' },
      },
      required: ['first_name', 'last_name', 'type', 'confidence'],
    },
    200,
  );
}

/**
 * Combines the rules guess with the AI answer. The AI can only write directly (≥ 0.85) when its
 * first name is on the embedded first-name list; otherwise it is capped at 0.8 and reviewed.
 */
function cfMergeAiGuess(
  rules: CfNameGuess,
  ai: { first_name: string; last_name: string; type: CfNameType; confidence: number },
): CfNameGuess {
  const reasons = rules.reasons.slice();
  let conf = Math.max(0, Math.min(1, Number(ai.confidence) || 0));
  const first = cfTitleName(cfCleanAiName(String(ai.first_name || '')).split(/\s+/)[0]);
  const last = cfTitleName(cfCleanAiName(String(ai.last_name || '')));
  if (ai.type === 'person' && first && !cfNameSet('first')[first.toLowerCase()] && conf > 0.8) {
    conf = 0.8;
    reasons.push(`AI read "${first}", which isn't on the common first-name list`);
  }
  // Company mismatch found by the rules still forces a review.
  if (rules.reasons.some((x) => x.indexOf("doesn't match email domain") !== -1)) conf = Math.min(conf, 0.8);
  const aiName = [first, last].filter(Boolean).join(' ');
  reasons.push(`AI read ${ai.type}${aiName ? ` "${aiName}"` : ''} (${conf.toFixed(2)})`);
  const aiGuess: CfNameGuess = { first, last, type: ai.type, confidence: conf, source: 'ai', reasons };
  return aiGuess.confidence >= rules.confidence ? aiGuess : { ...rules, reasons };
}

function cfCompanyMatchesDomain(company: string, domain: string): boolean {
  const root = cfDomainRoot(domain);
  const comp = cfSquash(company);
  if (!root || !comp) return false;
  if (root.indexOf(comp) !== -1 || comp.indexOf(root) !== -1) return true;
  // Acronym: ice.edu ↔ Institute of Culinary Education.
  const initials = company
    .toLowerCase()
    .split(/[^a-z0-9]+/)
    .filter((w) => w && ['of', 'the', 'and', 'at', 'for', 'a'].indexOf(w) === -1)
    .map((w) => w[0])
    .join('');
  if (initials.length >= 3 && root.indexOf(initials) === 0) return true;
  // A distinctive company word inside the domain: walkerhotels ↔ Walker Hotel, beaire ↔ AIRE.
  const words = company
    .toLowerCase()
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .split(/[^a-z0-9]+/)
    .filter((w) => w.length >= 4 && CF_GENERIC_COMPANY_WORDS.indexOf(w) === -1);
  if (words.some((w) => root.indexOf(w) !== -1)) return true;
  return cfDice(root, comp) >= 0.6;
}

/** Core of the domain: cowgirlnyc.com → cowgirlnyc, mail.foo.co.uk → foo. */
function cfDomainRoot(domain: string): string {
  const parts = domain.toLowerCase().split('.').filter(Boolean);
  if (parts.length < 2) return parts[0] || '';
  const twoLevel = /^(co|com|org|net|ac|gov)$/.test(parts[parts.length - 2]) && parts[parts.length - 1].length === 2;
  return cfSquash(parts[parts.length - (twoLevel ? 3 : 2)] || '');
}

function cfSquash(s: string): string {
  return String(s || '')
    .toLowerCase()
    .normalize('NFD')
    .replace(/[̀-ͯ]/g, '')
    .replace(/\b(the|inc|llc|ltd|co|corp|company|group|nyc|ny|new york)\b/g, '')
    .replace(/[^a-z0-9]/g, '');
}

/** Bigram (Dice) similarity, 0–1. */
function cfDice(a: string, b: string): number {
  if (a.length < 2 || b.length < 2) return a === b ? 1 : 0;
  const grams = (s: string) => {
    const m: { [g: string]: number } = {};
    for (let i = 0; i < s.length - 1; i++) m[s.slice(i, i + 2)] = (m[s.slice(i, i + 2)] || 0) + 1;
    return m;
  };
  const ga = grams(a);
  const gb = grams(b);
  let overlap = 0;
  Object.keys(ga).forEach((k) => (overlap += Math.min(ga[k], gb[k] || 0)));
  return (2 * overlap) / (a.length - 1 + b.length - 1);
}

/** Company Name as written in column B, minus anything in parentheses. */
function cfCleanCompany(s: string): string {
  return String(s || '').replace(/\s*\([^)]*\)/g, '').replace(/\s+/g, ' ').trim();
}

function cfTitleName(s: string): string {
  return String(s || '')
    .toLowerCase()
    .replace(/(^|[\s'-])([a-z])/g, (_m, p: string, c: string) => p + c.toUpperCase())
    .replace(/^Mc([a-z])/, (_m, c: string) => 'Mc' + c.toUpperCase());
}

function cfIsPlaceWord(t: string): boolean {
  return /(village|square|street|ave|avenue|soho|tribeca|chelsea|nyc|downtown|uptown|midtown|brooklyn)$/.test(t) && t.length > 4;
}

let CF_NAME_SETS: { [kind: string]: { [w: string]: true } } | null = null;

function cfNameSet(kind: 'first' | 'role' | 'place'): { [w: string]: true } {
  if (!CF_NAME_SETS) {
    const toSet = (s: string) => {
      const o: { [w: string]: true } = {};
      s.split(/\s+/).filter(Boolean).forEach((w) => (o[w] = true));
      return o;
    };
    CF_NAME_SETS = { first: toSet(CF_FIRST_NAMES), role: toSet(CF_ROLE_WORDS), place: toSet(CF_PLACE_WORDS) };
  }
  return CF_NAME_SETS[kind];
}

/** Words too common to prove a company/domain match on their own. */
const CF_GENERIC_COMPANY_WORDS = ['village', 'west', 'east', 'north', 'south', 'street', 'avenue', 'hotel', 'hotels',
  'spa', 'spas', 'studio', 'group', 'house', 'cafe', 'restaurant', 'center', 'york', 'club', 'shop', 'store', 'salon',
  'wellness', 'health', 'medical', 'dental', 'design', 'designs', 'collection', 'nyc'];

const CF_FREE_MAIL = [
  'gmail.com', 'googlemail.com', 'yahoo.com', 'ymail.com', 'hotmail.com', 'aol.com', 'icloud.com', 'me.com',
  'mac.com', 'outlook.com', 'msn.com', 'live.com', 'verizon.net', 'optonline.net', 'comcast.net', 'earthlink.net',
  'protonmail.com', 'proton.me', 'att.net', 'sbcglobal.net', 'rocketmail.com',
];

/** Whole words that mean a shared mailbox, not a person. */
const CF_ROLE_WORDS = `info information hello hi hey hola ciao contact contacts contactus events event office admin
team sales marketing press pr media reservations reservation rsvp support general inquiries inquiry enquiries booking
bookings catering donation donations donationrequests requests request community giving giveback frontdesk reception
manager mail orders order service customerservice partnerships partnership partners sponsorship sponsorships eat shop
store studio care help concierge social news account accounts billing hr jobs careers gallery wedding weddings party
parties privateevents private group groups ops operations owner owners founder founders management feedback
clientservices guest guests wholesale collab collabs charity outreach nonprofit specialevents special spa tickets
ticket ticketservices boxoffice membership members volunteer hq studios desk mgmt business biz schedule scheduling
appointments appointment hotel online wellness spas front`;

/** Prefixes that mark a shared mailbox when run together ("donationrequests", "contactsuperstarstennis"). */
const CF_ROLE_PREFIXES = ['info', 'hello', 'contact', 'events', 'donation', 'partnership', 'sponsor', 'special',
  'reservation', 'giveback', 'ticket', 'booking', 'catering', 'marketing', 'support', 'privateevent', 'press',
  'spa'];

/** Long shared-mailbox words that mark a shared inbox anywhere in the address ("hlreservations"). */
const CF_ROLE_ANYWHERE = ['reservations', 'partnerships', 'donations', 'sponsorship', 'privateevents', 'specialevents'];

/** Business words that rule out a person when a run-together name ends with them ("johnspizzeria"). */
const CF_BUSINESS_WORDS = ['pizz', 'photo', 'design', 'studio', 'cafe', 'bake', 'bakery', 'nyc', 'spa', 'salon',
  'shop', 'kitchen', 'bar', 'grill', 'deli', 'tennis', 'yoga', 'pilates', 'dental', 'law', 'llc', 'events', 'music'];

const CF_PLACE_WORDS = `eastvillage village unionsquare tribeca soho noho nolita chelsea
flatiron gramercy midtown downtown uptown uws ues harlem brooklyn williamsburg dumbo 
greenwich nyc ny newyork manhattan hudson hudsonyards nomad fidi berkshires hamptons astor astorplace`;

/** Common US first names (lower case). The AI only writes directly when its answer is on this list. */
const CF_FIRST_NAMES = `aaron abby abigail ada adam adele adrian adriana adrienne aidan aileen aimee alan alana albert alex
alexa alexander alexandra alexis alfred ali alice alicia alison allison alyssa amanda amber amelia amy ana andrea andrew
andy angela angelica angie anita ann anna anne annie anthony antonio april ariana ariel arthur ashley audrey austin ava
avery bailey barbara barry beatrice becky ben benjamin bernard beth bethany betsy betty beverly bianca bill billy blair
blake bob bobby bonnie brad bradley brandon brenda brendan brett brian briana bridget brittany brooke bruce bryan buddy
caitlin caleb cameron camila candace cara carl carla carlos carmen carol caroline carolyn carrie casey cassandra
catherine cathy cecilia celia chad charles charlie charlotte chelsea cheryl chloe chris christian christina christine
christopher cindy claire clara claudia colin colleen connor courtney craig cristina crystal cynthia daisy dale dan dana
daniel daniela danielle danny daphne darren dave david dawn dean deborah debra delia denise dennis derek diana diane
dina dominic dominique don donald donna doris dorothy douglas drew dylan eden edward eileen elaine eleanor elena eli
elijah elisa elise eliza elizabeth ella ellen ellie elliot emilie emily emma eric erica erin ethan eugene eva evan
evelyn faith felicia felix fiona frances francesca francis frank fred gabriel gabriela gabrielle gail gary gavin gemma
george georgia gerald gina giovanni giselle gloria grace graham grant greg gregory gwen hailey haley hannah harold harper
harriet harry hayley heather heidi helen henry holly hope howard hugh hunter ian ingrid irene iris isaac isabel isabella
isabelle ivan jack jackie jackson jacob jacqueline jade jaime jake james jamie jane janet janice jared jasmine jason
javier jay jean jeanne jeff jeffrey jen jenna jennifer jenny jeremy jerry jesse jessica jill jillian jim jimmy jo joan
joann joanna joanne jocelyn jodi joe joel john johnny jon jonathan jordan jose joseph josh joshua joy joyce juan judith
judy julia julian juliana julie juliet june justin kara karen kate katherine kathleen kathryn kathy katie katrina kay
kayla keith kelly kelsey ken kendall kenneth kerry kevin kim kimberly kristen kristin kristina kyle lana lara larry laura
lauren laurie layla leah lee leigh leila leo leon leslie lia liam lila lillian lily linda lindsay lindsey lisa liz
logan lori lorraine louis louise lucas lucia lucy luis luke lydia lynn madeleine madison maggie malcolm mara marc marcus
margaret maria mariah marie marilyn marina mario marisa mark marsha martha martin mary matt matthew maura maureen max
maya megan meghan melanie melinda melissa meredith mia michael michaela michelle miguel mike mila miles miranda miriam
mitchell mohamed mohammed molly monica morgan nadia nancy naomi natalie natasha nathan neil nicholas nick nicole nina
noah noel nora olivia omar oscar owen paige pam pamela patricia patrick paul paula peggy penelope peter philip phoebe
phyllis priya rachel rafael ralph randy raquel ray raymond rebecca regina renee rhonda ricardo richard rick rita rob
robert roberta robin rodney roger ronald rosa rose rosemary ross ruby russell ruth ryan sabrina sally sam samantha
samuel sandra sara sarah scott sean serena seth shannon sharon shawn sheila shelby sherry shirley sienna simon sofia
sonia sophia sophie stacey stacy stella stephanie stephen steve steven sue susan suzanne sydney sylvia tamara tanya tara
taylor ted teresa terri terry theresa thomas tiffany tim timothy tina todd tom tony tracy travis trevor tyler valerie
vanessa vera veronica vicki victor victoria vincent violet virginia vivian walter wendy whitney will william willow
yasmin yvonne zachary zoe zoey`;

/**
 * Makes 2_Name_Review self-explanatory (Admin → Setup → Apply sheet updates):
 *  - renames old headers (Final First Name → "FINAL First Name (edit if wrong)", First Name in
 *    CRM → "Tool check: First Name in CRM"),
 *  - orders columns by what the reviewer needs: who (Company, Email), why, the FINAL name,
 *    Action, Status; tool-only columns go to the right in a collapsed group,
 *  - yellow headers + notes on the three columns to edit, Status green/red.
 */
function cfEnsureNameReviewHelp(): string {
  const sh = cfSheet(CF_NAME.REVIEW_SHEET);
  if (!sh) return 'no 2_Name_Review tab yet';
  const N = CF_NAME.COL;
  const H = cfHeaderRow(sh);
  const renames: { [oldName: string]: string } = {
    'Final First Name': N.FINAL_FIRST,
    'Final Last Name': N.FINAL_LAST,
    'First Name in CRM': N.FIRST_NOW,
    'Last Name in CRM': N.LAST_NOW,
  };
  const headers = () => sh.getRange(H, 1, 1, sh.getLastColumn()).getValues()[0].map((h) => String(h).trim());
  headers().forEach((h, i) => {
    if (renames[h]) sh.getRange(H, i + 1).setValue(renames[h]);
  });
  // Delete columns reviewers don't need (right to left so positions stay valid).
  headers()
    .map((h, i) => ({ h, i }))
    .filter((x) => (CF_NAME.REMOVED_COLS as readonly string[]).indexOf(x.h) !== -1)
    .reverse()
    .forEach((x) => sh.deleteColumn(x.i + 1));

  // Column order: reviewer columns first, tool-only columns after, in CF_NAME.COL order.
  const want = Object.keys(N).map((k) => (N as { [k: string]: string })[k]);
  try {
    sh.getRange(1, 1, 1, sh.getMaxColumns()).shiftColumnGroupDepth(-8); // clear old groups before moving
  } catch (e) {
    // no groups yet
  }
  const needsMove = want.some((h, target) => {
    const at = headers().indexOf(h);
    return at !== -1 && at !== target;
  });
  if (needsMove) {
    // A merged banner across the top blocks column moves: unmerge, move, then rewrite the banner.
    sh.getRange(1, 1, H, sh.getMaxColumns()).breakApart();
    want.forEach((h, target) => {
      const at = headers().indexOf(h);
      if (at === -1 || at === target) return;
      sh.moveColumns(sh.getRange(1, at + 1, 1, 1), target + 1);
    });
    if (H === 2) cfWriteBanner(sh, CF_TAB_BANNERS.Name_Review, 8);
  }
  sh.showColumns(1, sh.getMaxColumns());

  const t = new CfTable(CF_NAME.REVIEW_SHEET);
  const notes: { [h: string]: string } = {
    [N.COMPANY]: 'Who this is. Use it with the email to decide the person\'s name.',
    [N.EMAIL]: 'The address the name was read from. Usually the best clue (jane.doe@ → Jane Doe).',
    [N.WHY]: 'Why the AI wasn\'t sure. Its best guess is already in the FINAL columns.',
    [N.FINAL_FIRST]: 'THE FINAL VERSION. Starts as the AI\'s suggestion. Fix it if wrong (full first name, not an initial); this is what goes to 1_Master_CRM.',
    [N.FINAL_LAST]: 'THE FINAL VERSION. Fix it if wrong, or leave blank if unknown.',
    [N.ACTION]: 'Pick one: Accepted (the FINAL name was right), Edited (you changed it), Use company default ("[Company] Team"), or Needs research. Accepted or Edited sends the FINAL name to 1_Master_CRM within seconds.',
    [N.STATUS]: 'Filled in for you. Green "Pushed to CRM" = 1_Master_CRM now shows the FINAL name. Red "Not pushed: …" says what to fix.',
    [N.FIRST_NOW]: 'Not for review. What 1_Master_CRM had when this row was flagged (usually "[Company] Team"). The tool checks it so it never overwrites a name someone typed straight into 1_Master_CRM.',
    [N.LAST_NOW]: 'Not for review. See Tool check: First Name in CRM.',
  };
  const editable: string[] = [N.FINAL_FIRST, N.FINAL_LAST, N.ACTION];
  t.headers.forEach((h, i) => {
    const cell = sh.getRange(t.headerRow, i + 1);
    cell.setBackground(editable.indexOf(h) !== -1 ? '#FEF3C7' : '#F3F4F6');
    if (notes[h]) cell.setNote(notes[h]);
  });
  // Tool-only columns: grouped and collapsed (click + to see them).
  if (t.has(N.FIRST_NOW)) {
    const first = t.col(N.FIRST_NOW) + 1;
    const last = t.headers.length;
    if (last >= first) {
      sh.getRange(1, first, 1, last - first + 1).shiftColumnGroupDepth(1);
      const g = sh.getColumnGroup(first, 1);
      if (g) g.collapse();
    }
  }
  if (t.has(N.STATUS)) {
    const range = sh.getRange(t.dataRow, t.col(N.STATUS) + 1, Math.max(sh.getMaxRows() - t.headerRow, 1), 1);
    const rules = sh.getConditionalFormatRules().filter((r) => {
      const b = r.getBooleanCondition();
      const v = b ? String(b.getCriteriaValues()[0]) : '';
      return v !== CF_NAME.STATUS.PUSHED && v !== 'Not pushed';
    });
    rules.push(SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo(CF_NAME.STATUS.PUSHED).setBackground('#E6F4EA').setFontColor('#137333').setRanges([range]).build());
    rules.push(SpreadsheetApp.newConditionalFormatRule().whenTextStartsWith('Not pushed').setBackground('#FCE8E6').setFontColor('#A50E0E').setRanges([range]).build());
    sh.setConditionalFormatRules(rules);
  }
  sh.setFrozenColumns(0);
  return 'renamed FINAL and Tool check columns, reordered, tool columns collapsed, notes, Status colors';
}
