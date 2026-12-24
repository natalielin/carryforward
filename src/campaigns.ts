/**
 * campaigns.ts — campaign registry for links (Dec 15), a simplified version of the project owner's UTM framework.
 *
 *  Campaign_Lists  coded lists admins can extend: Source, Medium, Audience, Stage, Goal.
 *  Campaigns       one row per campaign ID (e.g. 27-014 = season 2027, number 14) with every
 *                  detail (name, source, medium, audience, stage, goal, link, dates) plus results
 *                  (links clicked, email-assisted gifts), refreshed with the engagement scores.
 *  Links carry only utm_source (source code), utm_medium (medium code), utm_campaign (the ID)
 *  and an optional utm_content, so they stay short; reports look the rest up by ID.
 *  Admin → Run now → Create a campaign link: 7 questions → link, ID and QR code.
 *  Emails from Carryforward get one ID per template per season automatically (links.ts).
 */

const CF_CAMPAIGN_LISTS_TAB = 'Campaign_Lists';
const CF_CAMPAIGNS_TAB = 'Campaigns';
const CF_CAMPAIGN_HEADERS = ['Campaign_ID', 'Created', 'By', 'Name', 'Season', 'Source', 'Medium', 'Audience', 'Stage', 'Goal', 'Category', 'Owner', 'Base URL', 'Content', 'Start', 'End', 'Tagged URL', 'Origin', 'Links clicked', 'Email-assisted gifts'];
/** List, Label, Code, Notes, Matches (CRM). Goal, Category and Owner also come from the CRM's own
 *  dropdown lists in 8_Rules_Config (Dropdown_Goal, Dropdown_Categories, Dropdown_Owners). */
const CF_CAMPAIGN_LIST_HEADERS = ['List', 'Label', 'Code', 'Notes', 'Matches (CRM)'];
const CF_CAMPAIGN_LIST_DEFAULTS: Array<[string, string, string, string, string]> = [
  ['Source', 'Carryforward email', 'cf', 'Emails sent from auction@example.org by this sheet', ''],
  ['Source', 'PTA newsletter', 'nl', '', ''],
  ['Source', 'Instagram', 'ig', '', ''],
  ['Source', 'Facebook', 'fb', '', ''],
  ['Source', 'WhatsApp or text', 'wa', '', ''],
  ['Source', 'School flyer (QR)', 'flyer', '', ''],
  ['Source', 'Konstella or class lists', 'kon', '', ''],
  ['Source', 'Other', 'other', '', ''],
  ['Medium', 'Email 1:1', 'em1', 'A personal email (drafts)', ''],
  ['Medium', 'Email bulk', 'emb', 'A bulk send (4_Send_Batches)', ''],
  ['Medium', 'Newsletter', 'nl', '', ''],
  ['Medium', 'Social', 'soc', '', ''],
  ['Medium', 'Print or QR', 'qr', '', ''],
  ['Medium', 'Text', 'txt', '', ''],
  ['Audience', 'Past donors', 'pd', 'Gave in any past year', 'Prior Years Donated: any'],
  ['Audience', 'New supporters', 'ns', 'Never gave in a past year', 'Prior Years Donated: none'],
  ['Audience', 'New businesses', 'nb', 'Never gave; not families', 'Prior Years Donated: none; Category: not Family/Individual'],
  ['Audience', 'Sponsors', 'sp', '', 'Goal: Sponsorship, Both'],
  ['Audience', 'Families', 'fam', '', 'Category: Family/Individual'],
  ['Audience', 'Volunteers', 'vol', 'Contacts a volunteer referred', 'Prospect Source: Volunteer referral'],
  ['Audience', 'High propensity', 'hp', 'Engagement Score 60 or more', 'Engagement Score: >=60'],
  ['Audience', 'Everyone', 'all', '', ''],
  ['Stage', 'Ask', 'ask', 'First ask', 'Outreach Stage: New, Queued'],
  ['Stage', 'Follow-up', 'fu', 'No reply yet', 'Outreach Stage: Sent (Awaiting Reply)'],
  ['Stage', 'Thank-you', 'ty', 'After a yes', 'Outreach Stage: Committed'],
  ['Stage', 'Listing live', 'live', '', 'Outreach Stage: In OneCause'],
  ['Stage', 'Auction week', 'wk', '', ''],
  ['Stage', 'Recap', 'recap', 'After the auction', ''],
  ['Goal', 'Bid or buy', 'bid', 'Campaign-only; Item Donation and Sponsorship come from Dropdown_Goal', ''],
  ['Goal', 'Attend', 'attend', 'Campaign-only', ''],
];

function cfCampaignListsSheet(): GoogleAppsScript.Spreadsheet.Sheet {
  let sh = cfSheet(CF_CAMPAIGN_LISTS_TAB);
  if (!sh) {
    sh = cfSpreadsheet().insertSheet(CF_CAMPAIGN_LISTS_TAB);
    sh.getRange(1, 1, 1, 5).setValues([CF_CAMPAIGN_LIST_HEADERS]).setFontWeight('bold');
    sh.getRange(1, 5).setNote('Which contacts this Audience or Stage covers, as CRM filters: "Column: value, value" (any of), "Column: not value", "Column: any" (not blank), "Column: none" (blank), "Column: >=60". Separate conditions with ";" (all must match). Blank = everyone. Used by menu 3, bulk sends and the campaign form.');
    sh.getRange(2, 1, CF_CAMPAIGN_LIST_DEFAULTS.length, 5).setValues(CF_CAMPAIGN_LIST_DEFAULTS);
    sh.setFrozenRows(1);
    cfLog('campaigns', 'CAMPAIGN_LISTS_CREATED', `${CF_CAMPAIGN_LISTS_TAB} created with ${CF_CAMPAIGN_LIST_DEFAULTS.length} coded values. Add rows to extend a list.`);
  }
  // Dec 15 (later): Matches (CRM) column; fill it for default labels that have none.
  if (String(sh.getRange(1, 5).getValue()).trim() !== 'Matches (CRM)') {
    sh.getRange(1, 5).setValue('Matches (CRM)').setFontWeight('bold');
    if (sh.getLastRow() >= 2) {
      const v = sh.getRange(2, 1, sh.getLastRow() - 1, 5).getValues();
      const have: { [k: string]: true } = {};
      v.forEach((r) => {
        have[`${r[0]}|${String(r[1]).toLowerCase()}`] = true;
        const d = CF_CAMPAIGN_LIST_DEFAULTS.filter((x) => x[0] === r[0] && x[1].toLowerCase() === String(r[1]).toLowerCase())[0];
        if (d && !String(r[4] || '').trim()) r[4] = d[4];
      });
      sh.getRange(2, 1, v.length, 5).setValues(v);
      const add = CF_CAMPAIGN_LIST_DEFAULTS.filter((d) => !have[`${d[0]}|${d[1].toLowerCase()}`] && (d[0] === 'Audience' || d[0] === 'Goal'));
      if (add.length) sh.getRange(sh.getLastRow() + 1, 1, add.length, 5).setValues(add);
    }
  }
  return sh;
}

function cfCampaignsSheet(): GoogleAppsScript.Spreadsheet.Sheet {
  let sh = cfSheet(CF_CAMPAIGNS_TAB);
  if (!sh) {
    sh = cfSpreadsheet().insertSheet(CF_CAMPAIGNS_TAB);
    sh.getRange(1, 1, 1, CF_CAMPAIGN_HEADERS.length).setValues([CF_CAMPAIGN_HEADERS]).setFontWeight('bold');
    sh.setFrozenRows(1);
  } else {
    const have = sh.getRange(1, 1, 1, Math.max(1, sh.getLastColumn())).getValues()[0].map(String);
    const missing = CF_CAMPAIGN_HEADERS.filter((h) => have.indexOf(h) === -1);
    if (missing.length) sh.getRange(1, have.length + 1, 1, missing.length).setValues([missing]).setFontWeight('bold');
  }
  return sh;
}

/** Appends one campaign row, matching values to the tab's headers (columns may be in any order). */
function cfAppendCampaignRow(rec: { [h: string]: CfCell }): void {
  const sh = cfCampaignsSheet();
  const head = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(String);
  sh.getRange(sh.getLastRow() + 1, 1, 1, head.length).setValues([head.map((h) => (h in rec ? rec[h] : ''))]);
}

/** A column of 8_Rules_Config's dropdown lists (row 2 header, values below until blank). */
function cfRulesDropdown(header: string): string[] {
  const sh = cfSheet(AUCTION_CFG.SHEETS.RULES);
  if (!sh) return [];
  const width = sh.getLastColumn();
  for (let hr = 1; hr <= 2; hr++) {
    const heads = sh.getRange(hr, 1, 1, width).getValues()[0].map((x) => String(x).trim());
    const c = heads.indexOf(header);
    if (c === -1) continue;
    const n = sh.getLastRow() - hr;
    if (n < 1) return [];
    const out: string[] = [];
    for (const v of sh.getRange(hr + 1, c + 1, n, 1).getValues()) {
      const x = String(v[0] || '').trim();
      if (!x) break;
      if (out.indexOf(x) === -1) out.push(x);
    }
    return out;
  }
  return [];
}

/**
 * True when the row matches a "Matches (CRM)" expression, e.g.
 * "Prior Years Donated: none; Category: not Family/Individual" or "Engagement Score: >=60".
 */
function cfAudienceMatches(r: CfRow, expr: string): boolean {
  const parts = String(expr || '').split(';').map((x) => x.trim()).filter(Boolean);
  return parts.every((part) => {
    const i = part.indexOf(':');
    if (i === -1) return true;
    const col = part.slice(0, i).trim();
    let want = part.slice(i + 1).trim();
    const v = r.str(col);
    const low = v.toLowerCase();
    if (/^any$/i.test(want)) return v !== '';
    if (/^none$/i.test(want)) return v === '';
    const cmp = want.match(/^(>=|<=|>|<)\s*(-?\d+(?:\.\d+)?)$/);
    if (cmp) {
      if (v === '' || isNaN(Number(v))) return false;
      const a = Number(v);
      const b = Number(cmp[2]);
      return cmp[1] === '>=' ? a >= b : cmp[1] === '<=' ? a <= b : cmp[1] === '>' ? a > b : a < b;
    }
    let neg = false;
    if (/^not\s+/i.test(want)) {
      neg = true;
      want = want.replace(/^not\s+/i, '');
    }
    const list = want.split(',').map((x) => x.trim().toLowerCase()).filter(Boolean);
    // Multi-value cells (Owner "A, B", Prior Years "2024, 2025") match on any part.
    const cell = [low].concat(low.split(/\s*[,;\/&]\s*/));
    const hit = list.some((w) => cell.indexOf(w) !== -1);
    return neg ? !hit : hit;
  });
}

/** The Matches (CRM) expression for a label in a list ('' = everyone). */
function cfListMatches(list: string, label: string): string {
  const hit = (cfCampaignLists()[list] || []).filter((x) => x.label.toLowerCase() === String(label || '').toLowerCase())[0];
  return hit ? hit.matches : '';
}

/** How many contacts an Audience + Stage (+ Category, Owner) covers right now. */
function cfCampaignAudienceCount(p: { audience?: string; stage?: string; category?: string; owner?: string }): number {
  const C = AUCTION_CFG.COL;
  const a = cfListMatches('Audience', p.audience || '');
  const st = cfListMatches('Stage', p.stage || '');
  const extra = [p.category ? `${C.CATEGORY}: ${p.category}` : '', p.owner ? `${C.OWNER}: ${p.owner}` : ''].filter(Boolean).join('; ');
  return new CfTable(AUCTION_CFG.SHEETS.CRM).rows().filter((r) => r.str(C.CONTACT_ID) && cfAudienceMatches(r, [a, st, extra].filter(Boolean).join('; '))).length;
}

/**
 * Keeps personal data out of links: UTM values and base URLs may not hold an email address,
 * a phone number or a Contact_ID (they would show in the link and in Google Analytics).
 */
function cfPiiProblem(text: string): string {
  const t = String(text || '');
  const email = /[^\s@/?&=#]+@[^\s@/?&=#]+\.[a-z]{2,}/i;
  const cid = /\b(CF|TEST)-\d{3,}\b/i;
  const phone = /^\+?1?[\s.-]?\(?\d{3}\)?[\s.-]?\d{3}[\s.-]?\d{4}$/;
  // For a URL, check its query and fragment values; otherwise the whole text.
  let values = [t];
  const q = t.match(/^https?:\/\/[^?#]*([?#].*)?$/i);
  if (q) {
    values = (q[1] || '').replace(/^[?#]/, '').split(/[&#]/).map((kv) => {
      const v = kv.indexOf('=') === -1 ? kv : kv.slice(kv.indexOf('=') + 1);
      try {
        return decodeURIComponent(v.replace(/\+/g, ' '));
      } catch (e) {
        return v;
      }
    });
    if (email.test(t.replace(/^https?:\/\/[^/]*/i, ''))) return 'an email address'; // e.g. in the path
  }
  for (const v of values) {
    if (email.test(v)) return 'an email address';
    if (cid.test(v)) return 'a Contact_ID';
    if (phone.test(v.trim())) return 'a phone number';
  }
  return '';
}

/** List name → [{label, code}] from Campaign_Lists (codes are lower case, no spaces). */
let CF_CAMPAIGN_LISTS_CACHE: { [list: string]: Array<{ label: string; code: string; matches: string }> } | null = null;

/** List name → [{label, code, matches}]. Goal also includes Dropdown_Goal; Category and Owner come from 8_Rules_Config. */
function cfCampaignLists(): { [list: string]: Array<{ label: string; code: string; matches: string }> } {
  if (CF_CAMPAIGN_LISTS_CACHE) return CF_CAMPAIGN_LISTS_CACHE;
  const sh = cfCampaignListsSheet();
  const out: { [list: string]: Array<{ label: string; code: string; matches: string }> } = {};
  const push = (list: string, label: string, code: string, matches: string) => {
    const arr = (out[list] = out[list] || []);
    if (arr.some((x) => x.label.toLowerCase() === label.toLowerCase())) return;
    arr.push({ label, code: cfSlug(code || label), matches });
  };
  // Shared with the CRM: the same values its dropdowns use.
  cfRulesDropdown('Dropdown_Goal').forEach((g) => push('Goal', g, g === 'Item Donation' ? 'item' : g === 'Sponsorship' ? 'spon' : g, `${AUCTION_CFG.COL.ASK}: ${g}`));
  cfRulesDropdown('Dropdown_Categories').forEach((c) => push('Category', c, c, `${AUCTION_CFG.COL.CATEGORY}: ${c}`));
  cfRulesDropdown('Dropdown_Owners').forEach((o) => push('Owner', o, o, `${AUCTION_CFG.COL.OWNER}: ${o}`));
  if (sh.getLastRow() >= 2) {
    sh.getRange(2, 1, sh.getLastRow() - 1, 5).getValues().forEach((v) => {
      const list = String(v[0] || '').trim();
      const label = String(v[1] || '').trim();
      if (list && label) push(list, label, String(v[2] || ''), String(v[4] || '').trim());
    });
  }
  CF_CAMPAIGN_LISTS_CACHE = out;
  return out;
}

function cfCampaignCode(list: string, label: string): string {
  const hit = (cfCampaignLists()[list] || []).filter((x) => x.label.toLowerCase() === String(label || '').toLowerCase())[0];
  return hit ? hit.code : cfSlug(label);
}

/** Next ID for this season: "27-001", "27-002", … */
function cfNextCampaignId(): string {
  const yy = cfAuctionYear().slice(-2);
  const sh = cfCampaignsSheet();
  let max = 0;
  if (sh.getLastRow() >= 2) {
    sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues().forEach((v) => {
      const m = String(v[0]).match(/^(\d{2})-(\d{3,})$/);
      if (m && m[1] === yy) max = Math.max(max, Number(m[2]));
    });
  }
  return `${yy}-${String(max + 1).padStart(3, '0')}`;
}

type CfCampaignInput = { url: string; source: string; medium: string; audience: string; stage: string; goal: string; name: string; content?: string; start?: string; end?: string; origin?: string; category?: string; owner?: string };

/** Creates a campaign row and returns { id, url }. Labels must come from Campaign_Lists. */
function cfCreateCampaign(p: CfCampaignInput): { id: string; url: string } {
  const base = String(p.url || '').trim();
  if (!/^https?:\/\/\S+$/i.test(base)) throw new Error('Enter a full web address starting with https://');
  if (!p.source || !p.medium) throw new Error('Pick a Source and a Medium.');
  if (!String(p.name || '').trim()) throw new Error('Give the campaign a short name.');
  // Personal data never goes into a link.
  const pii = cfPiiProblem(base) || cfPiiProblem(p.content || '');
  if (pii) throw new Error(`The link or version holds ${pii}. Links are visible to anyone and to Google Analytics, so leave personal details out.`);
  return (
    cfWithLock('campaigns', () => {
      const id = cfNextCampaignId();
      const content = cfSlug(p.content || '');
      const url = cfAddUtm(base, { source: cfCampaignCode('Source', p.source), medium: cfCampaignCode('Medium', p.medium), campaign: id, content });
      let by = '';
      try {
        by = Session.getActiveUser().getEmail();
      } catch (e) {
        by = '';
      }
      const date = (x?: string) => (x ? cfAsDate(x) || x : '');
      cfAppendCampaignRow({
        Campaign_ID: id, Created: new Date(), By: by, Name: String(p.name).trim(), Season: cfAuctionYear(), Source: p.source, Medium: p.medium,
        Audience: p.audience || '', Stage: p.stage || '', Goal: p.goal || '', Category: p.category || '', Owner: p.owner || '',
        'Base URL': base, Content: content, Start: date(p.start), End: date(p.end), 'Tagged URL': url, Origin: p.origin || 'Campaign link builder',
        'Links clicked': 0, 'Email-assisted gifts': 0,
      });
      cfLog('campaigns', 'CAMPAIGN_CREATED', `${id} "${p.name}" · ${p.source} / ${p.medium}${p.audience ? ' · ' + p.audience : ''}${p.goal ? ' · ' + p.goal : ''}`);
      return { id, url };
    }) || { id: '', url: '' }
  );
}

let CF_TEMPLATE_CAMPAIGN_CACHE: { [key: string]: string } | null = null;

/**
 * Campaign ID for a Carryforward email template this season (created on first use when
 * `create`). Medium is "Email 1:1" for drafts, "Email bulk" for bulk sends.
 */
function cfCampaignForTemplate(templateId: string, bulk: boolean, create: boolean): string {
  const medium = bulk ? 'Email bulk' : 'Email 1:1';
  const origin = `Template: ${templateId}`;
  const season = cfAuctionYear();
  const key = `${season}|${medium}|${origin}`;
  if (!CF_TEMPLATE_CAMPAIGN_CACHE) {
    CF_TEMPLATE_CAMPAIGN_CACHE = {};
    const sh = cfCampaignsSheet();
    if (sh.getLastRow() >= 2) {
      const H = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(String);
      sh.getRange(2, 1, sh.getLastRow() - 1, H.length).getValues().forEach((v) => {
        CF_TEMPLATE_CAMPAIGN_CACHE![`${v[H.indexOf('Season')]}|${v[H.indexOf('Medium')]}|${v[H.indexOf('Origin')]}`] = String(v[0]);
      });
    }
  }
  if (CF_TEMPLATE_CAMPAIGN_CACHE[key] || !create) return CF_TEMPLATE_CAMPAIGN_CACHE[key] || '';
  // Stage and goal from the template's own settings.
  let stage = '';
  let goal = '';
  let tplName = templateId;
  try {
    const T = AUCTION_CFG.TEMPLATE_COL;
    const tabT = new CfTable(AUCTION_CFG.SHEETS.TEMPLATES);
    const row = tabT.rows().filter((r) => r.str(T.ID) === templateId)[0];
    if (row) {
      if (tabT.has(T.NAME) && row.str(T.NAME)) tplName = `${row.str(T.NAME)} (${templateId})`;
      const touch = row.str(T.TOUCH_NUMBER).toLowerCase();
      stage = touch === 'committed' ? 'Thank-you' : touch === 'listed' ? 'Listing live' : /^[2-9]$/.test(touch) ? 'Follow-up' : 'Ask';
      goal = /spons/i.test(row.str(T.ASK)) ? 'Sponsorship' : 'Item Donation';
    }
  } catch (e) {
    // stage and goal stay blank
  }
  const id = cfWithLock('campaigns', () => {
    const next = cfNextCampaignId();
    cfAppendCampaignRow({
      Campaign_ID: next, Created: new Date(), By: 'Carryforward', Name: tplName, Season: season, Source: 'Carryforward email', Medium: medium,
      Stage: stage, Goal: goal, Origin: origin, 'Links clicked': 0, 'Email-assisted gifts': 0,
    });
    return next;
  });
  if (id) CF_TEMPLATE_CAMPAIGN_CACHE[key] = id;
  return id || '';
}

/** Results per campaign: links clicked (Link_Registry) and email-assisted gifts (engagement). */
function cfUpdateCampaignResults(assisted: { [campaignId: string]: number }): void {
  const sh = cfSheet(CF_CAMPAIGNS_TAB);
  if (!sh || sh.getLastRow() < 2) return;
  const clicked: { [id: string]: number } = {};
  const reg = cfSheet(CF_LINK_TAB);
  if (reg && reg.getLastRow() >= 2) {
    reg.getRange(2, 1, reg.getLastRow() - 1, CF_LINK_HEADERS.length).getValues().forEach((v) => {
      if (Number(v[5]) > 0) clicked[String(v[3])] = (clicked[String(v[3])] || 0) + 1;
    });
  }
  const H = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(String);
  const n = sh.getLastRow() - 1;
  const ids = sh.getRange(2, 1, n, 1).getValues().map((v) => String(v[0]));
  const ci = H.indexOf('Links clicked') + 1;
  const gi = H.indexOf('Email-assisted gifts') + 1;
  if (ci > 0) sh.getRange(2, ci, n, 1).setValues(ids.map((id) => [clicked[id] || 0]));
  if (gi > 0) sh.getRange(2, gi, n, 1).setValues(ids.map((id) => [assisted[id] || 0]));
}

function menuCampaignBuilder(): void {
  const lists = cfCampaignLists();
  const presets = cfUtmPresets();
  const esc = (s: string) => String(s).replace(/&/g, '&amp;').replace(/"/g, '&quot;').replace(/</g, '&lt;');
  const opts = (list: string) => (lists[list] || []).map((x) => `<option value="${esc(x.label)}">${esc(x.label)}</option>`).join('');
  const html = `
<style>body{font-family:Arial,sans-serif;font-size:13px;color:#202124}.q{margin:10px 0 3px;font-weight:bold}.n{color:#5f6368;font-weight:normal}
input,select{width:100%;box-sizing:border-box;padding:6px}.row{display:flex;gap:8px}.row>div{flex:1}button{margin-top:12px;padding:8px 14px}
#done{display:none}#url{width:100%;height:70px;font-family:monospace;font-size:12px}.id{font-size:20px;font-weight:bold;margin:6px 0}#err{color:#c5221f}</style>
<div id="form">
<div class="q">1. Where should the link go?</div><select id="preset" onchange="document.getElementById('url').value=this.value"><option value="">Pick a OneCause link, or paste one below</option>${presets.map((p) => `<option value="${esc(p.url)}">${esc(p.label)}</option>`).join('')}</select>
<input id="url" placeholder="https://…">
<div class="q">2. Where will it be shared? <span class="n">(Source)</span></div><select id="source">${opts('Source')}</select>
<div class="q">3. What kind of message? <span class="n">(Medium)</span></div><select id="medium">${opts('Medium')}</select>
<div class="q">4. Who is it for? <span class="n">(Audience)</span></div><select id="audience">${opts('Audience')}</select>
<div class="q">5. What stage? </div><select id="stage">${opts('Stage')}</select>
<div class="q">6. What should they do? <span class="n">(Goal)</span></div><select id="goal">${opts('Goal')}</select>
<div class="row"><div><div class="q">Category <span class="n">(optional)</span></div><select id="category"><option value="">Any</option>${opts('Category')}</select></div>
<div><div class="q">Owner <span class="n">(optional)</span></div><select id="owner"><option value="">Anyone</option>${opts('Owner')}</select></div></div>
<div class="n" id="count"></div>
<div class="q">7. Short name <span class="n">(e.g. Past donors, January wave)</span></div><input id="name">
<div class="row"><div><div class="q">Version <span class="n">(optional; no names, emails or phone numbers)</span></div><input id="content" placeholder="button-a"></div>
<div><div class="q">Start <span class="n">(optional)</span></div><input id="start" type="date"></div><div><div class="q">End <span class="n">(optional)</span></div><input id="end" type="date"></div></div>
<button onclick="cbCreate()">Create link</button> <span id="err"></span>
</div>
<div id="done"><div>Campaign ID</div><div class="id" id="cid"></div><div>Link to share</div><textarea id="out" readonly></textarea>
<button onclick="copy()">Copy link</button> <span id="msg"></span><div style="margin-top:12px"><img id="qr" width="160" height="160" alt="QR code"><div class="n">QR code for flyers: right-click → Save image.</div></div>
<p class="n">Saved in the Campaigns tab with every detail. Results (links clicked, gifts) fill in there.</p><button onclick="google.script.host.close()">Done</button></div>
<script>
function v(i){return document.getElementById(i).value}
function count(){google.script.run.withSuccessHandler(function(n){document.getElementById('count').textContent=n+' contact(s) in the sheet match this audience, stage, category and owner right now.';}).cfCampaignAudienceCount({audience:v('audience'),stage:v('stage'),category:v('category'),owner:v('owner')});}
['audience','stage','category','owner'].forEach(function(i){document.getElementById(i).addEventListener('change',count)});setTimeout(count,50);
function cbCreate(){document.getElementById('err').textContent='Creating…';google.script.run.withSuccessHandler(function(r){document.getElementById('form').style.display='none';document.getElementById('done').style.display='block';document.getElementById('cid').textContent=r.id;document.getElementById('out').value=r.url;document.getElementById('qr').src='https://quickchart.io/qr?size=320&text='+encodeURIComponent(r.url);}).withFailureHandler(function(e){document.getElementById('err').textContent=e.message}).cfCreateCampaign({url:v('url'),source:v('source'),medium:v('medium'),audience:v('audience'),stage:v('stage'),goal:v('goal'),name:v('name'),content:v('content'),start:v('start'),end:v('end'),category:v('category'),owner:v('owner')});}
function copy(){var t=document.getElementById('out');t.select();document.execCommand('copy');document.getElementById('msg').textContent='Copied.';}
</script>`;
  SpreadsheetApp.getUi().showModalDialog(HtmlService.createHtmlOutput(html).setWidth(480).setHeight(680), 'Create a campaign link');
}

/** The batch's campaign ID, created on its first send (Origin "Batch <id>"). */
function cfCampaignForBatch(batch: CfRow, tpl: CfTemplate): string {
  const B = CF_BATCH_COL;
  const have = batch.table.has(B.CAMPAIGN) ? batch.str(B.CAMPAIGN) : '';
  if (have) return have;
  const T = tpl.touch.toLowerCase();
  const stage = T === 'committed' ? 'Thank-you' : T === 'listed' ? 'Listing live' : /^[2-9]$/.test(T) ? 'Follow-up' : 'Ask';
  const id =
    cfWithLock('campaigns', () => {
      const next = cfNextCampaignId();
      cfAppendCampaignRow({
        Campaign_ID: next, Created: new Date(), By: 'Carryforward', Name: batch.str(B.NAME) || tpl.id, Season: cfAuctionYear(),
        Source: 'Carryforward email', Medium: 'Email bulk', Audience: batch.table.has(B.AUDIENCE) ? batch.str(B.AUDIENCE) : '',
        Stage: stage, Goal: /spons/i.test(tpl.ask) ? 'Sponsorship' : 'Item Donation', Origin: `Batch ${batch.str(B.ID)}`, 'Links clicked': 0, 'Email-assisted gifts': 0,
      });
      return next;
    }) || '';
  if (id && batch.table.has(B.CAMPAIGN)) batch.set(B.CAMPAIGN, id);
  return id;
}
