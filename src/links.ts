/**
 * links.ts — links in emails (Dec 15): UTM tags, tracked links and the UTM link builder.
 *
 * cfPrepareLinks(body, contactId, campaign) runs on every draft and bulk email body:
 *  1. UTM_TAGS: links to UTM_DOMAINS get utm_source=cf (Carryforward email), utm_medium=em1
 *     (1:1 draft) or emb (bulk), utm_campaign=<campaign ID for the template this season, see
 *     campaigns.ts>. Existing utm_ values are kept.
 *  2. TRACK_CLICKS: each link becomes <web app>?k=<token>. The token is saved in the hidden
 *     Link_Registry tab (contact, campaign, real URL). Opening it shows a page that records the
 *     click from the browser (so link scanners that don't run scripts don't count) and then
 *     opens the real page. The first click per link logs CLICKED for the contact. Only URLs in
 *     the registry are ever opened, so the link can't be used to send people elsewhere.
 * The web app is the one in Script Property UNSUB_URL (unsubscribe.ts doGet routes ?k=).
 * Link_Registry's Campaign column holds the campaign ID, so clicks roll up by campaign.
 */

const CF_LINK_TAB = 'Link_Registry';
const CF_LINK_HEADERS = ['Token', 'Created', 'Contact_ID', 'Campaign', 'URL', 'Clicks', 'First Click', 'Last Click'];
const CF_URL_RE = /https?:\/\/[^\s<>()"']+[^\s<>()"'.,;:!?]/g;

function cfSlug(s: string): string {
  return String(s || '').toLowerCase().replace(/\[|\]|\(|\)/g, '').replace(/[^a-z0-9]+/g, '-').replace(/^-+|-+$/g, '').slice(0, 60);
}

/** Adds UTM tags to one URL (keeps any utm_ already there). */
function cfAddUtm(url: string, p: { source?: string; medium?: string; campaign?: string; content?: string }): string {
  const hash = url.indexOf('#') === -1 ? '' : url.slice(url.indexOf('#'));
  let base = hash ? url.slice(0, url.indexOf('#')) : url;
  const add: string[] = [];
  const put = (k: string, v?: string) => {
    if (!v) return;
    if (new RegExp(`[?&]${k}=`).test(base)) return;
    add.push(`${k}=${encodeURIComponent(v)}`);
  };
  put('utm_source', p.source);
  put('utm_medium', p.medium);
  put('utm_campaign', p.campaign);
  put('utm_content', p.content);
  if (!add.length) return url;
  base += (base.indexOf('?') === -1 ? '?' : '&') + add.join('&');
  return base + hash;
}

function cfUtmDomain(url: string): boolean {
  const host = (url.match(/^https?:\/\/([^/?#:]+)/i) || [])[1] || '';
  const list = (cfRuleValue('UTM_DOMAINS') || 'onecause.com, example.org').split(/\s*,\s*/).map((d) => d.toLowerCase().replace(/^www\./, '')).filter(Boolean);
  return list.some((d) => host.toLowerCase() === d || host.toLowerCase().endsWith('.' + d));
}

function cfLinkToken(): string {
  const chars = 'ABCDEFGHJKLMNPQRSTUVWXYZabcdefghijkmnopqrstuvwxyz23456789';
  let t = '';
  for (let i = 0; i < 10; i++) t += chars.charAt(Math.floor(Math.random() * chars.length));
  return t;
}

function cfLinkSheet(): GoogleAppsScript.Spreadsheet.Sheet {
  let sh = cfSheet(CF_LINK_TAB);
  if (!sh) {
    sh = cfSpreadsheet().insertSheet(CF_LINK_TAB);
    sh.getRange(1, 1, 1, CF_LINK_HEADERS.length).setValues([CF_LINK_HEADERS]).setFontWeight('bold');
    sh.setFrozenRows(1);
    try {
      sh.hideSheet();
    } catch (e) {
      // the mock in tests can't hide
    }
  }
  return sh;
}

/**
 * Prepares the links in one email body. `register` false = preview only (UTM tags, no tokens).
 * Returns the new body.
 */
function cfPrepareLinks(body: string, contactId: string, templateId: string, register = true, bulk = false, campaignId = ''): string {
  // One campaign ID per template per season (campaigns.ts), or the bulk send's own; a preview doesn't create one.
  let campaign = campaignId;
  if (!campaign) {
    try {
      campaign = cfCampaignForTemplate(templateId, bulk, register);
    } catch (e) {
      campaign = '';
    }
  }
  const rules = cfRules().raw;
  const utmOn = rules['UTM_TAGS'] === undefined ? true : cfTruthy(rules['UTM_TAGS'] as CfCell);
  const trackOn = cfTruthy((rules['TRACK_CLICKS'] ?? false) as CfCell);
  const base = cfUnsubscribeUrl();
  const unsub = base ? base.split('?')[0] : '';
  const rows: CfCell[][] = [];
  const out = String(body || '').replace(CF_URL_RE, (url) => {
    if (unsub && url.indexOf(unsub) === 0) return url; // our own web app (unsubscribe) stays as is
    let u = url;
    // A link that already carries personal data (an email, phone or Contact_ID) gets no UTM tags,
    // so it isn't reported to Google Analytics; the tracked link below still hides it.
    if (utmOn && cfUtmDomain(u) && !cfPiiProblem(u)) u = cfAddUtm(u, { source: 'cf', medium: bulk ? 'emb' : 'em1', campaign: campaign || cfSlug(templateId) });
    if (trackOn && register && base && contactId) {
      const k = cfLinkToken();
      rows.push([k, new Date(), contactId, campaign || templateId, u, 0, '', '']);
      return `${unsub}?k=${k}`;
    }
    return u;
  });
  if (rows.length) {
    const sh = cfLinkSheet();
    sh.getRange(sh.getLastRow() + 1, 1, rows.length, CF_LINK_HEADERS.length).setValues(rows);
  }
  return out;
}

/** Web app page for ?k=: records the click from the browser, then opens the real page. */
function cfClickPage(k: string): GoogleAppsScript.HTML.HtmlOutput {
  const hit = cfFindLink(k);
  if (!hit) return cfUnsubPage('Link not found', 'This link has expired or is incomplete. Reply to the email and we will send it again.');
  const url = String(hit.values[4]);
  const safe = url.replace(/"/g, '&quot;').replace(/</g, '&lt;');
  const js = JSON.stringify(url).replace(/</g, '\\u003c');
  return HtmlService.createHtmlOutput(
    `<div style="font-family:Arial,sans-serif;max-width:480px;margin:48px auto;color:#202124"><p>Opening the school auction page…</p><p><a href="${safe}" target="_top">Continue</a></p></div>` +
      `<script>var u=${js},gone=false;function go(){if(gone)return;gone=true;window.top.location.replace(u);}` +
      `try{google.script.run.withSuccessHandler(go).withFailureHandler(go).cfRecordClick(${JSON.stringify(k)});}catch(e){go();}setTimeout(go,1500);</script>`,
  )
    .setTitle('School PTA Auction')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function cfFindLink(k: string): { row: number; values: CfCell[] } | null {
  if (!/^[A-Za-z0-9]{6,20}$/.test(k)) return null;
  const sh = cfSheet(CF_LINK_TAB);
  if (!sh || sh.getLastRow() < 2) return null;
  const f = sh.getRange(2, 1, sh.getLastRow() - 1, 1).createTextFinder(k).matchEntireCell(true).findNext();
  if (!f) return null;
  const row = f.getRow();
  return { row, values: sh.getRange(row, 1, 1, CF_LINK_HEADERS.length).getValues()[0] };
}

/** Called from the click page (google.script.run). Counts the click; logs CLICKED on the first one. */
function cfRecordClick(k: string): boolean {
  return (
    cfWithLock('links', () => {
      const hit = cfFindLink(String(k || ''));
      if (!hit) return false;
      const sh = cfSheet(CF_LINK_TAB)!;
      const now = new Date();
      const clicks = Number(hit.values[5] || 0) + 1;
      sh.getRange(hit.row, 6, 1, 3).setValues([[clicks, hit.values[6] || now, now]]);
      if (clicks === 1) {
        const crm = new CfTable(AUCTION_CFG.SHEETS.CRM);
        const id = String(hit.values[2]).toUpperCase();
        const row = crm.rows().filter((r) => r.str(AUCTION_CFG.COL.CONTACT_ID).toUpperCase() === id)[0];
        cfLog('links', 'CLICKED', `${hit.values[3]}: ${String(hit.values[4]).split('?')[0]}`, row);
      }
      return true;
    }) || false
  );
}

// ---------------------------------------------------------------------------
// Presets for the campaign link builder (campaigns.ts)
// ---------------------------------------------------------------------------
function cfUtmPresets(): Array<{ label: string; url: string }> {
  const r = (k: string) => cfRuleValue(k);
  return [
    { label: 'Auction site (AUCTION_SITE_URL)', url: r('AUCTION_SITE_URL') },
    { label: 'Item donation form (ITEM_DONATION_FORM_URL)', url: r('ITEM_DONATION_FORM_URL') },
    { label: 'Sponsorship payment (SPONSORSHIP_PAYMENT_URL)', url: r('SPONSORSHIP_PAYMENT_URL') },
  ].filter((p) => p.url);
}
