/**
 * unsubscribe.ts — the unsubscribe link in bulk emails (web app: doGet shows a confirm button,
 * doPost unsubscribes; Gmail's one-click unsubscribe also POSTs here).
 *
 * Setup (once, as auction@example.org): Deploy → New deployment → Web app, Execute as: Me,
 * Who has access: Anyone. Put the /exec URL in Script Property UNSUB_URL. Links carry the
 * Contact_ID and a signature (HMAC with Script Property UNSUB_SECRET, created automatically),
 * so nobody can unsubscribe someone else by editing the link.
 */

function cfUnsubscribeUrl(): string {
  return PropertiesService.getScriptProperties().getProperty('UNSUB_URL') || '';
}

function cfUnsubSecret(): string {
  const props = PropertiesService.getScriptProperties();
  let s = props.getProperty('UNSUB_SECRET');
  if (!s) {
    s = Utilities.getUuid() + Utilities.getUuid();
    props.setProperty('UNSUB_SECRET', s);
  }
  return s;
}

function cfUnsubToken(contactId: string): string {
  const sig = Utilities.computeHmacSha256Signature(contactId.toUpperCase(), cfUnsubSecret());
  return Utilities.base64EncodeWebSafe(sig).replace(/=+$/, '').slice(0, 22);
}

/** Link for one contact, or '' when the web app isn't set up yet. */
function cfUnsubscribeLink(contactId: string): string {
  const base = cfUnsubscribeUrl();
  if (!base || !contactId) return '';
  return `${base}?c=${encodeURIComponent(contactId)}&t=${cfUnsubToken(contactId)}`;
}

function cfUnsubPage(title: string, text: string, form = ''): GoogleAppsScript.HTML.HtmlOutput {
  const esc = (s: string) => s.replace(/[&<>"]/g, (ch) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' } as any)[ch]);
  return HtmlService.createHtmlOutput(
    `<div style="font-family:Arial,sans-serif;max-width:480px;margin:48px auto;color:#202124"><h2>${esc(title)}</h2><p>${esc(text)}</p>${form}</div>`,
  ).setTitle('School PTA Auction emails');
}

function doGet(e: GoogleAppsScript.Events.DoGet): GoogleAppsScript.HTML.HtmlOutput {
  // Tracked links in emails (links.ts) use the same web app: ?k=<token>.
  if ((e.parameter || {}).k) return cfClickPage(String(e.parameter.k));
  const c = String((e.parameter || {}).c || '');
  const t = String((e.parameter || {}).t || '');
  if (!c || t !== cfUnsubToken(c)) return cfUnsubPage('Link not recognized', 'This unsubscribe link is incomplete. Reply to the email with "unsubscribe" and we will remove you.');
  const url = cfUnsubscribeUrl() || ScriptApp.getService().getUrl();
  const form = `<form method="post" action="${url}"><input type="hidden" name="c" value="${encodeURIComponent(c)}"><input type="hidden" name="t" value="${t}"><button style="padding:10px 18px;font-size:15px">Unsubscribe</button></form>`;
  return cfUnsubPage('Unsubscribe from school PTA auction emails?', 'You will stop getting auction emails from auction@example.org.', form);
}

function doPost(e: GoogleAppsScript.Events.DoPost): GoogleAppsScript.HTML.HtmlOutput {
  // Gmail's one-click POST keeps c and t in the URL; the confirm form sends them in the body.
  const p = e.parameter || {};
  const c = decodeURIComponent(String(p.c || ''));
  const t = String(p.t || '');
  if (!c || t !== cfUnsubToken(c)) return cfUnsubPage('Link not recognized', 'Reply to the email with "unsubscribe" and we will remove you.');
  cfWithLock('unsubscribe', () => {
    const crm = new CfTable(AUCTION_CFG.SHEETS.CRM);
    const row = crm.rows().filter((r) => r.str(AUCTION_CFG.COL.CONTACT_ID).toUpperCase() === c.toUpperCase())[0];
    if (!row) return;
    if (row.table.has(AUCTION_CFG.COL.OPT_OUT) && !cfTruthy(row.get(AUCTION_CFG.COL.OPT_OUT))) row.set(AUCTION_CFG.COL.OPT_OUT, true);
    cfSetEmailStatus(row, CF_EMAIL_STATUS.UNSUBSCRIBED, 'OPTED_OUT', `Unsubscribed with the link in a bulk email (${c}).`);
  });
  return cfUnsubPage("You're unsubscribed", 'You will not get more school PTA auction emails. Thank you for your support.');
}
