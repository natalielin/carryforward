/**
 * Carryforward template helper — a "Merge tags" menu inside the email templates Google Doc.
 * Bound to that doc only (documents.currentonly). Source: carryforward/doc-addon.
 *
 *   Merge tags → Open tag picker            sidebar: click a tag to insert it at the cursor
 *   Merge tags → Insert tag → {{…}}         the common tags, straight from the menu
 *   Merge tags → Check tags in this doc     highlights known tags blue, unknown or broken ones red
 *   Merge tags → Insert blank template      copies the "Blank template" block to the cursor
 *
 * Keep TAGS in step with the sheet's merge tags (src/templates.ts CF_MERGE_ALIASES and the
 * importer's cfKnownMergeTags). Any CRM column header also works as a tag.
 */

var TAGS = [
  { tag: '{{First_Name}}', group: 'Any email', note: 'First Name · blank → "Friend"' },
  { tag: '{{Last_Name}}', group: 'Any email', note: 'Last Name' },
  { tag: '{{Company_Name}}', group: 'Any email', note: 'Company Name' },
  { tag: '{{Owner_Name}}', group: 'Any email', note: 'Owner(s) · blank → "The School Auction Team"' },
  { tag: '{{Prior_Contribution}}', group: 'Any email', note: 'e.g. a $2,500 contribution (2025) · blank → "your past support"' },
  { tag: '{{Prior_Years}}', group: 'Any email', note: 'e.g. 2025, 2026 · blank → "past years"' },
  { tag: '{{Goal_Type}}', group: 'Any email', note: 'Item Donation or Sponsorship' },
  { tag: '{{Auction_Year}}', group: 'Any email', note: 'This season, e.g. 2027 (never type the year)' },
  { tag: '{{Prior_Auction_Stats}}', group: 'Any email', note: 'e.g. $425 sold | 12 bids · blank → "strong community support"' },
  { tag: '{{Live_Lot_URL}}', group: 'Any email', note: 'Their listing link in the current auction' },
  { tag: '{{Live_Momentum}}', group: 'Any email', note: 'e.g. 9 bids | high $310' },
  { tag: '{{Committed_Item}}', group: 'Thank-you emails', note: 'What they offered, from their reply' },
  { tag: '{{Donation_Form_URL}}', group: 'Links (any email)', note: 'Item donation form link (ITEM_DONATION_FORM_URL)' },
  { tag: '{{Auction_Site_URL}}', group: 'Links (any email)', note: 'Auction website (AUCTION_SITE_URL)' },
  { tag: '{{Sponsorship_Payment_URL}}', group: 'Links (any email)', note: 'Sponsor payment link (SPONSORSHIP_PAYMENT_URL)' },
  { tag: '{{Unsubscribe_URL}}', group: 'Bulk emails', note: 'Already in the bulk footer' }
];

/** Other names the sheet accepts (CRM headers and old names). Lower case, spaces for _. */
var EXTRA_OK = ['ask type', 'category', 'prospect source', 'owner', 'goal', 'primary email', 'secondary email', 'phone',
  'full address', 'last donation value', 'prior years donated', 'last auction stats', 'lot url', 'bid activity',
  'contact history', 'outreach stage', 'email template', 'last touch date', 'last touch channel', 'touch count',
  'contact id', 'date added', 'first name', 'last name', 'company name'];

var HIGHLIGHT = '#E8F0FE';
var PROBLEM = '#F4C7C3';

function onOpen() {
  var ui = DocumentApp.getUi();
  var insert = ui.createMenu('Insert tag');
  insert.addItem('{{First_Name}}', 'insFirstName').addItem('{{Company_Name}}', 'insCompanyName')
    .addItem('{{Owner_Name}}', 'insOwnerName').addItem('{{Prior_Contribution}}', 'insPriorContribution')
    .addItem('{{Prior_Years}}', 'insPriorYears').addItem('{{Auction_Year}}', 'insAuctionYear')
    .addItem('{{Committed_Item}}', 'insCommittedItem');
  ui.createMenu('Merge tags')
    .addItem('Open tag picker', 'showTagPicker')
    .addSubMenu(insert)
    .addSeparator()
    .addItem('Check tags in this doc', 'checkTags')
    .addItem('Insert blank template', 'insertBlankTemplate')
    .addSeparator()
    .addItem('How tags work', 'showHelp')
    .addToUi();
}

function onInstall() { onOpen(); }

function insFirstName() { insertTag('{{First_Name}}'); }
function insCompanyName() { insertTag('{{Company_Name}}'); }
function insOwnerName() { insertTag('{{Owner_Name}}'); }
function insPriorContribution() { insertTag('{{Prior_Contribution}}'); }
function insPriorYears() { insertTag('{{Prior_Years}}'); }
function insAuctionYear() { insertTag('{{Auction_Year}}'); }
function insCommittedItem() { insertTag('{{Committed_Item}}'); }

function showTagPicker() {
  var html = HtmlService.createTemplateFromFile('Sidebar');
  html.tags = TAGS;
  DocumentApp.getUi().showSidebar(html.evaluate().setTitle('Merge tags'));
}

function getTags() { return TAGS; }

/** Inserts a tag at the cursor, or in place of selected text. Returns a message for the sidebar. */
function insertTag(tag) {
  tag = String(tag || '').trim();
  if (!/^\{\{[^{}]+\}\}$/.test(tag)) tag = '{{' + tag.replace(/^\{+|\}+$/g, '') + '}}';
  var doc = DocumentApp.getActiveDocument();
  var cursor = doc.getCursor();
  if (cursor) {
    var el = cursor.insertText(tag);
    if (!el) return say('Click inside a paragraph first, then insert the tag.');
    el.setBackgroundColor(HIGHLIGHT);
    var after = doc.newPosition(el, el.getText().length);
    try { doc.setCursor(after); } catch (e) {}
    // Text typed right after the tag shouldn't inherit the highlight.
    return 'Inserted ' + tag;
  }
  var sel = doc.getSelection();
  if (sel) {
    var parts = sel.getRangeElements();
    if (parts.length === 1 && parts[0].getElement().editAsText) {
      var r = parts[0];
      var text = r.getElement().editAsText();
      var start = r.isPartial() ? r.getStartOffset() : 0;
      var end = r.isPartial() ? r.getEndOffsetInclusive() : text.getText().length - 1;
      text.deleteText(start, end);
      text.insertText(start, tag);
      text.setBackgroundColor(start, start + tag.length - 1, HIGHLIGHT);
      return 'Replaced the selection with ' + tag;
    }
    return say('Select text inside one paragraph, or click where the tag should go.');
  }
  return say('Click where the tag should go, then insert it.');
}

function say(msg) {
  try { DocumentApp.getUi().alert(msg); } catch (e) {}
  return msg;
}

function normTag(t) { return String(t).toLowerCase().replace(/[_\s]+/g, ' ').trim(); }

function knownTags() {
  var ok = {};
  TAGS.forEach(function (t) { ok[normTag(t.tag.slice(2, -2))] = true; });
  EXTRA_OK.forEach(function (t) { ok[t] = true; });
  return ok;
}

/** Highlights every tag: blue if the sheet can fill it, red if not; also flags single braces. */
/** Body of the tab the user is in (docs with tabs), else the first tab. */
function activeBody(doc) {
  try {
    var tab = doc.getActiveTab();
    if (tab) return tab.asDocumentTab().getBody();
  } catch (e) {}
  return doc.getBody();
}

/** Every tab's body, child tabs included. */
function allBodies(doc) {
  var out = [];
  function walk(tabs) {
    (tabs || []).forEach(function (t) {
      if (t.getType() === DocumentApp.TabType.DOCUMENT_TAB) out.push(t.asDocumentTab().getBody());
      walk(t.getChildTabs());
    });
  }
  try { walk(doc.getTabs()); } catch (e) {}
  if (!out.length) out.push(doc.getBody());
  return out;
}

function checkTags() {
  var body = activeBody(DocumentApp.getActiveDocument());
  var ok = knownTags();
  var bad = [];
  var good = 0;
  var found = body.findText('\\{\\{[^{}]*\\}\\}');
  while (found) {
    var el = found.getElement().asText();
    var s = found.getStartOffset();
    var e = found.getEndOffsetInclusive();
    var tag = el.getText().substring(s, e + 1);
    var known = ok[normTag(tag.slice(2, -2))];
    el.setBackgroundColor(s, e, known ? HIGHLIGHT : PROBLEM);
    if (known) good++; else if (bad.indexOf(tag) === -1) bad.push(tag);
    found = body.findText('\\{\\{[^{}]*\\}\\}', found);
  }
  // One brace on a side: {First_Name}, {{First_Name}, {First_Name}}
  var broken = [];
  var f2 = body.findText('(^|[^{])\\{[A-Za-z_ ]+\\}([^}]|$)|\\{\\{[A-Za-z_ ]+\\}([^}]|$)|(^|[^{])\\{[A-Za-z_ ]+\\}\\}');
  while (f2) {
    var el2 = f2.getElement().asText();
    el2.setBackgroundColor(f2.getStartOffset(), f2.getEndOffsetInclusive(), PROBLEM);
    var t2 = el2.getText().substring(f2.getStartOffset(), f2.getEndOffsetInclusive() + 1).trim();
    if (broken.indexOf(t2) === -1) broken.push(t2);
    f2 = body.findText('(^|[^{])\\{[A-Za-z_ ]+\\}([^}]|$)|\\{\\{[A-Za-z_ ]+\\}([^}]|$)|(^|[^{])\\{[A-Za-z_ ]+\\}\\}', f2);
  }
  var msg = good + ' tag(s) look right (blue).';
  if (bad.length) msg += '\n\nNot recognized (red): ' + bad.join(', ') + '\nThese would come out blank. Check the spelling against the tag picker.';
  if (broken.length) msg += '\n\nBraces look wrong (red): ' + broken.slice(0, 8).join(', ') + '\nTags need two curly braces on each side, like {{First_Name}}.';
  if (!bad.length && !broken.length) msg += ' No problems found.';
  DocumentApp.getUi().alert('Tag check', msg, DocumentApp.getUi().ButtonSet.OK);
  return msg;
}

/** Copies the block under the "Blank template" heading (heading, table, Subject, Body) to the cursor. */
function insertBlankTemplate() {
  var doc = DocumentApp.getActiveDocument();
  var cursor = doc.getCursor();
  if (!cursor) return say('Click on an empty line where the new template should go.');
  // The Blank template section can be in any tab (usually the Guide tab).
  var src = null;
  var start = -1;
  allBodies(doc).forEach(function (b) {
    if (src) return;
    for (var i = 0; i < b.getNumChildren(); i++) {
      var c = b.getChild(i);
      if (c.getType() === DocumentApp.ElementType.PARAGRAPH && /^blank template/i.test(c.asParagraph().getText())) { src = b; start = i + 1; return; }
    }
  });
  if (!src) return say('No "Blank template" section found in this doc.');
  var n = src.getNumChildren();
  var block = [];
  for (var j = start; j < n; j++) {
    var el = src.getChild(j);
    if (j > start + 1 && el.getType() === DocumentApp.ElementType.PARAGRAPH && el.asParagraph().getHeading() !== DocumentApp.ParagraphHeading.NORMAL) break;
    if (j === start && el.getType() === DocumentApp.ElementType.PARAGRAPH && el.asParagraph().getHeading() === DocumentApp.ParagraphHeading.NORMAL) continue; // intro line
    block.push(el.copy());
  }
  // Insert after the paragraph that holds the cursor.
  var at = cursor.getElement();
  while (at.getParent().getType() !== DocumentApp.ElementType.BODY_SECTION) at = at.getParent();
  var body = at.getParent().asBody();
  var idx = body.getChildIndex(at) + 1;
  block.forEach(function (el, k) {
    var t = el.getType();
    if (t === DocumentApp.ElementType.TABLE) body.insertTable(idx + k, el.asTable());
    else if (t === DocumentApp.ElementType.LIST_ITEM) body.insertListItem(idx + k, el.asListItem());
    else body.insertParagraph(idx + k, el.asParagraph());
  });
  return say('Blank template inserted. Replace the heading with the template\u2019s name (the import adds its em1-/emb- ID), fill the table, then write Subject and Body. Set Status to Approved once a chair approves.');
}

function showHelp() {
  DocumentApp.getUi().alert('How tags work',
    'Tags are placeholders in two curly braces, like {{First_Name}}. When a draft is made they are replaced with the contact\'s details.\n\n' +
    '• Capitals, spaces and underscores don\'t matter.\n• A misspelled tag comes out blank: run Check tags in this doc.\n' +
    '• Never type the year; use {{Auction_Year}}.\n• Any column in 1_Master_CRM works too, e.g. {{Category}}.\n\n' +
    'When a template is approved, set its Status to Approved. An admin then runs Admin → Run now → Import templates from the doc in the sheet.',
    DocumentApp.getUi().ButtonSet.OK);
}
