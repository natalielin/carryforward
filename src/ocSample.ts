/**
 * ocSample.ts — Admin: "Save OneCause sample records". Writes a few real records from each
 * OneCause endpoint we use (every field, one row per field) to the tab OneCause_Sample, so we can
 * see which fields exist before building the donor, purchaser and learning journeys.
 * The current event (ONECAUSE_EVENT_ID) is tried first; if it has no records of a kind yet (e.g. no auction wins before
 * April), the most recent other event that has some is used. Read-only: nothing is sent to OneCause.
 * The tab holds real donor details: delete it when you're done.
 */

function saveOneCauseSamples(): void {
  const ui = SpreadsheetApp.getUi();
  const PER_KIND = 2;
  const events = cfOcGetAll('events', {});
  const current = cfOcEventFilter();
  const eventIds = [current]
    .concat(
      events
        .slice()
        .sort((a, b) => String(b.event_date || '').localeCompare(String(a.event_date || '')))
        .map((e) => 'vevt:' + cfOcId(e.event_id)),
    )
    .filter((id, i, all) => id && id !== 'vevt:' && all.indexOf(id) === i);
  const eventName = (filter: string) => {
    const e = events.filter((x) => 'vevt:' + cfOcId(x.event_id) === filter)[0];
    return e ? `${e.event_name || ''} (${String(e.event_date || '').slice(0, 10)})` : filter;
  };

  type Kind = { label: string; path: string; param: string; extra?: { [k: string]: string }; pick?: (r: any) => boolean };
  const kinds: Kind[] = [
    { label: 'Item donation', path: 'item-donations', param: 'eventID', extra: { includeAllItems: 'true' } },
    { label: 'Paid: auction win', path: 'supporters/activities-v3', param: 'originIDs', pick: (r) => /auction/i.test(String(r.purchased_item_type || '')) },
    { label: 'Paid: sponsorship or donation', path: 'supporters/activities-v3', param: 'originIDs', pick: (r) => /sponsor|donation/i.test(String(r.purchased_item_type || '')) },
    { label: 'Unpaid item', path: 'unpaid-items', param: 'eventID' },
  ];

  const out: CfCell[][] = [['Kind', 'Event', 'Record', 'Field', 'Value']];
  const notes: string[] = [];
  const cache: { [key: string]: any[] } = {};
  kinds.forEach((k) => {
    let found: any[] = [];
    let usedEvent = '';
    for (const ev of eventIds) {
      const key = `${k.path}|${ev}`;
      try {
        cache[key] = cache[key] || cfOcGetAll(k.path, { [k.param]: ev, ...(k.extra || {}) });
      } catch (e) {
        notes.push(`${k.label}: ${String(e).slice(0, 120)}`);
        break;
      }
      found = cache[key].filter((r) => !k.pick || k.pick(r)).slice(0, PER_KIND);
      if (found.length) {
        usedEvent = ev;
        break;
      }
    }
    if (!found.length) notes.push(`${k.label}: none found in any event.`);
    found.forEach((rec, i) => cfOcFlatten(rec).forEach(([f, v]) => out.push([k.label, eventName(usedEvent), i + 1, f, v])));
  });
  // One supporter and one company record (not tied to an event).
  [
    { label: 'Supporter (individual)', path: 'supporters/individuals' },
    { label: 'Supporter (company)', path: 'supporters/companies' },
  ].forEach((k) => {
    try {
      const rec = cfOcGetAll(k.path, {})[0];
      if (rec) cfOcFlatten(rec).forEach(([f, v]) => out.push([k.label, '', 1, f, v]));
      else notes.push(`${k.label}: none found.`);
    } catch (e) {
      notes.push(`${k.label}: ${String(e).slice(0, 120)}`);
    }
  });

  const ss = cfSpreadsheet();
  const name = 'OneCause_Sample';
  const old = ss.getSheetByName(name);
  if (old) ss.deleteSheet(old);
  const sh = ss.insertSheet(name);
  sh.getRange(1, 1, out.length, 5).setValues(out.map((r) => r.map((v) => (typeof v === 'string' && v.length > 5000 ? v.slice(0, 5000) + '…' : v))));
  sh.getRange(1, 1, 1, 5).setFontWeight('bold');
  sh.setFrozenRows(1);
  sh.setColumnWidths(1, 3, 170);
  sh.setColumnWidth(4, 260);
  sh.setColumnWidth(5, 420);
  ss.setActiveSheet(sh);
  cfLog('ocSample', 'SAMPLES_SAVED', `${out.length - 1} fields saved to ${name}. ${notes.join(' ')}`.trim());
  ui.alert(
    'OneCause samples saved',
    `${out.length - 1} fields saved to the "${name}" tab.${notes.length ? '\n\n' + notes.join('\n') : ''}\n\nThe tab holds real donor details: delete it when you're done.`,
    ui.ButtonSet.OK,
  );
}

/** Flattens a record to [field path, value] pairs. JSON strings (e.g. auction_allocations) are opened up too. */
function cfOcFlatten(rec: any, prefix = '', depth = 0): Array<[string, CfCell]> {
  const out: Array<[string, CfCell]> = [];
  Object.keys(rec || {}).forEach((key) => {
    let v = rec[key];
    const path = prefix ? `${prefix}.${key}` : key;
    if (typeof v === 'string' && /^\s*[\[{]/.test(v)) {
      try {
        v = JSON.parse(v);
      } catch (e) {
        /* keep as text */
      }
    }
    if (v && typeof v === 'object' && depth < 3) {
      const inner = cfOcFlatten(v, path, depth + 1);
      if (inner.length) out.push(...inner);
      else out.push([path, Array.isArray(v) ? '[]' : '{}']);
    } else {
      out.push([path, v === null || v === undefined ? '' : typeof v === 'object' ? JSON.stringify(v) : (v as CfCell)]);
    }
  });
  return out;
}
