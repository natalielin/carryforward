/**
 * dashboard.ts — the "Dashboard" tab, the sheet's landing page. Top: Carryforward header
 * (value prop read from Read_Me!B3, links to Read_Me and the technical guide), KPI tiles,
 * then in-cell bar charts (SPARKLINE formulas, no chart objects to maintain): funnel,
 * needs attention, commit rate by source, gifts by stage, email A/B. Below: detail tables.
 * Every count is a live formula over its source tab (built by cfDashFormulas from the current
 * column letters); values that no tab holds (by owner, OneCause totals) carry an N("…") label so
 * the formula bar names their source. After writing, each formula is checked against the
 * script's own count and any difference is logged as FORMULA_MISMATCH. Rebuilt in full on every refresh (menu, after the reply scan, after the
 * nightly OneCause sync). Rows whose Contact_ID starts with TEST- are left out.
 * Read-only for the CRM: it never writes anywhere but the Dashboard tab.
 */

function refreshDashboard(): void {
  cfRefreshDashboard();
  SpreadsheetApp.getActive().toast('Dashboard refreshed.', 'School Auction', 5);
}

function cfRefreshDashboard(): void {
  try {
    cfRefreshSendHistory(); // 7_Send_History, rebuilt from 6_Agent_Log
  } catch (e) {
    cfLog('sendHistory', 'ERROR', String(e));
  }
  let templateResults: { [id: string]: { sent: number; replied: number; committed: number } } = {};
  try {
    cfRefreshTemplateResults(); // L1: counts in 3_Templates_and_Tests
    templateResults = cfTemplateResults();
  } catch (e) {
    cfLog('dashboard', 'WARN', 'Template results not updated: ' + e);
  }
  const C = AUCTION_CFG.COL;
  const S = AUCTION_CFG.SYNC_COL;
  const ST = AUCTION_CFG.STAGE;
  const GS = AUCTION_CFG.GIFT_STAGE;
  const isTest = (id: string) => /^TEST-/i.test(id);

  const crm = new CfTable(AUCTION_CFG.SHEETS.CRM).rows().filter((r) => r.str(C.CONTACT_ID) && !isTest(r.str(C.CONTACT_ID)));
  let gifts: CfRow[] = [];
  try {
    gifts = new CfTable(AUCTION_CFG.SHEETS.ONECAUSE_SYNC).rows().filter((r) => !isTest(r.str(S.CONTACT_ID)) && (r.str(S.CONTACT_ID) || r.str(S.OC_ITEM_ID)));
  } catch (e) {
    gifts = [];
  }

  // Live formulas: every count on the tab is a formula over its source tab, so clicking a cell
  // shows exactly where the number comes from. F builds them from the current column letters.
  const F = cfDashFormulas();
  const REPLIED: string[] = [ST.IN_CONVERSATION, ST.COMMITTED, ST.IN_ONECAUSE, ST.DECLINED];
  const COMMITTED: string[] = [ST.COMMITTED, ST.IN_ONECAUSE];
  const emailed = (r: CfRow) =>
    Number(r.get(C.TOUCH_COUNT)) > 0 || ([ST.SENT, ST.MAX_TOUCHES] as string[]).concat(REPLIED).indexOf(r.str(C.STAGE)) !== -1;
  const replied = (r: CfRow) => REPLIED.indexOf(r.str(C.STAGE)) !== -1;
  const committed = (r: CfRow) => COMMITTED.indexOf(r.str(C.STAGE)) !== -1;
  const inOc = (r: CfRow) => r.str(C.STAGE) === ST.IN_ONECAUSE;
  const num = (v: CfCell) => Number(String(v === null ? '' : v).replace(/[$,\s]/g, '')) || 0;
  const pct = (a: number, b: number) => (b ? Math.round((a / b) * 100) + '%' : '–');

  // Owners: "A, B" or "A & B" credits each owner.
  const ownersOf = (r: CfRow | undefined) => {
    const list = r ? r.str(C.OWNER).split(/\s*(?:,|&|\band\b|\/)\s*/i).filter(Boolean) : [];
    return list.length ? list : ['(no owner)'];
  };
  const crmById: { [id: string]: CfRow } = {};
  crm.forEach((r) => (crmById[r.str(C.CONTACT_ID).toUpperCase()] = r));

  const out: CfCell[][] = [];
  const W = 8;
  const line = (...cells: CfCell[]) => out.push(cells.concat(Array(W).fill('')).slice(0, W));
  const heads: number[] = [];
  // Transparency: rates are written as short formulas over the cells beside them (R1C1,
  // relative), counts carry a hover note naming their source and definition.
  const fx: Array<{ i: number; c: number; f: string }> = [];
  const notes: Array<{ i: number; c: number; note: string }> = [];
  const fxLast = (c: number, f: string) => fx.push({ i: out.length - 1, c, f });
  // A1 formulas with the value the script computed, checked against the sheet after writing.
  const fa: Array<{ i: number; c: number; f: string; expect: number }> = [];
  const faLast = (c: number, f: string, expect: number) => { if (f) fa.push({ i: out.length - 1, c, f, expect }); };
  const labelled = (v: number, why: string) => `=${Math.round(v * 100) / 100}+N(${cfQ(why)})`;
  const noteLast = (c: number, note: string) => notes.push({ i: out.length - 1, c, note });
  const section = (title: string, caption: string) => {
    if (out.length) line();
    heads.push(out.length + 1);
    line(title, caption);
  };
  const N = CF_DASH_NOTES;
  const tz = Session.getScriptTimeZone();

  line('Details');

  // 1. Outreach funnel
  section('Outreach funnel', 'Source: Outreach Stage and Touch Count in 1_Master_CRM. Click a % to see its formula.');
  line('Step', 'Contacts', '% of all', '% of previous step');
  const funnelStart = out.length; // index of the first funnel data row
  const steps: Array<[string, number]> = [
    ['All contacts', crm.length],
    ['Emailed', crm.filter(emailed).length],
    ['Replied', crm.filter(replied).length],
    ['Committed', crm.filter(committed).length],
    ['In OneCause', crm.filter(inOc).length],
  ];
  const funnelNotes = [N.all, N.emailed, N.replied, N.committed, N.inOc];
  steps.forEach(([name, n], i) => {
    line(name, n, '', '');
    faLast(2, F.crm([F.all, F.emailed, F.replied, F.committed, F.inOc][i]), n);
    fxLast(3, `=IFERROR(RC[-1]/${i ? `R[-${i}]` : "R"}C[-1],"–")`);
    if (i) fxLast(4, '=IFERROR(RC[-2]/R[-1]C[-2],"–")');
    noteLast(2, funnelNotes[i]);
  });

  // 2. Outreach Stage
  section('Contacts by Outreach Stage', 'Source: Outreach Stage column in 1_Master_CRM.');
  line('Stage', 'Contacts');
  const stageCount: { [s: string]: number } = {};
  crm.forEach((r) => {
    const s = r.str(C.STAGE) || '(blank)';
    stageCount[s] = (stageCount[s] || 0) + 1;
  });
  const order: string[] = ['(blank)', ST.NEW, ST.QUEUED, ST.ON_HOLD, ST.DRAFT_READY, ST.SENT, ST.IN_CONVERSATION, ST.COMMITTED, ST.IN_ONECAUSE, ST.DECLINED, ST.MAX_TOUCHES];
  Object.keys(stageCount)
    .sort((a, b) => (order.indexOf(a) + 1 || 99) - (order.indexOf(b) + 1 || 99))
    .forEach((s) => {
      line(s, stageCount[s]);
      faLast(2, F.crm(F.stage(s)), stageCount[s]);
    });

  // 3. Gifts by stage
  section('Gifts by stage (5_OneCause_Sync)', 'Source: Gift_Stage, Estimated_Value and Amount_Raised in 5_OneCause_Sync.');
  line('Gift stage', 'Gifts', 'Est. value', 'Raised');
  const giftStages: string[] = [GS.COMMITTED, GS.IN_ONECAUSE, GS.RECEIVED, GS.LISTED, GS.SOLD, GS.PAID];
  const byGs: { [s: string]: { n: number; est: number; raised: number } } = {};
  gifts.forEach((g) => {
    const s = g.str(S.GIFT_STAGE) || GS.COMMITTED;
    const b = (byGs[s] = byGs[s] || { n: 0, est: 0, raised: 0 });
    b.n++;
    b.est += num(g.get(S.ESTIMATED_VALUE));
    b.raised += num(g.get(S.RAISED));
  });
  const tot = { n: 0, est: 0, raised: 0 };
  let giftRows = 0;
  let giftStartIdx = 0;
  giftStages.concat(Object.keys(byGs).filter((s) => giftStages.indexOf(s) === -1)).forEach((s) => {
    const b = byGs[s] || { n: 0, est: 0, raised: 0 };
    line(s, b.n, b.est, b.raised);
    if (giftRows === 0) giftStartIdx = out.length - 1;
    faLast(2, F.gift(F.giftStage(s)), b.n);
    faLast(3, F.giftSum(F.giftStage(s), 'est'), b.est);
    faLast(4, F.giftSum(F.giftStage(s), 'raised'), b.raised);
    giftRows++;
    tot.n += b.n;
    tot.est += b.est;
    tot.raised += b.raised;
  });
  line('Total', tot.n, tot.est, tot.raised);
  [2, 3, 4].forEach((c) => fxLast(c, `=SUM(R[-${giftRows}]C:R[-1]C)`));
  const giftTotalIdx = out.length - 1;

  // 4. By owner
  section('By owner', 'Source: Owner in 1_Master_CRM. Co-owned contacts count for each owner; gift value is split evenly.');
  line('Owner', 'Contacts', 'Emailed', 'Replied', 'Committed', 'Est. value', 'Raised');
  type Agg = { contacts: number; emailed: number; replied: number; committed: number; est: number; raised: number };
  const byOwner: { [o: string]: Agg } = {};
  const agg = (o: string) => (byOwner[o] = byOwner[o] || { contacts: 0, emailed: 0, replied: 0, committed: 0, est: 0, raised: 0 });
  crm.forEach((r) =>
    ownersOf(r).forEach((o) => {
      const a = agg(o);
      a.contacts++;
      if (emailed(r)) a.emailed++;
      if (replied(r)) a.replied++;
      if (committed(r)) a.committed++;
    }),
  );
  gifts.forEach((g) => {
    const owners = ownersOf(crmById[g.str(S.CONTACT_ID).toUpperCase()]);
    owners.forEach((o) => {
      // Split credit evenly between co-owners so totals still add up.
      agg(o).est += num(g.get(S.ESTIMATED_VALUE)) / owners.length;
      agg(o).raised += num(g.get(S.RAISED)) / owners.length;
    });
  });
  Object.keys(byOwner)
    .sort((a, b) => byOwner[b].committed - byOwner[a].committed || byOwner[b].contacts - byOwner[a].contacts)
    .forEach((o) => {
      const a = byOwner[o];
      line(o, a.contacts, a.emailed, a.replied, a.committed, Math.round(a.est), Math.round(a.raised));
      const why = `By owner, computed at the last refresh from Owner in 1_Master_CRM (co-owned contacts count for each owner; gift value is split evenly). Owner: ${o}`;
      [a.contacts, a.emailed, a.replied, a.committed, Math.round(a.est), Math.round(a.raised)].forEach((v, k) => faLast(k + 2, labelled(v, why), v));
    });

  // 5. By Prospect Source (what kind of lead works)
  section('By Prospect Source', 'Source: Prospect Source in 1_Master_CRM. Rates are Replied ÷ Emailed and Committed ÷ Emailed.');
  line('Source', 'Contacts', 'Emailed', 'Replied', 'Committed', 'Reply rate', 'Commit rate', 'Avg score');
  noteLast(8, 'Average Engagement Score (1_Master_CRM) of the scored contacts from this source. Unsubscribed contacts are not scored. Points are the SCORE_ rules in 8_Rules_Config.');
  const bySource: { [s: string]: { n: number; e: number; r: number; c: number; ss: number; sn: number } } = {};
  const sourceIdx: { [s: string]: number } = {};
  crm.forEach((r) => {
    // "New Prospect (https://…)" → "New Prospect"
    const s = r.str(C.PROSPECT_SOURCE).replace(/\s*\(.*$/, '').trim() || '(blank)';
    const b = (bySource[s] = bySource[s] || { n: 0, e: 0, r: 0, c: 0, ss: 0, sn: 0 });
    b.n++;
    const sc = r.get('Engagement Score');
    if (sc !== null && sc !== '' && !isNaN(Number(sc))) {
      b.ss += Number(sc);
      b.sn++;
    }
    if (emailed(r)) b.e++;
    if (replied(r)) b.r++;
    if (committed(r)) b.c++;
  });
  Object.keys(bySource)
    .sort((a, b) => bySource[b].n - bySource[a].n)
    .forEach((s) => {
      const b = bySource[s];
      line(s, b.n, b.e, b.r, b.c, '', '');
      sourceIdx[s] = out.length - 1;
      faLast(2, F.crm(F.source(s)), b.n);
      faLast(3, F.crm(F.source(s) + '*' + F.emailed), b.e);
      faLast(4, F.crm(F.source(s) + '*' + F.replied), b.r);
      faLast(5, F.crm(F.source(s) + '*' + F.committed), b.c);
      fxLast(6, '=IFERROR(RC[-2]/RC[-3],"–")');
      fxLast(7, '=IFERROR(RC[-2]/RC[-4],"–")');
      if (b.sn) {
        const avg = Math.round((b.ss / b.sn) * 10) / 10;
        faLast(8, labelled(avg, `Average Engagement Score of ${b.sn} scored contact(s) with Prospect Source "${s}", at the last refresh.`), avg);
      }
    });

  // 6. Email templates (A/B results, counted from the agent log)
  section('Email templates (A/B results)', 'Source: 6_Agent_Log. Each send counts for the template of its draft; a first reply or yes counts for the last template sent.');
  line('Template', 'Sent', 'Replied', 'Committed', 'Reply rate', 'Commit rate');
  const tplIdx: { [id: string]: number } = {};
  // Dec 16: show "Name (em1-001)"; results stay keyed by the permanent ID.
  const tplLabel: { [id: string]: string } = {};
  try {
    cfLoadTemplates().forEach((t) => (tplLabel[t.id] = cfTemplateLabel(t)));
  } catch (e) {
    // labels fall back to IDs
  }
  const tplIds = Object.keys(templateResults).sort((a, b) => templateResults[b].sent - templateResults[a].sent);
  if (!tplIds.length) line('No emails sent yet with a recorded template.');
  tplIds.forEach((id) => {
    const x = templateResults[id];
    line(tplLabel[id] || id, x.sent, x.replied, x.committed, '', '');
    tplIdx[id] = out.length - 1;
    faLast(2, F.tpl(id, 'Sent_Count'), x.sent);
    faLast(3, F.tpl(id, 'Reply_Count'), x.replied);
    faLast(4, F.tpl(id, 'Committed_Count'), x.committed);
    fxLast(5, '=IFERROR(RC[-2]/RC[-3],"–")');
    fxLast(6, '=IFERROR(RC[-2]/RC[-4],"–")');
  });

  // 7. OneCause event snapshot
  section('OneCause event (from the last sync)', 'Source: OneCause API, read nightly (read-only).');
  let snap: any = {};
  try {
    snap = JSON.parse(PropertiesService.getScriptProperties().getProperty('CF_OC_SNAPSHOT') || '{}');
  } catch (e) {
    snap = {};
  }
  if (!snap.at) {
    line('No OneCause sync yet. Run School Auction → Admin → Run now → Sync with OneCause.');
  } else {
    const raisedTotal = (Number(snap.sponsorshipsPaid) || 0) + (Number(snap.auctionSales) || 0);
    line('Measure', 'Value');
    line('Event', [snap.eventName, snap.eventDate ? String(snap.eventDate).slice(0, 10) : ''].filter(Boolean).join(' · '));
    const ocWhy = `From the OneCause API at the last sync (${Utilities.formatDate(new Date(snap.at), tz, 'MMM d, yyyy h:mm a')}). No sheet cell holds this value.`;
    line('Goal (set in OneCause)', Number(snap.goal) || 0);
    faLast(2, labelled(Number(snap.goal) || 0, ocWhy), Number(snap.goal) || 0);
    line('Committed in tracker (est. value)', tot.est);
    fxLast(2, `=R[${giftTotalIdx - (out.length - 1)}]C[1]`);
    line('% of goal committed', '');
    fxLast(2, '=IFERROR(R[-1]C/R[-2]C,"–")');
    line('Sponsorships paid', Number(snap.sponsorshipsPaid) || 0);
    faLast(2, labelled(Number(snap.sponsorshipsPaid) || 0, ocWhy), Number(snap.sponsorshipsPaid) || 0);
    line('Auction sales paid', Number(snap.auctionSales) || 0);
    faLast(2, labelled(Number(snap.auctionSales) || 0, ocWhy), Number(snap.auctionSales) || 0);
    line('% of goal raised (sponsorships + auction)', '');
    fxLast(2, '=IFERROR((R[-2]C+R[-1]C)/R[-5]C,"–")');
    void raisedTotal;
    line('Donations total (OneCause)', Number(snap.donationsTotal) || 0);
    faLast(2, labelled(Number(snap.donationsTotal) || 0, ocWhy), Number(snap.donationsTotal) || 0);
    line('Items in OneCause · listed', `${snap.itemCount || 0} · ${snap.itemsListed || 0}`);
    line('Last sync', Utilities.formatDate(new Date(snap.at), tz, 'MMM d, yyyy h:mm a'));
  }

  // Overview (top of the tab)
  const week = cfWeekActivity(isTest);
  let namesToReview = 0;
  try {
    namesToReview = new CfTable(AUCTION_CFG.SHEETS.NAME_REVIEW).rows().filter((r) => /^open/i.test(r.str('Status'))).length;
  } catch (e) {
    namesToReview = 0;
  }
  const stageN = (s: string) => crm.filter((r) => r.str(C.STAGE) === s).length;
  const csvReady = gifts.filter((g) => g.str(S.STATUS) === AUCTION_CFG.SYNC_STATUS.CSV).length;
  const goal = Number(snap.goal) || 0;
  const nEmailed = steps[1][1];
  const nReplied = steps[2][1];
  const nCommitted = steps[3][1];
  const sources = Object.keys(bySource)
    .filter((k) => bySource[k].e > 0)
    .sort((a, b) => bySource[b].e - bySource[a].e)
    .slice(0, 6)
    .map((k) => ({ label: k, rate: bySource[k].e ? bySource[k].c / bySource[k].e : 0, n: bySource[k].e }));
  const giftBars = giftStages.map((g) => ({ label: g, n: (byGs[g] || { n: 0 }).n }));
  const tpls = tplIds.slice(0, 8).map((id) => ({ id, label: tplLabel[id] || id, rate: templateResults[id].sent ? templateResults[id].replied / templateResults[id].sent : 0, n: templateResults[id].sent }));

  const ss = SpreadsheetApp.getActive();
  let sh = cfSheet(AUCTION_CFG.SHEETS.DASHBOARD);
  if (!sh) sh = ss.insertSheet(AUCTION_CFG.SHEETS.DASHBOARD, 0);
  sh.getRange(1, 1, sh.getMaxRows(), sh.getMaxColumns()).breakApart();
  sh.clear();
  sh.clearFormats();
  sh.clearConditionalFormatRules();
  const ov: CfOverview = {
    updated: Utilities.formatDate(new Date(), tz, 'MMM d, yyyy h:mm a'),
    tiles: [
      { label: 'Contacts in play', value: crm.length, sub: `${stageN(ST.NEW)} not contacted yet` },
      { label: 'Emailed', value: nEmailed, sub: `+${week.sent} sent this week` },
      { label: 'Reply rate', value: pct(nReplied, nEmailed), sub: `${week.replies} replies this week` },
      { label: 'Committed', value: nCommitted, sub: `+${week.committed} this week` },
      { label: goal ? 'Committed vs goal' : 'Committed (est. value)', value: tot.est, sub: goal ? `${pct(tot.est, goal)} of $${Math.round(goal).toLocaleString('en-US')}` : 'Goal appears after OneCause sync', progress: goal ? Math.min(tot.est / goal, 1) : -1, money: true },
    ],
    funnel: steps.map(([label, n]) => ({ label, n })),
    attention: [
      { label: 'Replies to answer (In Conversation)', n: stageN(ST.IN_CONVERSATION), urgent: true, note: 'Contacts whose Outreach Stage is In Conversation in 1_Master_CRM: they replied with a question; follow-ups are paused until someone answers.' },
      { label: 'Drafts waiting to send (Draft Ready)', n: stageN(ST.DRAFT_READY), urgent: false, note: 'Contacts whose Outreach Stage is Draft Ready: a draft is waiting in auction@example.org Drafts.' },
      { label: 'Committed, not yet in OneCause', n: stageN(ST.COMMITTED), urgent: false, note: 'Contacts whose Outreach Stage is Committed: they said yes, but the nightly sync has not found their gift in OneCause yet.' },
      { label: 'Gifts ready for CSV import', n: csvReady, urgent: false, note: 'Rows in 5_OneCause_Sync with Sync_Status "Ready for CSV Export", for the OneCause lead to import.' },
      { label: 'Names to review (2_Name_Review)', n: namesToReview, urgent: false, note: 'Rows in 2_Name_Review whose Status starts with Open.' },
    ],
    sources,
    giftBars,
    tpls,
    pos: { funnel: [], sources: [], gifts: [], tpls: [], attention: [], tiles: [], health: [] },
  };
  const startDetails = cfWriteOverview(sh, ov);

  // Details (tables) below the overview
  const R0 = startDetails;
  const details = sh.getRange(R0, 1, out.length, W);
  details.setNumberFormat('#,##0').setFontSize(10).setVerticalAlignment('middle');
  details.setValues(out);
  sh.getRange(R0, 1).setFontSize(14).setFontWeight('bold');
  heads.forEach((r, k) => {
    sh!.getRange(R0 + r - 1, 1).setFontWeight('bold').setFontSize(11);
    sh!.getRange(R0 + r, 1, 1, W).setFontWeight('bold').setBackground(CF_DASH.TILE);
    // Light row rules from the header to the end of this table (the blank line before the next section).
    const end = k + 1 < heads.length ? heads[k + 1] - 2 : out.length;
    const rows = end - r;
    if (rows > 0) sh!.getRange(R0 + r, 1, rows, W).setBorder(null, null, true, null, null, true, CF_DASH.RULE, SpreadsheetApp.BorderStyle.SOLID);
  });
  out.forEach((row, i) => {
    const label = String(row[0]);
    if (/^(Goal \(set in OneCause\)|Committed in tracker|Sponsorships paid|Auction sales paid|Donations total)/.test(label) && typeof row[1] === 'number') sh!.getRange(R0 + i, 2).setNumberFormat('$#,##0');
  });
  let header: CfCell[] = [];
  out.forEach((row, i) => {
    if (heads.indexOf(i) !== -1) header = row;
    else header.forEach((h, c) => {
      if (/Est\. value|Raised/.test(String(h)) && typeof row[c] === 'number') sh!.getRange(R0 + i, c + 1).setNumberFormat('$#,##0');
    });
  });
  heads.forEach((r) => sh!.getRange(R0 + r - 1, 2).setFontColor(CF_DASH.MUTED).setFontSize(9).setFontWeight('normal'));
  fx.forEach((x) => {
    const cell = sh!.getRange(R0 + x.i, x.c).setFormulaR1C1(x.f);
    if (x.f.indexOf('IFERROR') === 0 || x.f.indexOf('=IFERROR') === 0) cell.setNumberFormat('0%');
  });
  notes.forEach((n) => sh!.getRange(R0 + n.i, n.c).setNote(n.note));
  fa.forEach((x) => sh!.getRange(R0 + x.i, x.c).setFormula(x.f));

  // Tiles point at the detail cells, so clicking one shows where it comes from.
  const fRow = (k: number) => R0 + funnelStart + k; // funnel data rows: all, emailed, replied, committed, in OneCause
  const tileFx: Array<[string, string, string]> = [
    ['A6', `=B${fRow(0)}`, N.all],
    ['B6', `=B${fRow(1)}`, N.emailed + ' ' + N.week],
    ['D6', `=IFERROR(B${fRow(2)}/B${fRow(1)},"  –")`, 'Replied ÷ Emailed. ' + N.replied + ' ' + N.week],
    ['F6', `=B${fRow(3)}`, N.committed + ' ' + N.week],
    ['H6', `=C${R0 + giftTotalIdx}`, N.value],
  ];
  tileFx.forEach(([a1, f, note]) => sh!.getRange(a1).setFormula(f).setNote(note));
  sh.getRange('D6').setNumberFormat('"  "0%');
  // Tile sub-lines and overview panels: formulas pointing at the detail cells or source tabs.
  sh.getRange('A7').setFormula(`="  "&${F.crm(F.stage(ST.NEW)).slice(1)}&" not contacted yet"`);
  sh.getRange('B7').setFormula(`="  +"&${F.week('sent').slice(1)}&" sent this week"`);
  sh.getRange('D7').setFormula(`="  "&${F.week('replies').slice(1)}&" replies this week"`);
  sh.getRange('F7').setFormula(`="  +"&${F.week('committed').slice(1)}&" this week"`);
  const D = CF_DASH;
  const fa1 = (k: number) => R0 + funnelStart + k;
  ov.pos.funnel.forEach((row, k) => {
    sh!.getRange(row, 2).setFormula(cfBarFormula(`B${fa1(k)}`, `B${fa1(0)}`, D.FUNNEL[Math.min(k, D.FUNNEL.length - 1)]));
    sh!.getRange(row, 5).setFormula(`=B${fa1(k)}`);
  });
  const srcRows = ov.sources.map((x) => R0 + sourceIdx[x.label]);
  const srcMax = srcRows.length ? `MAX(${srcRows.map((d) => `G${d}`).join(',')})` : '1';
  ov.pos.sources.forEach((row, k) => {
    const d = srcRows[k];
    sh!.getRange(row, 8).setFormula(cfBarFormula(`G${d}`, srcMax, D.TEAL[Math.min(k, D.TEAL.length - 1)]));
    sh!.getRange(row, 10).setFormula(`=IFERROR(TEXT(G${d},"0%"),"–")&" (n="&C${d}&")"`);
  });
  const gRow = (k: number) => R0 + giftStartIdx + k;
  ov.pos.gifts.forEach((row, k) => {
    sh!.getRange(row, 2).setFormula(cfBarFormula(`B${gRow(k)}`, `MAX(B${gRow(0)}:B${gRow(ov.giftBars.length - 1)})`, D.FUNNEL[Math.min(k, D.FUNNEL.length - 1)]));
    sh!.getRange(row, 5).setFormula(`=B${gRow(k)}`);
  });
  const tRows = ov.tpls.map((x) => R0 + tplIdx[x.id || x.label]);
  const tMax = tRows.length ? `MAX(${tRows.map((d) => `E${d}`).join(',')})` : '1';
  ov.pos.tpls.forEach((row, k) => {
    const d = tRows[k];
    const few = ov.tpls[k].n < 30;
    sh!.getRange(row, 2).setFormula(cfBarFormula(`E${d}`, tMax, few ? D.GRAY : k % 2 ? D.PURPLE_LIGHT : D.PURPLE));
    sh!.getRange(row, 5).setFormula(`=IF(B${d}<30,"n="&B${d}&", too few",IFERROR(TEXT(E${d},"0%"),"–")&" (n="&B${d}&")")`);
  });
  const attentionFx = [
    F.crm(F.stage(ST.IN_CONVERSATION)),
    F.crm(F.stage(ST.DRAFT_READY)),
    F.crm(F.stage(ST.COMMITTED)),
    F.gift(F.giftStatus(AUCTION_CFG.SYNC_STATUS.CSV)),
    F.namesOpen(),
  ];
  ov.pos.attention.forEach((row, k) => { if (attentionFx[k]) sh!.getRange(row, 10).setFormula(attentionFx[k]); });
  if (ov.pos.attention.length) {
    const first = ov.pos.attention[0];
    const rules = sh.getConditionalFormatRules();
    rules.push(SpreadsheetApp.newConditionalFormatRule().whenNumberGreaterThan(0).setFontColor(D.ALERT).setRanges([sh.getRange(first, 10)]).build());
    rules.push(SpreadsheetApp.newConditionalFormatRule().whenNumberGreaterThan(0).setFontColor(D.WARN).setRanges([sh.getRange(first + 1, 10, ov.pos.attention.length - 1, 1)]).build());
    sh.setConditionalFormatRules(rules);
  }
  // Inbox health values and traffic lights
  const hv: { [k: string]: string } = {
    sent: F.logCount(['TOUCH_SENT']),
    bounce: `=IFERROR(${F.logCount(['BOUNCED']).slice(1)}/${F.logCount(['TOUCH_SENT']).slice(1)},0)`,
    optout: `=IFERROR((${F.logCount(['UNSUBSCRIBE']).slice(1)}+${F.logAny('OPTED_OUT').slice(1)})/${F.logCount(['TOUCH_SENT']).slice(1)},0)`,
    reply: `=IFERROR(${F.week('replies', true).slice(1)}/${F.logCount(['TOUCH_SENT']).slice(1)},0)`,
    today: `=${F.sentToday().slice(1)}&" of "&${F.rule('DAILY_DRAFT_CAP').slice(1)}`,
    ooo: `=IFERROR(${F.logCount(['OUT_OF_OFFICE']).slice(1)}/${F.logCount(['TOUCH_SENT']).slice(1)},0)`,
    address: `=IFERROR(${F.logCount(['BOUNCED', 'ADDRESS_INVALID']).slice(1)}/${F.logCount(['TOUCH_SENT']).slice(1)},0)`,
    click: `=IFERROR(${F.logCount(['CLICKED']).slice(1)}/${F.logCount(['TOUCH_SENT']).slice(1)},0)`,
    clickgift: (() => {
      const eng = cfSheet(AUCTION_CFG.SHEETS.ENGAGEMENT);
      if (!eng) return '=0';
      const col = `'${eng.getName().replace(/'/g, "''")}'!D:D`;
      return `=IFERROR(COUNTIF(${col},"Email-assisted gift")/COUNTIF(${col},"Clicked a link"),0)`;
    })(),
  };
  const hRules = sh.getConditionalFormatRules();
  ov.pos.health.forEach((row, k) => {
    const key = CF_HEALTH_ROWS[k].key;
    const cell = sh!.getRange(row, 10).setFormula(hv[key]);
    if (['bounce', 'optout', 'reply', 'ooo', 'address', 'click', 'clickgift'].indexOf(key) !== -1) cell.setNumberFormat('0.0%');
    const [amber, red] = key === 'bounce' ? [0.02, 0.05] : key === 'optout' ? [0.005, 0.02] : [0, 0];
    if (red) {
      hRules.push(SpreadsheetApp.newConditionalFormatRule().whenNumberGreaterThanOrEqualTo(red).setFontColor(D.ALERT).setBackground('#FCE8E6').setRanges([cell]).build());
      hRules.push(SpreadsheetApp.newConditionalFormatRule().whenNumberBetween(amber, red).setFontColor(D.WARN).setBackground('#FEF7E0').setRanges([cell]).build());
      hRules.push(SpreadsheetApp.newConditionalFormatRule().whenNumberLessThan(amber).setFontColor(D.GOOD_TEXT).setRanges([cell]).build());
    }
    if (key === 'today') {
      const a1 = cell.getA1Notation();
      hRules.push(SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied(`=VALUE(LEFT(${a1},FIND(" ",${a1})-1))>=0.8*VALUE(MID(${a1},FIND("of ",${a1})+3,9))`).setFontColor(D.WARN).setRanges([cell]).build());
    }
  });
  sh.setConditionalFormatRules(hRules);
  if (goal) {
    sh.getRange('H7').setFormula(cfBarFormula(`MIN(H6/${goal},1)`, '1', D.TEAL[0]));
    sh.getRange('H8').setFormula(`="  "&TEXT(H6/(${goal}+N(${cfQ('Goal set in OneCause, read at the last sync')})),"0%")&" of $"&TEXT(${goal},"#,##0")`);
  }

  // Check: each live formula must match what the script counted. A mismatch means a
  // formula and the code define a number differently; it is logged for an admin.
  SpreadsheetApp.flush();
  const bad: string[] = [];
  fa.forEach((x) => {
    const got = Number(sh!.getRange(R0 + x.i, x.c).getValue());
    if (!(Math.abs(got - x.expect) <= 0.5)) bad.push(`${sh!.getRange(R0 + x.i, x.c).getA1Notation()} formula ${got} vs script ${x.expect}`);
  });
  if (bad.length) cfLog('dashboard', 'FORMULA_MISMATCH', `${bad.length} cell(s) differ: ${bad.slice(0, 8).join('; ')}`, undefined, { review: true });
  cfProtectDashboard(sh);

  sh.setFrozenRows(0);
  sh.setHiddenGridlines(true);
  sh.setColumnWidth(1, 200);
  sh.setColumnWidths(2, 9, 100);
  if (sh.getIndex() !== 1) {
    ss.setActiveSheet(sh);
    ss.moveActiveSheet(1);
  }
}

const CF_DASH_NOTES = {
  all: 'Rows in 1_Master_CRM with a Contact_ID. Test rows (TEST-) are left out.',
  emailed: 'Contacts with Touch Count above 0, or a Outreach Stage of Sent (Awaiting Reply), Max Touches Reached, In Conversation, Committed, In OneCause or Declined. Source: 1_Master_CRM.',
  replied: 'Replied = Outreach Stage is In Conversation, Committed, In OneCause or Declined (set when a reply is read).',
  committed: 'Outreach Stage is Committed or In OneCause. Source: 1_Master_CRM.',
  inOc: 'Outreach Stage is In OneCause (set when the nightly sync finds the gift in OneCause).',
  week: 'The "this week" line counts 6_Agent_Log entries from the last 7 days.',
  value: 'Sum of Estimated_Value in 5_OneCause_Sync (Gifts by stage, Total). Goal and progress come from OneCause at the last sync.',
};

/**
 * Locks the Dashboard tab: everyone can click cells and read formulas and notes, but only
 * the account that refreshes it (auction@example.org) and the file owner can edit.
 */
function cfProtectDashboard(sh: GoogleAppsScript.Spreadsheet.Sheet): void {
  try {
    if (sh.getProtections(SpreadsheetApp.ProtectionType.SHEET).length) return;
    const p = sh.protect().setDescription('Rebuilt automatically on every refresh. Click cells to see formulas and sources; edits are not allowed.');
    p.addEditor(Session.getEffectiveUser());
    p.removeEditors(p.getEditors().filter((u) => u.getEmail() !== Session.getEffectiveUser().getEmail()));
    if (p.canDomainEdit()) p.setDomainEdit(false);
    cfLog('dashboard', 'DASHBOARD_PROTECTED', `Only ${Session.getEffectiveUser().getEmail()} and the owner can edit the Dashboard tab.`);
  } catch (e) {
    cfLog('dashboard', 'WARN', 'Could not protect the Dashboard tab: ' + e);
  }
}

const CF_HEALTH_ROWS = [
  { key: 'sent', label: 'Emails sent this season', note: 'TOUCH_SENT lines in 6_Agent_Log (one per outreach email sent).' },
  { key: 'bounce', label: 'Bounce rate', note: 'BOUNCED ÷ emails sent. A bounce marks Email Status "Bounced" in 1_Master_CRM and stops follow-ups.' },
  { key: 'optout', label: 'Opt-out rate', note: 'Opt-outs ÷ emails sent. Opt-outs = replies asking to be removed (UNSUBSCRIBE) plus Email Status set to Unsubscribed by a person or the unsubscribe link (OPTED_OUT).' },
  { key: 'reply', label: 'Reply rate', note: 'Replies read by the sheet ÷ emails sent (out-of-office replies left out).' },
  { key: 'ooo', label: 'Out-of-office rate', note: 'Out-of-office replies ÷ emails sent. Counts as engagement: a real inbox received the email.' },
  { key: 'address', label: 'Address problem rate', note: 'Bounces plus addresses marked Invalid address (failed the address check) ÷ emails sent.' },
  { key: 'click', label: 'Click rate', note: 'Links clicked (first click on each tracked link, CLICKED) ÷ emails sent. Needs TRACK_CLICKS = TRUE in 8_Rules_Config.' },
  { key: 'clickgift', label: 'Click-to-gift rate', note: 'Email-assisted gifts ÷ link clicks, from 9_Engagement. A gift counts as email-assisted when it follows a click by the same contact within SCORE_ASSIST_DAYS.' },
  { key: 'today', label: 'Sent today vs daily cap', note: 'TOUCH_SENT lines since midnight vs DAILY_DRAFT_CAP in 8_Rules_Config. Amber at 80%.' },
];

const CF_TECH_GUIDE_URL = 'https://docs.google.com/document/d/YOUR_TECH_GUIDE_DOC_ID/edit';
const CF_DASH = {
  TILE: '#F1F3F4', TRACK: '#E8EAED', RULE: '#E3E3E3', MUTED: '#6B6B6B', GOOD_TEXT: '#188038', WARN: '#B06000', ALERT: '#C5221F', TEXT: '#202124',
  FUNNEL: ['#AFA9EC', '#7F77DD', '#534AB7', '#3C3489', '#1D9E75'], TEAL: ['#1D9E75', '#5DCAA5', '#9FE1CB'], PURPLE: '#7F77DD', PURPLE_LIGHT: '#AFA9EC', GRAY: '#C7C7C7',
};

/** Sends, replies and commitments logged in the last 7 days (test rows excluded). */
function cfWeekActivity(isTest: (id: string) => boolean): { sent: number; replies: number; committed: number } {
  const res = { sent: 0, replies: 0, committed: 0 };
  const sheet = cfSheet(AUCTION_CFG.SHEETS.LOG);
  if (!sheet || sheet.getLastRow() < cfDataRow(sheet)) return res;
  const since = Date.now() - 7 * 24 * 3600 * 1000;
  const REPLY = ['COMMITTED', 'NEEDS_INFO', 'DECLINED', 'UNSUBSCRIBE', 'OTHER'];
  const LD = cfDataRow(sheet);
  const rows = sheet.getRange(LD, 1, Math.min(sheet.getLastRow() - LD + 1, 5000), 6).getValues();
  for (const v of rows) {
    if (!(v[0] instanceof Date)) continue;
    if ((v[0] as Date).getTime() < since) break; // newest on top
    const id = String(v[2]).trim();
    if (!id || isTest(id)) continue;
    const action = String(v[5]).trim();
    if (action === 'TOUCH_SENT') res.sent++;
    else if (/^REPLYWATCHER-/i.test(String(v[1])) && REPLY.indexOf(action) !== -1) {
      res.replies++;
      if (action === 'COMMITTED') res.committed++;
    }
  }
  return res;
}

type CfBar = { label: string; n: number };
type CfRateBar = { label: string; rate: number; n: number; id?: string };
type CfOverview = {
  updated: string;
  tiles: Array<{ label: string; value: number | string; sub: string; progress?: number; money?: boolean }>;
  funnel: CfBar[];
  attention: Array<{ label: string; n: number; urgent: boolean; note: string }>;
  sources: CfRateBar[];
  giftBars: CfBar[];
  tpls: CfRateBar[];
  /** Filled by the writer: sheet rows of each panel's lines, for linking them to formulas. */
  pos: { funnel: number[]; sources: number[]; gifts: number[]; tpls: number[]; attention: number[]; tiles: number[]; health: number[] };
};

/** In-cell bar: a SPARKLINE formula, so there is no chart object to keep in sync. */
function cfBarFormula(value: number | string, max: number | string, color: string): string {
  // Two stacked segments: the value in color, the rest of the scale as a light track, so a
  // zero still shows as an (empty) bar. value and max may be numbers or cell references.
  const v = `MAX(N(${value}),0)`;
  const m = `MAX(N(${max}),${v},1E-9)`;
  return `=SPARKLINE({${v},${m}-${v}},{"charttype","bar";"max",${m};"color1","${color}";"color2","${CF_DASH.TRACK}"})`;
}

/** Formula-safe string literal. */
function cfQ(s: string): string {
  return '"' + String(s).replace(/"/g, '""') + '"';
}

function cfColLetter(n: number): string {
  let out = '';
  while (n > 0) {
    const m = (n - 1) % 26;
    out = String.fromCharCode(65 + m) + out;
    n = Math.floor((n - 1) / 26);
  }
  return out;
}

/**
 * Builders for the Dashboard's live formulas. Column letters are looked up by header name at
 * every refresh, so moving a column never breaks a formula. Each mirrors the code's definition.
 */
function cfDashFormulas() {
  const C = AUCTION_CFG.COL;
  const S = AUCTION_CFG.SYNC_COL;
  const ST = AUCTION_CFG.STAGE;
  const GS = AUCTION_CFG.GIFT_STAGE;
  const range = (sheet: string, header: string) => {
    try {
      const t = new CfTable(sheet);
      if (!t.has(header)) return '';
      const L = cfColLetter(t.col(header) + 1);
      return `'${t.sheet.getName()}'!$${L}$${t.dataRow}:$${L}`;
    } catch (e) {
      return '';
    }
  };
  const list = (xs: string[]) => '{' + xs.map(cfQ).join(',') + '}';
  const ID = range(AUCTION_CFG.SHEETS.CRM, C.CONTACT_ID);
  const STG = range(AUCTION_CFG.SHEETS.CRM, C.STAGE);
  const TC = range(AUCTION_CFG.SHEETS.CRM, C.TOUCH_COUNT);
  const SRC = range(AUCTION_CFG.SHEETS.CRM, C.PROSPECT_SOURCE);
  const inStages = (xs: string[]) => `ISNUMBER(MATCH(${STG},${list(xs)},0))`;
  const REPLIED = [ST.IN_CONVERSATION, ST.COMMITTED, ST.IN_ONECAUSE, ST.DECLINED];
  const SENTISH = ([ST.SENT, ST.MAX_TOUCHES] as string[]).concat(REPLIED);
  const GID = range(AUCTION_CFG.SHEETS.ONECAUSE_SYNC, S.CONTACT_ID);
  const GITEM = range(AUCTION_CFG.SHEETS.ONECAUSE_SYNC, S.OC_ITEM_ID);
  const GST = range(AUCTION_CFG.SHEETS.ONECAUSE_SYNC, S.GIFT_STAGE);
  const GSTATUS = range(AUCTION_CFG.SHEETS.ONECAUSE_SYNC, S.STATUS);
  const GEST = range(AUCTION_CFG.SHEETS.ONECAUSE_SYNC, S.ESTIMATED_VALUE);
  const GRAISED = range(AUCTION_CFG.SHEETS.ONECAUSE_SYNC, S.RAISED);
  const LTS = range(AUCTION_CFG.SHEETS.LOG, 'Timestamp');
  const LRUN = range(AUCTION_CFG.SHEETS.LOG, 'Run_ID');
  const LID = range(AUCTION_CFG.SHEETS.LOG, 'Contact_ID');
  const LACT = range(AUCTION_CFG.SHEETS.LOG, 'Action');
  const money = (r: string) => `IFERROR(VALUE(SUBSTITUTE(SUBSTITUTE(${r}&"","$",""),",","")),0)`;
  const gBase = GID ? `((${GID}<>"")${GITEM ? `+(${GITEM}<>"")` : ''}>0)*(LEFT(${GID},5)<>"TEST-")` : '';
  return {
    // Conditions over 1_Master_CRM rows (multiply them together)
    all: '1',
    emailed: `((${TC ? `ISNUMBER(${TC})*(${TC}>0)+` : ''}${inStages(SENTISH)})>0)`,
    replied: inStages(REPLIED),
    committed: inStages([ST.COMMITTED, ST.IN_ONECAUSE]),
    inOc: `(${STG}=${cfQ(ST.IN_ONECAUSE)})`,
    stage: (s: string) => (s === '(blank)' ? `(${STG}="")` : `(${STG}=${cfQ(s)})`),
    source: (s: string) => (SRC ? `(TRIM(REGEXREPLACE(${SRC}&"","\\s*\\(.*$",""))=${cfQ(s === '(blank)' ? '' : s)})` : '0'),
    /** Count of real (non-test) CRM rows meeting cond. */
    crm: (cond: string) => (ID && STG ? `=ARRAYFORMULA(SUMPRODUCT((${ID}<>"")*(LEFT(${ID},5)<>"TEST-")*${cond}))` : ''),
    // 5_OneCause_Sync
    giftStage: (s: string) => (GST ? (s === GS.COMMITTED ? `((${GST}=${cfQ(s)})+(${GST}="")>0)` : `(${GST}=${cfQ(s)})`) : (s === GS.COMMITTED ? '1' : '0')),
    giftStatus: (s: string) => (GSTATUS ? `(${GSTATUS}=${cfQ(s)})` : '0'),
    gift: (cond: string) => (gBase ? `=ARRAYFORMULA(SUMPRODUCT(${gBase}*${cond}))` : ''),
    giftSum: (cond: string, what: 'est' | 'raised') => {
      const r = what === 'est' ? GEST : GRAISED;
      return gBase && r ? `=ARRAYFORMULA(SUMPRODUCT(${gBase}*${cond}*${money(r)}))` : '';
    },
    // 6_Agent_Log, last 7 days
    week: (what: 'sent' | 'replies' | 'committed', allTime = false) => {
      if (!LTS || !LACT || !LID) return '=0';
      const base = `${allTime ? '' : `(${LTS}>=NOW()-7)*`}(${LID}<>"")*(LEFT(${LID},5)<>"TEST-")`;
      if (what === 'sent') return `=ARRAYFORMULA(SUMPRODUCT(${base}*(${LACT}="TOUCH_SENT")))`;
      const reply = `(LEFT(${LRUN},13)="REPLYWATCHER-")`;
      if (what === 'committed') return `=ARRAYFORMULA(SUMPRODUCT(${base}*${reply}*(${LACT}="COMMITTED")))`;
      return `=ARRAYFORMULA(SUMPRODUCT(${base}*${reply}*ISNUMBER(MATCH(${LACT},${list(['COMMITTED', 'NEEDS_INFO', 'DECLINED', 'UNSUBSCRIBE', 'OTHER'])},0))))`;
    },
    /** All-time count of log lines with one of these actions (test rows left out). */
    logCount: (acts: string[]) =>
      LACT && LID ? `=ARRAYFORMULA(SUMPRODUCT((${LID}<>"")*(LEFT(${LID},5)<>"TEST-")*ISNUMBER(MATCH(${LACT},${list(acts)},0))))` : '=0',
    /** Count of log lines with this action, with or without a Contact_ID (e.g. OPTED_OUT from crmEdit). */
    logAny: (act: string) => (LACT ? `=COUNTIF(${LACT},${cfQ(act)})` : '=0'),
    sentToday: () =>
      LTS && LACT && LID ? `=ARRAYFORMULA(SUMPRODUCT((${LTS}>=TODAY())*(${LID}<>"")*(LEFT(${LID},5)<>"TEST-")*(${LACT}="TOUCH_SENT")))` : '=0',
    rule: (key: string) => {
      const K = range(AUCTION_CFG.SHEETS.RULES, 'Rule_Key');
      const V = range(AUCTION_CFG.SHEETS.RULES, 'Value');
      return K && V ? `=IFERROR(INDEX(${V},MATCH(${cfQ(key)},${K},0)),"")` : '=""';
    },
    // 3_Templates_and_Tests
    tpl: (id: string, col: string) => {
      const TID = range(AUCTION_CFG.SHEETS.TEMPLATES, 'Template_ID');
      const V = range(AUCTION_CFG.SHEETS.TEMPLATES, col);
      return TID && V ? `=IFERROR(INDEX(${V},MATCH(${cfQ(id)},${TID},0)),0)` : '';
    },
    // 2_Name_Review
    namesOpen: () => {
      const R = range(AUCTION_CFG.SHEETS.NAME_REVIEW, 'Status');
      return R ? `=COUNTIF(${R},"Open*")` : '=0';
    },
  };
}

/**
 * Writes the overview in columns A–J (A 200px, B–J 100px) and returns the first row for the
 * detail tables. Layout mirrors a BI landing page: tiles, then two-up panels of in-cell bars.
 * Gaps between tiles and panels are thick white borders (no gridlines on this tab).
 */
function cfWriteOverview(sh: GoogleAppsScript.Spreadsheet.Sheet, o: CfOverview): number {
  const D = CF_DASH;
  const WHITE_GAP = (rg: GoogleAppsScript.Spreadsheet.Range) =>
    rg.setBorder(true, true, true, true, null, null, '#FFFFFF', SpreadsheetApp.BorderStyle.SOLID_THICK);
  let readMeGid = '';
  let valueProp = 'Objective: Help school volunteers ask for, and keep track of, every auction gift, year over year.';
  const readMe = cfSheet('Read_Me');
  if (readMe) {
    readMeGid = String(readMe.getSheetId());
    const v = String(readMe.getRange('B3').getValue() || '').trim();
    if (v) valueProp = v;
  }
  sh.getRange(1, 1, 60, 10).setFontColor(D.TEXT).setVerticalAlignment('middle').setFontSize(10);

  // Header
  sh.getRange('A1:J1').merge().setValue('School Auction Outreach Hub').setFontSize(20).setFontWeight('bold');
  sh.setRowHeight(1, 40);
  sh.getRange('A2:J2').merge().setValue(valueProp).setWrap(true).setFontColor(D.MUTED).setFontSize(10).setVerticalAlignment('top');
  sh.setRowHeight(2, 36);
  sh.getRange('A3').setFormula(readMeGid ? `=HYPERLINK("#gid=${readMeGid}","How to use this sheet →")` : '="How to use this sheet: see Read_Me"');
  sh.getRange('B3:C3').merge().setFormula(`=HYPERLINK("${CF_TECH_GUIDE_URL}","Technical guide (admins) →")`);
  sh.getRange('F3:J3').merge().setValue(`Updated ${o.updated} · test rows excluded`).setFontColor(D.MUTED).setFontSize(9).setHorizontalAlignment('right');
  sh.setRowHeight(4, 10);

  // KPI tiles, rows 5–8: A | B:C | D:E | F:G | H:J
  const spans: Array<[number, number]> = [[1, 1], [2, 2], [4, 2], [6, 2], [8, 3]];
  o.tiles.forEach((t, i) => {
    const [col, w] = spans[i];
    const tile = sh.getRange(5, col, 4, w);
    tile.setBackground(D.TILE).setHorizontalAlignment('left');
    sh.getRange(5, col, 1, w).merge().setValue('  ' + t.label).setFontColor(D.MUTED).setFontSize(9).setVerticalAlignment('bottom');
    const value = sh.getRange(6, col, 1, w).merge().setValue(t.value).setFontSize(22).setFontWeight('bold');
    if (typeof t.value === 'number') value.setNumberFormat(t.money ? '"  "$#,##0' : '"  "#,##0');
    else value.setValue('  ' + t.value);
    const sub = sh.getRange(7, col, 1, w).merge();
    const subText = sh.getRange(8, col, 1, w).merge();
    if (t.progress !== undefined && t.progress >= 0) {
      sub.setFormula(cfBarFormula(t.progress, 1, D.TEAL[0]));
      subText.setValue('  ' + t.sub).setFontColor(D.MUTED).setFontSize(9).setVerticalAlignment('top');
    } else {
      sub.setValue('  ' + t.sub).setFontSize(9).setFontColor(/^\+[1-9]/.test(t.sub) ? D.GOOD_TEXT : D.MUTED).setVerticalAlignment('top');
    }
    WHITE_GAP(tile);
  });
  sh.setRowHeight(5, 24);
  sh.setRowHeight(6, 38);
  sh.setRowHeight(7, 18);
  sh.setRowHeight(8, 16);
  sh.setRowHeight(9, 14);

  const title = (row: number, col: number, text: string, note = '') => {
    sh.getRange(row, col).setValue(text).setFontWeight('bold').setFontSize(12).setNote(note);
    sh.setRowHeight(row, 28);
  };
  // Left panel: label A, bar B:D, value E. Right panel: label F:G, bar H:I, value J.
  const LEFT = { label: 1, labelW: 1, bar: 2, barW: 3, value: 5 };
  const RIGHT = { label: 6, labelW: 2, bar: 8, barW: 2, value: 10 };
  const barRow = (row: number, P: typeof LEFT, label: string, value: number, max: number, color: string, shown: string | number, muted = false) => {
    sh.getRange(row, P.label, 1, P.labelW).merge().setValue(label).setWrapStrategy(SpreadsheetApp.WrapStrategy.CLIP).setFontColor(muted ? D.MUTED : D.TEXT);
    sh.getRange(row, P.bar, 1, P.barW).merge().setFormula(cfBarFormula(value, max, color));
    sh.getRange(row, P.value).setValue(shown).setHorizontalAlignment('left').setFontColor(muted ? D.WARN : D.TEXT);
    sh.setRowHeight(row, 22);
  };
  const empty = (row: number, col: number) => sh.getRange(row, col).setValue('Shows once emails are sent.').setFontColor(D.MUTED);

  // Panel row 1: Outreach funnel | Commit rate by Prospect Source
  let r = 10;
  title(r, LEFT.label, 'Outreach funnel', 'Counts from 1_Master_CRM (Outreach Stage and Touch Count). Exact numbers and % formulas: Details → Outreach funnel below.');
  title(r, RIGHT.label, 'Commit rate by Prospect Source', 'Committed ÷ Emailed for each Prospect Source in 1_Master_CRM (top 6 by emails sent). Formulas: Details → By Prospect Source.');
  const top = Math.max(1, o.funnel.length ? o.funnel[0].n : 1);
  o.funnel.forEach((f, i) => o.pos.funnel.push(r + 1 + i));
  o.funnel.forEach((f, i) => barRow(r + 1 + i, LEFT, f.label, f.n, top, D.FUNNEL[Math.min(i, D.FUNNEL.length - 1)], f.n));
  const maxRate = Math.max(0.01, ...o.sources.map((x) => x.rate));
  if (!o.sources.length) empty(r + 1, RIGHT.label);
  o.sources.forEach((x, i) => o.pos.sources.push(r + 1 + i));
  o.sources.forEach((x, i) => barRow(r + 1 + i, RIGHT, x.label, x.rate, maxRate, D.TEAL[Math.min(i, D.TEAL.length - 1)], `${Math.round(x.rate * 100)}% (n=${x.n})`));
  r += 2 + Math.max(o.funnel.length, o.sources.length || 1);

  // Panel row 2: Email A/B | Needs attention (boxed list)
  title(r, LEFT.label, 'Email A/B: reply rate', 'Replied ÷ Sent per email template, counted from 6_Agent_Log. Under 30 sends is too few to compare. Formulas: Details → Email templates.');
  title(r, RIGHT.label, 'Needs attention', 'Hover over each line for how it is counted.');
  const maxT = Math.max(0.01, ...o.tpls.map((x) => x.rate));
  if (!o.tpls.length) empty(r + 1, LEFT.label);
  o.tpls.forEach((x, i) => o.pos.tpls.push(r + 1 + i));
  o.tpls.forEach((x, i) => {
    const few = x.n < 30;
    barRow(r + 1 + i, LEFT, x.label, x.rate, maxT, few ? D.GRAY : i % 2 ? D.PURPLE_LIGHT : D.PURPLE, few ? `n=${x.n}, too few` : `${Math.round(x.rate * 100)}% (n=${x.n})`, few);
  });
  o.attention.forEach((a, i) => o.pos.attention.push(r + 1 + i));
  o.attention.forEach((a, i) => {
    const row = r + 1 + i;
    sh.getRange(row, RIGHT.label, 1, 4).merge().setValue('  ' + a.label).setNote(a.note);
    const cell = sh.getRange(row, RIGHT.value).setValue(a.n).setFontWeight('bold').setHorizontalAlignment('right');
    cell.setFontColor(a.n > 0 ? (a.urgent ? D.ALERT : D.WARN) : D.TEXT);
    sh.setRowHeight(row, 24);
  });
  const box = sh.getRange(r + 1, RIGHT.label, o.attention.length, 5);
  box.setBorder(true, true, true, true, null, true, D.RULE, SpreadsheetApp.BorderStyle.SOLID);
  r += 2 + Math.max(o.tpls.length || 1, o.attention.length);

  // Panel row 3: Gifts by stage | Inbox health (values are formulas set by the link pass)
  title(r, LEFT.label, 'Gifts by stage', 'Gift_Stage in 5_OneCause_Sync. Values and totals: Details → Gifts by stage.');
  title(r, RIGHT.label, 'Inbox health', 'Deliverability, counted from 6_Agent_Log (test rows left out). Green / amber / red: bounce rate under 2% / 2–5% / over 5%; opt-out rate under 0.5% / 0.5–2% / over 2%. Red means pause sending and clean the list.');
  CF_HEALTH_ROWS.forEach((h, i) => {
    const row = r + 1 + i;
    o.pos.health.push(row);
    sh.getRange(row, RIGHT.label, 1, 4).merge().setValue('  ' + h.label).setNote(h.note);
    sh.getRange(row, RIGHT.value).setFontWeight('bold').setHorizontalAlignment('right');
    sh.setRowHeight(row, 24);
  });
  sh.getRange(r + 1, RIGHT.label, CF_HEALTH_ROWS.length, 5).setBorder(true, true, true, true, null, true, D.RULE, SpreadsheetApp.BorderStyle.SOLID);
  const maxGift = Math.max(1, ...o.giftBars.map((g) => g.n));
  o.giftBars.forEach((g, i) => o.pos.gifts.push(r + 1 + i));
  o.giftBars.forEach((g, i) => barRow(r + 1 + i, LEFT, g.label, g.n, maxGift, D.FUNNEL[Math.min(i, D.FUNNEL.length - 1)], g.n));
  r += 2 + Math.max(o.giftBars.length, CF_HEALTH_ROWS.length);

  // Divider before the detail tables
  sh.getRange(r, 1, 1, 10).setBorder(true, null, null, null, null, null, D.RULE, SpreadsheetApp.BorderStyle.SOLID);
  return r + 1;
}
