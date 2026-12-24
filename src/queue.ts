/**
 * queue.ts — menu item 3: move eligible bulk rows to "Queued", respecting 8_Rules_Config.
 *
 * First counts any sent drafts (sentTracker.ts) so the caps use current Touch Counts.
 * Eligible = stage in QUEUEABLE_STAGES, has an email, not 1:1 High-Touch, not opted out /
 * hard-stopped, Touch Count < MAX_TOUCHES, inside MAX_WINDOW_DAYS of the first sent email,
 * and at least COOLDOWN_DAYS since Last Contact Date.
 * Rows past the cap or the window are marked "Max Touches Reached" so they stop for good.
 */
function queueEligibleBulkOutreach(seg: CfSegment = {}, previewOnly = false): { queued: number; capped: number; sample: string[] } {
  const result = cfWithLock('queue', () => {
    cfAssertRunningAsInbox();
    const crm = new CfTable(AUCTION_CFG.SHEETS.CRM);
    if (!previewOnly) cfTrackSentOutreach(crm);

    const rules = cfRules();
    const log = cfReadLogIndex();
    const C = AUCTION_CFG.COL;
    const now = new Date();
    let queued = 0;
    let capped = 0;
    const sample: string[] = [];

    crm.rows().forEach((row) => {
      // Route unowned prospects (High-Touch included) before any eligibility checks.
      if (!previewOnly && !cfIsHardStopped(row)) cfApplyCategoryOwner('queue', row, rules);
      if (!cfRowEmails(row).length) return;
      if (cfIsHighTouch(row)) return; // never bulk-queued; volunteers queue these by hand
      const stage = row.str(C.STAGE);
      if ((AUCTION_CFG.QUEUEABLE_STAGES as readonly string[]).indexOf(stage) === -1) return;
      if (cfDraftMsgId(row)) return; // an outreach draft is still outstanding
      if (!cfRowMatchesSegment(row, seg)) return; // filters picked in the menu 3 dialog

      const block = cfOutreachBlock(row, rules, log, now);
      if (previewOnly) {
        if (!block) {
          queued++;
          if (sample.length < 12) sample.push(row.str(C.COMPANY) || row.str(C.CONTACT_ID));
        }
        return;
      }
      if (block === 'cap' || block === 'window') {
        cfMarkMaxTouches('queue', row, block, rules);
        capped++;
        return;
      }
      if (block) return;

      row.set(C.STAGE, AUCTION_CFG.STAGE.QUEUED);
      cfLog('queue', 'QUEUED', `Ask: ${row.str(C.ASK)} · touch ${cfTouchCount(row) + 1} of ${rules.MAX_TOUCHES}`, row, {
        oldStage: stage,
        newStage: AUCTION_CFG.STAGE.QUEUED,
      });
      queued++;
    });
    if (!previewOnly) cfLog('queue', 'QUEUE_RUN', `Queued ${queued} · filters ${JSON.stringify(seg)}`);
    return { queued, capped, sample };
  });
  return result || { queued: 0, capped: 0, sample: [] };
}

/** Moves Queued contacts that match the filters back to New (no draft made yet). */
function cfUnqueueSegment(seg: CfSegment): number {
  return (
    cfWithLock('queue', () => {
      const C = AUCTION_CFG.COL;
      const crm = new CfTable(AUCTION_CFG.SHEETS.CRM);
      let n = 0;
      crm.rows().forEach((row) => {
        if (row.str(C.STAGE) !== AUCTION_CFG.STAGE.QUEUED || cfDraftMsgId(row)) return;
        if (!cfRowMatchesSegment(row, seg)) return;
        row.set(C.STAGE, AUCTION_CFG.STAGE.NEW);
        n++;
      });
      cfLog('queue', 'UNQUEUED', `Moved ${n} Queued contacts back to New · filters ${JSON.stringify(seg)}`);
      return n;
    }) || 0
  );
}

// ---------------------------------------------------------------------------
// Menu 3 dialog: pick who to queue
// ---------------------------------------------------------------------------

/** Values for the dialog's checkboxes, from the CRM itself. */
function cfQueueDialogData(): { categories: string[]; owners: string[]; queued: number; audiences: string[] } {
  const C = AUCTION_CFG.COL;
  const rows = new CfTable(AUCTION_CFG.SHEETS.CRM).rows();
  const uniq = (xs: string[]) => xs.filter((x, i) => x && xs.indexOf(x) === i).sort();
  return {
    categories: uniq(rows.map((r) => r.str(C.CATEGORY))),
    owners: uniq(rows.reduce((acc: string[], r) => acc.concat(r.str(C.OWNER).split(/\s*[,;\/&]\s*/)), [])),
    queued: rows.filter((r) => r.str(C.STAGE) === AUCTION_CFG.STAGE.QUEUED).length,
    audiences: (() => {
      try {
        return (cfCampaignLists()['Audience'] || []).map((x) => x.label);
      } catch (e) {
        return [];
      }
    })(),
  };
}

function cfQueuePreview(seg: CfSegment): { queued: number; sample: string[] } {
  const r = queueEligibleBulkOutreach(seg, true);
  return { queued: r.queued, sample: r.sample };
}

function cfQueueSegment(seg: CfSegment): { queued: number; capped: number } {
  const r = queueEligibleBulkOutreach(seg, false);
  return { queued: r.queued, capped: r.capped };
}

function cfQueueAndDraft(seg: CfSegment): { queued: number; drafts: number } {
  const r = queueEligibleBulkOutreach(seg, false);
  return { queued: r.queued, drafts: r.queued ? cfRequestDraftsNow() : 0 };
}

function menuQueueDialog(): void {
  const d = cfQueueDialogData();
  const box = (name: string, v: string, checked: boolean) =>
    `<label style="display:block"><input type="checkbox" name="${name}" value="${v.replace(/"/g, '&quot;')}"${checked ? ' checked' : ''}> ${v}</label>`;
  const html = `
<div style="font:13px Arial;color:#202124">
<p>Queue first emails for the contacts you pick. Sponsors (1:1), opted-out, On Hold and finished contacts are never queued. <b>Queue and draft now</b> makes the Gmail drafts right away; <b>Queue them</b> waits for the draft schedule (DRAFT_SCHEDULE in 8_Rules_Config).</p>
<b>Has given before</b>
<label style="display:block"><input type="checkbox" id="gave"> Only contacts with a Prior Years Donated value</label>
<b>Goal</b>${['Item Donation', 'Both'].map((g) => box('goal', g, true)).join('')}
<b>Categories</b> <span style="color:#5f6368">(tick the ones to queue; none ticked = every category)</span>
<div style="margin:2px 0"><a href="#" onclick="setAll(true);return false">Check all</a> · <a href="#" onclick="setAll(false);return false">Uncheck all</a></div>
<div style="max-height:150px;overflow:auto;border:1px solid #dadce0;padding:4px">${box('cat', '(no category)', false)}${d.categories.map((c) => box('cat', c, false)).join('')}</div>
<b>Added recently</b>
<label style="display:block">Only contacts added in the last <input id="hours" type="number" min="1" style="width:50px"> hours <span style="color:#5f6368">(blank = any time; uses Date Added)</span></label>
<b>Owner</b> <select id="owner"><option value="">Anyone</option>${d.owners.map((o) => `<option>${o}</option>`).join('')}</select>
<br><b>Audience</b> <select id="audience"><option value="">Anyone</option>${d.audiences.map((o) => `<option>${o}</option>`).join('')}</select> <span style="color:#5f6368">(saved filters from the Campaign_Lists tab)</span>
<p><button onclick="go('preview')">Preview</button> <button onclick="go('queue')">Queue them</button> <button onclick="go('queuedraft')"><b>Queue and draft now</b></button>
 <button onclick="go('unqueue')" title="Moves Queued contacts that match these filters back to New">Move matching Queued back to New</button></p>
<div id="out" style="white-space:pre-wrap"></div>
<p style="color:#5f6368">Queued right now: ${d.queued}</p>
</div>
<script>
function seg(){
  const vals=n=>[...document.querySelectorAll('input[name='+n+']')];
  const on=vals('cat').filter(c=>c.checked).map(c=>c.value);
  const s={goals:vals('goal').filter(c=>c.checked).map(c=>c.value).join(','),owners:document.getElementById('owner').value,audience:document.getElementById('audience').value};
  if(on.length) s.categories=on.join(',');
  if(document.getElementById('gave').checked) s.priorYears='any';
  const h=Number(document.getElementById('hours').value); if(h>0) s.addedWithinHours=h;
  return s;
}
function setAll(v){document.querySelectorAll('input[name=cat]').forEach(c=>c.checked=v);}
function go(what){
  const out=document.getElementById('out'); out.textContent='Working…';
  const r=google.script.run.withFailureHandler(e=>out.textContent='Error: '+e.message);
  if(what==='preview') r.withSuccessHandler(x=>out.textContent=x.queued+' contacts would be queued.'+(x.sample.length?'\\nFor example: '+x.sample.join(', '):'')).cfQueuePreview(seg());
  if(what==='queue') r.withSuccessHandler(x=>out.textContent='Queued '+x.queued+'.'+(x.capped?' '+x.capped+' reached the email limit.':'')+' Drafts come on the next scheduled run, or click Queue and draft now.').cfQueueSegment(seg());
  if(what==='queuedraft') r.withSuccessHandler(x=>out.textContent='Queued '+x.queued+'. '+(x.drafts<0?'Drafts appear within a minute':'Made '+x.drafts+' draft(s)')+' in the Drafts folder of auction@example.org (Draft Link in each row).'+(x.drafts>=40?' More follow, 40 a minute.':'')).cfQueueAndDraft(seg());
  if(what==='unqueue' && confirm('Move Queued contacts that match these filters back to New?')) r.withSuccessHandler(n=>out.textContent='Moved '+n+' back to New.').cfUnqueueSegment(seg());
}
</script>`;
  SpreadsheetApp.getUi().showModalDialog(HtmlService.createHtmlOutput(html).setWidth(460).setHeight(560), 'Queue contacts');
}
