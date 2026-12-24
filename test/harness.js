// Fake-data test harness: runs the built dist/ files against mock Sheets/Gmail/OneCause objects.
// Usage: npm test  (builds first). Uses only made-up contacts; never point it at real data.
const fs=require('fs'),vm=require('vm');
const dist=process.argv[2];
// ---- sheet mock
class Range{constructor(sh,r,c,nr=1,nc=1){Object.assign(this,{sh,r,c,nr,nc});}
 getValues(){const o=[];for(let i=0;i<this.nr;i++){const row=[];for(let j=0;j<this.nc;j++)row.push(this.sh.cell(this.r+i,this.c+j));o.push(row);}return o;}
 getFormulas(){return this.getValues().map(r=>r.map(()=>''));}
 getNotes(){const o=[];for(let i=0;i<this.nr;i++){const row=[];for(let j=0;j<this.nc;j++)row.push(((this.sh.notes||{})[(this.r+i)+':'+(this.c+j)])||'');o.push(row);}return o;}
 setNotes(v){this.sh.notes=this.sh.notes||{};v.forEach((row,i)=>row.forEach((x,j)=>this.sh.notes[(this.r+i)+':'+(this.c+j)]=x));return this;}
 getValue(){return this.sh.cell(this.r,this.c);}
 getDisplayValues(){return this.getValues().map(r=>r.map(x=>String(x)));}
 getCell(i,j){return new Range(this.sh,this.r+i-1,this.c+j-1);}
 setValues(v){v.forEach((row,i)=>row.forEach((x,j)=>this.sh.put(this.r+i,this.c+j,x)));return this;}
 setValue(x){this.sh.put(this.r,this.c,x);return this;}
 copyTo(){}
 setFormula(f){this.sh.put(this.r,this.c,f);return this;}
 getA1Notation(){let n=this.c,s='';while(n>0){const m=(n-1)%26;s=String.fromCharCode(65+m)+s;n=Math.floor((n-1)/26);}return s+this.r;}
 setFormulaR1C1(f){this.sh.put(this.r,this.c,'R1C1:'+f);return this;} };
['setFontWeight','setFontSize','setFontColor','setBackground','setNumberFormat','setDataValidation','setFontStyle','setWrap','setNote','merge','breakApart','setBorder','setWrapStrategy','setVerticalAlignment','setHorizontalAlignment','activate','insertCheckboxes'].forEach(m=>Range.prototype[m]=function(){return this;});
class Sheet{constructor(name,rows){this.name=name;this.d=rows.map(r=>r.slice());this.cols=Math.max(26,...this.d.map(r=>r.length));}
 cell(r,c){return (this.d[r-1]||[])[c-1]??'';}
 put(r,c,x){while(this.d.length<r)this.d.push([]);const row=this.d[r-1];while(row.length<c)row.push('');row[c-1]=x;this.cols=Math.max(this.cols,c);}
 getName(){return this.name} getIndex(){return ss.sheets.indexOf(this)+1}
 getLastRow(){for(let i=this.d.length;i>0;i--)if(this.d[i-1].some(v=>v!==''&&v!==null))return i;return 0;}
 getLastColumn(){let m=0;this.d.forEach(r=>{for(let j=r.length;j>0;j--)if(r[j-1]!==''&&r[j-1]!==null){m=Math.max(m,j);break;}});return m;}
 getMaxColumns(){return this.cols} getMaxRows(){return Math.max(1000,this.d.length)}
 insertColumnsAfter(a,n){this.cols+=n} insertRowsAfter(a,n){this.d.splice(a,0,...Array.from({length:n},()=>[]));}
 insertRowsBefore(a,n){this.d.splice(a-1,0,...Array.from({length:n},()=>[]));}
 appendRow(v){this.d.splice(this.getLastRow(),0,v.slice());}
 getRange(r,c,nr,nc){if(typeof r==='string'){const m=r.match(/^([A-Z]+)(\d+)(?::([A-Z]+)(\d+))?$/);const col=x=>[...x].reduce((a,ch)=>a*26+ch.charCodeAt(0)-64,0);const c1=col(m[1]),r1=+m[2],c2=m[3]?col(m[3]):c1,r2=m[4]?+m[4]:r1;return new Range(this,r1,c1,r2-r1+1,c2-c1+1);}return new Range(this,r,c,nr,nc);}
 setRowHeight(){} getSheetId(){if(!this._id)this._id=++Sheet._n;return this._id} getFrozenColumns(){return this.fc||0} getFrozenRows(){return this.fr||0} insertRowBefore(a){this.d.splice(a-1,0,[]);} deleteRow(a){this.d.splice(a-1,1);} setHiddenGridlines(){} setFrozenColumns(n){this.fc=n} getConditionalFormatRules(){return []} setConditionalFormatRules(){} getProtections(){return this.prot?[1]:[]} protect(){this.prot=1;const p={setDescription(){return p},addEditor(){},removeEditors(){},getEditors(){return []},canDomainEdit(){return false}};return p} clearFormats(){} clearConditionalFormatRules(){}
 clear(){this.d=[]} activate(){} hideColumns(){} setFrozenRows(n){this.fr=n} autoResizeColumns(){} setColumnWidths(){} setColumnWidth(){} };
Sheet._n=0;
const ss={sheets:[],getSheetByName(n){return this.sheets.find(s=>s.name===n)||null},getSheets(){return this.sheets},
 deleteSheet(s){this.sheets.splice(this.sheets.indexOf(s),1)},setActiveSheet(){},moveActiveSheet(){},insertSheet(n,i){const s=new Sheet(n,[]);this.sheets.splice(i===undefined?this.sheets.length:i,0,s);return s},toast(m){console.log('TOAST',m)}};
const add=(n,rows)=>ss.sheets.push(new Sheet(n,rows));
add('Read_Me',[['x']]);
const crmH=['Contact_ID','Company Name','Goal','2027 Legacy Owner','Email Opt Out','First Name','Primary Email','Secondary Email','2027 Stage','Touch Count','Gmail Thread ID','Draft Link','AI Latest Summary','Prospect Source','Last Processed Msg ID'];
add('1_Master_CRM',[crmH,
 ['CF-0001','Acme','Item Donation','Alex Kim, Sam Rivera','','A','a@x.com','','Committed',2,'','','','2025 Historic Donor',''],
 ['CF-0002','Beta Co','Sponsorship','Sam Rivera','','C','c@beta.com','','Committed',1,'','','','2025 Historic Donor',''],
 ['CF-0003','Gamma','Item Donation','Alex Kim','','B','b@y.com','','Sent (Awaiting Reply)',1,'','','','2025 Historic Donor',''],
 ['CF-0004','Delta','Item Donation','','','D','d@d.com','','',0,'','','','2025 Historic Donor',''],
 ['TEST-0001','Test','Item Donation','Alex Kim','','T','t@t.com','','Committed',1,'','','','2025 Historic Donor','']]);
add('3_Templates_and_Tests',[['Template_ID','Segment','Goal_Type','Variant','Subject_Template','Body_Template','Active','Sent_Count','Reply_Count','Committed_Count','Reply_Rate','Touch_Number'],
 ['Item A1','s','Item Donation','A','Ask {{Company_Name}}','Hi {{First_Name}}','TRUE',45,18,12,'','1'],
 ['Item B1','s','Item Donation','B','Ask B','Hi B','TRUE',30,9,5,'','1'],
 ['Thanks Item','s','Item Donation','ALL','Thank you, {{Company_Name}}!','Hi {{First_Name}}, thanks for {{Committed_Item}}. Form: {{Donation_Form_URL}}','TRUE',0,0,0,'','Committed'],
 ['Thanks Sponsor','s','Sponsorship','ALL','Thank you sponsor','Thanks for {{Committed_Item}}. Pay: {{Sponsorship_Payment_URL}}','TRUE',0,0,0,'','Committed']]);
add('5_Agent_Log',[['Timestamp','Run','Module','Action','Contact_ID','Company','Old','New','Details','Review','Link']]);
add('4_OneCause_Sync',[['Contact_ID','Sync_Status','OneCause_Supporter_ID','OneCause_Item_ID','Company Name','Contact Email','Contribution_Type','Item_or_Sponsor_Title','Estimated_Value','Date_Confirmed'],
 ['CF-0001','Pending','','','Acme','a@x.com','Item Donation','Spa day',450,'','','2025 Historic Donor',''],
 ['CF-0002','Ready for CSV Export','','','Beta Co','c@beta.com','Sponsorship','Gold',2500,'','','2025 Historic Donor',''],
 ['CF-0005','Pending','','','Epsilon','e@e.com','Item Donation','Pizza party',150,'','','2025 Historic Donor','']]);
add('6_Rules_Config',[['Rule_Key','Value'],['COOLDOWN_DAYS','0'],['DRAFT_TEST_ONLY_PREFIX','TEST-'],['ITEM_DONATION_FORM_URL','https://cf.example/donate'],['OWNER_EMAIL_Alex Kim','owner@x.com']]);
// ---- OneCause fake
const EV='00000000-0000-4000-8000-000000000001';
const api={
 'events':[{event_id:'vevt:'+EV,event_name:'School 2027 Auction',event_date:'2027-04-14T00:00:00Z',goal_total_donations_amount_in_dollars:50000,total_donations_amount_in_dollars:12000}],
 'supporters/individuals':[{supporter_id:'supp:s1',supporter_external_id:'CF-0001',identity_email:'a@x.com'},{supporter_id:'supp:s2',supporter_external_id:'',identity_email:'b@y.com'}],
 'supporters/companies':[{identity_company_id:'comp:c1',external_company_id:'CF-0002',company_name:'Beta Co'}],
 'item-donations':[
  {item_ID:'item:i1',item_name:'Spa day for two',item_status:'Received',value:500,auction_allocations:JSON.stringify([{lot_id:'lot:L1',lot_number:'101'}]),donor_supporter_id:'supp:s1',donor_email:'other@x.com'},
  {item_ID:'item:i2',item_name:'Art class',item_status:'Approved',value:300,auction_allocations:'[]',donor_supporter_id:'supp:s2',donor_email:'b@y.com'},
  {item_ID:'item:i3',item_name:'Walk-in gift',item_status:'Pending',value:200,auction_allocations:null,donor_email:'new@z.com'},
  {item_ID:'item:i4',item_name:'Rejected',item_status:'Rejected',value:999,donor_email:'a@x.com'}],
 'supporters/activities-v3':[
  {purchased_item_type:'Sponsorship',source_id:'src:sp1',activity_total_amount_in_dollars:2500,payment_status:'paid',supporter_identity_company_id:'comp:c1',supporter_company_name:'Beta Co',activity_details:'Gold sponsor'},
  {purchased_item_type:'Silent Auction',purchased_item_id:'lot:L1',activity_price_in_dollars:750,payment_status:'paid'},
  {purchased_item_type:'Ticket',source_id:'t1',activity_price_in_dollars:100}],
 'unpaid-items':[{purchased_item_type:'vevt-donation',source_id:'src:d1',activity_price_in_dollars:100,supporter_identity_email:'b@y.com'},{purchased_item_type:'vevt-auction-lot',activity_price_in_dollars:40}]};
const calls=[];
const props={ONECAUSE_API_KEY:'k',ONECAUSE_ORG_ID:'org1',ONECAUSE_EVENT_ID:EV};
const ctx={console,JSON,Math,Date,Object,Array,String,Number,RegExp,Error,encodeURIComponent,
 SpreadsheetApp:{newDataValidation:()=>{const b={requireValueInList(){return b},setAllowInvalid(){return b},build(){return {}}};return b;},getActiveSpreadsheet:()=>ss,getActive:()=>ss,openById:()=>ss,CopyPasteType:{},WrapStrategy:{CLIP:'CLIP'},BorderStyle:{SOLID:1,SOLID_THICK:2},ProtectionType:{SHEET:'SHEET'},flush(){},newConditionalFormatRule(){const b={whenNumberGreaterThanOrEqualTo(){return b},whenNumberBetween(){return b},whenNumberLessThan(){return b},whenFormulaSatisfied(){return b},setBackground(){return b},whenNumberGreaterThan(){return b},setFontColor(){return b},setRanges(){return b},build(){return 1}};return b},getUi:()=>({alert:(...a)=>console.log('ALERT',a.slice(0,2).join(' | ').slice(0,300)),ButtonSet:{OK:1}})},
 PropertiesService:{getScriptProperties:()=>({getProperty:k=>props[k]??null,setProperty:(k,v)=>{props[k]=v}})},
 LockService:{getScriptLock:()=>({tryLock:()=>true,waitLock(){},releaseLock(){}})},
 CacheService:{getScriptCache:()=>null},
 Utilities:{formatDate:(d)=>new Date(d).toISOString().slice(0,16),sleep(){}},
 Session:{getScriptTimeZone:()=>'America/New_York',getEffectiveUser:()=>({getEmail:()=>'auction@example.org'})},
 GmailApp:{getDrafts:()=>[]},
 UrlFetchApp:{fetch(url){calls.push(url);const path=url.split('/organizations/org1/')[1].split('?')[0];
   const pn=+(new URL(url).searchParams.get('pageNumber')||1);
   const items=pn===1?(api[path]||[]):[];
   return {getResponseCode:()=>200,getContentText:()=>JSON.stringify({data:{items,next_page_number:null}}),getHeaders:()=>({})};}}};
vm.createContext(ctx);
for(const f of fs.readdirSync(dist).filter(f=>f.endsWith('.js')))vm.runInContext(fs.readFileSync(dist+'/'+f,'utf8'),ctx,{filename:f});

const drafts=[];
const mkMsg=(from)=>({getFrom:()=>from,createDraftReply:(b,o)=>{drafts.push({b,o});}});
const t=()=>vm.runInContext("new CfTable('1_Master_CRM')",ctx);
ctx.__t=t; ctx.__mk=mkMsg;
// TEST-0001 (item) committed -> draft; CF-0004 (real) -> test mode skip
vm.runInContext(`(()=>{const tb=new CfTable('1_Master_CRM');const rows=tb.rows();
 const test=rows.filter(r=>r.str('Contact_ID')==='TEST-0001')[0]; const real=rows.filter(r=>r.str('Contact_ID')==='CF-0004')[0];
 const a={intent:'COMMITTED',item_or_tier:'a cake class for 8',estimated_value:400,summary:'yes',suggested_reply:''};
 test.set('2027 Stage','Sent (Awaiting Reply)'); real.set('2027 Stage','Sent (Awaiting Reply)');
 cfApplyAnalysis(tb,test,{getId:()=>'th1'},__mk('t@t.com'),a);
 cfApplyAnalysis(tb,real,{getId:()=>'th2'},__mk('d@d.com'),a);
 // second COMMITTED reply for the same contact: no second draft
 cfApplyAnalysis(tb,test,{getId:()=>'th1'},__mk('t@t.com'),a);
})()`,ctx);
console.log('DRAFTS',JSON.stringify(drafts));
const log=ss.getSheetByName('5_Agent_Log').d;
log.slice(1,8).forEach(r=>console.log('LOG',r[5],'|',String(r[9]).slice(0,110)));
// L1: synthetic log events (newest on top, like the real log)
const L=ss.getSheetByName('5_Agent_Log');
const ev=(min,id,run,act,note)=>[new Date(2026,11,1,10,min),run+'-x',id,'','',act,'','','',note,'No'];
const extra=[
 ev(1,'CF-0001','DRAFTGENERATOR','DRAFT_CREATED','Touch 1 · template: Item A1 / Touch_Number 1'),
 ev(2,'CF-0001','SENTTRACKER','TOUCH_SENT','Touch 1 sent'),
 ev(3,'CF-0001','REPLYWATCHER','COMMITTED','yes'),
 ev(4,'CF-0002','DRAFTGENERATOR','DRAFT_CREATED','Touch 1 · template: Item B1 / Touch_Number 1'),
 ev(5,'CF-0002','SENTTRACKER','TOUCH_SENT','Touch 1 sent'),
 ev(6,'CF-0002','DRAFTGENERATOR','DRAFT_CREATED','Touch 2 · template: Item A1 / Touch_Number 1'),
 ev(7,'CF-0002','SENTTRACKER','TOUCH_SENT','Touch 2 sent'),
 ev(8,'CF-0002','REPLYWATCHER','OUT_OF_OFFICE','ooo'),
 ev(9,'CF-0002','REPLYWATCHER','DECLINED','no'),
 ev(10,'CF-0003','DRAFTGENERATOR','DRAFT_CREATED','Touch 1 · template: Item B1 / Touch_Number 1'),
];
L.d.splice(1,0,...extra.reverse());
console.log('RESULTS',JSON.stringify(vm.runInContext('cfTemplateResults()',ctx)));
vm.runInContext('cfRefreshDashboard()',ctx);
ss.getSheetByName('3_Templates_and_Tests').d.forEach(r=>console.log('TPL',r[0],r[7],r[8],r[9]));
const dash=ss.getSheetByName('Dashboard').d; const i0=dash.findIndex(r=>r[0]==='By Prospect Source');
dash.slice(i0,i0+14).forEach(r=>console.log('DASH',JSON.stringify(r.filter(x=>x!==''))));
// Overview block at the top of the Dashboard tab
ss.getSheetByName("Dashboard").d.slice(0,30).forEach((r,i)=>{const v=r.filter(x=>x!=='');if(v.length)console.log('OV'+(i+1),JSON.stringify(v).slice(0,230));});
// Details: rows with formulas
{const D=ss.getSheetByName("Dashboard").d;D.forEach((r,i)=>{if(r.some(x=>typeof x==='string'&&/^(R1C1:|=B|=C|=IFERROR\(B)/.test(x)))console.log('FX'+(i+1),JSON.stringify(r.filter(x=>x!=='')).slice(0,200));});}
// Inbox health: bounce detection, failed recipient, unsubscribe, hard stop
{
  const msg=(from,subject,body,hdr)=>({getFrom:()=>from,getSubject:()=>subject,getPlainBody:()=>body,getHeader:(h)=>hdr||''});
  const b1=msg('Mail Delivery Subsystem <mailer-daemon@googlemail.com>','Delivery Status Notification (Failure)',"Address not found\nYour message wasn't delivered to old@gone.com because the address couldn't be found.");
  const b2=msg('Jane <jane@x.com>','Re: school auction','Happy to help!');
  ctx.__b1=b1;ctx.__b2=b2;
  console.log('BOUNCE', vm.runInContext('cfIsBounce(__b1)',ctx), vm.runInContext('cfIsBounce(__b2)',ctx), vm.runInContext('cfFailedRecipient(__b1)',ctx));
  const crm=ss.getSheetByName('1_Master_CRM');
  const h=crm.d[0]; if(h.indexOf('Email Status')<0){h.push('Email Status');}
  const ri=crm.d.findIndex(r=>r[0]==='CF-0004'); const sc=h.indexOf('Email Status');
  crm.d[ri][sc]='Bounced';
  console.log('HARDSTOP', vm.runInContext(`(function(){const t=new CfTable('1_Master_CRM');const r=t.rows().filter(x=>x.str('Contact_ID')==='CF-0004')[0];return cfIsHardStopped(r);})()`,ctx));
  crm.d[ri][sc]='';
}
// 8_Send_History
{const H=ss.getSheetByName('7_Send_History'); if(!H)console.log('HIST missing'); else H.d.slice(0,6).forEach((r,i)=>console.log('HIST'+i,JSON.stringify(r).slice(0,260)));}
{const L=ss.getSheetByName('5_Agent_Log');L.d.filter(r=>String(r[1]).indexOf('SENDHISTORY')===0).slice(0,3).forEach(r=>console.log('HISTLOG',String(r[9]).slice(0,300)));
 const H=ss.getSheetByName('7_Send_History');console.log('HISTROWS',H?H.d.length:'none');}

// Banner rows: add banners, then re-run reads/writes and check nothing shifts.
{
  const count=()=>vm.runInContext("cfResetHeaderRowCache(); new CfTable('1_Master_CRM').rows().length",ctx);
  const before=count();
  vm.runInContext('cfEnsureBanners()',ctx);
  const crm=ss.getSheetByName('1_Master_CRM');
  console.log('BANNER A1', String(crm.d[0][0]).slice(0,40), '| header', crm.d[1][0], '| rows', before, '->', count(), '| frozen', crm.fr);
  vm.runInContext('cfEnsureBanners()',ctx);
  console.log('BANNER idempotent', String(crm.d[1][0]).indexOf('About')===0?'NO (double banner)':'yes');
  vm.runInContext("cfLog('test','INFO','banner log line')",ctx);
  const L=ss.getSheetByName('5_Agent_Log'); console.log('BANNER log row3', String(L.d[2][9]||L.d[2].join('|')).slice(0,40), '| header', L.d[1][0]);
  vm.runInContext('cfResetHeaderRowCache(); refreshDashboard()',ctx);
  const D=ss.getSheetByName('Dashboard').d; const f=D.flat().find(x=>typeof x==='string'&&x.indexOf("'1_Master_CRM'!$")>=0)||'';
  console.log('BANNER dash range', (f.match(/'1_Master_CRM'!\$[A-Z]+\$\d+/)||['none'])[0]);
  const H=ss.getSheetByName('7_Send_History'); console.log('BANNER hist', String(H.d[0][0]).slice(0,30), '|', H.d[1][0], '|', String(H.d[2][0]).slice(0,40));
  const ws=vm.runInContext("JSON.stringify(cfWeekActivity ? 'ok':'')",ctx); 
}

// ---- Bulk batches (batches.ts) and unsubscribe (unsubscribe.ts)
{
  Range.prototype.insertCheckboxes=function(){return this;};
  Range.prototype.getSheet=function(){return this.sh;};
  Range.prototype.getRow=function(){return this.r;};
  Range.prototype.getLastRow=function(){return this.r+this.nr-1;};
  Range.prototype.protect=function(){const p={setDescription(){return p},getDescription(){return ''},removeEditors(){return p},addEditors(){return p},getEditors(){return []},canDomainEdit(){return false},remove(){}};return p;};
  Sheet.prototype.hideColumns=function(){};
  ss.getOwner=()=>({getEmail:()=>'owner@x.com'});
  ctx.SpreadsheetApp.ProtectionType.RANGE='RANGE';
  ctx.SpreadsheetApp.newDataValidation=()=>{const b={requireValueInList(){return b},setAllowInvalid(){return b},build(){return {}}};return b;};
  const crypto=require('crypto');
  Object.assign(ctx.Utilities,{Charset:{UTF_8:'utf8'},getUuid:()=>crypto.randomUUID(),
    base64Encode:(s)=>Buffer.from(s,'utf8').toString('base64'),
    base64EncodeWebSafe:(s)=>Buffer.from(s).toString('base64url')+'==',
    computeHmacSha256Signature:(v,k)=>[...crypto.createHmac('sha256',k).update(v).digest()]});
  const sent=[];
  ctx.Gmail={Users:{Messages:{send:(m)=>{sent.push(Buffer.from(m.raw.replace(/=+$/,''),'base64url').toString());return {id:'m'+sent.length,threadId:'t'+sent.length};}}}};
  ctx.HtmlService={createHtmlOutput:(h)=>({setTitle(){return this},h})};
  ctx.ScriptApp={getService:()=>({getUrl:()=>'https://script.google.com/x/exec'})};
  props.UNSUB_URL='https://script.google.com/x/exec';
  const crm=ss.getSheetByName('1_Master_CRM'); const H=crm.d[1]; // banner row 1, headers row 2
  const row=H.map(h=>({'Contact_ID':'TEST-0002','Company Name':'Zeta','Goal':'Item Donation','First Name':'Zed','Primary Email':'z@z.com','2027 Stage':'','Touch Count':0,'Prospect Source':'2025 Historic Donor'}[h]??''));
  crm.d.splice(2,0,row);
  vm.runInContext('cfResetHeaderRowCache(); CF_RULES_CACHE=null; cfEnsureRegistryColumns()',ctx);
  const T=ss.getSheetByName('3_Templates_and_Tests'); const th=T.d[1]||T.d[0]; const ti=(h)=>th.indexOf(h);
  const hdrRow=T.d[0][0]===th[0]?0:1;
  console.log('REG headers', th.slice(-4).join('|'), '| Item A1 class', T.d[hdrRow+1][ti('Class')], '| Thanks class', T.d[hdrRow+3][ti('Class')]);
  const rec=th.map(h=>({'Template_ID':'Recap','Goal_Type':'Item Donation','Subject_Template':'Thanks, {{Company_Name}}','Body_Template':'Hi {{First_Name}}, we raised $X.','Active':'TRUE','Touch_Number':'ALL','Class':'Broadcast','Trigger':'Manual batch','Delivery':'Send','Bulk_Approved':true}[h]??''));
  T.d.push(rec);
  vm.runInContext('menuNewBatch()',ctx);
  const B=ss.getSheetByName('4_Send_Batches'); const bh=B.d[1]; const bi=(h)=>bh.indexOf(h)+1;
  B.put(3,bi('Template_ID'),'Recap'); B.put(3,bi('Goals'),'Item Donation');
  ctx.__ev={range:B.getRange(3,bi('Template_ID'))};
  vm.runInContext('onBatchEdit(__ev)',ctx);
  console.log('BATCH preview', B.cell(3,bi('Batch_ID')), '|', B.cell(3,bi('Status')), '| n', B.cell(3,bi('Recipients')), '| ids', B.cell(3,bi('Recipient_IDs')));
  console.log('BATCH sample', JSON.stringify(String(B.cell(3,bi('Sample'))).slice(0,220)));
  B.put(3,bi('Launch'),true); vm.runInContext('onBatchEdit(__ev)',ctx);
  console.log('BATCH launch', B.cell(3,bi('Status')));
  vm.runInContext('runSendBatches()',ctx);
  console.log('BATCH after', B.cell(3,bi('Status')), '| sent', B.cell(3,bi('Sent')), '| skipped', B.cell(3,bi('Skipped')), '| launch', B.cell(3,bi('Launch')));
  const mime=sent[0]||''; console.log('MIME', JSON.stringify(mime.split('\r\n\r\n')[0].split('\r\n').filter(l=>/^(To|List-Unsub|From)/.test(l))));
  console.log('MIME body', JSON.stringify(Buffer.from((mime.split('\r\n\r\n')[1]||'').replace(/\r\n/g,''),'base64').toString().slice(-160)));
  const L=ss.getSheetByName('5_Agent_Log'); console.log('BATCH log', String((L.d.find(r=>r[5]==='TOUCH_SENT'&&/batch/.test(r[9]))||[])[9]).slice(-80));
  // Second send: blocked by cooldown? (COOLDOWN 0) and cap 2; run again → nothing new.
  const tok=vm.runInContext("cfUnsubToken('TEST-0002')",ctx);
  ctx.__post={parameter:{c:'TEST-0002',t:tok}}; ctx.__bad={parameter:{c:'TEST-0002',t:'nope'}};
  console.log('UNSUB bad', /not recognized/.test(vm.runInContext('doPost(__bad).h',ctx)));
  console.log('UNSUB ok', /unsubscribed/i.test(vm.runInContext('doPost(__post).h',ctx)));
  const r2=crm.d.find(r=>r[0]==='TEST-0002'); console.log('UNSUB row', 'opt', r2[H.indexOf('Email Opt Out')], '| status', r2[H.indexOf('Email Status')]);
  console.log('HIST type', JSON.stringify((vm.runInContext('cfRefreshSendHistory()',ctx), ss.getSheetByName('7_Send_History').d.slice(2).map(r=>r[7]))));
}
{const L=ss.getSheetByName('5_Agent_Log'); L.d.filter(r=>/^BATCHES/.test(String(r[1]))).slice(0,8).forEach(r=>console.log('BLOG',r[5],String(r[9]).slice(0,140)));}
// No approval step (Dec 14): launching a Broadcast template starts sending right away.
{
  {const crm=ss.getSheetByName('1_Master_CRM'),H=crm.d[1],r=crm.d.find(x=>x[0]==='TEST-0002'); r[H.indexOf('Email Opt Out')]=''; r[H.indexOf('Email Status')]='';}
  vm.runInContext('menuNewBatch()',ctx);
  const B=ss.getSheetByName('4_Send_Batches'); const bh=B.d[1]; const bi=(h)=>bh.indexOf(h)+1;
  console.log('GATE no approval column', bh.indexOf('Admin_Approved'));
  B.put(3,bi('Template_ID'),'Recap'); B.put(3,bi('Launch'),true); ctx.__ev2={range:B.getRange(3,bi('Template_ID'))};
  vm.runInContext('onBatchEdit(__ev2)',ctx);
  console.log('GATE launch', B.cell(3,bi('Batch_ID')), B.cell(3,bi('Status')), '| n', B.cell(3,bi('Recipients')));
  B.put(3,bi('Template_ID'),'Item A1'); vm.runInContext('onBatchEdit(__ev2)',ctx);
  console.log('GATE personal', B.cell(3,bi('Status')));
}

// ===== Dec 9: fixes and new features =====
{
  ctx.Session.getActiveUser=()=>({getEmail:()=>''});
  Range.prototype.getColumn=function(){return this.c;};
  Range.prototype.getLastColumn=function(){return this.c+this.nc-1;};
  Range.prototype.getNote=function(){return (this.sh.notes||{})[this.r+':'+this.c]||'';};
  Range.prototype.setNote=function(n){this.sh.notes=this.sh.notes||{};this.sh.notes[this.r+':'+this.c]=n;return this;};
  Sheet.prototype.insertColumnAfter=function(c){this.d.forEach(r=>{if(r.length>c)r.splice(c,0,'');});this.cols++;};
  const crm=ss.getSheetByName('1_Master_CRM'); const H=()=>crm.d[1];
  const cell=(id,h)=>{const r=crm.d.find(x=>x[0]===id);return r?r[H().indexOf(h)]:undefined;};
  // Columns the new features need in the mock CRM.
  ['Category','Prior Years Donated','Phone','Last Name','Last Touch Date','Last Touch Channel','2027 Legacy Owner'].forEach(h=>{if(H().indexOf(h)<0)H().push(h);});
  const setc=(id,h,v)=>{const r=crm.d.find(x=>x[0]===id);while(r.length<H().length)r.push('');r[H().indexOf(h)]=v;};
  vm.runInContext('cfResetHeaderRowCache(); CF_RULES_CACHE=null',ctx);

  // 1. AI "<unknown>" never becomes a name; initials are refused at review.
  console.log('T name clean', JSON.stringify(vm.runInContext("[cfCleanAiName('<unknown>'),cfCleanAiName('N/A'),cfCleanAiName('Kaufman')]",ctx)));

  // 2. Name review with a banner row: push works, initial refused.
  vm.runInContext('cfEnsureNameReviewSheet()',ctx);
  const NR=ss.getSheetByName('2_Name_Review'); NR.d.unshift(['About this tab: names']);
  // The live tab still has the old header names until Apply sheet updates runs: test with those.
  NR.d[1]=NR.d[1].concat(['Confidence','Flagged At','Reviewed At','Reviewed By']).map(h=>({'FINAL First Name (edit if wrong)':'Final First Name','FINAL Last Name (edit if wrong)':'Final Last Name','Tool check: First Name in CRM':'First Name in CRM','Tool check: Last Name in CRM':'Last Name in CRM'}[h]||h));
  vm.runInContext('cfResetHeaderRowCache()',ctx);
  const nh=NR.d[1]; const nrow=(id,first,last,action,firstNow)=>{const r=nh.map(()=> '');r[nh.indexOf('Contact_ID')]=id;r[nh.indexOf('First Name in CRM')]=firstNow;r[nh.indexOf('Final First Name')]=first;r[nh.indexOf('Final Last Name')]=last;r[nh.indexOf('Action')]=action;return r;};
  NR.d.push(nrow('CF-0003','Bea','<unknown>','Accepted the suggestion',cell('CF-0003','First Name')));
  NR.d.push(nrow('CF-0004','C','Manning','Accepted the suggestion',cell('CF-0004','First Name')));
  ctx.__nr={range:NR.getRange(3,nh.indexOf('Action')+1,2,1),user:null};
  vm.runInContext('onNameReviewEdit(__nr)',ctx);
  console.log('T review push', cell('CF-0003','First Name'), '| last:', JSON.stringify(cell('CF-0003','Last Name')), '| status:', NR.d[2][nh.indexOf('Status')]);
  console.log('T review initial', cell('CF-0004','First Name'), '| status:', NR.d[3][nh.indexOf('Status')]);
  console.log('T banner untouched', String(NR.d[0][0]).slice(0,20));

  // 3. Date Added column after Contact_ID.
  vm.runInContext('cfEnsureDateAddedColumn()',ctx);
  console.log('T date added col', H().indexOf('Date Added'), 'after', H().indexOf('Contact_ID'));

  // 4. Duplicates.
  console.log('T dup email', JSON.stringify(vm.runInContext("(function(){const c=new CfTable('1_Master_CRM');const h=cfFindDuplicate(c,'A@X.com','');return h&&[h.row.str('Contact_ID'),h.why];})()",ctx)));
  console.log('T dup company', JSON.stringify(vm.runInContext("(function(){const c=new CfTable('1_Master_CRM');const h=cfFindDuplicate(c,'','Gamma, Inc.');return h&&[h.row.str('Contact_ID'),h.why];})()",ctx)));

  // 5. Queue filters: only past donors, families left out.
  setc('CF-0004','Stage',''); setc('CF-0004','Category','Family/Individual'); setc('CF-0004','Prior Years Donated','2025');
  setc('CF-0003','Category','Retail Stores'); setc('CF-0003','Prior Years Donated','');
  ['CF-0003','CF-0004'].forEach(id=>{setc(id,'2027 Stage','New');setc(id,'Email Opt Out','');setc(id,'Email Status','');setc(id,'Last Touch Date','');setc(id,'Touch Count',0);});
  vm.runInContext("CF_RULES_CACHE=null",ctx);
  const pv=(seg)=>JSON.stringify(vm.runInContext(`cfQueuePreview(${JSON.stringify(seg)})`,ctx));
  console.log('T queue all', pv({}));
  console.log('T queue no families', pv({excludeCategories:'Family/Individual'}));
  console.log('T queue past donors', pv({priorYears:'any'}));
  setc('CF-0003','2027 Stage','On Hold');
  console.log('T queue skips On Hold', pv({}));
  setc('CF-0003','2027 Stage','New');
  console.log('T preview wrote nothing', cell('CF-0003','2027 Stage'), cell('CF-0004','2027 Stage'));

  // 6. Volunteer intake: new contact, update of existing, a yes.
  const intake=(o)=>vm.runInContext(`cfProcessIntake(${JSON.stringify(Object.assign({volunteer:'Jordan',company:'',first:'',last:'',email:'',phone:'',outcome:'Just suggesting them (no contact yet)',giving:'',offered:'',notes:'',source:'Form'},o))})`,ctx);
  console.log('T intake new', intake({company:'Omega Cafe',first:'Ola',email:'ola@omega.com',giving:'Item or experience'}));
  const om=crm.d.find(r=>r[H().indexOf('Company Name')]==='Omega Cafe');
  console.log('T intake row', om[H().indexOf('Contact_ID')], '|', om[H().indexOf('Goal')], '|', om[H().indexOf('2027 Stage')], '|', om[H().indexOf('Prospect Source')], '| date', !!om[H().indexOf('Date Added')], '| optout', om[H().indexOf('Email Opt Out')]);
  console.log('T intake same email', intake({company:'Omega Coffee LLC',email:'OLA@omega.com',outcome:'I reached out or talked with them',phone:'555-1212'}));
  console.log('T intake updated', om[H().indexOf('2027 Stage')], '| phone', om[H().indexOf('Phone')], '| channel', om[H().indexOf('Last Touch Channel')]);
  console.log('T intake bad email', intake({company:'X',email:'not-an-email'}));
  const syncBefore=ss.getSheetByName('4_OneCause_Sync').d.length; {const S=ss.getSheetByName('4_OneCause_Sync');S.d.forEach(r=>{if(r[0]==='CF-0005')r[0]='CF-0999';});}
  console.log('T intake yes', intake({company:'Omega Cafe',outcome:'They said yes',offered:'Brunch for 4'}));
  const sy=ss.getSheetByName('4_OneCause_Sync');
  console.log('T intake yes stage', om[H().indexOf('2027 Stage')], '| sync rows', syncBefore, '->', sy.d.length);
  console.log('T intake yes twice', intake({company:'Omega Cafe',outcome:'They said yes'}), '| sync rows', sy.d.length);
  console.log('T intake hold', intake({company:'Hold Co',outcome:'Not now (put on hold)'}), '|', crm.d.find(r=>r[H().indexOf('Company Name')]==='Hold Co')[H().indexOf('2027 Stage')]);

  // 7. Committed by hand → gift row.
  const tid='CF-0003'; setc(tid,'2027 Stage','Committed');
  const rn=crm.d.findIndex(r=>r[0]===tid)+1;
  ctx.__ce={range:crm.getRange(rn,H().indexOf('2027 Stage')+1),oldValue:'In Conversation'};
  const before=sy.d.length; vm.runInContext('onCrmEdit(__ce)',ctx);
  console.log('T manual commit sync rows', before, '->', sy.d.length);

  const L=ss.getSheetByName('5_Agent_Log'); L.d.slice(0,40).filter(r=>/INTAKE|CRMEDIT|JOURNEYS|CONTACTS|NAMEREVIEW/.test(String(r[1]))).slice(0,12).forEach(r=>console.log('T log',r[5],String(r[9]).slice(0,120)));
}
// OneCause: email filled from OneCause when the sheet has none; unmatched gifts flagged; manual link.
{
  const crm=ss.getSheetByName('1_Master_CRM'); const H=crm.d[1];
  api['item-donations'].push({item_ID:'item:i9',item_name:'Hold Co basket',item_status:'Pending',value:80,auction_allocations:'[]',donor_email:'owner@holdco.com',donor_company_name:'Hold Co'});
  calls.length=0; vm.runInContext('cfResetHeaderRowCache(); syncWithOneCause()',ctx);
  const hc=crm.d.find(r=>r[H.indexOf('Company Name')]==='Hold Co');
  console.log('T oc email backfill', hc[H.indexOf('Primary Email')], '| stage', hc[H.indexOf('2027 Stage')]);
  const L=ss.getSheetByName('5_Agent_Log');
  console.log('T oc no match', String((L.d.find(r=>r[5]==='NO_CRM_MATCH')||[])[9]).slice(0,140));
  // Link the walk-in gift by typing a Contact_ID into its tracker row, then sync again.
  const S=ss.getSheetByName('4_OneCause_Sync'); const sh=S.d.find(r=>r.includes('OneCause_Item_ID'));
  const walk=S.d.find(r=>JSON.stringify(r).indexOf('Walk-in gift')!==-1);
  const wid=vm.runInContext(`cfProcessIntake({volunteer:'Taylor',company:'Walkin Studio',first:'',last:'',email:'',phone:'',outcome:'I reached out or talked with them',giving:'',offered:'',notes:'',source:'Form'})`,ctx).match(/CF-\d+/)[0];
  walk[sh.indexOf('Contact_ID')]=wid;
  vm.runInContext('syncWithOneCause()',ctx);
  const wr=crm.d.find(r=>r[H.indexOf('Contact_ID')]===wid);
  console.log('T oc linked', wid, wr[H.indexOf('Primary Email')], '| stage', wr[H.indexOf('2027 Stage')]);
}
// Name review layout: rename + reorder (Apply sheet updates).
{
  Sheet.prototype.moveColumns=function(range,dest){const from=range.c-1,to=dest-1;this.d.forEach(r=>{while(r.length<this.cols)r.push('');const v=r.splice(from,1)[0];r.splice(to>from?to-1:to,0,v);});};
  Sheet.prototype.showColumns=function(){};
  Sheet.prototype.deleteColumn=function(c){this.d.forEach(r=>{if(r.length>=c)r.splice(c-1,1);});}; Sheet.prototype.getColumnGroup=function(){return null;};
  Range.prototype.shiftColumnGroupDepth=function(){return this;};
  const cf=ctx.SpreadsheetApp.newConditionalFormatRule; ctx.SpreadsheetApp.newConditionalFormatRule=()=>{const b=cf();['whenTextEqualTo','whenTextStartsWith','setFontColor','setBackground','setRanges'].forEach(m=>{if(!b[m])b[m]=()=>b;});return b;};
  vm.runInContext('cfResetHeaderRowCache(); cfEnsureNameReviewHelp()',ctx);
  const NR=ss.getSheetByName('2_Name_Review');
  console.log('T review layout', JSON.stringify(NR.d[1].filter(Boolean)));
  console.log('T review row kept', JSON.stringify(NR.d[2].slice(0,8)));
}
// Option B: OneCause import file.
{
  const alerts=[]; ctx.SpreadsheetApp.getUi=()=>({alert:(...a)=>{alerts.push(a.slice(0,2).join(' | '));return 'YES';},ButtonSet:{OK:1,YES_NO:2},Button:{YES:'YES'}});
  Sheet.prototype.autoResizeColumns=function(){};
  const S=ss.getSheetByName('4_OneCause_Sync'); const sh=S.d.find(r=>r.includes('Sync_Status')); const si=sh.indexOf('Sync_Status');
  S.d.forEach(r=>{if(r!==sh && r[0]==='CF-0002') r[si]='Ready for CSV Export';});
  vm.runInContext('menuBuildOneCauseImport()',ctx);
  const X=ss.getSheetByName('OneCause_Import');
  console.log('T export head', JSON.stringify(X.d[0]));
  console.log('T export rows', JSON.stringify(X.d.slice(1)));
  vm.runInContext('menuMarkOneCauseUploaded()',ctx);
  console.log('T export marked', JSON.stringify(S.d.filter(r=>r[0]==='CF-0002').map(r=>r[si])), '|', alerts.length);
}
{const pv=(seg)=>JSON.stringify(vm.runInContext(`cfQueuePreview(${JSON.stringify(seg)})`,ctx).queued);
 console.log('T cat include', pv({categories:'Retail Stores'}), pv({categories:'(no category)'}), pv({}));}
// Dec 15: Email Opt Out merged into Email Status; address checks in bulk and for everyone.
{
  ctx.CacheService={getScriptCache:()=>null};
  const realFetch=ctx.UrlFetchApp.fetch;
  ctx.UrlFetchApp.fetch=(url,o)=>{ if(String(url).indexOf('dns.google')!==-1){const bad=/deadomain/.test(url);return {getResponseCode:()=>200,getContentText:()=>JSON.stringify(bad?{Status:3}:{Status:0,Answer:[{type:15}]})};} return realFetch(url,o); };
  Sheet.prototype.deleteColumn=Sheet.prototype.deleteColumn||function(c){this.d.forEach(r=>{if(r.length>=c)r.splice(c-1,1);});};
  const crm=ss.getSheetByName('1_Master_CRM'); const H=()=>crm.d[1];
  const setc=(id,h,v)=>{const r=crm.d.find(x=>x[0]===id||x[H().indexOf('Contact_ID')]===id);while(r.length<H().length)r.push('');r[H().indexOf(h)]=v;};
  const get=(id,h)=>{const r=crm.d.find(x=>x[H().indexOf('Contact_ID')]===id);return r[H().indexOf(h)];};
  setc('CF-0002','Email Opt Out',true); setc('CF-0002','Email Status','');
  vm.runInContext('cfResetHeaderRowCache()',ctx);
  console.log('T merge', vm.runInContext('cfMergeOptOutIntoStatus()',ctx));
  console.log('T merge result', H().indexOf('Email Opt Out'), '| CF-0002 status', get('CF-0002','Email Status'));
  console.log('T hard stop', vm.runInContext("(function(){cfResetHeaderRowCache();const t=new CfTable('1_Master_CRM');const r=t.rows().filter(x=>x.str('Contact_ID')==='CF-0002')[0];return cfIsHardStopped(r);})()",ctx));
  // Person clears Bounced → STATUS_OVERRIDE flagged.
  setc('CF-0001','Email Status','');
  const rn=crm.d.findIndex(r=>r[H().indexOf('Contact_ID')]==='CF-0001')+1;
  ctx.__se={range:crm.getRange(rn,H().indexOf('Email Status')+1),oldValue:'Bounced'};
  vm.runInContext('onCrmEdit(__se)',ctx);
  const L=ss.getSheetByName('5_Agent_Log'); const ov=L.d.find(r=>r[5]==='STATUS_OVERRIDE');
  console.log('T override', ov?String(ov[9]).slice(0,110):'none', '| review', ov&&ov[10]);
  // Bulk check marks a dead domain Invalid.
  {const R=ss.getSheetByName('6_Rules_Config');R.d.forEach(r=>{if(r[0]==='DRAFT_TEST_ONLY_PREFIX'||r[1]==='DRAFT_TEST_ONLY_PREFIX'){r[r.indexOf('DRAFT_TEST_ONLY_PREFIX')+1]='';}});vm.runInContext('CF_RULES_CACHE=null',ctx);}
  setc('CF-0001','Primary Email','x@deadomain.zz');
  console.log('T bulk check', vm.runInContext("(function(){const t=new CfTable('1_Master_CRM');const r=t.rows().filter(x=>x.str('Contact_ID')==='CF-0001')[0];const tpl={touch:'ALL',id:'Recap'};return cfBatchBlock(r,tpl,cfRules(),cfReadBatchLog(),new Date());})()",ctx), '|', get('CF-0001','Email Status'));
  // Check all.
  setc('CF-0001','Email Status',''); setc('CF-0006','Primary Email','y@deadomain.zz');
  ctx.SpreadsheetApp.getUi=()=>({alert:(...a)=>console.log('T check all alert', String(a[1]).slice(0,90)),ButtonSet:{OK:1}});
  vm.runInContext('menuCheckAllEmails()',ctx);
  console.log('T check all', get('CF-0001','Email Status'), '|', get('CF-0006','Email Status'), '|', get('CF-0005','Email Status')||'(blank)');
}
// Dec 15: "Opted in" never blocks email.
console.log('T opted in', JSON.stringify(vm.runInContext("[cfEmailBlocked('Opted in'),cfEmailBlocked(''),cfEmailBlocked('Bounced'),cfEmailBlocked('Unsubscribed')]",ctx)));
{const crm=ss.getSheetByName('1_Master_CRM'),H=crm.d[1],r=crm.d.find(x=>x[H.indexOf('Contact_ID')]==='CF-0005'); r[H.indexOf('Email Status')]='Opted in'; r[H.indexOf('2027 Stage')]='New';
 console.log('T opted in not stopped', vm.runInContext("(function(){const t=new CfTable('1_Master_CRM');const r=t.rows().filter(x=>x.str('Contact_ID')==='CF-0005')[0];return cfIsHardStopped(r);})()",ctx), '| stage', r[H.indexOf('2027 Stage')]);}
console.log('T new default', vm.runInContext(`cfProcessIntake({volunteer:'Taylor',company:'Brand New Co',first:'',last:'',email:'hi@brandnew.com',phone:'',outcome:'Just suggesting them (no contact yet)',giving:'',offered:'',notes:'',source:'Form'})`,ctx),
  '|', (()=>{const crm=ss.getSheetByName('1_Master_CRM'),H=crm.d[1];const r=crm.d.find(x=>x[H.indexOf('Company Name')]==='Brand New Co');return r[H.indexOf('Email Status')];})());
{const crm=ss.getSheetByName('1_Master_CRM'),H=crm.d[1]; const row=H.map(()=> ''); crm.d.splice(2,0,row); row[H.indexOf('Company Name')]='Typed Co';
 ctx.__ne={range:crm.getRange(3,H.indexOf('Company Name')+1)}; vm.runInContext('cfResetHeaderRowCache(); onCrmEdit(__ne)',ctx);
 console.log('T typed row', row[H.indexOf('Contact_ID')], '|', row[H.indexOf('Email Status')]);}
{const pv=(seg)=>vm.runInContext(`cfQueuePreview(${JSON.stringify(seg)})`,ctx);
 const crm=ss.getSheetByName('1_Master_CRM'),H=crm.d[1]; const old=crm.d.find(x=>x[H.indexOf('Company Name')]==='Brand New Co'); 
 const r1=pv({addedWithinHours:2}); old[H.indexOf('Date Added')]=new Date(Date.now()-5*3600e3); const r2=pv({addedWithinHours:2});
 console.log('T added within', r1.queued, JSON.stringify(r1.sample), '->', r2.queued, JSON.stringify(r2.sample));}
// Dec 15: a new contact with an email already in the sheet merges into the oldest contact.
{const crm=ss.getSheetByName('1_Master_CRM'),H=crm.d[1],c=n=>H.indexOf(n);
 const old=crm.d.find(x=>x[c('Company Name')]==='Brand New Co'); const oldId=old[c('Contact_ID')];
 old[c('2027 Stage')]='Sent (Awaiting Reply)'; old[c('Touch Count')]=1; old[c('AI Latest Summary')]='Old note'; old[c('Goal')]='';
 const row=H.map(()=> ''); crm.d.splice(2,0,row);
 row[c('Company Name')]='Brand New Company'; row[c('Primary Email')]='HI@brandnew.com'; row[c('Goal')]='Sponsorship'; row[c('2027 Stage')]='New'; row[c('Touch Count')]=3; row[c('AI Latest Summary')]='New note';
 const n0=crm.d.length;
 ctx.__me={range:crm.getRange(3,c('Company Name')+1,1,1)}; vm.runInContext('cfResetHeaderRowCache(); onCrmEdit(__me)',ctx);
 const left=crm.d.filter(x=>String(x[c('Primary Email')]).toLowerCase()==='hi@brandnew.com');
 const s=left[0]||[]; const log=ss.getSheetByName('5_Agent_Log').d.filter(x=>x.join('|').indexOf('MERGED')!==-1).length;
 console.log('T merge', n0-crm.d.length, left.length, s[c('Contact_ID')]===oldId, s[c('Company Name')], s[c('Goal')], s[c('2027 Stage')], s[c('Touch Count')], JSON.stringify(s[c('AI Latest Summary')]), 'log', log);}
// Dec 15: drafts on demand + DRAFT_SCHEDULE.
{
  const fmt=ctx.Utilities.formatDate;
  ctx.Utilities.formatDate=(d,tz,p)=>{d=new Date(d);if(p==='H')return String(d.getUTCHours());if(p==='u')return String(((d.getUTCDay()+6)%7)+1);if(p==='yyyy-MM-dd')return d.toISOString().slice(0,10);return fmt(d,tz,p);};
  const slot=(s,h,iso)=>vm.runInContext(`cfDraftScheduleSlot(${JSON.stringify(s)},${h},new Date(${JSON.stringify(iso)}))`,ctx);
  console.log('T sched', JSON.stringify([slot('Off',8,'2026-12-15T09:00:00Z'),slot('Hourly',8,'2026-12-15T09:30:00Z'),slot('Daily',8,'2026-12-15T07:00:00Z'),slot('Daily',8,'2026-12-15T08:05:00Z'),slot('Weekdays',8,'2026-12-19T09:00:00Z'),slot('Weekdays',8,'2026-12-18T09:00:00Z')]));
  // Runner: nothing due with Off; a request runs once.
  vm.runInContext("cfDraftRunner()",ctx);
  console.log('T runner idle', props.CF_DRAFT_REQUEST===undefined||props.CF_DRAFT_REQUEST===null);
  ctx.Session.getEffectiveUser=()=>({getEmail:()=>'owner@x.com'});
  console.log('T request (not inbox)', vm.runInContext('cfRequestDraftsNow()',ctx), '| flag set', !!props.CF_DRAFT_REQUEST);
  ctx.Session.getEffectiveUser=()=>({getEmail:()=>'auction@example.org'});
  ctx.PropertiesService.getScriptProperties=()=>({getProperty:k=>props[k]??null,setProperty:(k,v)=>{props[k]=v},deleteProperty:k=>{delete props[k]}});
  vm.runInContext('cfDraftRunner()',ctx);
  const L=ss.getSheetByName('5_Agent_Log'); console.log('T runner did request', String((L.d.find(r=>r[5]==='DRAFTS_ON_DEMAND')||[])[9]).slice(0,80), '| flag cleared', props.CF_DRAFT_REQUEST===undefined);
  ctx.Utilities.formatDate=fmt;
}
// Dec 15: contacts from OneCause (A donors, B businesses after the baseline).
{
  const L=ss.getSheetByName('6_Agent_Log')||ss.getSheetByName('5_Agent_Log');
  const lines=(a)=>L.d.filter(r=>r[5]===a).map(r=>String(r[9]).slice(0,100));
  console.log('T oc A added', JSON.stringify(lines('CONTACT_FROM_ONECAUSE')));
  console.log('T oc B baseline', JSON.stringify(lines('COMPANY_BASELINE')));
  api['supporters/companies'].push({identity_company_id:'comp:newbiz1',external_company_id:'',company_name:'Fresh Bakery LLC',company_email:'hello@freshbakery.com'});
  api['supporters/companies'].push({identity_company_id:'comp:newbiz2',external_company_id:'',company_name:'Beta Co'});
  vm.runInContext('syncWithOneCause()',ctx);
  console.log('T oc B new', JSON.stringify(lines('CONTACT_FROM_ONECAUSE').filter(x=>/business/.test(x))));
  const crm=ss.getSheetByName('1_Master_CRM'),H=crm.d[1];
  const fb=crm.d.find(r=>r[H.indexOf('Company Name')]==='Fresh Bakery LLC');
  console.log('T oc B owner', fb&&fb[H.indexOf('2027 Legacy Owner')!==-1?H.indexOf('2027 Legacy Owner'):H.indexOf('Owner')]);
  console.log('T oc B row', fb&&[fb[H.indexOf('Contact_ID')],fb[H.indexOf('Primary Email')],fb[H.indexOf('2027 Stage')],fb[H.indexOf('Prospect Source')],fb[H.indexOf('Email Status')]].join(' | '));
  vm.runInContext('syncWithOneCause()',ctx);
  console.log('T oc B no repeat', lines('CONTACT_FROM_ONECAUSE').filter(x=>/Fresh/.test(x)).length);
}
// Dec 15: year-free headers and {{Auction_Year}}.
{
  const crm=ss.getSheetByName('1_Master_CRM'), H=()=>crm.d[1];
  const tpl=ss.getSheetByName('3_Templates_and_Tests'), TH=tpl.d[tpl.d[0][0]==='Template_ID'?0:1];
  const thi=tpl.d.indexOf(TH); const trow=tpl.d.slice(thi+1).find(r=>r[0]); const sj=TH.indexOf('Subject_Template');
  trow[sj]='School Gala 2027 for {{Company_Name}}';
  const res=vm.runInContext('cfResetHeaderRowCache(); cfRemoveYearReferences()',ctx);
  console.log('T year refs', res, '|', H().indexOf('Outreach Stage')!==-1, H().indexOf('Owner')!==-1, H().indexOf('2027 Stage'), '|', trow[sj]);
  console.log('T auction year tag', vm.runInContext("cfFillTemplate('Gala {{Auction_Year}}: {{Owner_Name}}',{'Owner':'Alex Kim'})",ctx));
  // Code still works on the renamed headers: a typed row gets an ID, stage default and merges.
  const row=H().map(()=> ''); crm.d.splice(2,0,row); row[H().indexOf('Company Name')]='After Rename Co'; row[H().indexOf('Primary Email')]='after@rename.com';
  ctx.__ar={range:crm.getRange(3,H().indexOf('Company Name')+1)}; vm.runInContext('cfResetHeaderRowCache(); onCrmEdit(__ar)',ctx);
  console.log('T after rename', row[H().indexOf('Contact_ID')], '|', row[H().indexOf('Email Status')], '| stage', row[H().indexOf('Outreach Stage')]||'(blank)');
  const pv=vm.runInContext("cfQueuePreview({addedWithinHours:1})",ctx);
  console.log('T queue after rename', pv.queued, JSON.stringify(pv.sample).slice(0,120));
}
// Dec 15: Contact History (records only, no AI).
{
  const crm=ss.getSheetByName('1_Master_CRM'), H=()=>crm.d[1];
  const target=crm.d.find(r=>r[H().indexOf('Company Name')]==='After Rename Co'); const tid=target[H().indexOf('Contact_ID')];
  if(H().indexOf('Historic Notes Summary')===-1){H().push('Historic Notes Summary');}
  target[H().indexOf('Historic Notes Summary')]='2026: Donated $500 gift card | 2025: Declined';
  target[H().indexOf('Last Touch Date')]=new Date('2027-01-05T15:00:00Z'); target[H().indexOf('Last Touch Channel')]='Phone';
  const L=ss.getSheetByName('5_Agent_Log'); const D=L.d[0][0]==='Timestamp'?1:2;
  const lg=(iso,act,details,ns)=>L.d.splice(D,0,[new Date(iso),'T',tid,'After Rename Co','',act,'',ns||'','',details,'No']);
  lg('2027-01-10T15:00:00Z','TOUCH_SENT','Touch 1 sent');
  lg('2027-01-20T15:00:00Z','TOUCH_SENT','Touch 2 sent');
  lg('2027-01-22T15:00:00Z','COMMITTED','Offered a cake class for 8 | thread x','Committed');
  lg('2027-03-10T15:00:00Z','STAGE','Found in OneCause','In OneCause');
  const G=ss.getSheetByName('4_OneCause_Sync'), GH=G.d.find(r=>r[0]==='Contact_ID'); const gr=GH.map(()=> '');
  const gs=(h,v)=>{let i=GH.indexOf(h); if(i===-1){GH.push(h); i=GH.length-1;} gr[i]=v;};
  gs('Contact_ID',tid); gs('Item_or_Sponsor_Title','Cake class for 8'); gs('Date_Confirmed',new Date('2027-01-22T15:00:00Z')); gs('Gift_Stage','Sold'); gs('Amount_Raised',310);
  G.d.splice(G.d.indexOf(GH)+1,0,gr);
  const n=vm.runInContext('cfResetHeaderRowCache(); cfUpdateContactHistory()',ctx);
  const row=crm.d.find(r=>r[H().indexOf('Contact_ID')]===tid);
  console.log('T history col', H().indexOf('Contact History'), 'after', H().indexOf('Historic Notes Summary'), '| updated', n);
  console.log('T history\n'+row[H().indexOf('Contact History')]);
}
// Dec 15: Prospect Source cleanup + dropdown that allows free text.
{
  const crm=ss.getSheetByName('1_Master_CRM'), H=()=>crm.d[1];
  if(H().indexOf('Prospect Source')===-1) H().push('Prospect Source');
  const ps=H().indexOf('Prospect Source'), idc=H().indexOf('Contact_ID');
  const real=crm.d.filter((r,i)=>i>1&&/^CF-/.test(r[idc]||''));
  const vals=['2024-26 Historic Donor','2024-26 Historic Prospect','New Prospect (https://shop.example/contact)','Volunteer: Jordan','OneCause (business)','Alumni ','ChatGPT','Neighborhood walk'];
  vals.forEach((v,i)=>{ if(real[i]) real[i][ps]=v; });
  const res=vm.runInContext('cfResetHeaderRowCache(); cfNormalizeProspectSources()',ctx);
  console.log('T sources', res);
  console.log('T sources after', JSON.stringify(real.slice(0,vals.length).map(r=>r[ps])));
  console.log('T sources again', vm.runInContext('cfNormalizeProspectSources()',ctx));
  console.log('T source dropdown', vm.runInContext('cfEnsureProspectSourceDropdown()',ctx));
}
{const crm=ss.getSheetByName('1_Master_CRM'); console.log('T source notes', JSON.stringify(Object.values(crm.notes||{}).filter(Boolean)));}
// Dec 15: AI Latest Summary + Historic Notes Summary consolidated into Contact History.
{
  const crm=ss.getSheetByName('1_Master_CRM'), H=()=>crm.d[1];
  const t=crm.d.find(r=>r[H().indexOf('Company Name')]==='After Rename Co'); const tid=t[H().indexOf('Contact_ID')];
  if(H().indexOf('AI Latest Summary')!==-1) t[H().indexOf('AI Latest Summary')]='[2027-01-22] COMMITTED: Offered a cake class for 8';
  const before=H().length;
  const res=vm.runInContext('cfResetHeaderRowCache(); cfConsolidateNoteColumns()',ctx);
  const row=crm.d.find(r=>r[H().indexOf('Contact_ID')]===tid);
  console.log('T consolidate', res, '| cols', before, '->', H().length, '| old gone', H().indexOf('AI Latest Summary'), H().indexOf('Historic Notes Summary'), '| backup rows', (ss.getSheetByName('Notes_Backup')||{d:[]}).d.length);
  console.log('T consolidated history\n'+row[H().indexOf('Contact History')]);
  vm.runInContext('cfUpdateContactHistory()',ctx);
  console.log('T history stable', row[H().indexOf('Contact History')].split('\n').length, /2026: Donated \$500/.test(row[H().indexOf('Contact History')]));
  console.log('T donation from history', JSON.stringify(vm.runInContext("cfLastDonation('2027: Gift: Cake (Sold, raised $310).\\n2026: Donated $500 gift card.')",ctx)));
  console.log('T again', vm.runInContext('cfConsolidateNoteColumns()',ctx));
}
// Dec 15: OneCause direction in the log and Contact History.
{
  const L=ss.getSheetByName('5_Agent_Log'); const acts=L.d.map(r=>r[5]);
  console.log('T direction log', ['MATCHED','EMAIL_FROM_ONECAUSE','CONTACT_FROM_ONECAUSE','FROM_ONECAUSE','SENT_TO_ONECAUSE'].map(a=>a+':'+acts.filter(x=>x===a).length).join(' '),
    '| contact ids on CONTACT_FROM_ONECAUSE', L.d.filter(r=>r[5]==='CONTACT_FROM_ONECAUSE').map(r=>r[2]||'(none)').join(','));
  vm.runInContext('cfUpdateContactHistory()',ctx);
  const crm=ss.getSheetByName('1_Master_CRM'), H=crm.d[1], hc=H.indexOf('Contact History');
  crm.d.filter(r=>/OneCause/.test(String(r[hc]||''))).slice(0,3).forEach(r=>console.log('T direction history', String(r[hc]).split('\n')[0].slice(0,260)));
}
// Dec 15: templates doc parser, checks and import plan.
{
  const blocks=[
    {kind:'heading',level:2,text:'Standard sign-off'},
    {kind:'para',text:'Every ask and follow-up ends with this sign-off. It\'s listed once here.'},
    {kind:'para',text:'--\nWith gratitude,\nThe School Auction Team'},
    {kind:'heading',level:2,text:'Blank template (copy this)'},
    {kind:'heading',level:3,text:'<Ask> - <Segment> [Var A] (Email #1)'},
    {kind:'table',rows:[['Status','Goal_Type','Variant','Touch_Number','Class','Trigger','Delivery'],['Draft','Item Donation','A','1','Personal','Queued','Draft']],ref:0},
    {kind:'heading',level:4,text:'Item Ask - Doc Test [Var A] (Email #1)'},
    {kind:'table',rows:[['Status','Goal_Type','Variant','Touch_Number','Class','Trigger','Delivery'],['Approved','Item Donation','A','1','Personal','Queued','Draft']],ref:1},
    {kind:'para',text:'Subject: {{Company_Name}} and the school {{Auction_Year}} auction'},
    {kind:'para',text:'Body:'},
    {kind:'para',text:'Dear {{First_Name}},'},
    {kind:'para',text:'Would {{Company_Name}} donate again?'},
    {kind:'para',text:'+ standard sign-off'},
    {kind:'heading',level:4,text:'Item Ask - Typo [Var B] (Email #1)'},
    {kind:'table',rows:[['Status','Goal_Type','Variant','Touch_Number','Class','Trigger','Delivery'],['Approved','Item Donation','B','1','Personal','Queued','Draft']],ref:2},
    {kind:'para',text:'Subject: Hi {{Frist_Name}} for 2027'},
    {kind:'para',text:'Body:'},
    {kind:'para',text:'Dear {First_Name},'},
    {kind:'heading',level:4,text:'Example only'},
    {kind:'table',rows:[['Status','Goal_Type','Variant','Touch_Number','Class','Trigger','Delivery'],['Example','Item Donation','A','2','Nurture','No reply','Draft']],ref:3},
    {kind:'para',text:'Subject: x'},
  ];
  ctx.__tb=blocks;
  const parsed=vm.runInContext('cfParseTemplateDoc(__tb)',ctx);
  console.log('T tdoc parsed', parsed.length, JSON.stringify(parsed[1]&&{id:parsed[1].id,subject:parsed[1].subject,body:parsed[1].body}));
  const plan=vm.runInContext("(function(){const k=cfKnownMergeTags(new CfTable('1_Master_CRM').headers);return cfPlanTemplateImport(cfParseTemplateDoc(__tb),k);})()",ctx);
  console.log('T tdoc plan new', plan.create.map(t=>t.id).join('|'), '| skipped', plan.skipped.length, '| problems', JSON.stringify(plan.problems.map(x=>x.problems)));
  const n=vm.runInContext("(function(){const k=cfKnownMergeTags(new CfTable('1_Master_CRM').headers);return cfApplyTemplateImport(cfPlanTemplateImport(cfParseTemplateDoc(__tb),k));})()",ctx);
  const again=vm.runInContext("(function(){const k=cfKnownMergeTags(new CfTable('1_Master_CRM').headers);const p=cfPlanTemplateImport(cfParseTemplateDoc(__tb),k);return [p.create.length,p.update.length,p.same.length];})()",ctx);
  console.log('T tdoc applied', n, '| rerun new/updated/same', JSON.stringify(again));
}
// Dec 15: UTM tags, tracked links, clicks, engagement scores.
Sheet.prototype.clearContents=Sheet.prototype.clearContents||function(){this.d=[];return this;};
{
  Range.prototype.createTextFinder=function(t){const sh=this.sh,r0=this.r,c0=this.c,nr=this.nr;return {matchEntireCell(){return this;},findNext(){for(let i=0;i<nr;i++){if(String(sh.cell(r0+i,c0))===t)return {getRow:()=>r0+i};}return null;}};};
  const rules=ss.getSheetByName('6_Rules_Config');
  const setRule=(k,v)=>{const r=rules.d.find(x=>x[0]===k); if(r) r[1]=v; else rules.d.push([k,v]);};
  setRule('TRACK_CLICKS','TRUE'); setRule('UTM_TAGS','TRUE');
  vm.runInContext("CF_RULES_CACHE=null",ctx);
  ctx.PropertiesService.getScriptProperties().setProperty('UNSUB_URL','https://script.google.com/macros/s/APP/exec');
  const body='Give here: https://my.onecause.com/donate/abc?x=1. Or reply. Unsub: https://script.google.com/macros/s/APP/exec?c=CF-0001&t=zz';
  const prev=vm.runInContext(`cfPrepareLinks(${JSON.stringify(body)},'CF-0001','Item Ask - Past Donor [Var A] (Email #1)',false)`,ctx);
  console.log('T utm preview', prev);
  const out=vm.runInContext(`cfPrepareLinks(${JSON.stringify(body)},'CF-0001','Item Ask - Past Donor [Var A] (Email #1)',true)`,ctx);
  const reg=ss.getSheetByName('Link_Registry'); const tok=(out.match(/\?k=([A-Za-z0-9]+)/)||[])[1];
  console.log('T tracked', out.replace(/k=[A-Za-z0-9]+/,'k=TOKEN'), '| registry rows', reg.d.length-1, '| url', reg.d[1][4]);
  console.log('T click', vm.runInContext(`cfRecordClick(${JSON.stringify(tok)})`,ctx), vm.runInContext(`cfRecordClick(${JSON.stringify(tok)})`,ctx), '| clicks', reg.d[1][5], '| bad token', vm.runInContext("cfRecordClick('nope')",ctx));
  const L=ss.getSheetByName('5_Agent_Log'); console.log('T clicked logged', L.d.filter(r=>r[5]==='CLICKED').length);
  console.log('T campaign', JSON.stringify(vm.runInContext("cfCreateCampaign({url:'https://e.onecause.com/cf?x=1',source:'Instagram',medium:'Social',audience:'Families',stage:'Auction week',goal:'Bid or buy',name:'Auction week stories',content:'Story A'})",ctx)), '| rows', JSON.stringify(ss.getSheetByName('Campaigns').d.map(r=>[r[0],r[3],r[15]])));
  try{vm.runInContext("cfCreateCampaign({url:'not a link',source:'Instagram',medium:'Social',name:'x'})",ctx);}catch(e){console.log('T campaign bad url', e.message);}
  setRule('TRACK_CLICKS','FALSE'); vm.runInContext("CF_RULES_CACHE=null",ctx);
  console.log('T tracking off', vm.runInContext(`cfPrepareLinks('See https://example.org/auction','CF-0001','Wave',true)`,ctx));
  // Engagement
  const n=vm.runInContext('cfResetHeaderRowCache(); cfUpdateEngagement()',ctx);
  const crm=ss.getSheetByName('1_Master_CRM'), H=crm.d[1];
  const E=ss.getSheetByName('9_Engagement');
  console.log('T engagement', n, '| events', E.d.length-2, '| kinds', JSON.stringify([...new Set(E.d.slice(2).map(r=>r[3]))]));
  const sc=H.indexOf('Engagement Score'), le=H.indexOf('Last Engaged'), id=H.indexOf('Contact_ID'), es=H.indexOf('Email Status');
  crm.d.slice(2).filter(r=>r[id]&&r[sc]!=='').slice(0,6).forEach(r=>console.log('T score', r[id], r[sc], r[es]||'', r[le] instanceof Date ? 'last '+r[le].toISOString().slice(0,10) : ''));
  setRule('SCORE_CLICK','50'); vm.runInContext("CF_RULES_CACHE=null",ctx); vm.runInContext('cfUpdateEngagement()',ctx);
  console.log('T rescore', crm.d.find(r=>r[id]==='CF-0001')[sc], '|', L.d.find(r=>r[5]==='ENGAGEMENT_SCORED')[9]);
}
{const crm=ss.getSheetByName('1_Master_CRM'),H=crm.d[1],r=crm.d.find(x=>x[H.indexOf('Contact_ID')]==='CF-0001');
 console.log('T 0001 status', r[H.indexOf('Email Status')]||'(blank)', '| score', r[H.indexOf('Engagement Score')]);
 r[H.indexOf('Email Status')]='Opted in'; vm.runInContext('cfUpdateEngagement()',ctx);
 const L=ss.getSheetByName('5_Agent_Log');
 console.log('T 0001 reachable score', r[H.indexOf('Engagement Score')], '|', L.d.find(x=>x[5]==='ENGAGEMENT_SCORED')[9]);}

// Dec 15: campaign IDs on email links and results per campaign.
{
  const C=ss.getSheetByName('Campaigns'); const L=ss.getSheetByName('Link_Registry');
  console.log('T campaign lists', JSON.stringify(vm.runInContext("Object.keys(cfCampaignLists()).map(k=>k+':'+cfCampaignLists()[k].length)",ctx)));
  const reg=L.d.length;
  const rules=ss.getSheetByName('6_Rules_Config'); const r=rules.d.find(x=>x[0]==='TRACK_CLICKS'); r[1]='TRUE'; vm.runInContext("CF_RULES_CACHE=null",ctx);
  const a=vm.runInContext("cfPrepareLinks('Give: https://my.onecause.com/give','CF-0001','Item Ask - Doc Test [Var A] (Email #1)',true,false)",ctx);
  const b=vm.runInContext("cfPrepareLinks('Give: https://my.onecause.com/give','CF-0002','Item Ask - Doc Test [Var A] (Email #1)',true,false)",ctx);
  const c=vm.runInContext("cfPrepareLinks('Give: https://my.onecause.com/give','CF-0002','Item Ask - Doc Test [Var A] (Email #1)',true,true)",ctx);
  const rows=L.d.slice(reg); console.log('T email campaigns', rows.map(x=>x[3]).join(','), '| url', rows[0][4]);
  console.log('T template campaign rows', JSON.stringify(C.d.filter(x=>/^Template/.test(x[15])).map(x=>[x[0],x[6],x[8],x[9]])));
  const tok=(a.match(/k=([A-Za-z0-9]+)/)||[])[1]; vm.runInContext(`cfRecordClick('${tok}')`,ctx);
  vm.runInContext('cfUpdateEngagement()',ctx);
  console.log('T campaign results', JSON.stringify(C.d.slice(1).map(x=>[x[0],x[16],x[17]])));
  r[1]='FALSE'; vm.runInContext("CF_RULES_CACHE=null",ctx);
}
// Dec 15: audiences as saved CRM filters, PII guard, bulk send campaign.
{
  const pii=(t)=>vm.runInContext(`cfPiiProblem(${JSON.stringify(t)})`,ctx)||'ok';
  console.log('T pii', [pii('https://my.onecause.com/items/1234567890?x=1'), pii('https://x.org/?email=jane%40doe.com'), pii('https://x.org/?c=CF-0832'), pii('https://x.org/?p=212-555-1234'), pii('story-a'), pii('jane@doe.com'), pii('https://e.onecause.com/vevt:00000000-0000-4000-8000-000000000001/items/donate')].join(' | '));
  try{vm.runInContext("cfCreateCampaign({url:'https://x.org/?email=jane@doe.com',source:'Instagram',medium:'Social',name:'x'})",ctx);}catch(e){console.log('T pii blocked', e.message.slice(0,60));}
  console.log('T pii link no utm', vm.runInContext("cfPrepareLinks('See https://my.onecause.com/give?who=jane@doe.com','CF-0001','X',false)",ctx));
  const crm=ss.getSheetByName('1_Master_CRM'),H=crm.d[1];
  const rows="new CfTable('1_Master_CRM').rows().filter(r=>r.str('Contact_ID'))";
  const cnt=(expr)=>vm.runInContext(`${rows}.filter(r=>cfAudienceMatches(r,${JSON.stringify(expr)})).length`,ctx);
  console.log('T audience', 'all', cnt(''), '| past donors', cnt('Prior Years Donated: any'), '| never gave', cnt('Prior Years Donated: none'), '| not family', cnt('Category: not Family/Individual'), '| score>=60', cnt('Engagement Score: >=60'), '| sponsor', cnt('Goal: Sponsorship, Both'));
  console.log('T audience count (form)', vm.runInContext("cfCampaignAudienceCount({audience:'Past donors',stage:'Ask'})",ctx), vm.runInContext("cfCampaignAudienceCount({audience:'High propensity'})",ctx));
  console.log('T segment audience', vm.runInContext("cfQueuePreview({audience:'Past donors'}).queued",ctx), 'vs any', vm.runInContext("cfQueuePreview({}).queued",ctx));
}
{const C=ss.getSheetByName('Campaigns'),H=C.d[0];console.log('T batch campaigns', JSON.stringify(C.d.filter(r=>/^Batch/.test(r[H.indexOf('Origin')])).map(r=>[r[0],r[H.indexOf('Medium')],r[H.indexOf('Origin')]])));
 const B=ss.sheets.find(s=>/Send_Batches$/.test(s.name)); const BH=B.d.find(r=>r.indexOf('Batch_ID')!==-1)||[]; console.log('T batch cols', BH.indexOf('Audience')!==-1, BH.indexOf('Campaign_ID')!==-1);}
// Dec 16: template IDs (em1-/emb-), Name column, CRM label "Name (ID)", doc headings
{
  const res = vm.runInContext("cfAssignTemplateIds()", ctx);
  console.log('T tpl ids', res);
  const T = ss.getSheetByName('3_Templates_and_Tests'); const hr = T.d.findIndex(r => r.indexOf('Template_ID') !== -1); const H = T.d[hr];
  const rows = T.d.slice(hr + 1).filter(r => r[0]);
  console.log('T tpl rows', JSON.stringify(rows.map(r => [r[H.indexOf('Template_ID')], r[H.indexOf('Name')]]).slice(0, 4)), H.indexOf('Created') !== -1, H.indexOf('Last_Changed') !== -1);
  const bad = rows.filter(r => !/^em[1b]-\d{3}$/.test(r[H.indexOf('Template_ID')]));
  if (bad.length) { console.log('FAIL tpl id format', bad.length); process.exitCode = 1; }
  console.log('T tpl again', vm.runInContext("cfAssignTemplateIds()", ctx));
  const first = rows.find(r => r[H.indexOf('Name')]);
  const label = vm.runInContext(`cfTemplateLabel({id:${JSON.stringify(first[H.indexOf('Template_ID')])},name:${JSON.stringify(first[H.indexOf('Name')])}})`, ctx);
  const found = vm.runInContext(`(cfFindTemplate(cfLoadTemplates(), ${JSON.stringify(label)})||{}).id`, ctx);
  const byName = vm.runInContext(`(cfFindTemplate(cfLoadTemplates(), ${JSON.stringify(String(first[H.indexOf('Name')]).toUpperCase())})||{}).id`, ctx);
  console.log('T tpl find', label, '→', found, '| by name →', byName);
  if (found !== first[H.indexOf('Template_ID')] || byName !== found) { console.log('FAIL tpl find'); process.exitCode = 1; }
  console.log('T tpl next', vm.runInContext("cfNextTemplateId('emb',['emb-001','em1-007','EMB-004'])", ctx), vm.runInContext("cfTemplatePrefix('Broadcast','')+cfTemplatePrefix('','Manual batch')+cfTemplatePrefix('Lifecycle','Stage')", ctx));
  const parsed = vm.runInContext(`cfParseTemplateDoc([{kind:'heading',level:2,text:'em1-004 · Past donor ask',ref:0},{kind:'table',ref:0,rows:[['Status','Goal_Type'],['Draft','Item']]},{kind:'heading',level:2,text:'New one',ref:1},{kind:'table',ref:1,rows:[['Status','Goal_Type'],['Draft','Item']]}]).map(t=>t.id+'|'+t.name)`, ctx);
  console.log('T doc headings', JSON.stringify(parsed));
}
// Dec 16: segment (audience) picking; follow-ups never reuse the first ask
{
  const res = vm.runInContext(`(function(){
    const mk=(id,seg,v,touch)=>({id,name:id,segment:seg,ask:'Item Donation',variant:v,touch,subject:'s',body:'b',cls:'',trigger:'',delivery:'Draft'});
    const list=[mk('em1-001','New supporters','ALL','1'),mk('em1-002','Past donors','ALL','1'),mk('em1-003','','ALL','2')];
    const crm=new CfTable('1_Master_CRM'); const rows=crm.rows();
    const C=AUCTION_CFG.COL;
    const past=rows.find(r=>r.str(C.PRIOR_YEARS||'Prior Years Donated')); const fresh=rows.find(r=>!r.str(C.PRIOR_YEARS||'Prior Years Donated'));
    return [past&&cfPickTemplate(list,'Item Donation','A',1,past).id, fresh&&cfPickTemplate(list,'Item Donation','B',1,fresh).id, cfPickTemplate(list,'Item Donation','A',2,fresh).id, String(cfPickTemplate(list,'Item Donation','A',3,fresh))];
  })()`, ctx);
  console.log('T segment pick', JSON.stringify(res));
  if (res[0] !== 'em1-002' || res[1] !== 'em1-001' || res[2] !== 'em1-003' || res[3] !== 'undefined') { console.log('FAIL segment pick'); process.exitCode = 1; }
  const tabs = vm.runInContext(`cfParseTemplateDoc([{kind:'heading',level:2,text:'Standard sign-off'},{kind:'para',text:'Warmly,\\nTeam'},{kind:'heading',level:9,text:''},{kind:'heading',level:2,text:'em1-001 · A'},{kind:'table',ref:0,rows:[['Status','Goal_Type'],['Live','Item Donation']]},{kind:'para',text:'Body:'},{kind:'para',text:'Hi'},{kind:'para',text:'+ standard sign-off'},{kind:'heading',level:9,text:''},{kind:'para',text:'stray'}]).map(t=>t.id+'|'+JSON.stringify(t.body))`, ctx);
  console.log('T doc tabs', JSON.stringify(tabs));
}

// Dec 17: Item Name column, filled from OneCause item_name
{
  const r = vm.runInContext(`(function(){
    const added = cfEnsureItemNameColumn();
    const again = cfEnsureItemNameColumn();
    const crm = new CfTable(AUCTION_CFG.SHEETS.CRM); const rows = crm.rows();
    const a = rows[0], b = rows[1];
    b.set('Item Name', 'Typed by a volunteer');
    const g = (t, row, kind) => ({kind: kind||'item', id: t, title: t, status:'', value:0, raised:0, paid:false, lots:[], supporterId:'', contactId: row.str(AUCTION_CFG.COL.CONTACT_ID), email:'', company:''});
    const by = {}; by[a.str(AUCTION_CFG.COL.CONTACT_ID)] = a; by[b.str(AUCTION_CFG.COL.CONTACT_ID)] = b;
    const gifts = [g('Cake class for 8', a), g('Gift card $100', a), g('Cake class for 8', a), g('Gold sponsor', a, 'sponsorship'), g('Pottery lesson', b)];
    const n = cfSyncItemNames(gifts, (x) => by[x.contactId]);
    const n2 = cfSyncItemNames(gifts, (x) => by[x.contactId]);
    const hi = crm.headers.indexOf('Item Name'), li = crm.headers.indexOf('Lot URL');
    return [added, again, n, n2, a.str('Item Name'), b.str('Item Name'), li < 0 || hi === li - 1];
  })()`, ctx);
  console.log('T item name', JSON.stringify(r));
  if (!(r[0] === true && r[1] === false && r[2] === 2 && r[3] === 0 && r[4] === 'Cake class for 8; Gift card $100' && r[5] === 'Pottery lesson' && r[6])) { console.log('FAIL item name'); process.exitCode = 1; }
}
