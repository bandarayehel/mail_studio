const ZONE = 'Asia/Colombo';
const CAP = 100;
const ACTIVE = ['Scheduled', 'Waiting for quota', 'Processing'];
const store_ = () => PropertiesService.getScriptProperties();
const effective_ = () => String(Session.getEffectiveUser().getEmail() || '').toLowerCase();
const active_ = () => String(Session.getActiveUser().getEmail() || '').toLowerCase();

function setup() {
  return locked_(() => {
    const who = effective_();
    if (!who || who !== active_()) throw Error('Run setup in the Apps Script editor under your own Google account.');
    const p = store_();
    const prior = p.getProperty('OWNER');
    if (prior && prior !== who) throw Error('Only the project owner can initialize this dashboard.');
    if (!p.getProperty('BOOK')) {
      const book = SpreadsheetApp.create('Mail Studio — private queue');
      const page = book.getSheets()[0].setName('Queue');
      page.appendRow(['Job JSON (do not edit)']);
      p.setProperties({ OWNER: who, BOOK: book.getId() });
    }
    if (!trigger_()) ScriptApp.newTrigger('processQueue_').timeBased().everyMinutes(1).create();
    Logger.log('Mail Studio ready. Deploy as Web app: Execute as User accessing the web app; Who has access: Only myself.');
  });
}
function trigger_() {
  return ScriptApp.getProjectTriggers().some(t => t.getHandlerFunction() === 'processQueue_');
}
function owner_() {
  const who = store_().getProperty('OWNER');
  if (!who || effective_() !== who || active_() !== who) throw Error('Owner access required. Run setup and deploy as Only myself.');
  return who;
}
function doGet() {
  try { owner_(); return HtmlService.createHtmlOutputFromFile('Index').setTitle('Mail Studio').addMetaTag('viewport','width=device-width, initial-scale=1'); }
  catch (e) { return HtmlService.createHtmlOutput('Mail Studio is private. Run setup and sign in as the owner.'); }
}
function locked_(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(8000);
  try { return fn(); } finally { lock.releaseLock(); }
}
function sheet_() { return SpreadsheetApp.openById(store_().getProperty('BOOK')).getSheetByName('Queue'); }
function jobs_(s) {
  const n = s.getLastRow() - 1;
  return n > 0 ? s.getRange(2,1,n,1).getValues().map(([v],i) => ({row:i+2,job:JSON.parse(v)})) : [];
}
function save_(s,row,j) { s.getRange(row,1).setValue(JSON.stringify(j)); SpreadsheetApp.flush(); }
function quota_() { return Math.min(CAP, MailApp.getRemainingDailyQuota()); }
function stamp_(value) { return Utilities.formatDate(new Date(value),ZONE,'yyyy-MM-dd HH:mm'); }
function state() {
  const owner = owner_(), jobs = jobs_(sheet_()).map(x => x.job);
  return {owner, quota:quota_(), clock:stamp_(Date.now()), installed:trigger_(),
    pending:jobs.filter(j=>ACTIVE.includes(j.status)).length,
    sent:jobs.reduce((n,j)=>n+j.results.filter(r=>r==='Sent').length,0),
    jobs:jobs.reverse().slice(0,80).map(j=>({id:j.id, subject:j.subject, at:stamp_(j.at), status:j.status,
      size:j.to.length, sent:j.results.filter(r=>r==='Sent').length, issues:j.results.filter(r=>r==='Review').length, test:j.test}))};
}
function localTime_(value) {
  if (!/^\d{4}-\d\d-\d\dT\d\d:\d\d$/.test(value)) throw Error('Choose a valid date and time.');
  const at=Date.parse(value+':00+05:30');
  if (!Number.isFinite(at) || stamp_(at) !== value.replace('T',' ')) throw Error('Invalid Sri Lanka date or time.');
  if (at < Date.now()+30000) throw Error('Choose a time at least one minute ahead.');
  return at;
}
function content_(p) {
  const subject=String(p.subject||'').trim(), body=String(p.body||'').trim();
  if (!subject || !body) throw Error('Fill in both subject and message.');
  if (subject.length>140 || /[\r\n]/.test(subject) || body.length>5000) throw Error('Limit: 140 characters for subject and 5,000 for message.');
  return {subject,body};
}
function recipients_(raw) {
  if (!Array.isArray(raw) || raw.length>CAP) throw Error('Use up to 100 recipients per campaign.');
  const unique=[...new Set(raw.map(x=>String(x).trim().toLowerCase()))];
  if (!unique.length || unique.some(x=>x.length>254 || !/^[a-z0-9.!#$%&'*+/=?^_`{|}~-]+@[a-z0-9](?:[a-z0-9-]*[a-z0-9])?(?:\.[a-z0-9](?:[a-z0-9-]*[a-z0-9])?)+$/i.test(x))) throw Error('Check the recipient email addresses.');
  return unique;
}
function queueCampaign(p) {
  const owner=owner_(), c=content_(p), test=p.test===true, at=localTime_(String(p.at||''));
  const token=String(p.token||'');
  if(!/^[a-zA-Z0-9-]{12,80}$/.test(token)) throw Error('Refresh the dashboard and try again.');
  if (!test && p.approved!==true) throw Error('Review the message and confirm recipient permission first.');
  if (!trigger_()) throw Error('Scheduler missing. Run setup in Apps Script again.');
  const to=test?[owner]:recipients_(p.to);
  return locked_(() => {
    const s=sheet_(), old=jobs_(s).find(x=>x.job.id===token);
    if(old) return {id:token, size:old.job.to.length};
    const j={id:token,...c, at,to,test,status:'Scheduled',results:to.map(()=> 'Pending')};
    save_(s,s.getLastRow()+1,j);
    return {id:j.id,size:to.length};
  });
}
function cancelCampaign(id) {
  owner_();
  return locked_(() => {
    const s=sheet_(), x=jobs_(s).find(v=>v.job.id===String(id));
    if (!x || !ACTIVE.includes(x.job.status)) throw Error('This job can no longer be canceled.');
    x.job.status='Canceled'; save_(s,x.row,x.job);
    return true;
  });
}
function sendTest(p) {
  const owner=owner_(), c=content_(p);
  return locked_(() => {
    if(quota_()<1) throw Error('No send quota available today.');
    MailApp.sendEmail(owner,'[Mail Studio test] '+c.subject,c.body);
    return owner;
  });
}
function processQueue_() {
  const who=store_().getProperty('OWNER');
  if(!who || effective_()!==who) return;
  const lock=LockService.getScriptLock();
  if(!lock.tryLock(500)) return;
  const started=Date.now();
  try {
    const s=sheet_(), queue=jobs_(s).filter(x=>ACTIVE.includes(x.job.status)&&x.job.at<=Date.now()).sort((a,b)=>a.job.at-b.job.at);
    for(const {row,job:j} of queue) {
      if(Date.now()-started>22000) break;
      // A crash after reserving a recipient could mean delivery already started. Never auto-retry that recipient.
      j.results=j.results.map(r=>r==='Attempting'?'Review':r);
      const pending=j.results.filter(r=>r==='Pending').length;
      if(pending && !j.started && quota_()<pending) {
        j.status='Waiting for quota'; save_(s,row,j); continue;
      }
      j.started=true; j.status='Processing'; save_(s,row,j);
      for(let i=0;i<j.to.length;i++) {
        if(j.results[i]!=='Pending') continue;
        if(Date.now()-started>22000 || quota_()<1) break;
        j.results[i]='Attempting'; save_(s,row,j);
        try { MailApp.sendEmail(j.to[i],(j.test?'[Scheduled test] ':'')+j.subject,j.body); j.results[i]='Sent'; }
        catch(e) { j.results[i]='Review'; save_(s,row,j); break; }
        save_(s,row,j);
      }
      j.status=j.results.includes('Review')?'Needs review':j.results.includes('Pending')?(quota_()?'Processing':'Waiting for quota'):'Sent';
      save_(s,row,j);
    }
  } finally { lock.releaseLock(); }
}
