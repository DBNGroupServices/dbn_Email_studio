'use strict';
/* Bulwark HQ Assistant — Outlook task pane (v3.3, Briefing layout).
   Two modes: "byok" (your own Claude API key, kept in your mailbox) and "service"
   (Bulwark HQ subscription: Microsoft sign-in, plans and billing). */
const $=id=>document.getElementById(id);
const all=sel=>Array.from(document.querySelectorAll(sel));
const Draft=window.DBNDraft,Claude=window.DBNClaude;
const CONFIG=window.DBN_CONFIG||{mode:'byok'},SERVICE=CONFIG.mode==='service';

const QUICK=[
  {intent:'acknowledge',title:'Acknowledge',tag:'HOLDING',preview:{formal:'Thank you for your email. I confirm receipt and will respond shortly.',balanced:'Thanks for your email. I’ve got this and will come back to you shortly.',friendly:'Thanks for this! I’m on it and will be back to you soon.'}},
  {intent:'confirm',title:'Confirm or approve',tag:'YES',preview:{formal:'I confirm the arrangements as outlined in your email.',balanced:'Confirming this is all fine as you’ve outlined.',friendly:'All good from my end, happy to confirm.'}},
  {intent:'more-info',title:'Ask for more information',tag:'QUESTIONS',preview:{formal:'To progress this, could you please provide the following details.',balanced:'Could you send through a few details so I can action this?',friendly:'Happy to help. Could you send me a couple of details first?'}},
  {intent:'decline',title:'Decline politely',tag:'NO',preview:{formal:'Unfortunately we are unable to accommodate this request.',balanced:'Unfortunately I can’t approve this one.',friendly:'Sorry, I can’t make this one work.'}}];
const TONE_STEPS=[['Very formal','Formal','formal'],['Formal','Professional','formal'],['Balanced','Use profile','balanced'],['Friendly','Warm & professional','friendly'],['Very friendly','Friendly','friendly']];
const GREETINGS=['Dear {n},','Good {t} {n},','Hi {n},','Hi {n},','Hey {n},'];
const MINUTES_PER_REPLY=4;
const AUDIENCE_VOICE={tenant:'builtin-tenant',contractor:'builtin-contractor',executive:'builtin-executive',team:'builtin-team'};
const TOOL_NAMES={summary:'Summary',actions:'Action items',proofread:'Proofread',translate:'Translation'};

const state={store:null,context:null,profiles:[],templates:[],versions:Draft.history(),resultContext:null,kind:'reply',
  lastTask:null,busy:false,applying:false,dirty:false,usingExample:false,armed:null,editing:null,
  cache:new Map(),suggestToken:0,voiceTouched:false,items:[],selected:0,tone:3,
  service:null,account:null,accountError:'',interval:'month',mobile:false};

/* ---------- small utilities ---------- */
const prefs={get(k,d){try{const v=localStorage.getItem('dbn.'+k);return v===null?d:JSON.parse(v);}catch(e){return d;}},
  set(k,v){try{localStorage.setItem('dbn.'+k,JSON.stringify(v));}catch(e){/* storage unavailable */}}};
function status(text,kind='',where='status'){const el=$(where);el.textContent=text;el.className='status'+(kind?' '+kind:'');}
function draftStatus(text,kind=''){status(text,kind,'draft-status');}
let toastTimer=null;
function settingsStatus(text,failed=false){
  const el=$('settings-status');el.textContent=text;el.className='status toast'+(failed?' error':' ok');el.hidden=!text;
  clearTimeout(toastTimer);if(!failed&&text)toastTimer=setTimeout(()=>{el.hidden=true;},4000);
}
function flash(id,text='Saved ✓'){
  const b=$(id);if(!b)return;const original=b.dataset.label||b.textContent;b.dataset.label=original;
  b.textContent=text;b.classList.add('done');clearTimeout(b._t);b._t=setTimeout(()=>{b.textContent=original;b.classList.remove('done');},2000);
}
function banner(text,action,handler,bad=false){
  $('banner').hidden=!text;$('banner').classList.toggle('bad',bad);$('banner-text').textContent=text||'';
  $('banner-action').hidden=!action;$('banner-action').textContent=action||'';$('banner-action').onclick=handler||null;
}
function option(value,label){const o=document.createElement('option');o.value=value;o.textContent=label;return o;}
function fill(select,items,selected){select.replaceChildren(...items.map(([v,l])=>option(v,l)));if(selected!==undefined)select.value=selected;}
function errorText(error){return error.message+(error.detail?'\n'+error.detail:'');}
function el(tag,cls,text){const e=document.createElement(tag);if(cls)e.className=cls;if(text!==undefined)e.textContent=text;return e;}
function show(view){$('view-compose').hidden=view!=='compose';$('view-draft').hidden=view!=='draft';}
function firstName(){return Draft.firstName(state.context?.meta?.from?.name||'')||'';}

/* ---------- connection & settings ---------- */
function modelName(id){return (Claude.MODELS.find(m=>m[0]===id)||[id,id])[1].split(' — ')[0];}
function connection(){
  if(SERVICE)return serviceConnection();
  const s=state.store.settings(),ok=!!state.store.apiKey();
  if(ok&&/Add your Claude API key/.test($('banner-text').textContent))banner('');
  $('connection').classList.toggle('ok',ok);$('connection').classList.toggle('bad',!ok);
  $('connection-label').textContent=ok?modelName(s.model).replace('Claude ',''):'Add key';
  $('settings-connection').textContent=ok?'Connected with your Claude API key · '+modelName(s.model)+'.':'Not connected yet. Paste your Claude API key below.';
  $('security-guard').checked=s.security_guard!==false;
  $('auto-suggest').checked=s.auto_suggest!==false;$('auto-draft').checked=!!s.auto_draft;$('sign-off').value=s.sign_off||'full';
  $('include-attachments').checked=!!s.include_attachments;
  fill($('model'),Claude.MODELS,s.model);
  $('api-key').value='';$('api-key').placeholder=ok?'Saved (…'+state.store.apiKey().slice(-4)+') · paste to replace':'sk-ant-…';
  $('remove-key').hidden=!ok;
  ['name','role','organisation','signature','style'].forEach(k=>{const e=$('me-'+(k==='organisation'?'org':k));if(e)e.value=s[k]||'';});
  const u=state.store.usage();
  $('storage-status').textContent=(state.store.kind==='mailbox'?'Saved in your Outlook mailbox (follows you to any PC). ':'Browser preview: saved in this browser only. ')+
    `Using ${(u.used/1024).toFixed(1)} KB of ${(u.limit/1024).toFixed(0)} KB.`;
}
function settingsCommon(){
  const s=state.store.settings();
  $('security-guard').checked=s.security_guard!==false;$('auto-suggest').checked=s.auto_suggest!==false;$('auto-draft').checked=!!s.auto_draft;$('sign-off').value=s.sign_off||'full';$('include-attachments').checked=!!s.include_attachments;
  ['name','role','organisation','signature','style'].forEach(k=>{const e=$('me-'+(k==='organisation'?'org':k));if(e)e.value=s[k]||'';});
  const u=state.store.usage();
  $('storage-status').textContent=(state.store.kind==='mailbox'?'Saved in your Outlook mailbox (follows you to any PC). ':'Browser preview: saved in this browser only. ')+
    `Using ${(u.used/1024).toFixed(1)} KB of ${(u.limit/1024).toFixed(0)} KB.`;
}
function loadAll(){connection();loadProfiles();loadTemplates();}

/* ---------- subscription (service mode) ---------- */
function ready(){return SERVICE?!!state.account&&state.account.plan!=='expired':!!state.store.apiKey();}
function serviceConnection(){
  settingsCommon();
  $('ai-title').textContent='Your plan';$('byok-fields').hidden=true;$('account-fields').hidden=false;
  const a=state.account,c=$('connection');
  c.classList.toggle('ok',!!a&&a.plan!=='expired'&&a.plan!=='trial');c.classList.toggle('trial',!!a&&a.plan==='trial');c.classList.toggle('bad',!a||a.plan==='expired');
  c.title=a?DBNService.planLine(a):'Sign in';
  if(!a){
    $('connection-label').textContent=state.accountError?'Sign in':'Connecting…';
    $('settings-connection').textContent=state.accountError||'Signing in with your Microsoft account…';
    $('usage-line').textContent='';$('usage-bar').style.width='0';$('see-plans').hidden=true;$('manage-billing').hidden=true;
    $('refresh-plan').textContent=state.accountError?'Sign in':'Refresh';return;
  }
  $('refresh-plan').textContent='Refresh';
  const left=a.trial?DBNService.workingDaysLeft(a.trial.ends_at):0;
  $('connection-label').textContent=a.plan==='trial'?`Trial · ${left}d`:a.plan==='expired'?(state.mobile?'Trial ended':'Upgrade'):a.label;
  $('settings-connection').textContent=(a.email?a.email+' · ':'')+DBNService.planLine(a)+'.';
  // The meter shows what runs out first: trial replies, premium (Opus) replies, or the monthly allowance.
  const u=a.usage||{},premium=u.premium_limit&&a.plan!=='trial';
  const used=a.plan==='trial'?50-(a.trial?a.trial.replies_left:0):premium?Math.min(u.premium||0,u.premium_limit):u.replies||0;
  const limit=a.plan==='trial'?50:premium?u.premium_limit:u.replies_limit||0;
  const pct=a.plan==='expired'?100:limit?Math.min(100,Math.round(used/limit*100)):0;
  $('usage-bar').style.width=pct+'%';$('usage-bar').classList.toggle('high',pct>=80);
  $('usage-line').textContent=a.plan==='expired'?'Your free trial has ended.':a.plan==='trial'?`${used} of 50 trial replies used.`:
    premium?`${used} of ${limit} premium (Opus) replies used this month. After that, replies use Sonnet.`:`${used} of ${limit} replies used this month.`;
  $('see-plans').hidden=state.mobile||(a.plan!=='trial'&&a.plan!=='expired'&&a.plan!=='essentials');
  $('see-plans').textContent=a.plan==='essentials'?'Upgrade':'See plans';
  $('manage-billing').hidden=state.mobile||!a.can_manage_billing;
  if(a.plan==='expired'&&!/^Your free trial/.test($('banner-text').textContent))
    banner(state.mobile?'Your free trial has ended.':'Your free trial has ended. Choose a plan to keep drafting.',state.mobile?'':'See plans',state.mobile?null:()=>openUpgrade());
  else if(a.plan!=='expired'&&/^Your free trial|^Welcome|^Sign in/.test($('banner-text').textContent))banner('');
}
async function refreshAccount(interactive){
  if(!SERVICE||!state.service)return;
  try{
    if(interactive)await state.service.signIn();
    state.account=await state.service.me();state.accountError='';
  }catch(error){
    state.accountError=error.message;
    if(error.code==='sso'||error.status===401)banner('Sign in with your Microsoft account to start your free trial.','Sign in',()=>refreshAccount(true));
  }
  if(state.store)connection();
  return state.account;
}
function setAccount(a){if(a){state.account=a;if(state.store)connection();}}
function paywall(error){
  if(error.account)setAccount(error.account);else refreshAccount();
  if(state.mobile)return status(error.code==='plan_required'?'Your free trial has ended.':'You have reached this month’s limit.','error');
  status(error.message,'error');openUpgrade(error.message);
}
function isPaywall(error){return SERVICE&&error&&(error.code==='plan_required'||error.code==='limit_reached');}
async function aiSuggest(email,s){return SERVICE?state.service.suggest(email,s):Claude.suggest(state.store.apiKey(),s.model,email,s);}
async function aiGenerate(task,s,profile,onBody){
  if(!SERVICE)return Claude.generate(state.store.apiKey(),s.model,task,s,profile,onBody);
  const r=await state.service.generate(task,s,profile);
  setAccount(r.account);return r;
}

function renderPlans(){
  const a=state.account||{},current=a.plan;
  all('.interval button').forEach(b=>b.setAttribute('aria-checked',String(b.dataset.interval===state.interval)));
  $('plans').replaceChildren(...DBNService.PRICING.map(p=>{
    const card=el('div','plan'+(p.best?' best':'')+(current===p.plan?' current':''));
    if(p.best)card.append(el('span','badge','MOST POPULAR'));
    const yr=state.interval==='year',price=yr?p.year:p.month;
    const pr=el('div','price','A$'+price);pr.append(el('small','',(p.seats?' per user':'')+(yr?' / year':' / month')));
    card.append(el('h3','',p.name),pr,el('div','blurb',p.blurb+(yr?` · A$${(p.year/12).toFixed(2)} a month`:'')));
    let seats=null;
    if(p.seats){const row=el('label','seats','Seats');seats=document.createElement('input');seats.type='number';seats.min='3';seats.max='500';seats.value='3';seats.id='team-seats';row.append(seats);card.append(row);}
    const b=el('button','primary',current===p.plan?'Your current plan':current==='trial'||current==='expired'?'Choose '+p.name:'Switch to '+p.name);b.type='button';
    b.disabled=current===p.plan;
    b.addEventListener('click',()=>checkout(p.plan,seats?Number(seats.value):undefined,b));
    card.append(b);return card;
  }));
}
function openUpgrade(reason){
  if(!SERVICE||state.mobile)return;
  const a=state.account;
  $('upgrade-reason').textContent=reason||(a&&a.plan==='trial'?`You are on the free trial: ${DBNService.planLine(a).replace('Free trial · ','')}. No card was needed to start.`:'');
  $('upgrade-status').textContent='';renderPlans();$('drawer').hidden=true;$('upgrade').hidden=false;$('close-upgrade').focus();
}
function closeUpgrade(){$('upgrade').hidden=true;}
function openUrl(url){
  try{if(window.Office&&Office.context&&Office.context.ui&&typeof Office.context.ui.openBrowserWindow==='function'){Office.context.ui.openBrowserWindow(url);return;}}catch(e){/* fall back */}
  window.open(url,'_blank','noopener');
}
async function checkout(plan,seats,button){
  const a=state.account;
  if(a&&a.can_manage_billing&&a.plan!=='trial'&&a.plan!=='expired')return manageBilling(); // switching plans happens in the Stripe portal
  $('upgrade-status').textContent='Opening secure checkout…';$('upgrade-status').className='status busy';
  if(button)button.disabled=true;
  try{
    const r=await state.service.checkout(plan,state.interval,seats);
    openUrl(r.url);
    $('upgrade-status').className='status ok';$('upgrade-status').textContent='Checkout opened in your browser. When you have paid, come back here: your plan updates automatically.';
  }catch(error){$('upgrade-status').className='status error';$('upgrade-status').textContent=error.message;}
  finally{if(button)button.disabled=false;}
}
async function manageBilling(){
  try{const r=await state.service.portal();openUrl(r.url);settingsStatus('Billing opened in your browser.');}
  catch(error){settingsStatus(error.message,true);}
}

/* ---------- voices (profiles) ---------- */
function currentProfile(){return state.profiles.find(p=>p.id===$('profile').value)||null;}
function loadProfiles(){
  state.profiles=state.store.profiles();
  const items=state.profiles.map(p=>[p.id,p.name]),def=state.store.settings().default_profile;
  const keep=$('profile').value;
  fill($('profile'),items,items.some(i=>i[0]===keep)?keep:(items.some(i=>i[0]===def)?def:items[0]?.[0]||''));
  fill($('default-profile'),[['','None'],...items],items.some(i=>i[0]===def)?def:'');
  fill($('edit-profile-pick'),items,state.editing&&items.some(i=>i[0]===state.editing)?state.editing:items[0]?.[0]);
  editProfile($('edit-profile-pick').value);
}
function setVoiceFor(audience){
  if(state.voiceTouched)return;
  const def=state.store.settings().default_profile;
  const want=AUDIENCE_VOICE[audience];
  const id=want&&state.profiles.some(p=>p.id===want)?want:(state.profiles.some(p=>p.id===def)?def:$('profile').value);
  $('profile').value=id;
  $('voice-note').textContent=want&&id===want?'auto-picked':'';
}
function exampleBox(text=''){
  const wrap=el('div','example');
  const area=document.createElement('textarea');area.rows=4;area.maxLength=2500;area.value=text;area.placeholder='Paste an email you wrote and liked';
  const remove=el('button','icon-btn sm','✕');remove.type='button';remove.setAttribute('aria-label','Remove example');
  remove.addEventListener('click',()=>wrap.remove());
  wrap.append(area,remove);return wrap;
}
function syncOutput(id){const out=document.querySelector('output[for="'+id+'"]');if(out)out.textContent=$(id).value;}
function editProfile(id){
  const p=state.profiles.find(x=>x.id===id)||{name:'',purpose:'',guidance:'',greeting:'',signoff:'',formality:3,warmth:3,directness:3,length:'Standard',format:'Paragraphs',avoid:'',signature:'',include_signature:true,examples:[]};
  state.editing=p.id||null;
  ['name','purpose','guidance','greeting','signoff','avoid','signature'].forEach(k=>$('pf-'+k).value=p[k]||'');
  ['formality','warmth','directness'].forEach(k=>{$('pf-'+k).value=p[k]||3;syncOutput('pf-'+k);});
  $('pf-length').value=p.length||'Standard';$('pf-format').value=p.format||'Paragraphs';
  $('pf-include-signature').checked=p.include_signature!==false;
  $('pf-examples').replaceChildren(...(p.examples||[]).map(exampleBox));
  $('pf-delete').hidden=!p.id;
}
async function saveProfile(event){
  event.preventDefault();
  const data={id:state.editing||'',include_signature:$('pf-include-signature').checked,
    examples:all('#pf-examples textarea').map(t=>t.value).filter(v=>v.trim()).slice(0,3)};
  ['name','purpose','guidance','greeting','signoff','avoid','signature'].forEach(k=>data[k]=$('pf-'+k).value);
  ['formality','warmth','directness'].forEach(k=>data[k]=Number($('pf-'+k).value));
  data.length=$('pf-length').value;data.format=$('pf-format').value;
  try{const r=await state.store.saveProfile(data);state.editing=r.saved.id;loadProfiles();connection();flash('pf-save');settingsStatus('Voice "'+r.saved.name+'" saved.');}
  catch(error){settingsStatus(error.message,true);}
}

/* ---------- templates ---------- */
function loadTemplates(){
  state.templates=state.store.templates();
  fill($('templates'),[['','Template…'],...state.templates.map(t=>[t.id,t.name])],'');
  $('templates').hidden=!state.templates.length;
  $('template-list').replaceChildren(...state.templates.map(t=>{
    const row=el('div','item');const name=el('span','',t.name);
    const del=el('button','link','Delete');del.type='button';
    del.addEventListener('click',async()=>{try{await state.store.deleteTemplate(t.id);loadTemplates();connection();}catch(error){settingsStatus(error.message,true);}});
    row.append(name,del);return row;
  }));
  if(!state.templates.length)$('template-list').append(el('p','muted small','No templates yet.'));
}

/* ---------- the open email ---------- */
function mode(){
  const c=state.usingExample?{compose:false}:state.context;
  if(!c)return 'new';
  if(c.compose&&!c.replyInCompose)return c.selection?'rewrite':'compose';
  return 'reply';
}
function subjectHtml(text){
  // Last two words in the accent colour, like the website's headlines.
  const box=$('email-subject');box.replaceChildren();
  const words=String(text||'').trim().split(/\s+/).filter(Boolean);
  if(words.length<4){box.textContent=words.join(' ');return;}
  box.append(words.slice(0,-2).join(' ')+' ',el('span','hl',words.slice(-2).join(' ')));
}
function showEmail(ctx,audience){
  const line=$('email-line');
  const m=mode();
  if(m==='reply'){const who=ctx?.meta?.from?.name||ctx?.meta?.from?.email||'Sender';line.textContent=who+(audience&&audience!=='other'?' · '+audience:'');}
  else line.textContent=m==='new'?'New email':m==='rewrite'?'Rewrite selected text':'Your draft';
  subjectHtml(ctx?.subject||(m==='new'?'What would you like to write?':''));
  $('generate').textContent={reply:'Draft a reply',new:'Draft an email',compose:'Draft it',rewrite:'Draft a rewrite'}[m];
  $('points').placeholder=m==='reply'?'Add a detail, or say exactly what you want…':m==='rewrite'?'How should it change?':'What should it say?';
  $('suggest-label').hidden=$('suggestions').hidden=m!=='reply';
  if(m!=='reply'){$('insights').hidden=true;$('summary').hidden=true;}
  renderPreview();
}
async function readCurrent(){
  const previous=state.context,candidate=DBNOffice.target(window.Office);
  try{
    state.context=await DBNOffice.read(window.Office);state.usingExample=false;
    $('source').value=state.context.text;
  }catch(error){state.context=previous||(!state.usingExample?candidate:null);status(error.message,'error');}
  state.voiceTouched=false;
  showEmail(state.context);banner('');
  if(mode()==='reply'&&!(state.context&&state.context.user&&state.context.meta&&state.context.meta.from&&state.context.meta.from.email===state.context.user))loadSuggestions();
  else{setVoiceFor('other');if(mode()==='reply'){renderCards(QUICK);}}
  if(!restoreKept())offerLearn();
}
/* Moving through emails with the arrow keys fires many events: wait until the
   selection settles so Outlook isn't asked to read every email on the way past. */
let itemTimer=null;
function onItemChanged(){clearTimeout(itemTimer);itemTimer=setTimeout(itemSettled,450);}
function itemSettled(){
  if(state.dirty){banner('You moved to another email. Your draft is kept until you load it.','Load new email',()=>{reset();readCurrent();});}
  else{reset();readCurrent();}
}
function reset(){state.versions.reset();state.dirty=false;state.resultContext=null;state.lastTask=null;state.armed=null;show('compose');status('');}


/* ---------- keep work when a reply is popped out ----------
   Outlook closes the pane when an inline reply is popped out into its own window,
   and add-ins can't follow it there. Work in progress (your notes, the draft and its
   versions) is kept on this PC only, per conversation, for 12 hours, so opening the
   Assistant in the new window carries on where you were. Nothing goes to a server. */
const KEEP_KEY='dbn.keep',KEEP_MS=12*3600e3;
function normSubject(s){return String(s||'').replace(/^\s*(?:(?:re|fw|fwd|aw|wg|sv)\s*:\s*)+/i,'').trim().toLowerCase();}
function keepKeys(ctx){return ctx?{conv:String(ctx.conversationId||''),subj:normSubject(ctx.subject||(ctx.meta&&ctx.meta.subject))}:{conv:'',subj:''};}
function keepMatch(x,k){return k.conv&&x.conv?x.conv===k.conv:!!k.subj&&x.subj===k.subj;}
function keepList(){try{const v=JSON.parse(localStorage.getItem(KEEP_KEY)||'[]'),cut=Date.now()-KEEP_MS;return Array.isArray(v)?v.filter(x=>x&&x.at>cut):[];}catch(e){return [];}}
function keepWrite(list){try{localStorage.setItem(KEEP_KEY,JSON.stringify(list.slice(0,10)));}catch(e){/* storage full or unavailable */}}
let keepTimer=null;
function keepSoon(){clearTimeout(keepTimer);keepTimer=setTimeout(keepNow,300);}
function keepNow(){
  clearTimeout(keepTimer);
  if(state.usingExample||!state.store)return;
  const k=keepKeys(state.versions.size&&state.resultContext||state.context);
  if(!k.conv&&!k.subj)return;
  const list=keepList().filter(x=>!keepMatch(x,k));
  const points=$('points').value,hist=state.versions.size?state.versions.snapshot():null;
  if(points.trim()||hist){
    list.unshift({...k,at:Date.now(),points,tone:state.tone,kind:state.kind,tool:state.tool||'',
      view:$('view-draft').hidden?'compose':'draft',hist,refine:$('refine-text').value,
      task:state.lastTask?{...state.lastTask,files:[]}:null});
  }
  keepWrite(list);
}
function keepForget(ctx){const k=keepKeys(ctx);keepWrite(keepList().filter(x=>!keepMatch(x,k)));}
function restoreKept(){
  if(state.usingExample||state.dirty||state.versions.size||!state.context)return false;
  const k=keepKeys(state.context),saved=keepList().find(x=>keepMatch(x,k));
  if(!saved)return false;
  if(saved.points)$('points').value=saved.points;
  if(saved.tone>=1&&saved.tone<=5){state.tone=saved.tone;renderTone();renderPreview();}
  if(saved.hist){
    state.kind=saved.kind||'reply';state.tool=saved.tool||'';state.lastTask=saved.task||null;
    state.resultContext=state.kind==='new'?null:state.context;
    state.versions.restore(saved.hist);
    state.dirty=state.kind!=='tool';
    showDraft();$('refine-text').value=saved.refine||'';
    if(saved.view==='compose')show('compose');
  }
  const ctx=state.context;
  banner(saved.hist?'Your draft was carried over. Nothing was sent.':'Your notes were carried over.',saved.hist&&saved.view==='compose'?'Open draft':'Start fresh',
    saved.hist&&saved.view==='compose'?()=>{banner('');show('draft');}:()=>{keepForget(ctx);reset();$('points').value='';$('refine-text').value='';banner('');});
  return true;
}

/* ---------- suggested replies ---------- */
function renderCards(items,loading){
  const box=$('suggestions');box.replaceChildren();
  if(loading){for(let i=0;i<3;i++){const b=el('div','card-btn skeleton');b.append(el('span','num','0'+(i+1)),el('span','txt'));box.append(b);}state.items=[];renderPreview();return;}
  state.items=items;state.selected=0;
  items.forEach((item,i)=>{
    const b=el('button','card-btn'+(i===0?' on':''));b.type='button';b.setAttribute('aria-pressed',String(i===0));
    b.append(el('span','num','0'+(i+1)),el('span','txt',item.title),el('span','tag',item.tag||''));
    b.addEventListener('click',()=>{state.selected=i;all('#suggestions .card-btn').forEach((x,j)=>{x.classList.toggle('on',j===i);x.setAttribute('aria-pressed',String(j===i));});renderPreview();});
    b.addEventListener('dblclick',()=>generate());
    box.append(b);
  });
  renderPreview();
}
function renderTone(){
  $('tone').replaceChildren(...TONE_STEPS.map(([label],i)=>{
    const b=el('button');b.type='button';b.setAttribute('role','radio');b.setAttribute('aria-label',label);b.setAttribute('aria-checked',String(i+1===state.tone));
    b.addEventListener('click',()=>{state.tone=i+1;prefs.set('tone',state.tone);renderTone();renderPreview();keepSoon();});
    return b;
  }));
  $('tone-label').textContent=TONE_STEPS[state.tone-1][0];
}
function renderPreview(){
  const item=state.items[state.selected],show=mode()==='reply'&&!!item&&!!item.preview;
  $('preview').hidden=!show;if(!show)return;
  const name=firstName()||(state.usingExample?'Alex':'')||'there';
  const part=new Date().getHours()<12?'morning':'afternoon';
  $('preview-greeting').textContent=GREETINGS[state.tone-1].replace('{n}',name).replace('{t}',part);
  $('preview-text').textContent=item.preview[TONE_STEPS[state.tone-1][2]]||item.preview.balanced||'';
}
function showInsights(r){
  const on=!!r;$('insights').hidden=!on;if(!on)return;
  $('in-priority').textContent=r.priority;$('in-priority').className=r.priority==='High'?'high':'';
  $('in-need').textContent=r.need||'—';$('in-mood').textContent=r.mood||'—';
}
async function loadSuggestions(){
  const ctx=state.usingExample?{itemId:'example',text:$('source').value,meta:{from:{name:'Alex (fictional)'}},subject:'Saturday dock access'}:state.context;
  const s=state.store.settings();
  const key=(ctx&&(ctx.id||ctx.itemId))||'';
  const fallback=()=>{renderCards(QUICK);$('summary').hidden=true;showInsights(null);};
  if(!ready()||s.auto_suggest===false||!ctx||!String(ctx.text||'').trim()){fallback();setVoiceFor('other');return;}
  if(key&&state.cache.has(key)){apply(state.cache.get(key));return;}
  const token=++state.suggestToken;
  renderCards(null,true);showInsights(null);$('summary').hidden=false;$('summary').className='summary loading';$('summary').textContent='Reading the email…';
  try{
    const r=await aiSuggest({text:ctx.text,meta:ctx.meta,subject:ctx.subject},s);
    if(token!==state.suggestToken)return;
    if(key)state.cache.set(key,r);
    apply(r);
  }catch(error){
    if(token!==state.suggestToken)return;
    fallback();if(isPaywall(error))refreshAccount();else status('Suggestions unavailable: '+error.message,'error');
  }
  function apply(r){
    $('summary').hidden=false;$('summary').className='summary';$('summary').textContent=r.summary;
    showInsights(r);renderCards(r.suggestions);setVoiceFor(r.audience);
    if(!state.usingExample)showEmail(state.context,r.audience);
    maybeAutoDraft(r);
  }
}

/* Optional: write a draft as soon as an email that needs an answer is opened. */
function maybeAutoDraft(r){
  const s=state.store.settings(),ctx=state.context;
  if(!s.auto_draft||state.usingExample||state.busy||state.dirty||!ctx||!ready())return;
  if(/^(nothing|none|no action|fyi)/i.test(r.need||'')||isMine({from:ctx.meta&&ctx.meta.from||{}}))return;
  const key='draft:'+(ctx.id||ctx.conversationId||ctx.subject||'');
  if(state.cache.has(key))return;state.cache.set(key,true);
  if(mode()==='reply'&&!$('view-compose').hidden)generate({auto:true});
}
/* Learn the user's style: when they open an email they sent, offer to keep it as an example. */
function offerLearn(){
  const ctx=state.context;
  if(!ctx||ctx.compose||!ctx.user||!ctx.meta||!ctx.meta.from||ctx.meta.from.email!==ctx.user)return;
  const own=(Draft.splitThread?Draft.splitThread(ctx.text).top:ctx.text).trim();
  if(own.length<60)return;
  banner('This is an email you wrote. Teach the Assistant your style from it?','Learn my style',async()=>{
    try{
      const id=state.store.settings().default_profile||'builtin-professional';
      const p=state.profiles.find(x=>x.id===id)||state.profiles[0];if(!p)return;
      const examples=[own.slice(0,2500),...(p.examples||[]).filter(e=>e!==own.slice(0,2500))].slice(0,3);
      await state.store.saveProfile({...p,examples});loadProfiles();
      banner('Learned. Your "'+p.name+'" voice now copies this email\'s style (it keeps your 3 most recent examples).');
    }catch(error){banner(error.message,'',null,true);}
  });
}

/* ---------- time saved (estimate, kept on this PC) ---------- */
function weekKey(){const d=new Date();d.setHours(0,0,0,0);d.setDate(d.getDate()-((d.getDay()+6)%7));return d.toISOString().slice(0,10);}
function showSaved(add){
  let st=prefs.get('stats',{week:'',count:0});if(st.week!==weekKey())st={week:weekKey(),count:0};
  if(add){st.count+=add;prefs.set('stats',st);}
  const mins=st.count*MINUTES_PER_REPLY,h=Math.floor(mins/60);
  $('saved-time').textContent=h?`${h}h ${mins%60}m`:`${mins}m`;
  $('saved-count').textContent=st.count+(st.count===1?' REPLY':' REPLIES');
}

/* ---------- writing ---------- */
function setBusy(value,text){
  state.busy=value;
  ['generate','points','refine','refine-text','profile','mic','mic2','back'].forEach(id=>{if($(id))$(id).disabled=value;});
  all('.card-btn,.chips button,.more button').forEach(b=>b.disabled=value);
  if(value){status(text||'Writing…','busy');draftStatus('');}
  else if($('status').classList.contains('busy'))status('');
  syncButtons();
}
async function readUploads(){
  const files=[];for(const file of $('uploads').files){
    if(file.size>10*1024*1024)throw new Error(file.name+' is over 10 MB.');
    const data=await new Promise((resolve,reject)=>{const reader=new FileReader();reader.onload=()=>resolve(String(reader.result).split(',')[1]||'');reader.onerror=()=>reject(new Error('Could not read '+file.name));reader.readAsDataURL(file);});
    files.push({name:file.name,data});
  }return files;
}
async function gatherFiles(ctx){
  const files=await readUploads();
  if(state.store.settings().include_attachments&&ctx&&!ctx.compose&&ctx.attachments?.length)files.push(...await DBNOffice.attachments(ctx));
  if(files.length>10)throw new Error('Choose up to 10 files.');
  return files;
}
/* ---------- thread context & sign-off ---------- */
function isMine(m){const u=state.context&&state.context.user;return !!u&&m.from&&m.from.email===u;}
function threadContext(ctx){
  if(!ctx||!Array.isArray(ctx.thread))return {thread:[],own:[]};
  const latestBody=ctx.text;
  const rest=ctx.thread.filter(m=>m.body!==latestBody);
  return {thread:rest.map(m=>({from:(m.from.name||m.from.email||'')+(isMine(m)?' (the user)':''),date:m.date,text:m.body})),
    own:rest.filter(isMine).map(m=>m.body)};
}
/* What the end of the email should look like. In a reply window that already holds the
   Outlook signature, never add another one. */
function signOffFor(ctx){
  const chosen=state.store.settings().sign_off||'full';
  if(ctx&&ctx.replyInCompose&&String(ctx.draftTop||'').trim()){
    return /\b(regards|cheers|thanks|thank you|sincerely|best|warm wishes)\b/i.test(ctx.draftTop)?'none':'signoff_only';
  }
  return chosen;
}
let streaming=false;
function showStreaming(text){
  if(!streaming){streaming=true;$('draft-title').textContent='Writing your draft…';$('subject-row').hidden=true;$('variant-tabs').hidden=true;show('draft');$('draft-body').readOnly=true;}
  $('draft-body').value=text;$('draft-body').scrollTop=$('draft-body').scrollHeight;
}
function endStreaming(){if(streaming){streaming=false;$('draft-body').readOnly=false;}}

async function generate(opts={}){
  if(state.busy)return;
  if(!state.store)return status('Still connecting to Outlook… try again in a moment.','error');
  if(SERVICE&&!state.account)await refreshAccount(!!state.accountError);
  if(SERVICE&&!state.account)return status(state.accountError||'Signing in… try again in a moment.','error');
  if(SERVICE&&state.account.plan==='expired')return paywall({code:'plan_required',message:'Your free trial has ended. Choose a plan to keep using Bulwark HQ Assistant.'});
  if(!SERVICE&&!state.store.apiKey()){openSettings();return status('Add your Claude API key first (Settings → AI connection).','error');}
  const m=mode(),typed=$('points').value.trim();
  if(!opts.tool&&m==='reply'){const pick=state.items[state.selected];if(pick){if(pick.intent)opts.intent=pick.intent;else opts.instruction=pick.instruction;}}
  if(!opts.tool&&!opts.intent&&!opts.instruction&&!typed&&m!=='rewrite'){status(m==='reply'?'Wait for the suggested replies, or type what the reply should say.':'Type what the email should say.','error');$('points').focus();return;}
  setBusy(true,opts.tool?'Working…':'Writing…');
  try{
    const ctx=state.usingExample?null:(state.context||DBNOffice.target(window.Office));
    const files=await gatherFiles(ctx);
    const points=[opts.instruction,typed].filter(Boolean).join('\n');
    const task={source:$('source').value,points,mode:m==='new'?'compose':m==='compose'?'compose':m==='rewrite'?'rewrite':'reply',
      files,tone:TONE_STEPS[state.tone-1][1],sliders:{formality:6-state.tone,warmth:state.tone},length:(currentProfile()||{}).length||'Standard',format:(currentProfile()||{}).format||'Paragraphs',
      intent:opts.intent||'',variants:1};
    if(ctx&&(!ctx.compose||ctx.replyInCompose)){
      task.meta={...ctx.meta,reply_all:false};
      const tc=threadContext(ctx);if(tc.thread.length)task.thread=tc.thread;if(tc.own.length)task.own_examples=tc.own;
    }
    if(!opts.tool)task.sign_off=signOffFor(ctx);
    if(opts.tool){task.action=opts.tool;task.language=typed||'English';task.points=opts.tool==='translate'?'':typed;}
    const s=state.store.settings();
    const result=await aiGenerate(task,s,currentProfile(),opts.tool?null:showStreaming);
    endStreaming();
    state.kind=opts.tool?'tool':m;state.tool=opts.tool||'';
    state.resultContext=m==='new'?null:ctx;
    state.lastTask=opts.tool?null:task;
    state.versions.reset();
    setBusy(false);
    showResult(result);
  }catch(error){const was=streaming;endStreaming();if(was)show('compose');setBusy(false);if(isPaywall(error))paywall(error);else status(errorText(error),'error');}
}
async function refine(instruction){
  if(state.busy||!instruction.trim())return;
  if(!state.lastTask)return draftStatus('Write a reply first, then ask for changes.','error');
  setBusy(true);draftStatus('Revising…','busy');
  try{
    const s=state.store.settings();
    const result=await aiGenerate({...state.lastTask,intent:'',variants:1,refinement:instruction,current:{subject:$('draft-subject').value,body:$('draft-body').value}},s,currentProfile());
    setBusy(false);showResult(result);$('refine-text').value='';draftStatus('Revised. Use ‹ › to compare versions.');
  }catch(error){setBusy(false);if(isPaywall(error))paywall(error);draftStatus(errorText(error),'error');}
}

/* ---------- draft view ---------- */
function showResult(result){
  state.versions.push({subject:result.subject,body:result.body,checks:result.checks||[],warnings:result.warnings||[],alternatives:result.alternatives&&result.alternatives.length>1?result.alternatives:null,variant:0});
  state.dirty=state.kind!=='tool';
  showDraft();keepSoon();
}
function showDraft(){
  const fn=firstName();
  $('draft-title').textContent=state.kind==='tool'?TOOL_NAMES[state.tool]:state.kind==='reply'?'Reply'+(fn?' to '+fn:''):state.kind==='new'?'New email':state.kind==='rewrite'?'Rewritten text':'For your draft';
  $('subject-row').hidden=state.kind!=='new';
  document.querySelector('.refine').hidden=$('refine-text').parentElement.hidden=state.kind==='tool';
  renderVersion();show('draft');banner('');
  $('draft-body').focus();$('draft-body').setSelectionRange(0,0);$('draft-body').scrollTop=0;
}
function renderVersion(){
  const v=state.versions.current();if(!v)return;
  $('draft-subject').value=v.subject;$('draft-body').value=v.body;
  const tabs=$('variant-tabs');tabs.hidden=!v.alternatives;
  tabs.replaceChildren(...(v.alternatives||[]).map((alt,i)=>{
    const b=el('button','',alt.label||('Option '+(i+1)));b.type='button';b.classList.toggle('on',i===v.variant);
    b.addEventListener('click',()=>{state.versions.update({variant:i,subject:alt.subject,body:alt.body});renderVersion();keepSoon();});
    return b;
  }));
  $('ver-label').textContent=state.versions.size>1?`${state.versions.position}/${state.versions.size}`:'';
  $('ver-back').hidden=$('ver-forward').hidden=state.versions.size<2;
  renderReview();
}
function renderReview(){
  const v=state.versions.current();if(!v)return;
  const items=state.kind==='tool'?[]:Draft.review($('draft-body').value+'\n'+$('draft-subject').value,{securityGuard:$('security-guard').checked,hasAttachments:!!state.context?.compose&&(state.context.attachments||[]).length>0});
  const list=[...items.map(i=>[i.level,i.message]),...v.checks.map(c=>['ai',c]),...v.warnings.map(w=>['warn',w])];
  const stops=list.filter(x=>x[0]==='stop');
  $('review').replaceChildren(...list.map(([level,text])=>el('li',level,text)));
  const line=$('review-line');line.hidden=!list.length;line.className='review-line'+(stops.length?' stop':'');
  if(list.length){
    const first=(stops[0]||list[0])[1];
    $('review-text').textContent=stops.length===1?first:list.length===1?first:stops.length?`${stops.length} to fix before sending · ${first}`:`${list.length} thing${list.length>1?'s':''} to check · ${first}`;
  }
  $('review-toggle').hidden=list.length<2;$('review-toggle').textContent=$('review').hidden?'Show':'Hide';
  state.armed=null;syncButtons();
}
function hasStops(){return all('#review li.stop').length>0;}
function canNewMessage(){return !!window.Office?.context?.mailbox?.displayNewMessageForm;}
function recipientsCount(){return (state.resultContext?.meta?.to?.length||0)+(state.resultContext?.meta?.cc?.length||0);}
function syncButtons(){
  const empty=!$('draft-body').value.trim(),k=state.kind;
  let label=k==='tool'?'Copy result':k==='reply'?'Insert reply':k==='compose'?'Insert into draft':k==='rewrite'?'Replace selection':(canNewMessage()?'Open as new email':'Copy email');
  if(!state.resultContext&&k!=='new'&&k!=='tool')label=canNewMessage()?'Open as new email':'Copy';
  if(state.applying)label='Opening in Outlook…';
  $('apply').textContent=state.armed==='apply'?'Fix the red item first — insert anyway?':label;
  $('apply-all').textContent=state.armed==='apply-all'?'Reply all anyway?':'Reply all';
  $('apply-all').hidden=k!=='reply'||!state.resultContext||!!state.resultContext.compose||recipientsCount()<2;
  $('copy').hidden=k==='tool';
  $('apply').disabled=$('apply-all').disabled=state.busy||state.applying||empty;
  $('copy').disabled=empty;
  $('apply-help').textContent=k==='tool'?'':'Opens in Outlook for you to review. Nothing is sent automatically.';
}
async function applyResult(how,button){
  if(state.busy||state.applying||!$('draft-body').value.trim())return;
  if(state.kind==='tool')return copyResult();
  if(hasStops()&&state.armed!==button){state.armed=button;syncButtons();return;}
  state.armed=null;state.applying=true;syncButtons();
  try{
    const linked=state.resultContext;
    if(linked&&state.kind!=='new'){await DBNOffice.apply(window.Office,linked,$('draft-body').value,how);}
    else if(canNewMessage()){Office.context.mailbox.displayNewMessageForm({subject:$('draft-subject').value,htmlBody:Draft.toHtml($('draft-body').value)});}
    else{state.applying=false;await copyResult();return;}
    state.dirty=false;showSaved(1);
    draftStatus(linked&&state.kind!=='new'?(linked.compose?'Inserted into your draft. Nothing was sent.':'Opened in Outlook for your review. Nothing was sent.'):'Opened as a new email. Add recipients and review it. Nothing was sent.');
  }catch(error){draftStatus(error.message,'error');}
  finally{state.applying=false;syncButtons();}
}
async function copyResult(){
  const text=$('draft-body').value;
  try{await navigator.clipboard.writeText(text);draftStatus('Copied.');}
  catch(error){$('draft-body').focus();$('draft-body').select();try{document.execCommand('copy');draftStatus('Copied.');}catch(e){draftStatus('Press Ctrl+C to copy the selected text.','error');}}
}

/* ---------- settings drawer ---------- */
function openSettings(){$('drawer').hidden=false;$('close-settings').focus();if(state.store)connection();else settingsStatus('Still connecting to Outlook… settings will appear in a moment.',true);}
function closeSettings(){$('drawer').hidden=true;$('open-settings').focus();}
async function saveKey(){
  const typed=$('api-key').value.trim(),model=$('model').value;
  settingsStatus('Checking your key…');
  try{
    const key=typed||state.store.apiKey();
    if(!key)throw new Error('Paste your Claude API key first.');
    const info=await Claude.testKey(key,model);
    if(typed)await state.store.setApiKey(typed);
    await state.store.saveSettings({model});
    connection();flash('save-key','Connected ✓');settingsStatus('Connected. '+info.name+' is ready.');
    if(/API key/.test($('status').textContent))status('');
    if(mode()==='reply'&&!$('view-compose').hidden)loadSuggestions();
  }catch(error){settingsStatus(errorText(error),true);}
}
async function saveFlag(key,value){
  try{await state.store.saveSettings({[key]:value});settingsStatus('Saved.');}catch(error){settingsStatus(error.message,true);}
}

/* ---------- theme ---------- */
function applyOfficeTheme(){
  try{
    const bg=Office.context.officeTheme?.bodyBackgroundColor;if(!bg)return;
    const n=parseInt(bg.replace('#',''),16),lum=((n>>16)&255)*.299+((n>>8)&255)*.587+(n&255)*.114;
    document.documentElement.dataset.theme=lum<110?'dark':'light';
  }catch(e){/* keep light */}
}

/* ---------- wiring ---------- */
function wire(){
  $('generate').addEventListener('click',()=>generate());
  $('points').addEventListener('keydown',e=>{if((e.ctrlKey||e.metaKey)&&e.key==='Enter'){e.preventDefault();generate();}});
  $('profile').addEventListener('change',()=>{state.voiceTouched=true;$('voice-note').textContent='';});
  all('.more [data-tool]').forEach(b=>b.addEventListener('click',()=>generate({tool:b.dataset.tool})));
  $('uploads').addEventListener('change',()=>{const n=$('uploads').files.length;$('files-note').hidden=!n;$('files-note').textContent=n?`${n} file${n>1?'s':''} attached for the next draft.`:'';});
  $('templates').addEventListener('change',()=>{const t=state.templates.find(x=>x.id===$('templates').value);if(t)$('points').value=[$('points').value,t.body].filter(Boolean).join('\n\n');$('templates').value='';$('points').focus();keepSoon();});
  $('back').addEventListener('click',()=>{show('compose');keepSoon();if(state.dirty)banner('Your draft is kept.','Open draft',()=>{banner('');show('draft');});});
  $('draft-body').addEventListener('input',()=>{state.versions.update({body:$('draft-body').value});if(state.kind!=='tool')state.dirty=true;renderReview();keepSoon();});
  $('draft-subject').addEventListener('input',()=>{state.versions.update({subject:$('draft-subject').value});keepSoon();});
  $('points').addEventListener('input',keepSoon);
  $('refine-text').addEventListener('input',keepSoon);
  // Save straight away if Outlook closes the pane (e.g. Pop Out).
  window.addEventListener('pagehide',keepNow);
  document.addEventListener('visibilitychange',()=>{if(document.hidden)keepNow();});
  $('review-toggle').addEventListener('click',()=>{$('review').hidden=!$('review').hidden;$('review-toggle').textContent=$('review').hidden?'Show':'Hide';});
  all('.refine button').forEach(b=>b.addEventListener('click',()=>refine(b.dataset.refine)));
  $('refine').addEventListener('click',()=>refine($('refine-text').value));
  $('refine-text').addEventListener('keydown',e=>{if(e.key==='Enter'){e.preventDefault();refine($('refine-text').value);}});
  $('ver-back').addEventListener('click',()=>{state.versions.back();renderVersion();keepSoon();});
  $('ver-forward').addEventListener('click',()=>{state.versions.forward();renderVersion();keepSoon();});
  $('apply').addEventListener('click',()=>applyResult('reply','apply'));
  $('apply-all').addEventListener('click',()=>applyResult('replyAll','apply-all'));
  $('copy').addEventListener('click',copyResult);
  $('example').addEventListener('click',()=>{
    state.context=null;state.usingExample=true;reset();state.voiceTouched=false;
    $('source').value='Hi Sam,\n\nCould you confirm whether contractors can access the loading dock this Saturday from 7am for the chiller replacement? They will need the goods lift on standby.\n\nThanks,\nAlex';
    showEmail({meta:{from:{name:'Alex (fictional example)'}},subject:'Saturday dock access for contractors'});
    loadSuggestions();
  });
  if(window.DBNDictation){
    const hint=$('mic-hint'),base=hint.textContent;
    DBNDictation.create({button:$('mic'),field:$('points'),onState:on=>{if(on)status('Listening… tap the mic to stop.');else if(/^Listening/.test($('status').textContent))status('');},onMessage:t=>{if(t)status(t);}});
    DBNDictation.create({button:$('mic2'),field:$('refine-text'),onMessage:t=>{if(t)draftStatus(t);}});
  }
  document.addEventListener('keydown',e=>{if(e.key!=='Escape')return;if(!$('upgrade').hidden)closeUpgrade();else if(!$('drawer').hidden)closeSettings();});
  // Plans & billing (service mode)
  $('close-upgrade').addEventListener('click',closeUpgrade);
  $('upgrade').addEventListener('click',e=>{if(e.target===$('upgrade'))closeUpgrade();});
  all('.interval button').forEach(b=>b.addEventListener('click',()=>{state.interval=b.dataset.interval;renderPlans();}));
  $('see-plans').addEventListener('click',()=>openUpgrade());
  $('manage-billing').addEventListener('click',manageBilling);
  $('refresh-plan').addEventListener('click',async()=>{settingsStatus('Checking your plan…');await refreshAccount(!!state.accountError);settingsStatus(state.accountError||'Plan up to date.',!!state.accountError);});
  // Coming back from checkout in the browser: pick up the new plan.
  window.addEventListener('focus',()=>{if(SERVICE&&state.service&&state.account&&Date.now()-(state._lastRefresh||0)>5000){state._lastRefresh=Date.now();refreshAccount();}});
  // Settings
  $('open-settings').addEventListener('click',openSettings);$('connection').addEventListener('click',()=>{if(SERVICE&&state.account&&(state.account.plan==='expired'||state.account.plan==='trial')&&!state.mobile)openUpgrade();else openSettings();});
  $('close-settings').addEventListener('click',closeSettings);
  $('drawer').addEventListener('click',e=>{if(e.target===$('drawer'))closeSettings();});
  $('show-key').addEventListener('click',()=>{const k=$('api-key');k.type=k.type==='password'?'text':'password';$('show-key').textContent=k.type==='password'?'Show':'Hide';});
  $('save-key').addEventListener('click',saveKey);
  $('remove-key').addEventListener('click',async()=>{try{await state.store.setApiKey('');connection();settingsStatus('Key removed from your mailbox settings.');}catch(error){settingsStatus(error.message,true);}});
  $('save-me').addEventListener('click',async()=>{try{await state.store.saveSettings({name:$('me-name').value,role:$('me-role').value,organisation:$('me-org').value,signature:$('me-signature').value,style:$('me-style').value});connection();flash('save-me');settingsStatus('Your details are saved.');}catch(error){settingsStatus(error.message,true);}});
  $('default-profile').addEventListener('change',async()=>{try{await state.store.saveSettings({default_profile:$('default-profile').value});settingsStatus('Default voice saved.');}catch(error){settingsStatus(error.message,true);}});
  $('security-guard').addEventListener('change',()=>{saveFlag('security_guard',$('security-guard').checked);renderReview();});
  $('auto-suggest').addEventListener('change',()=>saveFlag('auto_suggest',$('auto-suggest').checked));
  $('auto-draft').addEventListener('change',()=>saveFlag('auto_draft',$('auto-draft').checked));
  $('sign-off').addEventListener('change',()=>saveFlag('sign_off',$('sign-off').value));
  $('include-attachments').addEventListener('change',()=>saveFlag('include_attachments',$('include-attachments').checked));
  $('edit-profile-pick').addEventListener('change',()=>editProfile($('edit-profile-pick').value));
  $('new-profile').addEventListener('click',()=>{editProfile(null);$('pf-name').focus();});
  $('profile-form').addEventListener('submit',saveProfile);
  ['pf-formality','pf-warmth','pf-directness'].forEach(id=>$(id).addEventListener('input',()=>syncOutput(id)));
  $('pf-add-example').addEventListener('click',()=>{if(all('#pf-examples .example').length<3)$('pf-examples').append(exampleBox());});
  $('pf-from-email').addEventListener('click',()=>{
    const text=$('source').value.trim();if(!text)return settingsStatus('Open one of your sent emails first.',true);
    if(all('#pf-examples .example').length>=3)return settingsStatus('Remove an example first (maximum 3).',true);
    $('pf-examples').append(exampleBox(text.slice(0,2500)));settingsStatus('Added. Remove any quoted older messages, then Save voice.');
  });
  $('pf-delete').addEventListener('click',async()=>{if(!state.editing)return;try{await state.store.deleteProfile(state.editing);state.editing=null;loadProfiles();connection();settingsStatus('Voice deleted.');}catch(error){settingsStatus(error.message,true);}});
  $('save-template').addEventListener('click',async()=>{try{await state.store.saveTemplate($('template-name').value,$('template-body').value);$('template-name').value=$('template-body').value='';loadTemplates();connection();flash('save-template');settingsStatus('Template saved.');}catch(error){settingsStatus(error.message,true);}});
}

/* ---------- start-up ----------
   Buttons are wired straight away; mailbox settings and the open email are
   loaded once Outlook confirms the add-in is ready (Office.onReady). */
let started=false;
function init(inOutlook){
  if(started)return;started=true;window.__dbnStarted=true;
  state.store=DBNStore.create();
  if(SERVICE){
    try{const pf=inOutlook&&Office.context.platform;state.mobile=!!pf&&(pf===Office.PlatformType.iOS||pf===Office.PlatformType.Android);}catch(e){/* desktop */}
    state.service=window.__dbnServiceFactory?window.__dbnServiceFactory():DBNService.create({baseUrl:CONFIG.publicUrl||location.origin});
  }
  loadAll();syncButtons();
  const welcome=()=>{if(!SERVICE&&!state.store.apiKey())banner('Welcome! Add your Claude API key to start drafting.','Open settings',openSettings);};
  welcome();
  if(SERVICE)refreshAccount().then(()=>{if(state.account&&mode()==='reply'&&!$('view-compose').hidden&&!state.cache.size)loadSuggestions();});
  if(!inOutlook){state.context=null;showEmail(null);$('email-line').textContent='Browser preview';return;}
  applyOfficeTheme();
  readCurrent().then(()=>{if($('banner').hidden)welcome();});
  try{Office.context.mailbox.addHandlerAsync(Office.EventType.ItemChanged,()=>{onItemChanged();});}catch(error){/* older Outlook: reopen the pane */}
}
/* The Claude library (370 KB) is only needed when the pane calls Claude with the user's
   own key; the subscription service never loads it. Loaded after the pane has drawn. */
function loadSdk(){
  if(SERVICE||window.AnthropicSDK||document.getElementById('sdk-script'))return;
  const sc=document.createElement('script');sc.id='sdk-script';sc.src='vendor/anthropic-sdk.js?v='+APP_VERSION;sc.async=true;document.head.append(sc);
}
/* Outlook keeps its own copy of the pane and can go on showing an old version after an
   update. On start the pane asks the site which version is current (never from cache) and,
   if it is newer, reloads once from a fresh address so the new files are used. */
const APP_VERSION='3.6.1';
function checkForUpdate(){
  if(!window.fetch||location.protocol==='file:')return;
  fetch('version.json?t='+Date.now(),{cache:'no-store'}).then(r=>r.ok?r.json():null).then(v=>{
    const latest=v&&typeof v.version==='string'?v.version:'';
    if(!/^\d+(\.\d+)*$/.test(latest)||latest===APP_VERSION)return;
    if(new URLSearchParams(location.search).get('v')===latest)return; // already reloaded for it
    if(state.dirty||$('points').value.trim())return; // never throw away work in progress
    location.replace('taskpane.html?v='+encodeURIComponent(latest));
  }).catch(()=>{/* offline: keep the current version */});
}
function boot(){
  checkForUpdate();
  loadSdk();
  try{wire();show('compose');state.tone=Math.min(5,Math.max(1,Number(prefs.get('tone',3))||3));renderTone();renderCards(QUICK);showSaved(0);}
  catch(error){status('Start-up error: '+error.message,'error');throw error;}
  if(window.Office&&typeof Office.onReady==='function'){
    Office.onReady(info=>{
      window.__dbnOfficeReady=true;
      const inOutlook=!!(info&&info.host===Office.HostType.Outlook)||!!(Office.context&&Office.context.mailbox);
      try{init(inOutlook);}catch(error){status('Start-up error: '+error.message,'error');}
    });
  }else init(false);
}
boot();
