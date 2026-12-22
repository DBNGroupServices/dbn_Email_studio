/* End-to-end test of the hosted add-in (v3.1 "one box" design) in Chromium:
   static site + mocked Outlook (Office.js) + mocked Claude API + mocked speech
   recognition. Run: node tests/test_addin_browser.js  (SCREENSHOT_DIR=... optional) */
const assert=require('node:assert/strict');
const http=require('node:http');
const fs=require('node:fs');
const path=require('node:path');
const {chromium}=require('playwright');
const ROOT=path.resolve(__dirname,'..','addin');
const TYPES={'.html':'text/html','.js':'text/javascript','.css':'text/css','.png':'image/png','.xml':'application/xml','.svg':'image/svg+xml','.woff2':'font/woff2'};

const OFFICE_MOCK=`
window.__calls=[];const bag={};
const item={itemId:'fixture-1',subject:'Your whitelabel email is not functioning',
  from:{displayName:'Jordan Example',emailAddress:'jordan@example.com'},
  to:[{displayName:'Sam',emailAddress:'sam@example.com'},{displayName:'Facilities',emailAddress:'fm@example.com'}],cc:[],
  dateTimeCreated:new Date('2026-11-23T05:42:00Z'),attachments:[],
  body:{getAsync:(type,cb)=>cb({status:'succeeded',value:'Hi Sam,\\n\\nYour sending domain is missing SPF and DKIM records. Can we re-test?\\n\\nThanks,\\nJordan'})},
  displayReplyForm(v){window.__calls.push(['reply',v.htmlBody]);},displayReplyAllForm(v){window.__calls.push(['replyAll',v.htmlBody]);}};
window.Office={HostType:{Outlook:'Outlook'},EventType:{ItemChanged:'olkItemSelectedChanged'},
  context:{officeTheme:{bodyBackgroundColor:'#ffffff'},roamingSettings:{get:k=>bag[k],set:(k,v)=>{bag[k]=v;},remove:k=>{delete bag[k];},saveAsync:cb=>cb({status:'succeeded'})},
    mailbox:{item,addHandlerAsync(t,h){window.__itemChanged=h;},displayNewMessageForm(v){window.__calls.push(['new',v.subject,v.htmlBody]);}}},
  onReady(cb){setTimeout(()=>cb({host:'Outlook'}),0);return Promise.resolve({host:'Outlook'});}};
window.__bag=bag;`;
const SPEECH_MOCK=`
window.SpeechRecognition=window.webkitSpeechRecognition=class{start(){window.__sr=this;setTimeout(()=>{this.onresult&&this.onresult({results:[Object.assign([{transcript:'propose re-testing Tuesday at ten'}],{isFinal:true})]});},30);}stop(){this.onend&&this.onend();}};`;

const reply={subject:'Re: whitelabel',body:'Hi Jordan,\n\nAgreed, we will add the records.\n\n- SPF record\n- DKIM record\n\nCould we re-test on [confirm date]?\n\nKind regards,\nSam',checks:['Test date not supplied.']};
const pv=t=>({formal:'Formal: '+t,balanced:'Balanced: '+t,friendly:'Friendly: '+t});
const suggestions={summary:'Jordan says your sending domain is missing SPF and DKIM records and asks to re-test.',audience:'contractor',priority:'High',need:'Fix + re-test',mood:'Neutral',
  suggestions:[{title:'Agree and propose a new date',tag:'BEST FIT',preview:pv('agreed'),hint:'Ask which day suits them',instruction:'Agree the records are missing and propose re-testing; ask which day suits.'},
    {title:'Ask them to fix it',tag:'FASTEST',preview:pv('please fix'),hint:'Request the records be added',instruction:'Ask them to add the records on their side.'},
    {title:'Acknowledge for now',tag:'HOLDING',preview:pv('on it'),hint:'Short holding reply',instruction:'Acknowledge and say we are looking into it.'}]};
/* Server-sent events for a streamed response, split into small text deltas like the real API. */
const sse=msg=>{
  const text=msg.content.filter(b=>b.type==='text').map(b=>b.text).join('');const ev=(t,d)=>`event: ${t}\ndata: ${JSON.stringify({type:t,...d})}\n\n`;
  let out=ev('message_start',{message:{...msg,content:[],stop_reason:null,usage:{input_tokens:10,output_tokens:0}}})+ev('content_block_start',{index:0,content_block:{type:'text',text:''}});
  for(let i=0;i<text.length;i+=12)out+=ev('content_block_delta',{index:0,delta:{type:'text_delta',text:text.slice(i,i+12)}});
  return out+ev('content_block_stop',{index:0})+ev('message_delta',{delta:{stop_reason:'end_turn',stop_sequence:null},usage:{output_tokens:10}})+ev('message_stop',{});
};
const message=obj=>({id:'msg_1',type:'message',role:'assistant',model:'claude-opus-5-6',stop_reason:'end_turn',stop_sequence:null,
  content:[{type:'thinking',thinking:'',signature:'x'},{type:'text',text:JSON.stringify(obj)}],usage:{input_tokens:10,output_tokens:10}});

(async()=>{
  const server=http.createServer((req,res)=>{
    const file=path.join(ROOT,decodeURIComponent(req.url.split('?')[0]).replace(/^\/+/,'')||'index.html');
    if(!file.startsWith(ROOT)||!fs.existsSync(file)){res.writeHead(404);return res.end();}
    res.writeHead(200,{'Content-Type':TYPES[path.extname(file)]||'application/octet-stream'});fs.createReadStream(file).pipe(res);
  }).listen(0);
  const port=server.address().port;
  const browser=await chromium.launch();const errors=[],requests=[];
  let mode='ok';
  const route=async r=>{
    const req=r.request(),url=new URL(req.url());
    const cors={'access-control-allow-origin':'*','access-control-allow-headers':'*','content-type':'application/json'};
    if(req.method()==='OPTIONS')return r.fulfill({status:204,headers:cors});
    const entry={method:req.method(),path:url.pathname,headers:await req.allHeaders(),body:req.postData()?JSON.parse(req.postData()):null};requests.push(entry);
    if(mode==='auth')return r.fulfill({status:401,headers:cors,body:JSON.stringify({type:'error',error:{type:'authentication_error',message:'invalid x-api-key'}})});
    if(url.pathname.startsWith('/v1/models/'))return r.fulfill({status:200,headers:cors,body:JSON.stringify({id:'claude-opus-5-6',display_name:'Claude Opus 5.6',type:'model'})});
    if(entry.body.output_config.format.schema.properties.suggestions)return r.fulfill({status:200,headers:cors,body:JSON.stringify(message(suggestions))});
    const ctx=JSON.parse(entry.body.messages[0].content[0].text);
    const out=ctx.requested_revision?{...reply,body:ctx.current_draft.body+'\n\n(shorter)',checks:[]}:/Summarise/.test(entry.body.system)?{subject:'Summary',body:'- Records missing\n- Re-test requested',checks:[]}:reply;
    if(entry.body.stream)return r.fulfill({status:200,headers:{...cors,'content-type':'text/event-stream'},body:sse(message(out))});
    return r.fulfill({status:200,headers:cors,body:JSON.stringify(message(out))});
  };
  try{
    const page=await browser.newPage({viewport:{width:400,height:900},deviceScaleFactor:process.env.SCREENSHOT_DIR?2:1});
    page.on('pageerror',e=>errors.push(e.message));
    page.on('console',m=>{if(m.type()==='error'&&!/Failed to load resource/.test(m.text()))errors.push(m.text());});
    await page.addInitScript(SPEECH_MOCK);
    await page.route('https://appsforoffice.microsoft.com/**',r=>r.fulfill({contentType:'text/javascript',body:OFFICE_MOCK}));
    await page.route('https://api.anthropic.com/**',route);
    await page.goto(`http://127.0.0.1:${port}/taskpane.html`);
    const shot=async n=>{if(process.env.SCREENSHOT_DIR)await page.screenshot({path:path.join(process.env.SCREENSHOT_DIR,n+'.png'),fullPage:true});};

    // 1. Brand, email context, quick replies before a key exists
    assert.equal(await page.getAttribute('.brand','aria-label'),'Bulwark HQ Assistant');
    assert.ok(await page.$eval('.brand img',i=>i.complete&&i.naturalWidth>0),'logo loads');
    await page.waitForFunction(()=>/Jordan Example/.test(document.getElementById('email-line').textContent));
    assert.equal(await page.textContent('#email-subject'),'Your whitelabel email is not functioning');
    assert.equal(await page.textContent('#email-subject .hl'),'not functioning');
    assert.match(await page.textContent('#banner-text'),/Add your Claude API key/);
    assert.equal(await page.$$eval('#suggestions .card-btn',e=>e.length),4,'quick replies shown without a key');
    assert.equal(await page.isVisible('#insights'),false);
    await page.click('#generate');
    await page.waitForSelector('#drawer:not([hidden])');
    assert.equal(requests.length,0,'no API call without a key');

    // 2. Bad key rejected, good key saved, then insights and replies load for this email
    mode='auth';await page.fill('#api-key','sk-ant-api03-'+'b'.repeat(40));await page.click('#save-key');
    await page.waitForFunction(()=>/rejected/.test(document.getElementById('settings-status').textContent));
    assert.equal(await page.evaluate(()=>window.__bag.apiKey),undefined);
    mode='ok';const key='sk-ant-api03-'+'a'.repeat(40);
    await page.fill('#api-key',key);await page.click('#save-key');
    await page.waitForFunction(()=>/Connected/.test(document.getElementById('settings-status').textContent));
    assert.equal(await page.evaluate(()=>window.__bag.apiKey),key);
    await page.click('#close-settings');
    await page.waitForFunction(()=>/missing SPF/.test(document.getElementById('summary').textContent));
    assert.equal(await page.textContent('#status'),'','old "add your key" message cleared');
    const sug=requests.find(r=>r.body&&r.body.output_config.format.schema.properties.suggestions);
    assert.equal(sug.body.output_config.effort,'low');assert.match(sug.body.messages[0].content[0].text,/SPF and DKIM/);
    assert.deepEqual(await page.$$eval('#suggestions .card-btn .txt',e=>e.map(x=>x.textContent)),suggestions.suggestions.map(s=>s.title));
    assert.equal(await page.textContent('#in-priority'),'High');assert.equal(await page.getAttribute('#in-priority','class'),'high');
    assert.equal(await page.textContent('#in-need'),'Fix + re-test');
    assert.match(await page.textContent('#email-line'),/Jordan Example · contractor/);
    assert.equal(await page.inputValue('#profile'),'builtin-contractor','voice auto-picked from sender');

    // 3. Pick a reply and tone: live preview changes, then one request carries both
    assert.equal(await page.textContent('#preview-text'),'Balanced: agreed');
    await page.click('#suggestions .card-btn >> nth=1');
    assert.equal(await page.textContent('#preview-text'),'Balanced: please fix');
    await page.click('#tone button >> nth=0');
    assert.equal(await page.textContent('#tone-label'),'Very formal');
    assert.equal(await page.textContent('#preview-text'),'Formal: please fix');
    assert.equal(await page.textContent('#preview-greeting'),'Dear Jordan,');
    await page.click('#tone button >> nth=4');assert.equal(await page.textContent('#preview-text'),'Friendly: please fix');
    await page.click('#suggestions .card-btn >> nth=0');
    await shot('v32-1-open');
    const before=requests.length;
    await page.click('#generate');
    await page.waitForSelector('#view-draft:not([hidden])');
    const gen=requests.slice(before).find(r=>r.path==='/v1/messages');
    const ctx=JSON.parse(gen.body.messages[0].content[0].text);
    assert.match(ctx.user_dot_points,/propose re-testing/);assert.equal(ctx.task,'reply');
    assert.equal(ctx.tone,'Friendly');assert.deepEqual(ctx.tone_controls,{formality:1,warmth:5,directness:5});
    assert.match(ctx.voice_profile.name,/Contractors/);assert.equal(gen.body.fallbacks,'default');
    assert.equal(await page.textContent('#draft-title'),'Reply to Jordan');
    assert.match(await page.textContent('#review-text'),/placeholder/);assert.match(await page.getAttribute('#review-line','class'),/stop/);
    await shot('v32-2-draft');

    // 4. Red item guards insert; reply HTML has real list items
    await page.click('#apply');assert.match(await page.textContent('#apply'),/anyway/);
    await page.click('#apply');await page.waitForFunction(()=>window.__calls.length===1);
    assert.match((await page.evaluate(()=>window.__calls))[0][1],/<li>SPF record<\/li>/);
    await page.fill('#draft-body',(await page.inputValue('#draft-body')).replace('[confirm date]','Tuesday 10am'));
    assert.doesNotMatch(await page.getAttribute('#review-line','class'),/stop/);
    assert.equal(await page.isVisible('#apply-all'),true);
    await page.click('#apply-all');await page.waitForFunction(()=>window.__calls.length===2);
    assert.equal((await page.evaluate(()=>window.__calls))[1][0],'replyAll');
    assert.equal(await page.textContent('#saved-time'),'8m');assert.equal(await page.textContent('#saved-count'),'2 REPLIES');

    // 5. Refine with history; dictation into the change box
    await page.click('.refine button:has-text("Shorter")');
    await page.waitForFunction(()=>/\(shorter\)/.test(document.getElementById('draft-body').value));
    assert.equal(await page.textContent('#ver-label'),'2/2');
    await page.click('#mic2');
    await page.waitForFunction(()=>/Tuesday at ten/.test(document.getElementById('refine-text').value));

    // 6. Back keeps the draft
    await page.click('#back');assert.equal(await page.isVisible('#view-compose'),true);
    assert.match(await page.textContent('#banner-text'),/draft is kept/);
    await page.click('#banner-action');assert.equal(await page.isVisible('#view-draft'),true);
    await page.click('#back');

    // 7. Dictation into the main box, then write from it
    await page.fill('#points','');await page.click('#mic');
    await page.waitForFunction(()=>/Tuesday at ten/.test(document.getElementById('points').value));
    assert.equal(await page.getAttribute('#mic','aria-pressed'),'true');
    await page.click('#mic');assert.equal(await page.getAttribute('#mic','aria-pressed'),'false');

    // 8. Tools: Summarise shows a copyable result
    await page.click('.more [data-tool="summary"]');
    await page.waitForFunction(()=>document.getElementById('draft-title').textContent==='Summary');
    assert.equal(await page.textContent('#apply'),'Copy result');
    await page.click('#back');

    // 9. Haiku: no server-side fallback parameter
    await page.click('#open-settings');await page.selectOption('#model','claude-haiku-5-5');await page.click('#save-key');
    await page.waitForFunction(()=>/Connected/.test(document.getElementById('settings-status').textContent));
    await page.click('#close-settings');
    const n=requests.length;await page.fill('#points','thank them');await page.click('#generate');
    await page.waitForSelector('#view-draft:not([hidden])');
    const haiku=requests.slice(n).find(r=>r.path==='/v1/messages'&&!r.body.output_config.format.schema.properties.suggestions);
    assert.equal(haiku.body.model,'claude-haiku-5-5');assert.equal(haiku.body.fallbacks,undefined);

    // 10. Voice saved to mailbox; settings confirm visibly
    await page.click('#open-settings');await page.click('#new-profile');
    await page.fill('#pf-name','Fictional strata voice');await page.click('#pf-save');
    await page.waitForFunction(()=>(window.__bag.profiles||[]).some(p=>p.name==='Fictional strata voice'));
    assert.equal(await page.textContent('#pf-save'),'Saved ✓');
    await page.click('#close-settings');
    assert.deepEqual(errors,[],'no console errors');

    // 11. No speech recognition: the mic explains Windows dictation
    const plain=await browser.newPage({viewport:{width:400,height:900}});
    await plain.route('https://appsforoffice.microsoft.com/**',r=>r.fulfill({contentType:'text/javascript',body:OFFICE_MOCK}));
    await plain.route('https://api.anthropic.com/**',route);
    await plain.goto(`http://127.0.0.1:${port}/taskpane.html`);
    await plain.waitForFunction(()=>window.__dbnStarted);
    await plain.addInitScript('window.SpeechRecognition=undefined;window.webkitSpeechRecognition=undefined;');await plain.reload();await plain.waitForFunction(()=>window.__dbnStarted);
    await plain.click('#mic');
    await plain.waitForFunction(()=>/Win \+ H/.test(document.getElementById('status').textContent));
    await plain.close();

    // 12. Outlook never signals ready: buttons still work and the watchdog explains why
    const stuck=await browser.newPage({viewport:{width:400,height:900}});
    await stuck.route('https://appsforoffice.microsoft.com/**',r=>r.fulfill({contentType:'text/javascript',
      body:"window.Office={HostType:{Outlook:'Outlook'},onReady(){return new Promise(()=>{});}};"}));
    await stuck.goto(`http://127.0.0.1:${port}/taskpane.html`);
    await stuck.waitForFunction(()=>document.querySelectorAll('#suggestions .card-btn').length===4&&document.querySelectorAll('#tone button').length===5);
    await stuck.click('#open-settings');assert.match(await stuck.textContent('#settings-status'),/Still connecting/);
    await stuck.click('#close-settings');
    await stuck.waitForFunction(()=>/could not finish starting/.test(document.getElementById('status').textContent),null,{timeout:20000});
    await stuck.close();

    // 13. Reply window (compose) with quoted history: reads the latest message, uses the thread and
    //     the user's own earlier email, never adds a second signature, inserts above the signature.
    const THREAD='\n\nKind regards,\n\nDavor Baresic | Security Manager\n\n________________________________\nFrom: Scott Wyatt <scott.wyatt@example.com>\nSent: Thursday, 26 November 2026 9:08 AM\nTo: Security Manager <me@example.com>\nSubject: RE: Torus - Concierge setup\n\nThanks mate, I have asked for a time yesterday. Can you confirm Friday works?\n\nScott\n\nFrom: Security Manager <me@example.com>\nSent: Wednesday, 25 November 2026 4:00 PM\nTo: Scott Wyatt <scott.wyatt@example.com>\nSubject: Torus - Concierge setup\n\nHi Scott,\n\nCan you lock in the Torus concierge setup this week? Cheers.\n\nDavor';
    const COMPOSE_MOCK=`window.__calls=[];const bag={};
const item={itemId:'',subject:{getAsync:cb=>cb({status:'succeeded',value:'RE: Torus - Concierge setup'})},attachments:[],
  getSelectedDataAsync:(t,cb)=>cb({status:'succeeded',value:{data:'',sourceProperty:'body'}}),
  body:{getAsync:(t,cb)=>cb({status:'succeeded',value:${JSON.stringify(THREAD)}}),
    prependAsync:(h,o,cb)=>{window.__calls.push(['prepend',h]);cb({status:'succeeded'});},
    setSelectedDataAsync:(h,o,cb)=>{window.__calls.push(['insert',h]);cb({status:'succeeded'});}}};
window.Office={HostType:{Outlook:'Outlook'},EventType:{ItemChanged:'x'},
  context:{officeTheme:{bodyBackgroundColor:'#ffffff'},roamingSettings:{get:k=>bag[k],set:(k,v)=>{bag[k]=v;},remove:k=>{delete bag[k];},saveAsync:cb=>cb({status:'succeeded'})},
    mailbox:{item,userProfile:{emailAddress:'Me@example.com'},addHandlerAsync(){},displayNewMessageForm(){}}},
  onReady(cb){setTimeout(()=>cb({host:'Outlook'}),0);return Promise.resolve({host:'Outlook'});}};window.__bag=bag;`;
    mode='ok';
    const rw=await browser.newPage({viewport:{width:400,height:900}});
    rw.on('pageerror',e=>errors.push(e.message));
    await rw.route('https://appsforoffice.microsoft.com/**',r=>r.fulfill({contentType:'text/javascript',body:COMPOSE_MOCK}));
    await rw.route('https://api.anthropic.com/**',route);
    await rw.goto(`http://127.0.0.1:${port}/taskpane.html`);
    await rw.waitForFunction(()=>window.__dbnStarted);
    await rw.click('#open-settings');await rw.fill('#api-key',key);await rw.click('#save-key');
    await rw.waitForFunction(()=>/Connected/.test(document.getElementById('settings-status').textContent));
    await rw.click('#close-settings');
    await rw.waitForSelector('#suggestions .card-btn >> text=Agree and propose a new date');
    const rsug=requests.filter(r=>r.path==='/v1/messages'&&r.body.output_config.format.schema.properties.suggestions).at(-1);
    const sugCtx=JSON.parse(rsug.body.messages[0].content[0].text);
    assert.match(sugCtx.email_text,/Can you confirm Friday works/);assert.doesNotMatch(sugCtx.email_text,/Kind regards/);
    assert.equal(sugCtx.email_metadata.from.name,'Scott Wyatt');assert.equal(rsug.body.model,'claude-haiku-5-5','suggestions on the fast model');
    assert.equal(await rw.textContent('#generate'),'Draft a reply');
    assert.match(await rw.textContent('.safe-note'),/Nothing is sent/);
    assert.match(await rw.textContent('#email-line'),/Scott Wyatt/);
    const nb=requests.length;await rw.click('#generate');
    await rw.waitForSelector('#view-draft:not([hidden])');await rw.waitForFunction(()=>!document.getElementById('draft-body').readOnly&&document.getElementById('draft-title').textContent.startsWith('Reply'),null,{polling:100});
    const dr=requests.slice(nb).find(r=>r.path==='/v1/messages');
    const dctx=JSON.parse(dr.body.messages[0].content[0].text);
    assert.equal(dr.body.stream,true,'draft is streamed');assert.equal(dr.body.output_config.effort,'low');
    assert.equal(dctx.sign_off,'none','Outlook signature already in the reply window');assert.equal(dctx.sender.signature,'');
    assert.match(dctx.source_email_or_draft,/Friday works/);
    assert.equal(dctx.users_own_earlier_emails.length,1);assert.match(dctx.users_own_earlier_emails[0],/lock in the Torus/);
    assert.match(dctx.earlier_in_thread[0].from,/\(the user\)/);
    await rw.click('#apply');if(/anyway/.test(await rw.textContent('#apply')))await rw.click('#apply'); // the fixture leaves a [confirm …] placeholder
    await rw.waitForFunction(()=>window.__calls.some(c=>c[0]==='prepend'),null,{polling:100});
    assert.match(await rw.textContent('#draft-status'),/Inserted into your draft\. Nothing was sent/);
    assert.equal(await rw.isHidden('#apply-all'),true);

    // 14. Sign-off setting and auto-draft (both saved to the mailbox)
    await rw.click('#back');await rw.click('#open-settings');
    await rw.selectOption('#sign-off','signoff_only');
    await rw.waitForFunction(()=>window.__bag.settings&&JSON.parse(JSON.stringify(window.__bag.settings)));
    assert.equal(await rw.isChecked('#auto-draft'),false,'auto-draft is off by default');
    await rw.check('#auto-draft');
    await rw.waitForFunction(()=>{const s=window.__bag.settings;const o=typeof s==='string'?JSON.parse(s):s;return o&&o.auto_draft===true&&o.sign_off==='signoff_only';});
    await rw.close();
    const ad=await browser.newPage({viewport:{width:400,height:900}});
    await ad.route('https://appsforoffice.microsoft.com/**',r=>r.fulfill({contentType:'text/javascript',body:OFFICE_MOCK}));
    await ad.route('https://api.anthropic.com/**',route);
    await ad.goto(`http://127.0.0.1:${port}/taskpane.html`);await ad.waitForFunction(()=>window.__dbnStarted);
    await ad.click('#open-settings');await ad.fill('#api-key',key);await ad.click('#save-key');
    await ad.waitForFunction(()=>/Connected/.test(document.getElementById('settings-status').textContent),null,{polling:100});
    await ad.check('#auto-draft');await ad.click('#close-settings');
    const na=requests.length;
    await ad.evaluate(()=>window.__itemChanged());
    await ad.waitForFunction(()=>!document.getElementById('view-draft').hidden&&!document.getElementById('draft-body').readOnly&&/Reply/.test(document.getElementById('draft-title').textContent),null,{polling:100});
    const auto=requests.slice(na).find(r=>r.path==='/v1/messages'&&!r.body.output_config.format.schema.properties.suggestions);
    assert.match(JSON.parse(auto.body.messages[0].content[0].text).quick_intent||JSON.parse(auto.body.messages[0].content[0].text).user_dot_points,/re-test|Agree/i,'auto-draft uses the best suggestion');
    assert.equal(await ad.evaluate(()=>window.__calls.length),0,'auto-draft never opens or sends anything');
    await ad.close();

    // 15. Pop Out: Outlook closes the pane when a reply is popped out. Work in progress is kept on
    //     this PC per conversation, and reopening the Assistant in the new window carries on.
    const shared=await browser.newContext({viewport:{width:400,height:900}});
    const mainWin=await shared.newPage();mainWin.on('pageerror',e=>errors.push(e.message));
    await mainWin.route('https://appsforoffice.microsoft.com/**',r=>r.fulfill({contentType:'text/javascript',body:OFFICE_MOCK.replace("itemId:'fixture-1',","itemId:'fixture-1',conversationId:'conv-9',")}));
    await mainWin.route('https://api.anthropic.com/**',route);
    await mainWin.goto(`http://127.0.0.1:${port}/taskpane.html`);await mainWin.waitForFunction(()=>window.__dbnStarted);
    await mainWin.click('#open-settings');await mainWin.fill('#api-key',key);await mainWin.click('#save-key');
    await mainWin.waitForFunction(()=>/Connected/.test(document.getElementById('settings-status').textContent),null,{polling:100});
    await mainWin.click('#close-settings');
    await mainWin.waitForSelector('#suggestions .card-btn >> text=Agree and propose a new date');
    await mainWin.fill('#points','Mention Tuesday at ten');
    await mainWin.click('#generate');
    await mainWin.waitForFunction(()=>!document.getElementById('view-draft').hidden&&!document.getElementById('draft-body').readOnly&&/Reply/.test(document.getElementById('draft-title').textContent),null,{polling:100});
    await mainWin.fill('#draft-body',(await mainWin.inputValue('#draft-body'))+'\n\nPS my own edit');
    await mainWin.fill('#refine-text','make it warmer');
    await mainWin.close({runBeforeUnload:true}); // the pane is closed by Pop Out
    const popped=await shared.newPage();popped.on('pageerror',e=>errors.push(e.message));
    await popped.route('https://appsforoffice.microsoft.com/**',r=>r.fulfill({contentType:'text/javascript',body:COMPOSE_MOCK.replace("itemId:'',","itemId:'',conversationId:'conv-9',")}));
    await popped.route('https://api.anthropic.com/**',route);
    await popped.goto(`http://127.0.0.1:${port}/taskpane.html`);await popped.waitForFunction(()=>window.__dbnStarted);
    await popped.waitForFunction(()=>!document.getElementById('view-draft').hidden,null,{polling:100});
    assert.match(await popped.inputValue('#draft-body'),/PS my own edit/,'edited draft carried into the popped-out window');
    assert.equal(await popped.inputValue('#points'),'Mention Tuesday at ten');
    assert.equal(await popped.inputValue('#refine-text'),'make it warmer');
    assert.match(await popped.textContent('#banner-text'),/carried over\. Nothing was sent/);
    await popped.click('#apply');if(/anyway/.test(await popped.textContent('#apply')))await popped.click('#apply');
    await popped.waitForFunction(()=>window.__calls.some(c=>c[0]==='prepend'&&/PS my own edit/.test(c[1])),null,{polling:100});
    // A different conversation does not pick it up; Start fresh forgets it.
    await popped.click('#back');await popped.click('#banner-action').catch(()=>{});
    await popped.close();
    const other=await shared.newPage();
    await other.route('https://appsforoffice.microsoft.com/**',r=>r.fulfill({contentType:'text/javascript',body:COMPOSE_MOCK.replace("itemId:'',","itemId:'',conversationId:'conv-other',")}));
    await other.route('https://api.anthropic.com/**',route);
    await other.goto(`http://127.0.0.1:${port}/taskpane.html`);await other.waitForFunction(()=>window.__dbnStarted&&window.__dbnOfficeReady);
    await other.waitForTimeout(300);
    assert.equal(await other.isHidden('#view-draft'),true,'other conversations start clean');
    assert.equal(await other.inputValue('#points'),'');
    await shared.close();

    // 16. Self-update: a newer version on the site reloads the pane once from a fresh address.
    const up=await browser.newPage();let vjs=0;
    await up.route('https://appsforoffice.microsoft.com/**',r=>r.fulfill({contentType:'text/javascript',body:OFFICE_MOCK}));
    await up.route('https://api.anthropic.com/**',route);
    await up.route('**/version.json*',r=>{vjs++;r.fulfill({contentType:'application/json',body:'{"version":"9.9.9"}'});});
    await up.goto(`http://127.0.0.1:${port}/taskpane.html`);
    await up.waitForURL(/taskpane\.html\?v=9\.9\.9$/);await up.waitForFunction(()=>window.__dbnStarted);
    await up.waitForTimeout(400);assert.match(up.url(),/\?v=9\.9\.9$/,'reloads only once');assert.equal(vjs,2);
    await up.close();
    console.log('Bulwark HQ Assistant v3.6 (browser): pane reloads itself once when the site has a newer version.');
    console.log('Bulwark HQ Assistant v3.5 (browser): Pop Out keeps notes, draft, edits and refine text per conversation and inserts into the popped-out reply.');
    console.log('Bulwark HQ Assistant v3.4 (browser): reply window reads latest message + thread + own style, no double signature, streamed low-effort draft inserted above signature, sign-off setting, auto-draft on email open.');
    console.log('Bulwark HQ Assistant v3.2 (browser): brand + logo, quick replies, key flow, insights, reply + tone live preview, auto voice, time saved, send-check guard, reply/reply all HTML, refine history, dictation (both boxes + Win+H fallback), back keeps draft, tools, Haiku, voices, watchdog passed.');
  }finally{await browser.close();server.close();}
})().catch(e=>{console.error(e);process.exitCode=1;});
