import {loadOffice} from './lib/office-loader.js';
import {initializeOffice,mailboxScope} from './lib/outlook.js';
import {readSelection} from './lib/outlook-selection.js';
import {digestInput} from './lib/inbox-digest.js';
import {groups,dayKey,monthCells,messageLink,plannerStore,calendarEntries,marker} from './lib/schedule.js';
import {hkDate} from './lib/dates.js';
const $=id=>document.getElementById(id);
const esc=s=>String(s).replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
const today=hkDate(), pretty=(key,options)=>new Date(key+'T12:00:00').toLocaleDateString('en-GB',options);
const dateText=when=>when.length===10?pretty(when,{day:'numeric',month:'short',year:'numeric'}):new Date(when).toLocaleString('en-GB',{timeZone:'Asia/Hong_Kong',day:'numeric',month:'short',hour:'2-digit',minute:'2-digit'})+' HKT';
let pendingRead=Promise.resolve();
let office,scope,auto=false,busy=false,version=0,messages=[],brief=null,selected=today,controller,planner,saved=new Map(),cache=null;
function message(text){$('status').textContent=text;}
function setting(name){return 'campusbrief-planner:'+scope+':'+name;}
function readSetting(key,fallback){try{return JSON.parse(localStorage.getItem(key))??fallback;}catch{return fallback;}}
function storeSetting(name,value){try{localStorage.setItem(setting(name),JSON.stringify(value));}catch{/* Private browsing may disable persistence. */}}
function calendar(){
 const [year,month]=selected.split('-').map(Number);
 const items=calendarEntries(saved,brief?.items||[],messages);
 const cells=monthCells(year,month-1).map(key=>{
  if(!key)return '<span></span>';
  const color=marker(items.filter(i=>i.when.slice(0,10)===key));
  const description={activity:'confirmed activity',assignments:'saved assignment',mixed:'activity and assignment',tentative:'unconfirmed activity'}[color]||'nothing scheduled';
  return '<button class="day '+color+(key===today?' today':'')+'" data-day="'+key+'" aria-label="'+key+', '+description+'" aria-pressed="'+(selected===key)+'">'+Number(key.slice(-2))+'</button>';
 }).join('');
 $('calendar').innerHTML='<div class="monthbar"><strong>'+pretty(selected,{month:'long',year:'numeric'})+'</strong><div><button data-shift="-1" aria-label="Previous month">‹</button> <button data-day="'+today+'">Today</button> <button data-shift="1" aria-label="Next month">›</button></div></div><div class="grid">'+['S','M','T','W','T','F','S'].map(x=>'<span class="weekday">'+x+'</span>').join('')+cells+'</div><div class="legend"><span><i class="dot tentative"></i>Unconfirmed</span><span><i class="dot activity"></i>Attending</span><span><i class="dot assignments"></i>Assignment</span></div>';
 const list=items.filter(i=>i.when?.slice(0,10)===selected);
 const next=items.filter(i=>i.confirmed&&i.when&&i.when.slice(0,10)>selected).sort((a,b)=>a.when.localeCompare(b.when))[0];
 const heading='<h2>'+pretty(selected,{weekday:'short',day:'numeric',month:'long'})+'</h2>';
 const entry=i=>'<li><strong>'+esc(i.title)+'</strong> <a aria-label="View original message" href="'+esc(messageLink(i.itemId))+'" target="_blank" rel="noopener noreferrer">↗</a><small>'+(!i.confirmed?'Unconfirmed activity':i.category==='activity'?'Attending':'Saved assignment')+(i.when.length>10?' · '+esc(dateText(i.when)):'')+'</small>'+(i.confirmed?'<button data-remove="'+esc(i.itemId)+'">Remove from planner</button>':'')+'</li>';
 $('agenda').innerHTML=heading+(list.length?'<ul>'+list.map(entry).join('')+'</ul>':'<p>Nothing scheduled for this day.</p>'+(next?'<button class="next" data-day="'+next.when.slice(0,10)+'">Next up · '+esc(dateText(next.when))+' ↗</button>':''));

}
function draw(){
 calendar();$('refresh').disabled=busy;
 $('overview').textContent=brief?.overview||'';
 $('consent').innerHTML=auto?'<button id="disable">Turn off automatic AI</button>':scope?'<p class="notice">Allow DeepSeek to summarize the subjects, timestamps and up to 3,000 body characters of each selected message.</p><button id="enable">Allow and generate AI brief</button>':'';
 const cards=brief?.items||[];
 $('sections').innerHTML=Object.entries(groups).map(([category,label])=>{
  const items=cards.filter(i=>i.category===category);
  return '<section class="group" data-group="'+category+'"><div class="section-title"><h2>'+label+'</h2><span class="count">'+items.length+'</span></div>'+(items.length?items.map(card).join(''):'<p class="empty">'+(brief?'None in this selection.':'Waiting for your brief.')+'</p>')+'</section>';
 }).join('');
}
const cardIcons={
 notification:'<path d="M6 15h12l-2-3V9a4 4 0 0 0-8 0v3l-2 3Zm4 3a2 2 0 0 0 4 0"/>',
 activity:'<path d="m4 11 15-7-5 16-3-6-7-3Zm7 3 8-10"/>',
 assignments:'<rect x="5" y="4" width="14" height="16" rx="3"/><path d="M9 9h6m-6 4h6"/>',
 personal:'<rect x="3" y="5" width="18" height="14" rx="3"/><path d="m4 7 8 6 8-6"/>'
};
function card(i){
 const id=messages[i.source-1].itemId,activity=i.category==='activity',inPlanner=saved.has(id);
 const signup=activity&&i.registration&&!inPlanner;
 const original='<a href="'+esc(messageLink(id))+'" target="_blank" rel="noopener noreferrer"'+(signup?' class="primary"':'')+'>'+(signup?'Register ↗':'View original ↗')+'</a>';
 let action='';
 if(inPlanner)action='<button data-remove="'+esc(id)+'">Remove from planner</button>';
 else if(activity||i.category==='assignments'){
  if(!i.when)action='<label class="choose-date">Planner date <input type="date" required aria-label="Planner date"></label>';
  const label=activity?(i.registration?'Confirm registration &amp; add':'Confirm attendance &amp; add'):'Add to planner';
  action+='<button class="primary" data-add="'+i.source+'">'+label+'</button>';
 }
 const when=inPlanner?saved.get(id).when:i.when;
 return '<article class="card"><div class="card-heading"><span class="icon-tile"><svg viewBox="0 0 24 24" aria-hidden="true">'+cardIcons[i.category]+'</svg></span><h3>'+esc(i.title)+'</h3></div><p>'+esc(i.summary)+'</p>'+(when?'<small>'+esc(dateText(when))+'</small>':'')+(inPlanner?' <small class="saved">✓ In your planner</small>':'')+'<div class="actions">'+original+action+'</div></article>';

}
async function refresh(){
 if(!office){location.reload();return;}
 if(busy)return;
 const turn=++version;busy=true;messages=[];brief=null;draw();message('Reading your Outlook selection…');
 try{
  const task=pendingRead.then(()=>turn===version?readSelection(office,text=>{if(turn===version)message(text);}):[]);
  pendingRead=task.catch(()=>{});
  const next=await task;if(turn!==version)return;
  messages=next;
  const dateNotice=next.some(m=>m.at===null)?' · Some message dates are unavailable; check relative dates.':'';
  if(!auto){message(next.length+' selected · AI is off'+dateNotice);return;}
  const input=digestInput(next),key=JSON.stringify(input);
  if(cache?.key===key)brief=cache.value;
  else{
   message(next.length+' selected · Creating your AI brief…');controller=new AbortController();
   const r=await fetch('/api/inbox-brief',{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify({consent:true,messages:input}),signal:controller.signal});
   const result=await r.json();if(!r.ok)throw Error(result.error||'Unable to generate your brief.');
   if(turn!==version)return;
   brief=result;cache={key,value:result};
  }
  // Import confirmed v5 registrations once their original email supplies a date.
  const legacy=readSetting(setting('registered'),[]);
  if(Array.isArray(legacy)&&legacy.length){
   const remaining=new Set(legacy);
   for(const card of brief.items){
    const id=messages[card.source-1].itemId;
    if(remaining.has(id)&&card.category==='activity'&&card.when){
     if(!saved.has(id))planner.add(id,card,card.when);
     remaining.delete(id);
    }
   }
   storeSetting('registered',[...remaining]);saved=planner.all();
  }
  message(next.length+' selected · AI brief ready'+dateNotice);
 }catch(e){if(turn===version)message(e.message);}
 finally{if(turn===version){busy=false;draw();}}
}
function invalidate(){
 ++version;controller?.abort();busy=false;brief=null;messages=[];message('Selection changed. Refresh to read the new messages.');draw();
}
document.addEventListener('click',e=>{
 const b=e.target.closest('button');if(!b)return;
 if(b.id==='refresh'){refresh();return;}
 if(b.id==='enable'){auto=true;storeSetting('auto',true);invalidate();refresh();return;}
 if(b.id==='disable'){auto=false;cache=null;storeSetting('auto',false);invalidate();refresh();return;}
 if(b.dataset.day){selected=b.dataset.day;calendar();return;}
 if(b.dataset.shift){const [y,m]=selected.split('-').map(Number);selected=dayKey(new Date(y,m-1+Number(b.dataset.shift),1));calendar();return;}
 if(!planner)return;
 try{
  if(b.dataset.remove){planner.remove(b.dataset.remove);saved=planner.all();draw();return;}
  if(!b.dataset.add)return;
  const card=brief?.items.find(i=>i.source===Number(b.dataset.add));if(!card)return;
  const picker=b.closest('.card').querySelector('input[type=date]');
  if(picker&&!picker.reportValidity())return;
  const when=card.when||picker.value;
  planner.add(messages[card.source-1].itemId,card,when);
  saved=planner.all();selected=when.slice(0,10);draw();
  $('agenda').scrollIntoView({block:'center'});message('Saved to your CampusBrief planner.');
 }catch(e){message('Planner change could not be saved. '+e.message);}

});
let pull=null;
document.addEventListener('touchstart',e=>{pull=window.scrollY===0&&e.touches.length===1?e.touches[0].clientY:null;},{passive:true});
document.addEventListener('touchend',e=>{if(pull!==null&&window.scrollY===0&&e.changedTouches[0].clientY-pull>85&&!busy)refresh();pull=null;},{passive:true});
draw();
try{
 office=await initializeOffice(await loadOffice());scope=await mailboxScope(office);
 const previous=readSetting('campusbrief-selection-en-v1:'+scope,{});
 auto=readSetting(setting('auto'),previous.autoAI===true);planner=plannerStore(localStorage,scope);saved=planner.all();
 window.addEventListener('storage',event=>{if(!event.key||event.key.startsWith(planner.prefix)){saved=planner.all();draw();}});
 office.context.mailbox.addHandlerAsync(office.EventType.SelectedItemsChanged,invalidate,()=>{});
 await refresh();
}catch(e){message(e.message);draw();}
