export const groups={notification:'Notifications',activity:'Activities',assignments:'Assignments',personal:'Personal'};
export const dayKey=d=>[d.getFullYear(),String(d.getMonth()+1).padStart(2,'0'),String(d.getDate()).padStart(2,'0')].join('-');
export function monthCells(year,month){
 const first=new Date(year,month,1),last=new Date(year,month+1,0);
 return [...Array(first.getDay()).fill(null),...Array.from({length:last.getDate()},(_,i)=>dayKey(new Date(year,month,i+1)))];
}
export function messageLink(id){
 return 'https://outlook.cloud.microsoft/mail/deeplink/read/'+encodeURIComponent(id);
}
// One key per original message keeps additions from different selections independent.
export function plannerStore(storage,scope){
 const prefix='campusbrief-planner:'+scope+':event:';
 function all(){
  const events=new Map();
  for(let n=0;n<storage.length;n++){
   const key=storage.key(n);
   if(!key?.startsWith(prefix))continue;
   const itemId=key.slice(prefix.length);
   try{const e=JSON.parse(storage.getItem(key));if(e?.when&&e.title&&['activity','assignments'].includes(e.category))events.set(itemId,{...e,itemId});}catch{}
  }
  return events;
 }
 function add(id,card,when){
  if(!id||!['activity','assignments'].includes(card.category)||!/^\d{4}-\d{2}-\d{2}(?:T.*)?$/.test(when)||!Number.isFinite(Date.parse(when)))throw Error('Choose a valid date for this item.');
  const date=when.slice(0,10);
  if(new Date(date+'T12:00:00Z').toISOString().slice(0,10)!==date)throw Error('Choose a valid day.');
  storage.setItem(prefix+id,JSON.stringify({category:card.category,title:card.title,when}));
 }
 return {all,add,remove:id=>storage.removeItem(prefix+id),prefix};
}
export function calendarEntries(saved,cards,messages){
 const entries=[...saved.values()].map(e=>({...e,confirmed:true}));
 for(const card of cards){
  const id=messages[card.source-1]?.itemId;
  if(id&&!saved.has(id)&&card.category==='activity'&&card.when)entries.push({...card,itemId:id,confirmed:false});
 }
 return entries.sort((a,b)=>a.when.localeCompare(b.when));
}
export function marker(entries){
 const types=new Set(entries.filter(i=>i.confirmed).map(i=>i.category));
 if(types.size>1)return 'mixed';
 if(types.size)return [...types][0];
 return entries.length?'tentative':'';
}
