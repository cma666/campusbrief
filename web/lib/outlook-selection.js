import {sentDateFromHeaders} from './outlook.js';
import {LIMIT,TEXT_LIMIT} from './inbox-digest.js';

function officeCall(start,timeout=15000) {
 return new Promise((resolve,reject)=>{
  const timer=setTimeout(()=>reject(new Error('Outlook did not respond. Reopen CampusBrief and retry.')),timeout);
  try { start(result=>{
   clearTimeout(timer);
   if(result.status==='succeeded')resolve(result.value);
   else reject(new Error('Outlook could not read the selected messages. Check for protected messages and retry.'));
  }); } catch(e) { clearTimeout(timer);reject(e); }
 });
}

async function selectedIds(box) {
 const items=await officeCall(cb=>box.getSelectedItemsAsync(cb));
 const ids=[...new Set(items.map(item=>item.itemId))];
 if(!ids.length||ids.length>LIMIT)throw Error('In Outlook select 1 to 10 messages.');
 if(ids.some(id=>!id))throw Error('Outlook could not identify the selected messages.');
 return ids;
}

export async function readSelection(office,onProgress=()=>{}) {
 const box=office?.context?.mailbox;
 if(!office?.context?.requirements?.isSetSupported('Mailbox','1.15')||
    !box?.getSelectedItemsAsync||!box.loadItemByIdAsync)
  throw Error('This client cannot read multiple message bodies. Use a Mailbox 1.15 compatible Outlook web or desktop client.');
 const ids=await selectedIds(box);
 const messages=[];
 for(const id of ids) {
  onProgress(`Reading message ${messages.length+1} of ${ids.length}…`);
  const item=await officeCall(cb=>box.loadItemByIdAsync(id,cb));
  try {
   if(item.itemType!=='message'||typeof item.subject!=='string')throw Error('Select received messages.');
   const body=await officeCall(cb=>item.body.getAsync('text',cb));
   let date=item.dateTimeCreated?new Date(item.dateTimeCreated):null;
   if(!date||!Number.isFinite(+date)) {
    // Some Outlook multi-select loads omit the creation timestamp.
    // Use only a valid Date header; never invent a time from the subject or today.
    onProgress(`Reading the missing date for message ${messages.length+1} of ${ids.length}…`);
    const headers=typeof item.getAllInternetHeadersAsync==='function'
     ?await officeCall(cb=>item.getAllInternetHeadersAsync(cb),1500).catch(()=>null):null;
    const sent=sentDateFromHeaders(headers);
    date=sent?new Date(sent):null;
   }
   const label='Message '+(messages.length+1)+' ('+(item.subject||'No subject')+'): ';
   if(typeof body!=='string')throw Error(label+'Outlook returned no readable body.');
   messages.push({itemId:id,subject:item.subject||'(No subject)',at:date&&Number.isFinite(+date)?date.toISOString():null,body:body.slice(0,TEXT_LIMIT),limited:!body.trim()||body.length>TEXT_LIMIT});
  } finally {
   await officeCall(cb=>item.unloadAsync(cb));
  }
 }
 const current=await selectedIds(box);
 if(current.length!==ids.length||ids.some(id=>!current.includes(id)))throw Error('Your selection changed. Read it again.');
 return messages.sort((a,b)=>a.at===null?(b.at===null?0:1):b.at===null?-1:Date.parse(b.at)-Date.parse(a.at));
}
