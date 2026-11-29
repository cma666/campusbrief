import {LIMIT,TEXT_LIMIT} from './inbox-digest.js';

function officeCall(start) {
 return new Promise((resolve,reject)=>start(result=>{
  if(result.status==='succeeded')resolve(result.value);
  else reject(new Error('Outlook could not read the selected messages. Check for protected messages and retry.'));
 }));
}

async function selectedIds(box) {
 const items=await officeCall(cb=>box.getSelectedItemsAsync(cb));
 const ids=[...new Set(items.map(item=>item.itemId))];
 if(!ids.length||ids.length>LIMIT)throw Error('In Outlook select 1 to 10 messages.');
 if(ids.some(id=>!id))throw Error('Outlook could not identify the selected messages.');
 return ids;
}

export async function readSelection(office) {
 const box=office?.context?.mailbox;
 if(!office?.context?.requirements?.isSetSupported('Mailbox','1.15')||
    !box?.getSelectedItemsAsync||!box.loadItemByIdAsync)
  throw Error('This client cannot read multiple message bodies. Use a Mailbox 1.15 compatible Outlook web or desktop client.');
 const ids=await selectedIds(box);
 const messages=[];
 for(const id of ids) {
  const item=await officeCall(cb=>box.loadItemByIdAsync(id,cb));
  try {
   if(item.itemType!=='message'||typeof item.subject!=='string')throw Error('Select received messages.');
   const body=await officeCall(cb=>item.body.getAsync('text',cb));
   const date=new Date(item.dateTimeCreated);
   if(!item.dateTimeCreated||!Number.isFinite(+date)||typeof body!=='string')throw Error('The message time or body is unavailable.');
   messages.push({itemId:id,subject:item.subject||'(No subject)',at:date.toISOString(),body:body.slice(0,TEXT_LIMIT),limited:!body.trim()||body.length>TEXT_LIMIT});
  } finally {
   await officeCall(cb=>item.unloadAsync(cb));
  }
 }
 const current=await selectedIds(box);
 if(current.length!==ids.length||ids.some(id=>!current.includes(id)))throw Error('Your selection changed. Read it again.');
 return messages.sort((a,b)=>Date.parse(b.at)-Date.parse(a.at));
}
