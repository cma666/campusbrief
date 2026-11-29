// Office.js is injected by Microsoft Outlook. This adapter never uses mailbox scraping.
export function sentDateFromHeaders(raw){
 const unfolded=String(raw||'').replace(/\r?\n[ \t]+/g,' ');
 const values=[...unfolded.matchAll(/^Date:\s*(.+)$/gim)];
 if(values.length!==1)return null;
 const date=new Date(values[0][1].trim());return Number.isFinite(date.getTime())?date.toISOString():null;
}
const read=(start,timeout=15000)=>new Promise((resolve,reject)=>{
 const timer=setTimeout(()=>reject(new Error('Outlook did not respond. Reopen the message and try again.')),timeout);
 try{start(result=>{clearTimeout(timer);if(result.status==='succeeded')resolve(result.value);else reject(new Error('Outlook could not read this message. It may be protected or unavailable.'));});}catch{clearTimeout(timer);reject(new Error('This Outlook client does not expose the required message API.'));}
});
export async function readCurrentMail(office){
 const box=office?.context?.mailbox,item=box?.item;
 if(!item||item.itemType!=='message'||typeof item.subject!=='string'||!item.itemId||!item.body?.getAsync)throw new Error('Open a received email in Outlook, then choose Read current email.');
 const id=item.itemId,subject=item.subject||'(No subject)';
 const [body,headers]=await Promise.all([read(cb=>item.body.getAsync('text',cb)),typeof item.getAllInternetHeadersAsync==='function'?read(cb=>item.getAllInternetHeadersAsync(cb)).catch(()=>null):Promise.resolve(null)]);
 if(box.item?.itemId!==id)throw new Error('You switched emails while reading. Click Read current email again.');
 if(typeof body!=='string'||!body.trim())throw new Error('Outlook returned no readable body for this message.');
 if(body.length>30000)throw new Error('This email exceeds the 30,000-character prototype limit. It was not truncated or saved.');
 return {subject,body,sent_at:sentDateFromHeaders(headers),outlook_item_id:id,source_url:''};
}
export async function mailboxScope(office){
 const address=office?.context?.mailbox?.userProfile?.emailAddress;
 if(typeof address!=='string'||!address.includes('@'))throw new Error('Outlook mailbox identity is unavailable. Reopen the add-in.');
 const bytes=new TextEncoder().encode(address.trim().toLowerCase());
 return [...new Uint8Array(await crypto.subtle.digest('SHA-256',bytes))].map(x=>x.toString(16).padStart(2,'0')).join('');
}
export function initializeOffice(office,timeout=15000){return new Promise((resolve,reject)=>{
 if(!office?.onReady){reject(new Error('The Microsoft Outlook connection library did not load. Check access to appsforoffice.microsoft.com, then reopen CampusBrief from the Outlook Apps menu.'));return;}
 const timer=setTimeout(()=>reject(new Error('Outlook has not connected yet. Open a received email, then choose Retry connection.')),timeout);
 try{office.onReady(info=>{clearTimeout(timer);if(info?.host!=='Outlook')reject(new Error('Open CampusBrief from an email in Outlook to connect your mailbox.'));else resolve(office);});}catch{clearTimeout(timer);reject(new Error('Outlook could not initialize. Choose Retry connection.'));}
});}
