import test from 'node:test';
import assert from 'node:assert/strict';
import {checkedDigest,digestPayload} from '../web/lib/inbox-digest.js';
import {plannerStore,calendarEntries,marker,monthCells,messageLink} from '../web/lib/schedule.js';
import {readSelection} from '../web/lib/outlook-selection.js';
const mails=['Library repairs','Register for Friday','Exam announcement','A personal note'].map((subject,i)=>({subject,at:'2026-11-04T08:00:00Z',body:['No reply needed.','Register for 9 November 2026 at 2 pm.','Exam on 12 November 2026.','Can we talk this afternoon?'][i],itemId:'private-'+i}));
const raw={overview:'There is one exam and one optional event.',items:['notification','activity','assignments','personal'].map((category,i)=>({source:i+1,title:mails[i].subject,summary:'Short English summary.',category,registration:true,dateQuote:[null,'9 November 2026 at 2 pm','12 November 2026',null][i]}))};
test('Classifies every source once and validates calendar evidence',()=>{
 const {items}=checkedDigest(raw,mails);assert.deepEqual(items.map(i=>i.registration),[false,true,false,false]);assert.equal(items[1].when,'2026-11-09T14:00+08:00');assert.equal(items[2].when,'2026-11-12');
 for(const dateQuote of ['8 November 2026','2026-11-04','',null]){const changed=structuredClone(raw);changed.items[1].dateQuote=dateQuote;assert.equal(checkedDigest(changed,mails).items[1].when,null);}
});
test('Rejects incomplete, duplicate, and out-of-range sources',()=>{
 for(const n of [0,2,5]){const x=structuredClone(raw);x.items[0].source=n;assert.throws(()=>checkedDigest(x,mails));}assert.throws(()=>checkedDigest({...raw,items:[]},mails));
});
test('Month grid aligns weekdays and leap days',()=>{assert.equal(monthCells(2024,1)[4],'2024-02-01');assert.equal(monthCells(2024,1).at(-1),'2024-02-29');});
test('Ten source links survive sorting but never leave the device',async()=>{
 const ids=Array.from({length:10},(_,i)=>String(i+1)),ok=(cb,value)=>cb({status:'succeeded',value});let loaded=0;
 const box={getSelectedItemsAsync:cb=>ok(cb,ids.map(itemId=>({itemId}))),loadItemByIdAsync:(itemId,cb)=>{assert.equal(loaded++,0);ok(cb,{itemType:'message',subject:'Mail',dateTimeCreated:new Date(2026,10,+itemId),body:{getAsync:(_,fn)=>ok(fn,'a'.repeat(4000))},unloadAsync:fn=>{loaded--;ok(fn);}});}};
 const selection=await readSelection({context:{mailbox:box,requirements:{isSetSupported:()=>true}}});assert.equal(selection[0].itemId,'10');assert.equal(selection[9].itemId,'1');const input=JSON.parse(digestPayload(selection).messages[1].content);assert.equal(input.length,10);assert.equal(input[0].body.length,3000);assert.equal(input[0].itemId,undefined);
});

function memoryStorage(){
 const values=new Map();
 return {get length(){return values.size;},key:n=>[...values.keys()][n],getItem:key=>values.get(key)??null,setItem:(k,v)=>values.set(k,v),removeItem:k=>values.delete(k)};
}
test('Unconfirmed events are dashed and assignments need an explicit add',()=>{
 const {items}=checkedDigest(raw,mails);
 const upcoming=calendarEntries(new Map(),items,mails);
 assert.equal(upcoming.length,1);
 assert.equal(marker(upcoming),'tentative');
 assert.equal(upcoming[0].itemId,mails[1].itemId);
 assert.equal(marker([]),'');
});
test('Confirmed events persist across selections and reloads, and remain mailbox-specific',()=>{
 const storage=memoryStorage(),store=plannerStore(storage,'student'),other=plannerStore(storage,'other');
 const {items}=checkedDigest(raw,mails),activity=items[1],assignment=items[2],date=activity.when;
 store.add('a',activity,date);store.add('a',activity,date);
 const restored=plannerStore(storage,'student');
 assert.equal(other.all().size,0);
 assert.equal(restored.all().size,1);
 assert.equal(marker(calendarEntries(restored.all(),[],[])),'activity');
 restored.add('b',assignment,date);
 assert.equal(marker(calendarEntries(store.all(),[],[])),'mixed');
 restored.remove('a');assert.equal(marker(calendarEntries(store.all(),[],[])),'assignments');
 restored.remove('b');assert.equal(store.all().size,0);
});
test('Removing a confirmed activity restores its dashed marker only while selected',()=>{
 const storage=memoryStorage(),store=plannerStore(storage,'student'),{items}=checkedDigest(raw,mails);
 store.add(mails[1].itemId,items[1],items[1].when);
 assert.equal(calendarEntries(store.all(),items,mails).length,1);
 store.remove(mails[1].itemId);
 assert.equal(marker(calendarEntries(store.all(),items,mails)),'tentative');
 assert.equal(marker(calendarEntries(store.all(),[],[])),'');
 assert.throws(()=>store.add('a',items[1],null));
 assert.throws(()=>store.add('a',items[1],'2026-02-30'));
 assert.throws(()=>store.add('x',items[0],'2026-11-10'));
 assert.equal(messageLink('a/b+c='),'https://outlook.cloud.microsoft/mail/deeplink/read/a%2Fb%2Bc%3D');
});
test('Mixed-case labels retain date and signup checks, unknown labels fail explicitly',()=>{
 const changed=structuredClone(raw);
 changed.items.forEach(x=>{x.category=' '+x.category.toUpperCase()+' ';});
 assert.deepEqual(checkedDigest(changed,mails),checkedDigest(raw,mails));
 changed.items[0].category='newsletter';
 assert.throws(()=>checkedDigest(changed,mails),{code:'category'});
});
