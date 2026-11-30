import test from 'node:test';
import assert from 'node:assert/strict';
import {readSelection} from '../web/lib/outlook-selection.js';
function fixture({date='2026-11-26T09:49:00Z',headers='Date: Thu, 26 Nov 2026 17:49:00 +0800',body='Campus announcement',headerError=false}={}) {
 let unloaded=0,headerCalls=0;
 const ok=(cb,value)=>cb({status:'succeeded',value});
 const item={itemType:'message',subject:'Announcement',dateTimeCreated:date,
  body:{getAsync:(_,cb)=>ok(cb,body)},
  getAllInternetHeadersAsync:cb=>{headerCalls++;headerError?cb({status:'failed'}):ok(cb,headers);},
  unloadAsync:cb=>{unloaded++;ok(cb);}};
 const office={context:{requirements:{isSetSupported:()=>true},mailbox:{
  getSelectedItemsAsync:cb=>ok(cb,[{itemId:'m1'}]),loadItemByIdAsync:(_,cb)=>ok(cb,item)}}};
 return {office,stats:()=>({unloaded,headerCalls})};
}
test('valid Outlook timestamp does not request headers',async()=>{
 const f=fixture();const [m]=await readSelection(f.office);assert.equal(m.at,'2026-11-26T09:49:00.000Z');assert.deepEqual(f.stats(),{unloaded:1,headerCalls:0});
});
for(const date of [null,'invalid'])test('missing or invalid timestamp falls back to timezone-aware Date header: '+date,async()=>{
 const f=fixture({date});const [m]=await readSelection(f.office);assert.equal(m.at,'2026-11-26T09:49:00.000Z');assert.deepEqual(f.stats(),{unloaded:1,headerCalls:1});
});
for(const headers of ['', 'Date: invalid', 'Date: Thu, 26 Nov 2026 17:49:00 +0800\r\nDate: Thu, 26 Nov 2026 18:49:00 +0800'])test('unusable or ambiguous date remains null without dropping message: '+headers,async()=>{
 const f=fixture({date:null,headers});const [m]=await readSelection(f.office);assert.equal(m.at,null);assert.equal(m.body,'Campus announcement');assert.equal(f.stats().unloaded,1);
});
test('header read failure remains explicit and unloads message',async()=>{const f=fixture({date:null,headerError:true});const [m]=await readSelection(f.office);assert.equal(m.at,null);assert.equal(m.body,'Campus announcement');assert.equal(f.stats().unloaded,1);});
test('missing body remains a distinct error',async()=>{const f=fixture({body:null});await assert.rejects(readSelection(f.office),/no readable body/);assert.equal(f.stats().unloaded,1);});
test('ten-message batch retains every source when later timestamps are missing',async()=>{
 const ids=Array.from({length:10},(_,i)=>'mail-'+i),ok=(cb,value)=>cb({status:'succeeded',value});let active=0;
 const box={getSelectedItemsAsync:cb=>ok(cb,ids.map(itemId=>({itemId}))),loadItemByIdAsync:(id,cb)=>{
  assert.equal(active++,0);const i=ids.indexOf(id);
  ok(cb,{itemType:'message',subject:'Subject '+i,dateTimeCreated:i<5?new Date('2026-11-28T08:00:00Z'):null,
   body:{getAsync:(_,done)=>ok(done,'Body '+i)},unloadAsync:done=>{active--;ok(done);}});
 }};
 const result=await readSelection({context:{mailbox:box,requirements:{isSetSupported:()=>true}}});
 assert.equal(result.length,10);assert.equal(result.filter(m=>m.at===null).length,5);
 assert.deepEqual(new Set(result.map(m=>m.itemId)),new Set(ids));assert.equal(active,0);
 for(const m of result)assert.equal(m.body,'Body '+ids.indexOf(m.itemId));
});
