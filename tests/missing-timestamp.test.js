import test from 'node:test';
import assert from 'node:assert/strict';
import http from 'node:http';
import {digestInput,checkedDigest} from '../web/lib/inbox-digest.js';
import {dateMentions,weekdaySuggestions} from '../web/lib/dates.js';
import {createHandler} from '../server.mjs';
const mail={subject:'Assignment',body:'Submit the report by 30 November 2026 at 5 pm.',at:null};
const raw=quote=>({overview:'Submit the report.',items:[{source:1,category:'assignments',title:'Report',summary:mail.body,evidenceQuote:mail.body,dateQuote:quote}]});
test('unknown timestamp is retained, other malformed timestamps rejected',()=>{
 assert.equal(digestInput([mail])[0].at,null);
 for(const at of [undefined,'','invalid',123])assert.throws(()=>digestInput([{...mail,at}]));
});
test('unknown message date still permits explicit year and time evidence',()=>{
 assert.equal(checkedDigest(raw('30 November 2026 at 5 pm'),[mail]).items[0].when,'2026-11-30T17:00+08:00');
});
test('unknown message date never anchors relative or yearless dates to 1970 or today',()=>{
 for(const text of ['today','tomorrow at 5 pm','30 November','November 30','21–22 December']){
  const mentions=dateMentions(text,null);assert.ok(mentions.length);assert.ok(mentions.every(x=>x.value===null));
  assert.equal(checkedDigest(raw(text),[{...mail,body:'Submit '+text}]).items[0].when,null);
 }
 assert.deepEqual(weekdaySuggestions('this Monday',null),[]);
});
test('HTTP brief accepts a null timestamp and preserves it in the provider request',async()=>{
 let handler;
 const server=http.createServer((req,res)=>handler(req,res));
 await new Promise(resolve=>server.listen(0,'127.0.0.1',resolve));
 const origin='http://127.0.0.1:'+server.address().port;
 handler=createHandler({origin,summaryKey:()=>'test',fetcher:async(_url,init)=>{
  const request=JSON.parse(init.body);assert.equal(JSON.parse(request.messages[1].content)[0].at,null);
  return Response.json({choices:[{finish_reason:'stop',message:{content:JSON.stringify(raw('30 November 2026 at 5 pm'))}}]});
 }});
 try{const r=await fetch(origin+'/api/inbox-brief',{method:'POST',headers:{Origin:origin,'Content-Type':'application/json'},body:JSON.stringify({consent:true,messages:[mail]})});
 assert.equal(r.status,200);assert.equal((await r.json()).items[0].when,'2026-11-30T17:00+08:00');
 }finally{await new Promise(resolve=>server.close(resolve));}
});
