import test from 'node:test';
import assert from 'node:assert/strict';
import http from 'node:http';
import {createHandler} from '../server.mjs';

test('HTTP diagnostics distinguish provider and validation failures without returning mail content',async()=>{
 let handler,provider;
 const server=http.createServer((req,res)=>handler(req,res));
 await new Promise(resolve=>server.listen(0,'127.0.0.1',resolve));
 const origin='http://127.0.0.1:'+server.address().port;
 handler=createHandler({origin,summaryKey:()=>'test',fetcher:()=>provider()});
 const messages=[{subject:'Fixture',body:'Fixture body',at:'2027-03-02T10:00:00Z'}];
 const good={overview:'One note.',items:[{source:1,category:'PERSONAL',title:'A note',summary:'A short note.'}]};
 const wire=(content,finish_reason='stop')=>Response.json({choices:[{finish_reason,message:{content}}]});
 try{
  const cases=[
   [()=>wire(JSON.stringify(good)),200,undefined],
   [()=>wire(JSON.stringify({...good,items:[]})),502,'coverage'],
   [()=>wire(JSON.stringify({...good,items:[{...good.items[0],category:'foo'}]})),502,'category'],
   [()=>wire(JSON.stringify({...good,items:[{...good.items[0],source:2}]})),502,'source'],
   [()=>wire(JSON.stringify({...good,items:[{...good.items[0],summary:''}]})),502,'card_text'],
   [()=>wire('not json'),502,'invalid_json'],
   [()=>wire('{}','length'),502,'incomplete'],
   [()=>new Response('{}',{status:429}),502,'provider_http'],
   [()=>{throw new DOMException('Aborted','AbortError');},504,'timeout'],
   [()=>{throw new Error('Fixture body');},502,'upstream']
  ];
  for(const [fn,status,code] of cases){
   provider=fn;
   const r=await fetch(origin+'/api/inbox-brief',{method:'POST',headers:{Origin:origin,'Content-Type':'application/json'},body:JSON.stringify({messages,consent:true})});
   const value=await r.json();assert.equal(r.status,status);assert.equal(value.code,code);
   if(code)assert.ok(!JSON.stringify(value).includes('Fixture body'));
  }
 }finally{await new Promise(resolve=>server.close(resolve));}
});
