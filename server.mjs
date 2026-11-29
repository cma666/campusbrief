import {digestPayload,checkedDigest,BriefFormatError} from './web/lib/inbox-digest.js';
import https from 'node:https';
import http from 'node:http';
import fs from 'node:fs/promises';
import path from 'node:path';
import {fileURLToPath} from 'node:url';
const root=path.dirname(fileURLToPath(import.meta.url)),web=path.join(root,'web');
const types={'.html':'text/html; charset=utf-8','.js':'text/javascript; charset=utf-8','.css':'text/css; charset=utf-8','.json':'application/json','.png':'image/png','.xml':'application/xml'};
export function createHandler({origin='https://localhost:3444',fetcher=fetch,api=true,summaryKey=()=>process.env.DEEPSEEK_API_KEY||process.env.CAMPUSBRIEF_DEEPSEEK_API_KEY||''}={}){
 let busy=0;
 return async(req,res)=>{
  const send=(status,data)=>{res.writeHead(status,{'Content-Type':'application/json','Cache-Control':'no-store'});res.end(JSON.stringify(data));};
  res.setHeader('X-Content-Type-Options','nosniff');res.setHeader('Referrer-Policy','no-referrer');
  if(req.headers.host!==new URL(origin).host)return send(403,{error:'Unrecognized host.'});
  const url=new URL(req.url,origin);
  if(url.pathname==='/api/summary-status'){
   if(req.method!=='POST'||req.headers.origin!==origin)return send(403,{error:'Open from CampusBrief.'});
   return send(200,{configured:api&&!!summaryKey()});
  }
  if(url.pathname==='/api/inbox-brief'){
   if(!api)return send(403,{error:'API disabled in preview.'});
   if(req.method!=='POST'||req.headers.origin!==origin)return send(403,{error:'Open analysis from the CampusBrief Outlook pane.'});
   if(!String(req.headers['content-type']).startsWith('application/json'))return send(415,{error:'JSON required.'});
   const key=summaryKey();
   if(!key)return send(401,{error:'Restart the local service with your DeepSeek key.'});
   if(busy>=3)return send(429,{error:'Three analyses are already running. Try again shortly.'});
   busy++;
   let timer;try{
    let body='',size=0;for await(const chunk of req){size+=chunk.length;if(size>200000){send(413,{error:'Email request is too large.'});return;}body+=chunk;}
    let input;try{input=JSON.parse(body);}catch{return send(400,{error:'Invalid request.'});}
    if(input?.consent!==true)return send(400,{error:'Confirm sending this email to DeepSeek.'});
    let payload;try{payload=digestPayload(input.messages);}catch(e){return send(400,{error:e.message});}
    const ctl=new AbortController();timer=setTimeout(()=>ctl.abort(),25000);
    const r=await fetcher('https://api.deepseek.com/chat/completions',{method:'POST',signal:ctl.signal,headers:{'Content-Type':'application/json',Authorization:'Bearer '+key},body:JSON.stringify(payload)});
    if(!r.ok)return send(502,{code:'provider_http',error:`DeepSeek returned HTTP ${r.status}. Saved suggestions are unchanged.`});
    const data=await r.json(),choice=data.choices?.[0];if(choice?.finish_reason!=='stop')return send(502,{code:'incomplete',error:'The model response was incomplete. Saved suggestions are unchanged.'});
    const result=JSON.parse(choice.message.content);if(!result||Array.isArray(result)||typeof result!=='object')return send(502,{code:'invalid_json',error:'The model returned an invalid JSON object.'});
    send(200,checkedDigest(result,input.messages));
   }catch(e){
    if(e instanceof BriefFormatError)send(502,{code:e.code,error:e.message});
    else if(e instanceof SyntaxError)send(502,{code:'invalid_json',error:'The model returned unreadable JSON. Refresh to retry.'});
    else if(e.name==='AbortError')send(504,{code:'timeout',error:'DeepSeek timed out. Refresh to retry.'});
    else send(502,{code:'upstream',error:'Could not complete the DeepSeek request. Check the connection and retry.'});
   }finally{clearTimeout(timer);busy--;}
   return;
  }
  if(!['GET','HEAD'].includes(req.method))return send(405,{error:'Method not allowed.'});
  let rel;try{rel=decodeURIComponent(url.pathname);}catch{return send(400,{error:'Invalid path.'});}
  const file=path.resolve(web,'.'+(rel==='/'?'/workspace.html':rel));
  if(!file.startsWith(web+path.sep)||rel.split('/').some(x=>x.startsWith('.')))return send(404,{error:'Not found.'});
  // Outlook's MicrosoftAjax runtime evaluates culture JSON when the task pane opens in Chrome.
  const selectionPane=api && rel==='/workspace.html' && url.searchParams.get('selection')==='1' && url.searchParams.get('preview')!=='1';
  const sdkEval=selectionPane?" 'unsafe-eval'":'';
  try{const bytes=await fs.readFile(file);res.writeHead(200,{'Content-Type':types[path.extname(file)]||'application/octet-stream','Cache-Control':'no-store','Content-Security-Policy':"default-src 'self'; script-src 'self' https://appsforoffice.microsoft.com"+sdkEval+"; style-src 'self'; img-src 'self' data:; connect-src 'self' https://appsforoffice.microsoft.com; frame-src 'self'; object-src 'none'; base-uri 'self'"});res.end(req.method==='HEAD'?undefined:bytes);}catch{send(404,{error:'Not found.'});}
 };
}
if(process.argv[1]&&path.resolve(process.argv[1])===fileURLToPath(import.meta.url)){
 const preview=process.argv.includes('--preview'),port=preview?8767:3444,origin=(preview?'http':'https')+'://localhost:'+port;
 try{
 let runtimeKey='';
 if(!preview&&process.argv.includes('--key-stdin')){const {createInterface}=await import('node:readline');const lines=createInterface({input:process.stdin});runtimeKey=await new Promise(resolve=>lines.once('line',line=>{lines.close();resolve(line.trim());}));}
 const server=preview?http.createServer(createHandler({origin,api:false})):https.createServer({key:await fs.readFile(path.join(root,'certs/localhost.key')),cert:await fs.readFile(path.join(root,'certs/localhost.crt'))},createHandler({origin,summaryKey:()=>runtimeKey||process.env.DEEPSEEK_API_KEY||process.env.CAMPUSBRIEF_DEEPSEEK_API_KEY||''}));
 server.requestTimeout=30000;server.headersTimeout=10000;server.listen(port,'127.0.0.1',()=>console.log('CampusBrief '+(preview?'UI preview (no mailbox/API)':'Outlook development service')+': '+origin+'/workspace.html'+(preview?'?preview=1':'')));
 }catch{console.error('Local certificate missing. Run the certificate setup in the installation guide.');process.exitCode=1;}
}
