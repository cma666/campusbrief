// Offline evaluation of the CampusBrief pipeline against the 100 hand-reviewed labels.
// Uses the exact production prompt (digestPayload) and validator (checkedDigest).
// Key comes from DEEPSEEK_API_KEY or one line on stdin; it is never printed or saved.
import fs from 'node:fs/promises';
import {digestPayload,checkedDigest} from '../web/lib/inbox-digest.js';
import {dateMentions} from '../web/lib/dates.js';

const here=new URL('.',import.meta.url);
const LABELS=process.env.LABELS||'labels.json',OUT=process.env.OUT||'results.json';
const labels=JSON.parse(await fs.readFile(new URL(LABELS,here),'utf8')).map((l,i)=>({...l,no:i+1}));
let key=process.env.DEEPSEEK_API_KEY||'';
if(!key){const {createInterface}=await import('node:readline');const rl=createInterface({input:process.stdin});key=await new Promise(r=>rl.once('line',l=>{rl.close();r(l.trim());}));}
if(!key){console.error('No key provided.');process.exit(1);}

const BATCH=10,results=[],batches=[];
for(let s=0;s<labels.length;s+=BATCH){
 const group=labels.slice(s,s+BATCH),mails=group.map(l=>({subject:l.subject,body:l.body,at:l.at}));
 let record={start:s+1,attempts:[]};
 for(let attempt=1;attempt<=2;attempt++){
  const t0=Date.now();
  try{
   const r=await fetch('https://api.deepseek.com/chat/completions',{method:'POST',headers:{'Content-Type':'application/json',Authorization:'Bearer '+key},body:JSON.stringify(digestPayload(mails))});
   if(!r.ok)throw Object.assign(Error('HTTP '+r.status),{code:'provider_http'});
   const data=await r.json(),choice=data.choices?.[0];
   if(choice?.finish_reason!=='stop')throw Object.assign(Error('incomplete'),{code:'incomplete'});
   const raw=JSON.parse(choice.message.content);
   const checked=checkedDigest(raw,mails);
   record.attempts.push({ok:true,ms:Date.now()-t0,usage:data.usage});
   for(const item of checked.items){
    const label=group[item.source-1],rawItem=raw.items.find(i=>i.source===item.source);
    results.push({no:label.no,subject:label.subject,label:label.category,labelSignup:label.signup,labelDate:label.date,
     rawCategory:String(rawItem.category).trim().toLowerCase(),rawRegistration:rawItem.registration===true,category:item.category,registration:item.registration,when:item.when,
     dateQuote:rawItem.dateQuote??null,title:item.title,summary:item.summary});
   }
   break;
  }catch(e){
   record.attempts.push({ok:false,ms:Date.now()-t0,code:e.code||e.name,message:e.message});
   if(attempt===2)for(const l of group)results.push({no:l.no,subject:l.subject,label:l.category,failed:true});
  }
 }
 batches.push(record);
 process.stdout.write(`batch ${s/BATCH+1}/${Math.ceil(labels.length/BATCH)}: ${record.attempts.map(a=>a.ok?'ok':'fail('+a.code+')').join(', ')}\n`);
}

// ---- metrics ----
const cats=['notification','activity','assignments','personal'];
const scored=results.filter(r=>!r.failed);
const confusion=Object.fromEntries(cats.map(a=>[a,Object.fromEntries(cats.map(b=>[b,0]))]));
for(const r of scored)confusion[r.label][r.category]++;
const acc=f=>scored.filter(r=>r[f]===r.label).length/scored.length;
const perClass=cats.map(c=>{
 const tp=confusion[c][c],fp=cats.reduce((n,o)=>n+(o!==c?confusion[o][c]:0),0),fn=cats.reduce((n,o)=>n+(o!==c?confusion[c][o]:0),0);
 const p=tp+fp?tp/(tp+fp):0,rc=tp+fn?tp/(tp+fn):0;return {category:c,support:tp+fn,precision:p,recall:rc,f1:p+rc?2*p*rc/(p+rc):0};
});
// Signup: only activities with a definite Yes/No label.
const signupSet=scored.filter(r=>r.label==='activity'&&['Yes','No'].includes(r.labelSignup));
const signup={n:signupSet.length,correct:signupSet.filter(r=>r.registration===(r.labelSignup==='Yes')).length,
 falseYes:signupSet.filter(r=>r.registration&&r.labelSignup==='No').length,missedYes:signupSet.filter(r=>!r.registration&&r.labelSignup==='Yes').length};
// Dates: labels with exactly one parseable date, for activity/assignment emails.
const dateSet=[];
for(const r of scored){
 if(!['activity','assignments'].includes(r.label)||!r.labelDate)continue;
 const lines=String(r.labelDate).split('\n').filter(Boolean);if(lines.length!==1)continue;
 const found=dateMentions(lines[0],labels[r.no-1].at);if(found.length!==1)continue;
 const truth=found[0].value.slice(0,10),got=r.when?r.when.slice(0,10):null;
 dateSet.push({no:r.no,truth,got,outcome:got===null?'abstained':got===truth?'correct':'wrong'});
}
const count=(arr,k)=>arr.filter(x=>x.outcome===k).length;
const dates={n:dateSet.length,correct:count(dateSet,'correct'),wrong:count(dateSet,'wrong'),abstained:count(dateSet,'abstained')};
const usage=batches.flatMap(b=>b.attempts).filter(a=>a.usage).reduce((s,a)=>({prompt:s.prompt+a.usage.prompt_tokens,completion:s.completion+a.usage.completion_tokens}),{prompt:0,completion:0});
const latencies=batches.flatMap(b=>b.attempts).filter(a=>a.ok).map(a=>a.ms).sort((a,b)=>a-b);
const summary={runAt:new Date().toISOString(),emails:labels.length,scored:scored.length,failedEmails:results.length-scored.length,
 validatorRejections:batches.flatMap(b=>b.attempts).filter(a=>!a.ok).map(a=>a.code),
 categoryAccuracy:acc('category'),rawModelAccuracy:acc('rawCategory'),guardrailChanged:scored.filter(r=>r.rawCategory!==r.category).length,
 perClass,confusion,signup,dates,usage,latencyMs:{median:latencies[Math.floor(latencies.length/2)],max:latencies.at(-1)},
 errors:scored.filter(r=>r.category!==r.label).map(r=>({no:r.no,subject:r.subject,label:r.label,got:r.category,raw:r.rawCategory}))};
await fs.writeFile(new URL(OUT,here),JSON.stringify({summary,batches,results},null,1));
console.log(JSON.stringify({...summary,errors:summary.errors.length},null,1));
