// B0: "just call the API". A plain prompt a student might write, without CampusBrief's
// lane definitions, quoting rules, cutoff handling or validator. Same model, temperature,
// JSON mode, 10 emails per call and 3,000-character body limit as the add-in, so the only
// difference is our prompt engineering and checks.
// The prompt below was frozen on 2026-11-29 before any B0 result was seen. Do not tune it
// on results.
import fs from 'node:fs/promises';
const here=new URL('.',import.meta.url);
const LABELS=process.env.LABELS||'labels-team.json',OUT=process.env.OUT||'results-naive-team.json';
const labels=JSON.parse(await fs.readFile(new URL(LABELS,here),'utf8')).map((l,i)=>({...l,no:i+1}));
let key=process.env.DEEPSEEK_API_KEY||'';
if(!key){const {createInterface}=await import('node:readline');const rl=createInterface({input:process.stdin});key=await new Promise(r=>rl.once('line',l=>{rl.close();r(l.trim());}));}
if(!key){console.error('No key provided.');process.exit(1);}

export const NAIVE_PROMPT='For each email below, give its category (one of: notification, activity, assignments, personal), '+
 'whether the student needs to sign up (true or false), and the most important date in YYYY-MM-DD format, or null if there is none. '+
 'Reply in JSON: {"items":[{"id":1,"category":"...","signup":false,"date":null}]}';

const results=[],batches=[];
for(let s=0;s<labels.length;s+=10){
 const group=labels.slice(s,s+10);
 const emails=group.map((l,i)=>({id:i+1,subject:l.subject,received:l.at,body:String(l.body).slice(0,3000)}));
 const body={model:'deepseek-flash',thinking:{type:'disabled'},temperature:0,max_tokens:2800,response_format:{type:'json_object'},
  messages:[{role:'system',content:'You help a university student manage school email.'},{role:'user',content:NAIVE_PROMPT+'\n\nEmails:\n'+JSON.stringify(emails)}]};
 let ok=false;
 for(let attempt=1;attempt<=2&&!ok;attempt++){
  try{
   const r=await fetch('https://api.deepseek.com/chat/completions',{method:'POST',headers:{'Content-Type':'application/json',Authorization:'Bearer '+key},body:JSON.stringify(body)});
   if(!r.ok)throw Error('HTTP '+r.status);
   const data=await r.json(),items=JSON.parse(data.choices[0].message.content).items;
   if(!Array.isArray(items))throw Error('no items');
   for(const [i,l] of group.entries()){
    const it=items.find(x=>Number(x.id)===i+1)||{};
    const cat=String(it.category||'').trim().toLowerCase();
    results.push({no:l.no,category:['notification','activity','assignments','personal'].includes(cat)?cat:'notification',rawCategory:cat,
     signup:it.signup===true,date:typeof it.date==='string'&&/^\d{4}-\d{2}-\d{2}$/.test(it.date)?it.date:null});
   }
   batches.push({start:s+1,ok:true,usage:data.usage});ok=true;
  }catch(e){batches.push({start:s+1,ok:false,error:e.message});}
 }
 if(!ok)for(const l of group)results.push({no:l.no,failed:true});
 process.stdout.write(`batch ${s/10+1}/${Math.ceil(labels.length/10)}: ${ok?'ok':'fail'}\n`);
}
await fs.writeFile(new URL(OUT,here),JSON.stringify({prompt:NAIVE_PROMPT,batches,results},null,1));
console.log('wrote',OUT,'failed emails:',results.filter(r=>r.failed).length);
