// Replays the stored model answers (dateQuote) through the current date parser and
// validator, so a parser fix can be measured without calling the API again.
// Truth for a labelled range is its FIRST day, found by a separate regex.
import fs from 'node:fs/promises';
import {dateMentions} from '../web/lib/dates.js';
import {supportsEventDate} from '../web/lib/card-evidence.js';
const here=new URL('.',import.meta.url);
const data=JSON.parse(await fs.readFile(new URL('results.json',here),'utf8'));
const labels=JSON.parse(await fs.readFile(new URL('labels.json',here),'utf8'));
const months='january february march april may june july august september october november december'.split(' ');
const mailYear=at=>new Date(Date.parse(at)+28800000).toISOString().slice(0,4);
const firstDay=(line,at)=>{
 const m=line.match(/\b(\d{1,2})\s*(?:-|–|—|to)\s*\d{1,2}\s+([A-Za-z]+)\.?(?:\s+(20\d\d))?\b/);
 if(m)return `${m[3]||mailYear(at)}-${String(months.findIndex(x=>x.startsWith(m[2].toLowerCase().slice(0,3)))+1).padStart(2,'0')}-${m[1].padStart(2,'0')}`;
 const found=dateMentions(line,at);return found.length===1?found[0].value.slice(0,10):null;
};
const rows=[];
for(const r of data.results){
 if(r.failed||!['activity','assignments'].includes(r.label)||!r.labelDate)continue;
 const lines=String(r.labelDate).split('\n').filter(Boolean);if(lines.length!==1)continue;
 const mail=labels[r.no-1],truth=firstDay(lines[0],mail.at);if(!truth)continue;
 let when=null;const quote=r.dateQuote;
 if(['activity','assignments'].includes(r.category)&&typeof quote==='string'&&quote.length<=180&&quote.trim()&&[mail.subject,mail.body].some(s=>s.includes(quote))){
  const dates=dateMentions(quote,mail.at);
  if(dates.length===1&&(r.category!=='activity'||supportsEventDate(mail,quote,dates[0])))when=dates[0].value;
 }
 const got=when?when.slice(0,10):null;
 rows.push({no:r.no,truth,before:r.when?r.when.slice(0,10):null,after:got,outcome:got===null?'abstained':got===truth?'correct':'wrong'});
}
const n=k=>rows.filter(x=>x.outcome===k).length;
const nb=k=>rows.filter(x=>(x.before===null?'abstained':x.before===x.truth?'correct':'wrong')===k).length;
data.summary.datesStrict={n:rows.length,correct:nb('correct'),wrong:nb('wrong'),abstained:nb('abstained'),note:'model output as run, graded against the first day of each labelled range'};
data.summary.datesAfterFix={n:rows.length,correct:n('correct'),wrong:n('wrong'),abstained:n('abstained'),changed:rows.filter(x=>x.before!==x.after)};
await fs.writeFile(new URL('results.json',here),JSON.stringify(data,null,1));
console.log({before:data.summary.datesStrict,after:{...data.summary.datesAfterFix,changed:data.summary.datesAfterFix.changed.map(x=>x.no)}});
