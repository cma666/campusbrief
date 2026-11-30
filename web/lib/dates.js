const pad=n=>String(n).padStart(2,'0');
export function hkDate(now=new Date()){return new Date(now.getTime()+28800000).toISOString().slice(0,10);}
export function hkInput(now=new Date()){return new Date(now.getTime()+28800000).toISOString().slice(0,16);}
export function normalizeDeadline(value){
 if(value===null||value==='')return null;
 if(typeof value!=='string')throw new Error('Use an ISO date or a date and time with timezone.');
 if(/^\d{4}-\d{2}-\d{2}$/.test(value)){
  const d=new Date(value+'T00:00:00Z');if(!Number.isFinite(d.getTime())||d.toISOString().slice(0,10)!==value)throw new Error('Invalid calendar date.');return value;
 }
 if(!/^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}(?::\d{2}(?:\.\d{1,3})?)?(Z|[+-]\d{2}:\d{2})$/.test(value))throw new Error('A timed deadline needs a timezone, e.g. +08:00.');
 normalizeDeadline(value.slice(0,10));
 const d=new Date(value);if(!Number.isFinite(d.getTime()))throw new Error('Invalid date or time.');
 return new Date(d.getTime()+28800000).toISOString().slice(0,16)+'+08:00';
}
const monthNames=['january','february','march','april','may','june','july','august','september','october','november','december'];
const monthPattern='January|February|March|April|May|June|July|August|September|October|November|December|Jan|Feb|Mar|Apr|Jun|Jul|Aug|Sept|Sep|Oct|Nov|Dec';
const monthNumber=name=>monthNames.findIndex(m=>m.startsWith(name.toLowerCase().replace('.','').slice(0,3)))+1;
// Keep source order and uncertainty metadata. Dates with an inferred year never become deadlines automatically.
export function dateMentions(text,sent){
 const base=sent?new Date(sent):null,hasBase=base!==null&&Number.isFinite(+base);
 const found=[],year=hasBase?hkDate(base).slice(0,4):null;
 const push=(m,date,explicitYear=true)=>found.push({start:m.index,end:m.index+m[0].length,text:m[0],date,explicitYear});
 for(const m of text.matchAll(/\b(20\d\d-\d{2}-\d{2})(?=$|T|\W)/g))push(m,m[1]);
 // Same-month ranges ("21-22 December 2026") start on the first day. The whole span is
 // one mention, so the end day is not read as a second date. "Day 1 – 21 December" is
 // a label followed by a date, not a range.
 for(const m of text.matchAll(new RegExp(`\\b(\\d{1,2})(?:st|nd|rd|th)?\\s*(?:-|–|—|to)\\s*(\\d{1,2})(?:st|nd|rd|th)?\\s+(${monthPattern})\\.?(?:[ ,]+(20\\d\\d))?\\b`,'gi'))){
  if(/\b(?:day|week|lecture|session|no|part|round|phase|stage|group|level|year|room|step|chapter|lesson|module|unit)\.?\s*$/i.test(text.slice(0,m.index))||Number(m[1])>=Number(m[2]))continue;
  push(m,`${m[4]||year}-${pad(monthNumber(m[3]))}-${pad(m[1])}`,!!m[4]);
 }
 for(const m of text.matchAll(new RegExp(`\\b(\\d{1,2})(?:st|nd|rd|th)?\\s+(${monthPattern})\\.?(?:[ ,]+(20\\d\\d))?\\b`,'gi')))push(m,`${m[3]||year}-${pad(monthNumber(m[2]))}-${pad(m[1])}`,!!m[3]);
 for(const m of text.matchAll(new RegExp(`\\b(${monthPattern})\\.?\\s+(\\d{1,2})(?:st|nd|rd|th)?(?:[ ,]+(20\\d\\d))?\\b`,'gi')))push(m,`${m[3]||year}-${pad(monthNumber(m[1]))}-${pad(m[2])}`,!!m[3]);
 for(const m of text.matchAll(/\b(today|tomorrow)\b/gi)){if(!hasBase){push(m,null,false);continue;}const d=new Date(base);if(m[1].toLowerCase()==='tomorrow')d.setTime(d.getTime()+86400000);push(m,hkDate(d));}
 const out=[];
 for(const f of found.sort((a,b)=>a.start-b.start)){
  if(out.some(x=>f.start<x.end&&f.end>x.start))continue;
  const result={...f,value:null,problem:null};
  try{
   if(!hasBase&&!f.explicitYear)throw new Error('Message date unavailable. Confirm this date manually.');
   normalizeDeadline(f.date);const tail=text.slice(f.end);
   const time=tail.match(/^[\s,]*(?:\((?:Mon(?:day)?|Tue(?:sday)?|Wed(?:nesday)?|Thu(?:rsday)?|Fri(?:day)?|Sat(?:urday)?|Sun(?:day)?)\)\s*)?(?:at\s+|T)?(?:(\d{1,2}):(\d{2})(?:\s*(a\.?m\.?|p\.?m\.?))?|(\d{1,2})\s*(a\.?m\.?|p\.?m\.?)|\b(noon|midnight))\b/i);
   let value=f.date;
   const prefix=text.slice(0,f.start).match(/(\d{1,2}):(\d{2})(?:\s+(HKT|UTC|GMT|PST|PDT|EST|EDT|CST|CET|JST))?\s*,\s*$/i);
   if(prefix){
    if(time)throw new Error('Two clock times need manual confirmation.');
    const suffixZone=tail.match(/^\s*\(?(HKT|UTC|GMT|PST|PDT|EST|EDT|CST|CET|JST)\b/i)?.[1];
    if(prefix[3]&&suffixZone&&prefix[3].toUpperCase()!==suffixZone.toUpperCase())throw new Error('Conflicting time zones need manual confirmation.');
    const h=Number(prefix[1]),minute=Number(prefix[2]),zone=(prefix[3]||suffixZone||'HKT').toUpperCase();
    if(h>23||minute>59)throw new Error('Invalid clock time.');
    if(!['HKT','UTC','GMT'].includes(zone))throw new Error('Time zone needs manual confirmation.');
    value=normalizeDeadline(`${f.date}T${pad(h)}:${pad(minute)}${zone==='HKT'?'+08:00':'Z'}`);
    result.start=f.start-prefix[0].length;result.text=text.slice(result.start,result.end);
   }
   if(time){
    let h=time[6]?(time[6].toLowerCase()==='noon'?12:0):Number(time[1]||time[4]),minute=Number(time[2]||0),ampm=time[3]||time[5];
    if(ampm){if(h<1||h>12)throw new Error('Invalid clock time.');h=h%12+(ampm.toLowerCase().replace(/\./g,'')==='pm'?12:0);}
    if(h>23||minute>59)throw new Error('Invalid clock time.');
    // A numeric offset only follows an ISO time ("T15:30+08:00"). In prose, "15:30-16:30" is a time range, not UTC-16:30.
    const rest=tail.slice(time[0].length),offset=/^[\s,]*T/.test(time[0])?rest.match(/^([+-]\d{2}:?\d{2})\b/):null,utc=/^\s*(UTC|GMT|Z)\b/i.test(rest);
    if(/^\s*(?:UTC|GMT)[+-]/i.test(rest)||/^\s*(?:PST|PDT|EST|EDT|CST|CDT|BST|CET|CEST|IST|JST|AEST|AEDT)\b/i.test(rest))throw new Error('Time zone needs manual confirmation.');
    const zone=offset?offset[1].replace(/^([+-]\d{2})(\d{2})$/,'$1:$2'):utc?'Z':'+08:00';
    value=normalizeDeadline(`${f.date}T${pad(h)}:${pad(minute)}${zone}`);
    const zoneText=rest.match(/^\s*(?:HKT|UTC|GMT|Z)\b/i);
    result.end=f.end+time[0].length+(offset?offset[0].length:zoneText?zoneText[0].length:0);result.text=text.slice(result.start,result.end);
   }else if(/^[\s,]*(?:at\s+|T)\d/i.test(tail))throw new Error('Clock time needs manual confirmation.');
   result.value=value;
  }catch(e){result.problem=e.message;}
  out.push(result);
 }
 return out;
}
export function parseDates(text,sent){return [...new Set(dateMentions(text,sent).filter(d=>d.explicitYear&&d.value).map(d=>d.value))];}

// Relative weekday interpretation is offered for review, never auto-assigned.
export function weekdaySuggestions(text,sent){
 if(!sent||!Number.isFinite(+new Date(sent)))return [];
 const days=['sunday','monday','tuesday','wednesday','thursday','friday','saturday'];
 const base=new Date(hkDate(new Date(sent))+'T00:00:00Z'),out=[];
 for(const m of text.matchAll(/\b(this|coming) (Sunday|Monday|Tuesday|Wednesday|Thursday|Friday|Saturday)\b/gi)){
  const weekday=days.indexOf(m[2].toLowerCase()),delta=(weekday-base.getUTCDay()+7)%7;
  if(m[1].toLowerCase()==='this'&&((base.getUTCDay()+6)%7)>((weekday+6)%7))continue;
  const target=new Date(base.getTime()+delta*86400000).toISOString().slice(0,10);
  const parsed=dateMentions(target+text.slice(m.index+m[0].length),sent)[0];
  if(parsed?.value)out.push({value:parsed.value});
 }
 return out;
}
