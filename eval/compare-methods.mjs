// Compares the three Phase 1 approaches on the same 100 labelled emails.
//   A: traditional ML + rules. Multinomial Naive Bayes on TF-IDF-free bag of words for the
//      category, keyword rule for signup, "first date in the email" rule for the date.
//      Scored with 5-fold cross-validation; emails with the same subject share a fold,
//      so Canvas duplicates cannot leak from training into testing.
//   B: prompted LLM only. The stored DeepSeek answers (results.json), without our checks:
//      any date the model quotes is parsed and used.
//   C: the same answers through the production validator (what CampusBrief ships).
// No API calls; run after run-eval.mjs and rescore-after-fix.mjs.
import fs from 'node:fs/promises';
import {dateMentions} from '../web/lib/dates.js';
import {supportsEventDate,activityCategory,assessmentCategory,gradeNoticeCategory} from '../web/lib/card-evidence.js';
const here=new URL('.',import.meta.url);
// MODE=dev (default): the original 100, A by grouped 5-fold CV.
// MODE=heldout: the 165 team emails; A is trained on the original 100 only.
const MODE=process.env.MODE||'dev';
const devLabels=JSON.parse(await fs.readFile(new URL('labels.json',here),'utf8'));
const labels=MODE==='heldout'?JSON.parse(await fs.readFile(new URL('labels-team.json',here),'utf8')).map((l,i)=>({...l,no:i+1})):devLabels;
const data=JSON.parse(await fs.readFile(new URL(MODE==='heldout'?'results-team.json':'results.json',here),'utf8'));
const byNo=new Map(data.results.map(r=>[r.no,r]));
const cats=['notification','activity','assignments','personal'];

// ---------- truth helpers (same definitions as rescore-after-fix.mjs) ----------
const months='january february march april may june july august september october november december'.split(' ');
const mailYear=at=>new Date(Date.parse(at)+28800000).toISOString().slice(0,4);
function truthDate(l){
 if(!['activity','assignments'].includes(l.category)||!l.date)return null;
 const lines=String(l.date).split('\n').filter(Boolean);if(lines.length!==1)return null;
 const found=dateMentions(lines[0],l.at);if(found.length!==1)return null;
 const m=lines[0].match(/\b(\d{1,2})\s*(?:-|–|—|to)\s*\d{1,2}\s+([A-Za-z]+)\.?(?:\s+(20\d\d))?\b/);
 if(m)return `${m[3]||mailYear(l.at)}-${String(months.findIndex(x=>x.startsWith(m[2].toLowerCase().slice(0,3)))+1).padStart(2,'0')}-${m[1].padStart(2,'0')}`;
 return found[0].value.slice(0,10);
}

// ---------- A: Naive Bayes ----------
const tokens=s=>(s.toLowerCase().match(/[a-z][a-z'-]{1,}/g)||[]).filter(w=>w.length>2);
const textOf=l=>l.subject+' '+l.subject+' '+l.body; // subject counted twice: it carries most signal
function trainNB(train){
 const count={},total={},docs={},vocab=new Set();
 for(const c of cats){count[c]=new Map();total[c]=0;docs[c]=0;}
 for(const l of train){docs[l.category]++;for(const w of tokens(textOf(l))){vocab.add(w);count[l.category].set(w,(count[l.category].get(w)||0)+1);total[l.category]++;}}
 return l=>{
  let best=null,bestScore=-Infinity;
  for(const c of cats){
   if(!docs[c])continue;
   let s=Math.log(docs[c]/train.length);
   for(const w of tokens(textOf(l)))if(vocab.has(w))s+=Math.log(((count[c].get(w)||0)+1)/(total[c]+vocab.size));
   if(s>bestScore){bestScore=s;best=c;}
  }
  return best;
 };
}
// Folds by subject so duplicates stay together; deterministic assignment.
const subjects=[...new Set(labels.map(l=>l.subject))];
const foldOf=new Map(subjects.map((s,i)=>[s,i%5]));
const aCategory=new Map();
if(MODE==='heldout'){const predict=trainNB(devLabels);for(const l of labels)aCategory.set(l.no,predict(l));}
else for(let f=0;f<5;f++){
 const train=labels.filter(l=>foldOf.get(l.subject)!==f),predict=trainNB(train);
 for(const l of labels.filter(l=>foldOf.get(l.subject)===f))aCategory.set(l.no,predict(l));
}
const signupRule=/\b(register|registration|sign[- ]?up|enrol|enroll|rsvp|apply|application|book your|reserve)\b/i;
const firstDate=l=>{const d=dateMentions(l.subject+'\n'+l.body,l.at).find(x=>x.value&&x.explicitYear);return d?d.value.slice(0,10):null;};

// ---------- B: model answer without checks ----------
function bDate(r){
 if(!['activity','assignments'].includes(r.rawCategory)||!r.dateQuote)return null;
 const d=dateMentions(r.dateQuote,labels[r.no-1].at).find(x=>x.value);return d?d.value.slice(0,10):null;
}
// ---------- C: production validator (current parser and category rules) ----------
const cCat=r=>{const m=labels[r.no-1];return gradeNoticeCategory(assessmentCategory(activityCategory(r.rawCategory,m),m),m);};
const cReg=r=>cCat(r)==='activity'&&(r.rawRegistration??r.registration);
function cDate(r){
 const mail=labels[r.no-1],quote=r.dateQuote;
 if(!['activity','assignments'].includes(cCat(r))||typeof quote!=='string'||quote.length>180||!quote.trim()||![mail.subject,mail.body].some(s=>s.includes(quote)))return null;
 const dates=dateMentions(quote,mail.at);
 return dates.length===1&&(cCat(r)!=='activity'||supportsEventDate(mail,quote,dates[0]))?dates[0].value.slice(0,10):null;
}

// ---------- scoring ----------
function score(name,pred){
 let correct=0;const conf=Object.fromEntries(cats.map(a=>[a,Object.fromEntries(cats.map(b=>[b,0]))]));
 const signup={n:0,correct:0,falseYes:0},dates={n:0,correct:0,wrong:0,blank:0},extra={placed:0,placedOnNoDateEmail:0,placedOnNonEvent:0};
 for(const l of labels){
  const p=pred(l);
  conf[l.category][p.category]++;if(p.category===l.category)correct++;
  if(l.category==='activity'&&['Yes','No'].includes(l.signup)){signup.n++;if(p.signup===(l.signup==='Yes'))signup.correct++;if(p.signup&&l.signup==='No')signup.falseYes++;}
  const t=truthDate(l);
  if(t){dates.n++;if(!p.date)dates.blank++;else if(p.date===t)dates.correct++;else dates.wrong++;}
  if(p.date){extra.placed++;if(!l.date||/^\s*(none|unknown|n\/a|-)?\s*$/i.test(String(l.date)))extra.placedOnNoDateEmail++;if(l.category==='notification'||l.category==='personal')extra.placedOnNonEvent++;}
 }
 const perClass=cats.map(c=>{const tp=conf[c][c],fp=cats.reduce((n,o)=>n+(o!==c?conf[o][c]:0),0),fn=cats.reduce((n,o)=>n+(o!==c?conf[c][o]:0),0);const pr=tp+fp?tp/(tp+fp):0,rc=tp+fn?tp/(tp+fn):0;return {category:c,support:tp+fn,precision:pr,recall:rc,f1:pr+rc?2*pr*rc/(pr+rc):0};});
 const present=perClass.filter(p=>p.support>0);
 return {method:name,accuracy:correct/labels.length,macroF1:present.reduce((s,p)=>s+p.f1,0)/present.length,perClass,signup,dates,extra,confusion:conf};
}
const A=score('A',l=>({category:aCategory.get(l.no),signup:aCategory.get(l.no)==='activity'&&signupRule.test(l.subject+' '+l.body),date:['activity','assignments'].includes(aCategory.get(l.no))?firstDate(l):null}));
const B=score('B',l=>{const r=byNo.get(l.no);return {category:r.rawCategory,signup:r.rawCategory==='activity'&&(r.rawRegistration??r.registration),date:bDate(r)};});
const C=score('C',l=>{const r=byNo.get(l.no);return {category:cCat(r),signup:cReg(r),date:cDate(r)};});
// B0: naive "just call the API" baseline, if it has been run for this set.
const naiveFile=new URL(MODE==='heldout'?'results-naive-team.json':'results-naive-dev.json',here);
let B0=null;
try{const nv=new Map(JSON.parse(await fs.readFile(naiveFile,'utf8')).results.map(r=>[r.no,r]));
 B0=score('B0',l=>{const r=nv.get(l.no)||{};return {category:r.failed?'notification':r.category,signup:!!r.signup,date:r.date||null};});}catch{}
const differ=labels.filter(l=>bDate(byNo.get(l.no))!==cDate(byNo.get(l.no))).map(l=>({no:l.no,subject:l.subject,B:bDate(byNo.get(l.no)),C:cDate(byNo.get(l.no)),truth:truthDate(l),labelDate:l.date}));
const catDiff=labels.filter(l=>{const r=byNo.get(l.no);return r.rawCategory!==cCat(r);}).map(l=>{const r=byNo.get(l.no);return {no:l.no,subject:l.subject,label:l.category,B:r.rawCategory,C:cCat(r)};});
const out={runAt:new Date().toISOString(),mode:MODE,n:labels.length,note:MODE==='heldout'?'Held-out: A trained on the original 100; B and C on stored DeepSeek answers for the team emails.':'Dev: A uses 5-fold cross-validation grouped by subject; B and C reuse the stored DeepSeek answers.',A,B0,B,C,bVsC:differ,categoryChangedByRules:catDiff};
await fs.writeFile(new URL(MODE==='heldout'?'method-comparison-heldout.json':'method-comparison.json',here),JSON.stringify(out,null,1));
for(const m of [A,B0,B,C].filter(Boolean))console.log(m.method,'acc',(m.accuracy*100).toFixed(0)+'%','macroF1',m.macroF1.toFixed(2),'signup',m.signup.correct+'/'+m.signup.n,'falseYes',m.signup.falseYes,'dates',JSON.stringify(m.dates),'placed',JSON.stringify(m.extra),'F1',m.perClass.map(p=>p.category.slice(0,5)+':'+p.f1.toFixed(2)).join(' '));
console.log('B vs C date differences:',JSON.stringify(differ,null,1));
console.log('categories changed by rules:',JSON.stringify(catDiff,null,1));
