// Source evidence is local to one card; other messages in the selection never supply words.
const connectors=new Set(('a an the this that these those on in at by to of for from and with without as before after until while but if or only now still also already '+
 'you your yours it its their them they is are was were be been being will can could should must may has have had not no one '+
 'please send resend reply respond confirm check ask asks asking requests wants share provide tell return pay repay sign join attend book reserve register submit upload deliver bring '+
 'use move review find choose collect meet contact visit complete update wait note see read open get give need needs required available optional unchanged moved cancelled postponed '+
 'activity event date time deadline due prior new revised scheduled confirmed announced pending unknown session registration booking message sender recipient student students '+
 'by via up out into off during once any both either yet so though do would as already than instead non required apply prepare request reminder information apply confirm confirms offer via earlier submit submitting say says offer offered begin starting starts end change changed done help completed worth half fee fare time dated scheduled held given also about regarding whether which when where what who how more details original information takes place instead remains includes only also ready receive invitation requested').split(/\s+/));
const starts=new Set('A An The This These Please You Your Reply Send Resend Confirm Check Ask Share Provide Tell Return Pay Repay Sign Join Attend Book Reserve Register Submit Upload Deliver Bring Use Move Review Find Choose Collect Meet Contact Visit Complete Update Wait Note See Read Open No Only Apply Prepare Point Say Add Respond Place'.split(' '));
const tokens=s=>s.normalize('NFC').match(/[\p{L}\p{M}]+(?:[-’'][\p{L}\p{M}]+)*/gu)||[];
function supportedWords(text,source){
 const words=new Set(tokens(source));
 const lower=new Set([...words].map(w=>w.toLowerCase()));
 // Also verify adjacent proper-case words as a phrase; separate first and last
 // names elsewhere in the email do not license a new full name.
 const sequences=text.match(/\b\p{Lu}[\p{L}\p{M}’'-]*(?:[ \t]+\p{Lu}[\p{L}\p{M}’'-]*)+/gu)||[];
 for(const sequence of sequences){
  const pieces=sequence.split(/\s+/);
  if(starts.has(pieces[0]))pieces.shift();
  if(pieces.length>1&&!source.includes(pieces.join(' ')))return false;
 }
 return tokens(text).every((word,index)=>{
  const base=word.replace(/[’']s$/i,'');
  if(words.has(word)||words.has(base))return true;
  if(index===0&&starts.has(word))return true;
  if(word!==word.toLowerCase())return false;
  if(lower.has(word)||connectors.has(word))return true;
  if(!/^[a-z]+$/.test(word))return false;
  // Permit regular inflection of source words, but never infer a capitalized name.
  const stem=word.replace(/(?:ing|ed|s)$/,'');
  return [stem,stem+'e',stem+'s',stem+'ed',stem+'ing'].some(form=>lower.has(form));
 });
}
export function cardText(item,mail){
 const source=mail.subject+'\n'+mail.body;
 const english=s=>s&&!/\p{Script=Han}/u.test(s);
 const exact=typeof item.evidenceQuote==='string'&&item.evidenceQuote.trim();
 const excerpt=exact&&exact.length<=650&&english(exact)&&[mail.body,mail.subject].some(s=>s.includes(exact))?exact:null;
 const body=mail.body.trim();
 // Short source context preserves qualifications that a short selected quote can omit.
 const context=english(body)&&body.length<=240&&excerpt&&body.includes(excerpt)?body:null;
 const fallback=context||excerpt||(english(body)&&body.length<=650?body:null)||(english(mail.subject)&&mail.subject.length<=650?mail.subject:'Open the original message for details.');
 const title=item.title.trim(),summary=item.summary.trim();
 // Trim a salutation and short sign-off from a source-backed fallback.
 const clean=fallback.replace(/^(?:Hi|Dear|Hello) [^,\n]{1,50},\s*/,'').replace(/([.!?])\s+\p{Lu}[\p{L}’'-]*(?: \p{Lu}[\p{L}’'-]*)?$/u,'$1');
 return {title:supportedWords(title,source)?title:(english(mail.subject)?mail.subject.slice(0,200):'Selected message'),summary:supportedWords(summary,source)?summary:(clean||fallback)};
}
const eventTopic=/\b(concert|performance|tour|(?:guided|nature|sound|campus) walk|workshop|recital|lecture|screening|rehearsal|festival|session|clinic|show|seminar|open day|exhibition|acoustic set|chess|life drawing)\b/i;
const attendance=/\b(walk[ -]in|drop[ -]in|open to (?:all|everyone)|first[ -]come|just (?:come|turn up)|no (?:advance )?(?:booking|sign[ -]?up|registration|reservation)(?: is)? (?:needed|required|necessary)|no sign[ -]?up\b)/i;
export function activityCategory(category,mail){
 const source=mail.subject+'\n'+mail.body;
 return category==='notification'&&eventTopic.test(source)&&attendance.test(source)?'activity':category;
}
// Seat plans, venues and room changes for a quiz or exam announce an upcoming
// assessment, even when they read like a plain notice. Released marks are handled
// afterwards by gradeNoticeCategory and still end up as notifications.
const assessment=/\b(?:quiz(?:zes)?|exams?|examinations?|mid-?terms?|final exams?)\b/i;
const logistics=/\b(?:seat(?:ing)?(?: plan| arrangement| number)?s?|venues?|rooms?|classrooms?|locations?|exam timetable|arrangements?)\b/i;
export function assessmentCategory(category,mail){
 if(category!=='notification')return category;
 const parts=[mail.subject,...mail.body.split(/[.!?\n]+/)];
 return parts.some(p=>assessment.test(p)&&logistics.test(p))?'assignments':category;
}
// A published mark is information about completed work. New assessment duties
// take precedence, even when the same message also announces results.
export function gradeNoticeCategory(category,mail){
 if(!['assignments','notification'].includes(category))return category;
 const source=mail.subject+'\n'+mail.body;
 const released=/\b(?:grades?|marks?|scores?|results?|feedback)\b[^.!?\n]{0,80}\b(?:released|posted|published|available|viewable|ready)\b|\b(?:released|posted|published)\b[^.!?\n]{0,60}\b(?:grades?|marks?|scores?|results?|feedback)\b/i;
 if(!released.test(source))return category;
 const actionable=source.replace(/\b(?:do not(?: need to)?|don't(?: need to)?|no need to|not required to)\s+(?:submit|resubmit|upload|complete|hand in|take|sit|attend)[^.!?\n]*/gi,'');
 const assessmentDuty=/\b(?:submit|resubmit|upload|hand in)\b[^.!?\n]{0,65}\b(?:assignment|coursework|report|essay|project|work|corrections?|revision|by|before|due)\b|\b(?:assignment|coursework|report|essay|project|submission)\b[^.!?\n]{0,50}\b(?:due|deadline)\b|\b(?:resit|retake|make-up|supplementary)\s+(?:exam|test|assessment)\b|\b(?:exam|test|quiz|assessment)\b[^.!?\n]{0,35}\b(?:scheduled|will take place|will be held|is on|starts on)\b|\b(?:must|required to|need to|please)\s+(?:complete|take|sit|attend)\b[^.!?\n]{0,45}\b(?:exam|test|quiz|assessment|assignment)\b/i;
 return assessmentDuty.test(actionable)?category:'notification';
}

const pending=/\b(?:event|session|workshop|trip|tour|meeting|concert|date|schedule|timing)\b[^.;\n]{0,40}\b(?:no confirmed date|not (?:yet )?(?:confirmed|set|chosen|scheduled|known|announced)|to be (?:announced|confirmed|decided)|tba|tbd|tbc|pending|still unknown|date (?:later|to follow))\b|\b(?:new|event|session) date (?:has not|hasn't|will be announced)|\bdate\s*[:–-]?\s*(?:tbc|tba|tbd)\b/i;
const cutoff=/\b(?:register|book|reserve|rsvp|apply|sign[ -]?up|booking|applications?|registrations?|reservations?|forms?)\b[^.;\n]{0,65}\b(?:by|before|closes?(?: on)?|deadline(?: is)?|ends?(?: on)?|until)\s*(?:the\s*)?$|\b(?:signup|sign-up|registration|booking|application|rsvp)\s+(?:cutoff|cut-off|deadline)\s*[:–-]?\s*$/i;
export function supportsEventDate(mail,quote,date){
 const source=mail.subject+'\n'+mail.body;
 const relevant=source.split(/[.;!?\n]+/).filter(clause=>!/^\s*(?:(?:registration|booking|signup|application|rsvp) (?:date|deadline)|(?:venue|room|speaker) details?)\b/i.test(clause));
 if(relevant.some(clause=>pending.test(clause)))return false;
 for(const part of [mail.body,mail.subject]){
  for(let at=part.indexOf(quote);at!==-1;at=part.indexOf(quote,at+quote.length)){
   const start=at+date.start,end=at+date.end;
   const left=part.slice(Math.max(0,start-140),start),right=part.slice(end,end+80);
   const clause=left.split(/[.;!?\n]/).pop()+' '+right.split(/[.;!?\n]/)[0];
   if(/\b(?:cancelled|canceled|called off|postponed)\b/i.test(clause)&&!/\b(?:not (?:cancelled|canceled|postponed)|postponed (?:until|to)\s*$)/i.test(left))return false;
   if(cutoff.test(left)||/^\s*(?:is|was|marks) (?:the )?(?:registration|signup|sign-up|booking|application|rsvp) (?:deadline|cutoff)/i.test(right))return false;
  }
 }
 return true;
}
