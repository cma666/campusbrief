import test from 'node:test';
import assert from 'node:assert/strict';
import {checkedDigest} from '../web/lib/inbox-digest.js';
function check(body,category='assignments',subject='Course update'){
 const mail={subject,body,at:'2026-11-06T09:00:00+08:00'};
 const raw={overview:'Course update.',items:[{source:1,category,title:subject,summary:body,dateQuote:'8 November 2026',registration:true}]};
 return checkedDigest(raw,[mail]);
}
test('Published grades and Canvas feedback are informational, with no planner date',()=>{
 for(const body of [
  'The grades for the mid-term exam have been released on Canvas. The maximum mark is 20.',
  'Your instructor has released grade changes and new comments for the exam. These changes are now viewable.',
  'Project grades have been published. The Phase 2 submission channel is now open.',
  'Assignment feedback is available. You do not need to submit anything.',
  'Your score is posted. Do not resubmit the assignment by 8 November 2026.',
  'Exam results are ready on 8 November 2026.'
 ]){
  const {items}=check(body);
  assert.equal(items.length,1);assert.equal(items[0].category,'notification');
  assert.equal(items[0].when,null);assert.equal(items[0].registration,false);
 }
});
test('Keep actionable assessment requirements and direct personal correspondence',()=>{
 for(const body of [
  'Grades are released. Please resubmit your report by 8 November 2026.',
  'Results are available. Your next exam is on 8 November 2026.',
  'Scores are published. You must complete the graded quiz.',
  'Feedback is available. The revised assignment is due on 8 November 2026.'
 ])assert.equal(check(body).items[0].category,'assignments');
 assert.equal(check('Your grades are available. Could we discuss your plans?','personal').items[0].category,'personal');
 assert.equal(check('Submit your report by 8 November 2026.').items[0].category,'assignments');
});
test('One source cannot yield cards in two groups; distinct notices remain separate sources',()=>{
 const mails=[{subject:'Grades',body:'Grades are released.',at:'2026-11-06T09:00:00Z'},{subject:'Submission posted',body:'New grade feedback is available.',at:'2026-11-06T09:01:00Z'}];
 const make=(source,category)=>({source,category,title:'Grades',summary:'Grades are released.'});
 const raw={overview:'Two notices.',items:[make(1,'assignments'),make(2,'notification')]};
 const out=checkedDigest(raw,mails);
 assert.deepEqual(out.items.map(x=>x.category),['notification','notification']);
 assert.equal(new Set(out.items.map(x=>x.source)).size,2);
 assert.throws(()=>checkedDigest({...raw,items:[make(1,'notification'),make(1,'assignments')]},mails),{code:'source'});
 assert.throws(()=>checkedDigest({...raw,items:[...raw.items,make(1,'notification')]},mails),{code:'coverage'});
});
