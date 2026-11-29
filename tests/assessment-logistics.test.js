import test from 'node:test';
import assert from 'node:assert/strict';
import {assessmentCategory,gradeNoticeCategory} from '../web/lib/card-evidence.js';

const mail=(subject,body)=>({subject,body,at:'2026-11-09T06:00:00Z'});
const rules=(category,m)=>gradeNoticeCategory(assessmentCategory(category,m),m);

test('Quiz and exam logistics notices become assignments',()=>{
 assert.equal(rules('notification',mail('quiz 2 seat plan: Data Structures','Here is the change of the seat plan LI-4208 -> LI-4400.')),'assignments');
 assert.equal(rules('notification',mail('Midterm venue','The midterm exam will be held in room B5-210 instead.')),'assignments');
});

test('Unrelated notices and released marks stay notifications',()=>{
 assert.equal(rules('notification',mail('Library hours','Study rooms open until midnight this week.')),'notification');
 assert.equal(rules('notification',mail('Quiz 1 results released','Your quiz marks are now released. Check the venue for feedback sessions on Canvas.')),'notification');
 assert.equal(rules('notification',mail('CAP digest','Exam period support: counselling services are available.')),'notification');
});

test('Only notifications are reconsidered',()=>{
 assert.equal(rules('activity',mail('Exam stress workshop','Join us in room LI-4400 before the final exam.')),'activity');
 assert.equal(rules('personal',mail('Question about the exam room','Can we meet in my room after class?')),'personal');
});
