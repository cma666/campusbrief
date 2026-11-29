import test from 'node:test';
import assert from 'node:assert/strict';
import {dateMentions} from '../web/lib/dates.js';
import {checkedDigest} from '../web/lib/inbox-digest.js';

const sent='2026-11-09T06:00:00Z';
const values=text=>dateMentions(text,sent).map(d=>d.value);

test('Same-month ranges start on the first day',()=>{
 assert.deepEqual(values('21-22 December 2026'),['2026-12-21']);
 assert.deepEqual(values('Date: 9–10 November 2026'),['2026-11-09']);
 assert.deepEqual(values('13 — 15 November 2026'),['2026-11-13']);
 assert.deepEqual(values('21st to 22nd December 2026'),['2026-12-21']);
});

test('Labels and single dates are not read as ranges',()=>{
 assert.deepEqual(values('Day 1 – 21 December 2026'),['2026-12-21']);
 assert.deepEqual(values('Week 12 - 23 November 2026'),['2026-11-23']);
 assert.deepEqual(values('12 November 2026 at 2 pm'),['2026-11-12T14:00+08:00']);
 assert.deepEqual(values('Time: 15:30-16:30'),[]);
});

test('Cross-month ranges stay two dates and need manual confirmation',()=>{
 assert.equal(values('28 November – 2 December 2026').length,2);
});

test('A multi-day trip goes on its first day, never on the signup cutoff',()=>{
 const mails=[{subject:'2-Day Learning Trip',at:sent,body:'Submit your application by 13 November 2026 (Friday). Date: 21-22 December 2026. Day 1 – 21 December 2026.'}];
 const raw=item=>({overview:'One trip needs an application.',items:[{source:1,category:'activity',title:'Apply for the learning trip',summary:'Submit your application for the trip.',registration:true,...item}]});
 assert.equal(checkedDigest(raw({dateQuote:'21-22 December 2026'}),mails).items[0].when,'2026-12-21');
 assert.equal(checkedDigest(raw({dateQuote:'13 November 2026'}),mails).items[0].when,null);
});

test('A time range is not read as a time zone offset',()=>{
 assert.deepEqual(values('27 November 2026 (Friday) 15:30-16:30'),['2026-11-27T15:30+08:00']);
 assert.deepEqual(values('12 November 2026, 10:00 - 11:00'),['2026-11-12T10:00+08:00']);
 assert.deepEqual(values('2026-11-27T15:30+08:00'),['2026-11-27T15:30+08:00']);
});
