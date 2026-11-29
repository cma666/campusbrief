import test from 'node:test';
import assert from 'node:assert/strict';
import {checkedDigest} from '../web/lib/inbox-digest.js';
const make=(body,subject='Message')=>({subject,body,at:'2027-03-02T15:00:00+08:00'});
function card(mail,overrides){
 return checkedDigest({overview:'Selection brief.',items:[{source:1,title:'Message',summary:'Please check.',category:'activity',dateQuote:null,...overrides}]},[mail]).items[0];
}
test('A walk-in concert is an activity; walk-in help desk hours alone are not an event',()=>{
 const x=card(make('Drop in for the concert on 10 March 2027. No booking required.'),{category:'Notification',dateQuote:'10 March 2027'});
 assert.equal(x.category,'activity');assert.equal(x.registration,false);assert.equal(x.when,'2027-03-10');
 assert.equal(card(make('The help desk now has walk-in hours.'),{category:'notification'}).category,'notification');
});
test('Check the role around a quoted date; preserve the actual event even if a cutoff also exists',()=>{
 const dated=make('Book by 7 March 2027 for the concert on 11 March 2027.');
 assert.equal(card(dated,{dateQuote:'7 March 2027'}).when,null);
 assert.equal(card(dated,{dateQuote:'Book by 7 March 2027'}).when,null);
 assert.equal(card(dated,{dateQuote:'11 March 2027'}).when,'2027-03-11');
 assert.equal(card(make('RSVP by 8 March 2027. Event date: TBD.'),{dateQuote:'8 March 2027'}).when,null);
 assert.equal(card(make('8 March 2027 is the booking deadline.'),{dateQuote:'8 March 2027'}).when,null);
});
test('Keep supported names; reject capitalized, lowercase and accented names absent from the source',()=>{
 const mail=make('Hi Jo, please return the book. Lou');
 for(const name of ['Robin','robin','Éloïse']){
  const x=card(mail,{category:'personal',summary:name+' asks you to return the book.',title:name+' asks',evidenceQuote:'please return the book.'});
  assert.ok(x.summary.includes('please return the book.'));assert.ok(!x.summary.includes(name));assert.equal(x.title,'Message');
 }
 const ok=card(mail,{category:'personal',summary:'Lou asks Jo to return the book.'});
 assert.equal(ok.summary,'Lou asks Jo to return the book.');
 const bad=card(mail,{summary:'Robin asks you.',evidenceQuote:'Robin asks you.'});
 assert.ok(!bad.summary.includes('Robin'));
});

test('An unknown booking date does not suppress a confirmed performance date',()=>{
 const mail=make('Booking date: TBD. The performance is on 11 March 2027.');
 assert.equal(card(mail,{dateQuote:'11 March 2027'}).when,'2027-03-11');
});

test('Do not splice a full name from unrelated name fragments in the same source',()=>{
 const m=make('Ask Kai Chen to contact Lee Wong.');
 assert.ok(!card(m,{summary:'Kai Wong asks you to reply.'}).summary.includes('Kai Wong'));
 assert.equal(card(m,{summary:'Ask Kai Chen to contact Lee Wong.'}).summary,m.body);
});
test('Do not schedule the withdrawn date of a cancelled activity',()=>{
 assert.equal(card(make('We have cancelled the film screening arranged for 15 March 2027.'),{dateQuote:'15 March 2027'}).when,null);
 const mail=make('The tour on 12 March 2027 was cancelled. The replacement tour starts on 18 March 2027.');
 assert.equal(card(mail,{dateQuote:'12 March 2027'}).when,null);
 assert.equal(card(mail,{dateQuote:'18 March 2027'}).when,'2027-03-18');
});
