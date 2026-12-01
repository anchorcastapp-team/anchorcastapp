'use strict';
const test=require('node:test'),assert=require('node:assert/strict'),fs=require('node:fs'),path=require('node:path'),vm=require('node:vm');
const {harness,fillReferences,root,section}=require('./detection-test-harness.cjs');
const P=require('../src/renderer/js/detection-policy.js');
const tick=()=>new Promise(r=>setImmediate(r));
const fixtures={
 'Hebrews 4:1':'Let us therefore fear lest a promise being left us of entering into his rest any of you should seem to come short of it.',
 'Hebrews 4:4':'For he spake in a certain place of the seventh day on this wise And God did rest the seventh day from all his works.',
 'Hebrews 4:7':'Today if ye will hear his voice harden not your hearts.',
 'Hebrews 4:11':'Let us therefore be diligent to enter into that rest lest anyone fall according to the same example of disobedience.',
 'Hebrews 4:14':'Seeing then that we have a great high priest that is passed into the heavens Jesus the Son of God let us hold fast our profession.',
 'Hebrews 4:15':'For we have not an high priest which cannot be touched with the feeling of our infirmities but was in all points tempted like as we are yet without sin.',
 'Hebrews 4:16':'Let us therefore come boldly unto the throne of grace that we may obtain mercy and find grace to help in time of need.',
 'Psalms 119:105':'Thy word is a lamp unto my feet and a light unto my path.',
 'Psalms 119:89':'Forever O LORD thy word is settled in heaven.',
 'Psalms 119:97':'O how love I thy law it is my meditation all the day.',
 'Job 22:21':'Acquaint now thyself with him and be at peace thereby good shall come unto thee.',
 'Job 22:11':'Or darkness that thou canst not see and abundance of waters cover thee.',
 'Genesis 3:4':'And the serpent said unto the woman Ye shall not surely die.',
 'John 3:16':'For God so loved the world that he gave his only begotten Son that whosoever believeth in him should not perish but have everlasting life.',
};
async function engine(opts={}){const h=harness(opts);await h.ready;const rows=Object.entries(fixtures).map(([ref,t])=>{const p=h.db.parseReference(ref);return {b:p.bookIdx+1,c:p.chapter,v:p.verse,t};});h.db.loadFromJSON(rows,'TEST');return h;}
const refs=h=>h.hits.filter(d=>d.status!=='superseded').map(d=>d.ref);
const response=(items,extra={})=>({ok:true,json:async()=>({content:[{type:'text',text:typeof items==='string'?items:JSON.stringify(items)}],...extra})});
for(const [text,expected]of [
 ['Hebrew chapter four',['Hebrews',4,[]]],
 ['Chapter four of the book of Hebrew.',['Hebrews',4,[]]],
 ['Psalm 1 one nine verse one zero five',['Psalms',119,[105]]],
 ['Psalm one-one-nine verse one-zero-five',['Psalms',119,[105]]],
 ['Psalm 119:1-3',['Psalms',119,[1,2,3]]],
 ['Romans one one',['Romans',1,[1]]],
 ['Romans chapter one verse one',['Romans',1,[1]]],
 ['Hebrews four verse fourteen and fifteen',['Hebrews',4,[14,15]]],
 ['Hebrews chapter one, I mean chapter four verse sixteen',['Hebrews',4,[16]]],
 ['2 Peter chapter 35, I mean 1:3',['2 Peter',1,[3]]],
])test(`v172 grammar: ${text}`,async()=>{const h=await engine();const e=h.ctx.window.ScriptureReferences.create(h.db).scan(text)[0];assert.equal(e.book,expected[0]);assert.equal(e.chapter,expected[1]);assert.deepEqual(Array.from(e.verses),expected[2]);});
test('no premature Psalm card during incomplete first chunk; complete 105 settles then emits',async()=>{
 const h=await engine();h.line('Psalm 1 one nine verse',3000);assert.equal(h.hits.length,0);
 h.line('One zero five.',0);assert.equal(h.hits.length,0);h.advance(649);assert.equal(h.hits.length,0);h.advance(2);assert.deepEqual(refs(h),['Psalms 119:105']);
});
test('a number ending in zero is held for a possible further spoken digit',async()=>{const h=await engine();h.line('Psalm 1 one nine verse one zero',2000);assert.equal(h.hits.length,0);h.line('five.',700);assert.deepEqual(refs(h),['Psalms 119:105']);});
test('chapter-only remains context, not verse one, even after waiting',async()=>{const h=await engine();h.line('Hebrew chapter four',30000);assert.equal(h.hits.length,0);assert.equal(h.ai.getDiagnostics().passageContext.active.chapter,4);});
test('model chapter-only guess rejected in the common detector before either UI mode',async()=>{const evidence='we are in Hebrews chapter four';const h=await engine({online:true,apiKey:'fixture',fetch:async()=>response([{ref:'Hebrews 4:1',confidence:.99,evidence}])});h.line(evidence,700);await tick();assert.equal(h.hits.length,0);assert(h.ai.getDiagnostics().counters['candidate-held']>0);});
test('model must not race direct reference settling',async()=>{const evidence='Psalm 119:105';const h=await engine({online:true,apiKey:'fixture',fetch:async()=>response([{ref:'Psalms 119:105',confidence:.99,evidence}])});h.line(evidence,0);await tick();assert.equal(h.hits.length,0);h.advance(700);assert.deepEqual(refs(h),['Psalms 119:105']);});
test('same-line correction changes a verse field without overwriting its chapter',async()=>{const h=await engine();h.line('Psalm 119:105',700);h.line('Psalm 89... I mean, verse 89 of that scripture.',700);assert.deepEqual(refs(h),['Psalms 119:105','Psalms 119:89']);});
test('cross-chunk chapter-to-verse correction restores the context before the mistaken announcement',async()=>{const h=await engine();h.line('Hebrews chapter four',700);h.line('Hebrews chapter one',700);h.line('I mean, from verse one.',700);assert.deepEqual(refs(h),['Hebrews 4:1']);});
test('wrong candidate corrected before settling never enters history',async()=>{const h=await engine();fillReferences(h,['Romans 8:7','Romans 8:11']);h.line('Romans eight seven',150);h.line('I mean eleven.',700);assert.deepEqual(refs(h),['Romans 8:11']);});
test('correction after settling supersedes the old occurrence rather than erasing history',async()=>{const h=await engine();fillReferences(h,['Romans 8:7','Romans 8:11']);h.line('Romans eight seven',800);h.line('I mean eleven.',800);assert.equal(h.hits[0].status,'superseded');assert.deepEqual(refs(h),['Romans 8:11']);});
test('side passage cannot hijack an ambiguous verse 11; quotation restores known main reading',async()=>{
 const h=await engine();h.line('Hebrews chapter four.',1000);h.line('Job chapter 22 verse21',20000);h.line("Let's continue. Now verse eleven.",800);
 assert(!refs(h).includes('Job 22:11'));h.line('Let us therefore be diligent to enter into that rest.',800);
 assert(refs(h).includes('Hebrews 4:11'));assert(!refs(h).includes('Job 22:11'));
});
test('do not choose between two equally supported passage contexts',async()=>{const h=await engine();const q='Let us therefore be diligent to enter into that rest.';h.db.loadFromJSON([{b:58,c:4,v:11,t:q},{b:18,c:22,v:11,t:q},{b:18,c:22,v:21,t:'Test fixture for a side reference.'}],'TEST');h.line('Hebrews chapter4.',1000);h.line('Job22:21',20000);h.line('Now verse11',800);h.line(q,800);assert(!h.hits.some(d=>d.type==='direct'&&d.verse===11));});
test('after explicit return to main reading, verse seven stays in Hebrews4 rather than old cross-reference',async()=>{const h=await engine();h.line('Hebrews chapter4',1000);h.line('Job22:21',1000);h.line('Hebrew chapter four.',1000);h.line('Hebrews chapter one I mean from verse one.',60000);h.line('Verse seven of that scripture.',700);assert(refs(h).includes('Hebrews 4:7'));assert(!refs(h).includes('Hebrews 1:7'));});
test('read on alone never invents an unread verse',async()=>{const h=await engine();h.line('Hebrews4:14',1000);h.line('Read on.',1000);assert.deepEqual(refs(h),['Hebrews 4:14']);});
test('repeated identical explicit reference is preserved as two occurrences',async()=>{const h=await engine();h.line('Psalm119:105',1000);h.line('Psalm119:105',1000);assert.equal(h.hits.length,2);assert.notEqual(h.hits[0].eventKey,h.hits[1].eventKey);});
test('confirmed phrase without reference remains a valid quotation',async()=>{const h=await engine();h.line('Thy word is a lamp unto my feet and a light unto my path.',1000);assert(h.hits.some(d=>d.ref==='Psalms 119:105'&&d.confirmation==='quotation'));});
test('generic model association stays suggestion only despite high model confidence',async()=>{const evidence='we understand the place of rest';const h=await engine({online:true,apiKey:'fixture',fetch:async()=>response([{ref:'Hebrews 4:1',confidence:.99,evidence}])});h.line(evidence,0);await tick();assert(h.hits.length);assert(h.hits.every(d=>d.confirmation==='suggestion'&&d.autoEligible===false));});
test('stronger evidence updates existing occurrence and does not make a second card',async()=>{
 let calls=0;const first='Let us therefore come boldly unto the',full=first+' throne of grace that we may obtain mercy and find grace to help in time of need.';
 const h=await engine({online:true,apiKey:'fixture',fetch:async()=>response([{ref:'Hebrews 4:16',confidence:++calls===1?.85:.95,evidence:calls===1?first:full}])});
 h.db.searchVerses=()=>[];h.line(first,0);await tick();assert.equal(h.hits.length,1);const key=h.hits[0].eventKey;h.advance(5000);
 h.line('throne of grace that we may obtain mercy and find grace to help in time of need.',0);await tick();
 assert.equal(h.hits.length,1);assert.equal(h.hits[0].eventKey,key);assert.equal(h.hits[0].confidence,.95);assert.equal(h.hits[0].confirmation,'quotation');
});
test('no API token appears in diagnostics after a parse failure',async()=>{const h=await engine({online:true,apiKey:'fixture-secret-never-log',fetch:async()=>response('[broken')});h.line('An unrelated long sentence today.',0);await tick();assert(!JSON.stringify(h.ai.getDiagnostics()).includes('fixture-secret'));assert.equal(h.ai.getDiagnostics().counters['online-parse-error'],1);});
test('empty array followed by explanation is a normal no-result, not a minute-long outage',async()=>{let calls=0;const h=await engine({online:true,apiKey:'fixture',fetch:async()=>{calls++;return response('[]\n\nNo specific references.');}});h.line('An unrelated sentence about preparing lunch.',0);await tick();h.advance(5000);h.line('More unrelated words about the weather.',0);await tick();assert.equal(calls,2);assert.equal(h.ai.getDiagnostics().counters['online-empty'],2);assert(!h.ai.getDiagnostics().counters['online-unavailable']);});
test('malformed model response retries on normal short cadence',async()=>{let calls=0;const h=await engine({online:true,apiKey:'fixture',fetch:async()=>{calls++;return response('[bad');}});h.line('No scripture in this line.',0);await tick();h.advance(5000);h.line('Nor in this one.',0);await tick();assert.equal(calls,2);assert.equal(h.ai.getDiagnostics().counters['online-parse-error'],2);});
test('provider HTTP failures remain distinguishable and back off',async()=>{let calls=0;const h=await engine({online:true,apiKey:'fixture',fetch:async()=>{calls++;return {ok:false,status:429};}});h.line('A line.',0);await tick();h.advance(5000);h.line('A second line.',0);await tick();assert.equal(calls,1);const e=h.ai.getDiagnostics().events.find(e=>e.code==='online-unavailable');assert.equal(e.stage,'http');});
for(const value of ['[]','```json\n[]\n```','[]\nNo references found.','Here is the result:\n[]'])test(`parse empty: ${JSON.stringify(value)}`,()=>assert.equal(P.parseModelArray(value).items.length,0));
for(const value of ['[','[{"ref":"John 3:16"}','{}','[] []','[null]'.repeat(2),'null','[{"evidence": unquoted}]'])test(`reject malformed / ambiguous model JSON: ${value}`,()=>assert.throws(()=>P.parseModelArray(value)));
test('invalid schema item is not trusted; other valid item can be processed',()=>{const r=P.parseModelArray(JSON.stringify([{ref:'John3:16',confidence:'0.95',evidence:'sentence'},{ref:'John3:16',confidence:.75,evidence:'sentence'}]));assert.equal(r.rejected.length,1);assert.equal(r.items.length,1);});
test('escaped brackets inside evidence do not terminate JSON extraction',()=>{const r=P.parseModelArray('```json\n[{"ref":"John 3:16","confidence":0.8,"evidence":"a [word] and \\\"quotation\\\""}]\n```');assert.equal(r.items.length,1);});
test('truncated provider output fails closed even with a balanced partial array',()=>assert.throws(()=>P.modelText({stop_reason:'max_tokens',content:[{type:'text',text:'[]'}]}),e=>e.stage==='model-truncated'));
test('multiple provider text blocks are combined without treating thinking blocks as JSON',()=>assert.equal(P.modelText({content:[{type:'thinking',thinking:'not JSON'},{type:'text',text:'['},{type:'text',text:']'}]}),'[\n]'));
for(const val of [null,undefined,'',NaN,2,-1])test(`invalid threshold ${val} defaults safely`,()=>assert.equal(P.threshold({confidenceThreshold:val}),.75));
for(const value of [.6,.75,.85])test(`selected ${value} applies without legacy per-type override`,()=>assert.equal(P.threshold({confidenceThreshold:value,detectionThresholdDirect:.99}),value));
test('model-only orphan guess stays held until real passage context resolves it',async()=>{const evidence='in verse fourteen';const h=await engine({online:true,apiKey:'fixture',fetch:async()=>response([{ref:'Hebrews 4:14',confidence:.99,evidence}])});h.line(evidence,0);await tick();assert.equal(h.hits.length,0);assert(h.ai.getDiagnostics().counters['candidate-held']);});
test('late model prefix from unfinished Psalm digits cannot replace the subsequently completed119:105',async()=>{let finish;const h=await engine({online:true,apiKey:'fixture',fetch:()=>new Promise(r=>finish=r)});h.line('Psalm 1 one nine verse',0);h.advance(200);h.line('one zero five.',800);assert(refs(h).includes('Psalms 119:105'));finish(response([{ref:'Psalms 1:1',confidence:.99,evidence:'Psalm 1 one'}]));await tick();assert(!refs(h).includes('Psalms 1:1'));});
