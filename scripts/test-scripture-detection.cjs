'use strict';
const test=require('node:test'),assert=require('node:assert/strict');
const {harness,fillReferences}=require('./detection-test-harness.cjs');
const refs=['Ephesians 3:20','Ephesians 3:21','Ephesians 1:17','Ephesians 1:18','Ephesians 1:19',
 'Ephesians 1:20','2 Peter 1:3','2 Peter 3:5','Romans 8:7','Romans 8:11','Romans 8:12','Romans 8:26',
 '1 John 4:4','Colossians 1:27','Acts 1:8','Philippians 2:13','Philippians 2:14','Philippians 2:30',
 'John 14:26','Philippians 4:13','Ephesians 5:8','Ephesians 5:18','Ephesians 5:19',
 'Romans 10:10','Psalms 23:1','Psalms 119:105','Genesis 3:5','John 3:16','John 3:17','John 3:18',
 'Song of Solomon 2:1'];
async function ready(opts={}){const h=harness(opts);fillReferences(h,refs);await h.ready;return h;}
const hitRefs=h=>h.hits.map(d=>d.ref);
const cases=[
 ['Ephesians 3:20.',['Ephesians 3:20']],
 ['2 Peter 1:3.',['2 Peter 1:3']],
 ['Romans 8:11 says,',['Romans 8:11']],
 ['First John four four',['1 John 4:4']],
 ['1 John 4:4',['1 John 4:4']],
 ['In Colossians 1:27,',['Colossians 1:27']],
 ['I wrote here, in Acts 1:8, you shall receive what?',['Acts 1:8']],
 ['John 14:26 say, when the holy spirit will come',['John 14:26']],
 ['Ephesians chapter one. Verse eighteen and nineteen.',['Ephesians 1:18','Ephesians 1:19']],
 ['Ephesians 1:18 and nineteen.',['Ephesians 1:18','Ephesians 1:19']],
 ['Ephesians 1:18-20',['Ephesians 1:18','Ephesians 1:19','Ephesians 1:20']],
 ['Ephesians 1:17 and 19',['Ephesians 1:17','Ephesians 1:19']],
 ['eph 1:18 through 20',['Ephesians 1:18','Ephesians 1:19','Ephesians 1:20']],
 ['2 Peter chapter 35, I mean 1:3.',['2 Peter 1:3']],
 ['Romans eight seven, I mean, 11.',['Romans 8:11']],
 ['Romans eight eleven',['Romans 8:11']],
 ['Genesis three verse five',['Genesis 3:5']],
 ['Song of Solomon two verse one',['Song of Solomon 2:1']],
 ['Romans chapter eight. You remember what the Bible said in verse 26?',['Romans 8:26']],
 ['Philippians 2:30',['Philippians 2:30']], // valid reference; do NOT silently rewrite to 2:13
];
for(const [input,expected] of cases)test(`explicit reference: ${input}`,async()=>{
 const h=await ready();h.line(input,700);assert.deepEqual(hitRefs(h),expected);
});
for(const [lines,expected] of [
 [['Ephesians 3:20.','And 21. Amen.'],['Ephesians 3:20','Ephesians 3:21']],
 [['Ephesians chapter one.','Verse eighteen and nineteen.'],['Ephesians 1:18','Ephesians 1:19']],
 [['Ephesians','chapter','one','verse','eighteen','and nineteen.'],['Ephesians 1:18','Ephesians 1:19']],
 [['Second','Peter','one','verse','three'],['2 Peter 1:3']],
 [['John 3:16.','Through 18.'],['John 3:16','John 3:17','John 3:18']],
 [['Ephesians 5:18','Speaking to yourself in Psalms. In verse','19 of that scripture, he said'],['Ephesians 5:18','Ephesians 5:19']],
])test(`cross-chunk: ${lines.join(' / ')}`,async()=>{
 const h=await ready();for(const l of lines)h.line(l,1000);assert.deepEqual(hitRefs(h),expected);
});
for(const input of ['John chapter 3','Genesis chapters 5 and 6','2 Peter chapter 35','I did the job 79 times','There were 21 people.',
 'A completely ordinary conversation.','John 3:999','John 999:1'])test(`no invented verse: ${input}`,async()=>{
 const h=await ready();h.line(input);assert.deepEqual(hitRefs(h),[]);
});
test('bare continuation is bounded and rejects ordinary counts',async()=>{
 const h=await ready();h.line('Ephesians 3:20.',700);h.line('And 21 people attended.',700);
 h.advance(16000);h.line('And 21.');assert.deepEqual(hitRefs(h),['Ephesians 3:20']);
});
test('new incomplete book/chapter stops old context being reused',async()=>{
 const h=await ready();h.line('Romans 8:11',700);h.line('Ephesians chapter',700);h.line('Verse 26',700);
 assert.deepEqual(hitRefs(h),['Romans 8:11']);
});
test('context expires; do not connect an orphan after eight minutes',async()=>{
 const h=await ready();h.line('Romans 8:11',700);h.advance(480001);h.line('Verse 26');
 assert.deepEqual(hitRefs(h),['Romans 8:11']);
});
test('next/previous verse uses explicit context, not unrelated keyword suggestion',async()=>{
 const h=await ready();h.line('Romans 8:11');h.line('God so loved the world.');h.line('Next verse');
 assert.equal(h.hits.at(-1).ref,'Romans 8:12');
});
test('same verse, identical words, new occurrence allowed within ten seconds',async()=>{
 const h=await ready();h.line('Ephesians 5:18',1000);h.line('Ephesians 5:18',1000);
 assert.deepEqual(hitRefs(h),['Ephesians 5:18','Ephesians 5:18']);assert.notEqual(h.hits[0].eventKey,h.hits[1].eventKey);
});
test('same finalized source id is not ingested twice',async()=>{
 const h=await ready();h.line('Ephesians 5:18',700,{id:'provider-1'});h.line('Ephesians 5:18',700,{id:'provider-1'});
 assert.equal(h.hits.length,1);
});
test('old citation in rolling context is not re-emitted with unrelated new lines',async()=>{
 const h=await ready();h.line('Ephesians 5:18');for(let i=0;i<7;i++)h.line('A story about a car.');
 assert.deepEqual(hitRefs(h),['Ephesians 5:18']);
});
test('selected translation works with only small KJV fallback installed',async()=>{
 const h=await ready();assert.equal(h.db.getVerse('2 Peter',1,3),null);
 h.line('2 Peter 1:3');assert.equal(h.hits[0].translation,'TEST');assert(h.hits[0].text.startsWith('Fixture'));
});
test('missing selected/KJV verse text is diagnosed, not silently accepted',async()=>{
 const h=await ready({translation:'KJV'});h.line('2 Peter 1:3');assert.equal(h.hits.length,0);
 assert.equal(h.ai.getDiagnostics().counters['verse-text-unavailable'],1);
});
test('translation fallback is correctly identified, not mislabeled',async()=>{
 const h=await ready();h.line('John 14:6');assert.equal(h.hits[0].translation,'KJV');assert.equal(h.hits[0].fallbackTranslation,true);
});
test('database status does not falsely call KJV full after importing another translation',async()=>{
 const h=await ready();assert.equal(h.db.getDbStatus('KJV').status,'fallback');assert.equal(h.db.getDbStatus('TEST').status,'partial');
});
test('same-sized Bible replacement invalidates content index',async()=>{
 const h=await ready();const row={b:43,c:3,v:16,t:'specific apples lemons oranges bananas'};
 h.db.loadFromJSON([row],'TEST');assert.equal(h.db.searchVerses('specific apples lemons','TEST',1).length,1);
 h.db.loadFromJSON([{...row,t:'different grapes pears cherries plums'}],'TEST');
 assert.equal(h.db.searchVerses('specific apples lemons','TEST',1).length,0);
});
test('compound Psalm normalization preserves 23 and 119',async()=>{
 const h=await ready();const normalize=h.ctx.window.ScriptureReferences.normalizeSpokenReferences;
 assert.equal(normalize('Psalm twenty three'), 'Psalm 23');
 assert.equal(normalize('Psalm one hundred and nineteen verse one hundred and five'),'Psalm 119 verse one hundred and five');
 assert.equal(normalize('chapter twenty three verse fourteen'),'23:14');
 assert.equal(normalize('chapter eight verse twenty six'),'8:26');
 assert.equal(h.ctx.window.ScriptureReferences.wordsToNumber('eight eleven'),null);
});
test('actual adaptive-memory path does not split Psalm twenty three into chapter 20',async()=>{
 const h=await ready();const r=h.ctx.window.TranscriptMemory.process('Psalm twenty three verse one');
 assert.match(r.corrected,/Psalm 23 verse one/i);h.line(r.corrected);assert.deepEqual(hitRefs(h),['Psalms 23:1']);
});
test('local content search has a maximum wait during uninterrupted finalized chunks',async()=>{
 const h=await ready();for(let i=0;i<30;i++)h.line('We discussed the lesson and its meaning today.',100);
 assert(h.ai.getDiagnostics().counters['local-search-completed']>=2);
});
test('clearing panel cancels pending work but keeps passage context',async()=>{
 const h=await ready();h.line('Ephesians 1:18',700);h.ai.clearPending();h.line('Verse nineteen',1000);
 assert.deepEqual(hitRefs(h),['Ephesians 1:18','Ephesians 1:19']);
});
test('clearing transcript invalidates context',async()=>{
 const h=await ready();h.line('Ephesians 1:18',700);h.ai.clearCache();h.line('Verse nineteen',700);
 assert.equal(h.hits.length,1);
});
test('quote results are attributed to contributing lines, not later unrelated speech',async()=>{
 const h=await ready();h.db.searchVerses=()=>[{book:'Ephesians',chapter:1,verse:18,ref:'Ephesians 1:18',
  text:'The eyes of your understanding being enlightened',score:50}];
 h.line('The eyes of your understanding being enlightened',700);h.line('A car dealership.',1000);
 const hits=h.hits.filter(d=>d.type==='content');assert.equal(hits.length,1);assert.equal(hits[0].sourceLineId,'line-1');
});
test('ambiguous quote matches are not forced to a single verse',async()=>{
 const h=await ready();h.db.searchVerses=()=>[18,19].map(v=>({book:'Ephesians',chapter:1,verse:v,ref:`Ephesians 1:${v}`,
  text:'The eyes of your understanding being enlightened',score:50}));
 h.line('The eyes of your understanding being enlightened',700);assert.equal(h.hits.length,0);
});
test('optional online error does not disable local reference and keyword rules',async()=>{
 const h=await ready({online:true,apiKey:'test-only'});h.line('John 3:16',700);h.line('The Lord is my shepherd',700);
 await new Promise(resolve=>setImmediate(resolve));
 assert(h.hits.some(x=>x.ref==='John 3:16'));assert(h.hits.some(x=>x.ref==='Psalms 23:1'));
 assert.equal(h.ai.getDiagnostics().counters['online-unavailable'],1);
 assert(!JSON.stringify(h.ai.getDiagnostics()).includes('test-only'));
});
test('late online result after clear/reset cannot contaminate another session',async()=>{
 let finish;const h=await ready({online:true,apiKey:'test-only',fetch:()=>new Promise(r=>{finish=r;})});
 h.line('The eyes of your understanding being enlightened',700);h.ai.clearCache();
 finish({ok:true,json:async()=>({content:[{text:JSON.stringify([{ref:'Ephesians 1:18',confidence:0.94,type:'quote',evidence:'The eyes of your understanding being enlightened'}])}]})});
 await new Promise(resolve=>setImmediate(resolve));assert.equal(h.hits.length,0);
});
test('identical keyword quotation again within the rolling window is preserved',async()=>{
 const h=await ready();h.line('The Lord is my shepherd.',1000);h.line('Let us repeat that.',1000);h.line('The Lord is my shepherd.',1000);
 const hits=h.hits.filter(d=>d.ref==='Psalms 23:1');assert.equal(hits.length,2);
 assert.equal(hits[0].sourceLineId,'line-1');assert.equal(hits[1].sourceLineId,'line-3');
});
test('learned phrases preserve punctuation-spanning source and later repeat',async()=>{
 const h=await ready({electronAPI:{loadDetectionReviewData:async()=>({phrases:[{phrase:'my chosen phrase',ref:'Ephesians 1:18'}]})}});
 h.line('My chosen, phrase.',1000);h.line('My chosen phrase.',1000);
 const hits=h.hits.filter(d=>d.type==='learned');assert.equal(hits.length,2);
 assert.equal(hits[0].sourceText,'My chosen, phrase');assert.equal(hits[1].sourceLineId,'line-2');
});
