'use strict';
// Uses the production parser, detector, and status DOM hook with a deterministic clock.
const test=require('node:test'),assert=require('node:assert/strict'),fs=require('node:fs'),path=require('node:path'),vm=require('node:vm');
const {harness,fillReferences,section,root}=require('./detection-test-harness.cjs');
const tick=()=>new Promise(resolve=>setImmediate(resolve));
async function engine(options={}){
  const h=harness(options);await h.ready;
  const rows=fillReferences(h,['John 3:16','Psalms 119:105','Hebrews 4:1','Hebrews 4:11','Job 22:21','Job 22:11']);
  rows.find(r=>r.b===58&&r.c===4&&r.v===11).t='Let us therefore be diligent to enter into that rest lest anyone fall according to the same example of disobedience.';
  h.db.loadFromJSON(rows, 'TEST');
  const statusElement={textContent:'',hidden:true},statuses=[];
  h.ctx.document={getElementById:id=>id==='detectionPendingStatus'?statusElement:null};
  const app=fs.readFileSync(path.join(root,'src/renderer/js/app.js'),'utf8');
  vm.runInContext(section(app,'function showDetectionStatus(','// Groups share their identity'),h.ctx);
  await h.ai.init(options.apiKey||'',d=>{
    const old=h.hits.find(x=>x.eventKey===d.eventKey);
    if(d.isUpdate&&old)Object.assign(old,d);else if(d.action==='supersede'&&old)old.status='superseded';else h.hits.push(d);
    return true;
  },{getTranslation:()=> 'TEST',onStatus:s=>{statuses.push({at:h.now(),message:s});h.ctx.showDetectionStatus(s);}});
  return Object.assign(h,{statusElement,statuses});
}
const refs=h=>h.hits.filter(d=>d.status!=='superseded').map(d=>d.ref);
function hidden(h){assert.equal(h.statusElement.textContent,'');assert.equal(h.statusElement.hidden,true);}
function waiting(h){assert.equal(h.statusElement.hidden,false);assert.match(h.statusElement.textContent,/Waiting/);}

for(const phrase of ['John chapter','John three verse','Psalm 1 one nine verse one zero','verse'])
  test(`Silence clears unfinished ${JSON.stringify(phrase)} after 15 seconds without another line`,async()=>{
    const h=await engine();h.line(phrase,0);waiting(h);assert.equal(h.hits.length,0);
    h.advance(14999);waiting(h);h.advance(1);hidden(h);
    assert.equal(h.hits.length,0);assert.equal(h.pendingTimers(),0);
    assert.equal(h.ai.getDiagnostics().counters['reference-expired'],1);
  });

test('Unrelated narration does not restart the incomplete-reference deadline',async()=>{
  const h=await engine();h.line('John three verse',6000);h.line('We will pause for a moment.',6000);waiting(h);
  h.line('Please listen carefully to the reading.',0);h.advance(3000);hidden(h);assert.equal(h.hits.length,0);
});

test('New spoken digits extend the idle deadline while the reference is progressing',async()=>{
  const h=await engine();h.line('Psalm 1 one nine verse',10000);h.line('one zero',0);
  h.advance(14999);waiting(h);h.advance(1);hidden(h);assert.equal(h.hits.length,0);
});

test('Even continuously growing incomplete digits have a 30-second absolute deadline',async()=>{
  const h=await engine(),spokenAt=h.now();
  // A transcriber can reuse a chunk timestamp while supplying further digits.
  h.line('Psalm 1 one nine verse',8000,{time:spokenAt});h.line('one zero',8000,{time:spokenAt});
  h.line('zero',8000,{time:spokenAt});h.line('zero',0,{time:spokenAt});
  h.advance(5999);waiting(h);h.advance(1);hidden(h);assert.equal(h.hits.length,0);
});

test('An expired rolling fragment cannot reopen its waiting banner or create a verse',async()=>{
  const h=await engine(),spokenAt=h.now();h.line('Psalm 1 one nine verse one zero',15000,{time:spokenAt});hidden(h);
  h.line('zero',0,{time:spokenAt});hidden(h);h.advance(20000);hidden(h);assert.equal(h.hits.length,0);
  assert.equal(h.ai.getDiagnostics().counters['reference-expired'],1);
});

test('A newly announced citation works after an earlier incomplete citation expires',async()=>{
  const h=await engine();h.line('John three verse',15000);hidden(h);
  h.line('John three verse sixteen.',649);assert.equal(h.hits.length,0);h.advance(1);
  assert.deepEqual(refs(h),['John 3:16']);hidden(h);
});

test('Completing the citation just before expiry retains the normal settling delay',async()=>{
  const h=await engine();h.line('Psalm 1 one nine verse',14999);h.line('one zero five.',0);
  assert.equal(h.hits.length,0);assert.match(h.statusElement.textContent,/Confirming/);
  h.advance(649);assert.equal(h.hits.length,0);h.advance(1);assert.deepEqual(refs(h),['Psalms 119:105']);hidden(h);
});

test('A newer complete citation replaces an abandoned wait without discarding its own detection',async()=>{
  const h=await engine();h.line('Psalm chapter',1000);h.line('John three verse sixteen.',650);
  assert.deepEqual(refs(h),['John 3:16']);hidden(h);h.advance(30000);assert.deepEqual(refs(h),['John 3:16']);
});

test('Expiry leaves previously confirmed detection history intact',async()=>{
  const h=await engine();h.line('John three verse sixteen.',650);const before=JSON.stringify(h.hits);
  h.line('Psalm chapter',15000);hidden(h);assert.equal(JSON.stringify(h.hits),before);
});

async function ambiguous(h){
  h.line('Hebrews chapter four.',1000);h.line('Job chapter twenty two verse twenty one.',20000);
  h.line("Let's continue. Now verse eleven.",0);
  assert.match(h.statusElement.textContent,/passage confirmation/);
}

test('An ambiguous orphan verse expires after 45 seconds of silence without guessing a passage',async()=>{
  const h=await engine();await ambiguous(h);const before=JSON.stringify(h.hits);
  h.advance(44999);waiting(h);h.advance(1);hidden(h);
  assert.equal(JSON.stringify(h.hits),before);assert.equal(h.pendingTimers(),0);
  assert.equal(h.ai.getDiagnostics().counters['context-unresolved'],1);
});

test('Installed-text quotation can still resolve an ambiguous verse before its deadline',async()=>{
  const h=await engine();await ambiguous(h);h.advance(10000);
  h.line('Let us therefore be diligent to enter into that rest.',650);
  assert(h.hits.some(d=>d.ref==='Hebrews 4:11'&&d.confirmation==='reference'));
  assert(!h.hits.some(d=>d.ref==='Job 22:11'));hidden(h);
});

test('A new incomplete explicit citation replaces an older ambiguous waiting message',async()=>{
  const h=await engine();await ambiguous(h);h.line('John chapter',0);
  assert.match(h.statusElement.textContent,/complete Scripture reference/);
  h.advance(15000);hidden(h);assert(!h.hits.some(d=>d.verse===11));
});

test('Clear cancels pending work immediately and prevents a stale fragment from reviving it',async()=>{
  const h=await engine();h.line('Psalm 1 one nine verse one zero',0);h.ai.clearPending();hidden(h);
  h.line('zero',0);hidden(h);h.advance(60000);assert.equal(h.hits.length,0);hidden(h);
});

test('Clear retains passage context for a later deliberate verse announcement',async()=>{
  const h=await engine();h.line('Hebrews chapter four.',1000);h.line('verse',0);h.ai.clearPending();
  h.line('Verse eleven.',650);assert.deepEqual(refs(h),['Hebrews 4:11']);hidden(h);
});

test('Clear before settling cancels a completed but unpublished reference',async()=>{
  const h=await engine();h.line('John three verse sixteen.',0);h.ai.clearPending();h.advance(30000);
  assert.equal(h.hits.length,0);hidden(h);assert.equal(h.pendingTimers(),0);
});

test('New transcript reset clears waits and accepts an independent first citation',async()=>{
  const h=await engine();h.line('John chapter',0);h.ai.clearCache();hidden(h);assert.equal(h.pendingTimers(),0);
  h.line('John three verse sixteen.',650);assert.deepEqual(refs(h),['John 3:16']);hidden(h);
});

test('Save/flush commits completed references and discards unfinished references immediately',async()=>{
  const h=await engine();h.line('John three verse sixteen.',0);h.line('Psalm chapter',0);
  await h.ai.flushPending();assert.deepEqual(refs(h),['John 3:16']);hidden(h);assert.equal(h.pendingTimers(),0);
  h.advance(60000);assert.deepEqual(refs(h),['John 3:16']);
});

test('Save/flush drops unresolved ambiguous context without creating a detection',async()=>{
  const h=await engine();await ambiguous(h);const before=JSON.stringify(h.hits);
  await h.ai.flushPending();hidden(h);assert.equal(JSON.stringify(h.hits),before);assert.equal(h.pendingTimers(),0);
});

test('A late online guess cannot convert an expired incomplete citation into a confirmed verse',async()=>{
  let finish;const h=await engine({online:true,apiKey:'fixture',fetch:()=>new Promise(resolve=>finish=resolve)});
  h.line('John three verse',15000);hidden(h);
  finish({ok:true,json:async()=>({content:[{type:'text',text:JSON.stringify([{ref:'John 3:16',confidence:.99,evidence:'John three verse'}])}]})});
  await tick();assert.equal(h.hits.length,0);hidden(h);assert(h.ai.getDiagnostics().counters['candidate-held']);
});
