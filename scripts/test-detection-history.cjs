'use strict';
const test=require('node:test'),assert=require('node:assert/strict'),fs=require('node:fs'),path=require('node:path'),vm=require('node:vm');
const {root,section,harness,fillReferences}=require('./detection-test-harness.cjs');
const source=fs.readFileSync(path.join(root,'src/renderer/js/app.js'),'utf8');
function uiHarness(){
 const saved=[],autosaves=[],toasts=[],decisions=[];let cleared=0,confirmResult=true;
 const state={detections:[],detectionHistory:[],transcriptLines:[],transcriptGeneration:0,
  settings:{},isAutoMode:false,isLive:false,isRecording:false,recordingStartTime:Date.now(),currentTranslation:'TEST'};
 const ctx=vm.createContext({State:state,Date,console,setTimeout,clearTimeout,setInterval,clearInterval,
  confirm:()=>confirmResult,toast:m=>toasts.push(m),renderDetections(){},_pushReplayEvent(){},
  navigateBibleSearch(){},presentVerse(){},sendPreviewToLive(){},
  document:{getElementById:()=>({innerHTML:''})},
  window:{AIDetection:{recordDecision:(...a)=>decisions.push(a),clearPending(){},clearCache(){},flushPending:async()=>{}},
   electronAPI:{saveTranscript:async x=>{saved.push(x);return {success:true};},
    autosaveTranscript:async x=>{autosaves.push(x);return {success:true};},
    clearTranscriptAutosave:async()=>{cleared++;},checkTranscriptAutosave:async()=>({found:false})}} });
 vm.runInContext(fs.readFileSync(path.join(root,'src/renderer/js/detection-policy.js'),'utf8'),ctx);
 vm.runInContext(fs.readFileSync(path.join(root,'src/renderer/js/detection-groups.js'),'utf8'),ctx);
 vm.runInContext(section(source,'function showDetectionStatus(','function handleDetection('),ctx);
 vm.runInContext(section(source,'function handleDetection(','function renderDetections('),ctx);
 vm.runInContext(section(source,'function clearDetections() {','// ─── VERSE DETECTION REVIEW PANEL'),ctx);
 vm.runInContext(section(source,'async function saveTranscriptHistory() {','// ─── MIC ANIMATION'),ctx);
 vm.runInContext(section(source,'function clearTranscript() {','async function exportTranscript()'),ctx);
 function line(text){const entry={id:'l'+(state.transcriptLines.length+1),text,time:Date.now()};state.transcriptLines.push(entry);return entry;}
 function detect(ref='Ephesians 3:20',extra={}){return ctx.handleDetection({book:'Ephesians',chapter:3,verse:20,
   text:'Test-only verse content.',ref,type:'direct',confirmation:'reference',confidence:0.97,...extra});}
 return{ctx,state,saved,autosaves,toasts,decisions,line,detect,cleared:()=>cleared,setConfirm:v=>confirmResult=v};
}
test('Clear panel cannot remove earlier detections from saved transcript history',async()=>{
 const h=uiHarness();h.line('Ephesians 3:20');h.detect();h.ctx.clearDetections();h.line('Romans 8:26');h.detect('Romans 8:26');
 assert.equal(h.state.detections.length,1);assert.equal(h.state.detectionHistory.length,2);
 await h.ctx.saveTranscriptHistory();assert.equal(h.saved[0].verseCount,2);
 assert.deepEqual(Array.from(h.saved[0].detectedVerses),['Romans 8:26','Ephesians 3:20']);
 assert.equal(h.saved[0].text,'Ephesians 3:20\nRomans 8:26');
});
test('identical quotation later is a new event, not a whole-service text duplicate',()=>{
 const h=uiHarness();h.line('Ephesians 3:20');h.detect();h.line('An intervening sentence.');h.line('Ephesians 3:20');h.detect();
 assert.equal(h.state.detectionHistory.length,2);
});
test('an identical eventKey from overlapping paths is coalesced',()=>{
 const h=uiHarness();h.line('Ephesians 3:20');h.detect(undefined,{eventKey:'same'});h.line('New unrelated line.');
 assert.equal(h.detect(undefined,{eventKey:'same'}),false);assert.equal(h.state.detectionHistory.length,1);
});
test('same-source suppression still applies after panel clear',()=>{
 const h=uiHarness();h.line('Ephesians 3:20');h.detect(undefined,{eventKey:'same'});h.ctx.clearDetections();
 assert.equal(h.detect(undefined,{eventKey:'same'}),false);assert.equal(h.state.detections.length,0);
});
test('threshold-rejected candidate logs the real threshold and is not saved',()=>{
 const h=uiHarness();h.line('Ephesians 3:20');h.state.settings.confidenceThreshold=0.99;
 assert.equal(h.detect(),false);assert.equal(h.state.detectionHistory.length,0);
 assert.equal(h.decisions[0][0],'below-threshold');assert.equal(h.decisions[0][1].threshold,0.99);
});
test('asynchronous detection uses captured source metadata rather than last transcript line',()=>{
 const h=uiHarness();const first=h.line('Ephesians 3:20');h.line('An unrelated later statement.');
 h.detect(undefined,{sourceText:first.text,sourceLineId:first.id,sourceTime:first.time,eventKey:'captured-source'});
 assert.equal(h.state.detectionHistory[0].sourceLineId,first.id);assert.equal(h.state.detectionHistory[0].sourceText,first.text);
});
test('autosave contains detection history even after panel is cleared',async()=>{
 const h=uiHarness();h.line('Ephesians 3:20');h.detect();h.ctx.clearDetections();h.state.isRecording=true;
 await h.ctx._writeTranscriptAutosave();assert.equal(h.autosaves[0].detectionEvents.length,1);
 assert.equal(h.autosaves[0].detectedVerses[0],'Ephesians 3:20');
});
test('crash recovery retains persisted detection events and reference counts',async()=>{
 const h=uiHarness();h.ctx.window.electronAPI.checkTranscriptAutosave=async()=>({found:true,data:{text:'Existing transcript',lineCount:1,
   detectedVerses:['Ephesians 3:20','Ephesians 3:20'],detectionEvents:[{ref:'Ephesians 3:20'},{ref:'Ephesians 3:20'}]}});
 await h.ctx._checkTranscriptAutosaveOnStartup();assert.equal(h.saved[0].verseCount,2);assert.equal(h.saved[0].detectionEvents.length,2);
});
test('old recovery files without detection metadata are still readable',async()=>{
 const h=uiHarness();h.ctx.window.electronAPI.checkTranscriptAutosave=async()=>({found:true,data:{text:'Old transcript',lineCount:1}});
 await h.ctx._checkTranscriptAutosaveOnStartup();assert.equal(h.saved[0].text,'Old transcript');assert.equal(h.saved[0].verseCount,0);
});
test('operator reference correction updates the shared history event',async()=>{
 const h=uiHarness();h.line('Ephesians 3:20');h.detect();h.state.detections[0].ref='Ephesians 3:21';h.state.detections[0].status='replaced';
 await h.ctx.saveTranscriptHistory();assert.equal(h.saved[0].detectedVerses[0],'Ephesians 3:21');assert.equal(h.saved[0].detectionEvents[0].status,'replaced');
});
test('confirmed Clear transcript begins a new detection history; saved sessions untouched',()=>{
 const h=uiHarness();h.line('Ephesians 3:20');h.detect();h.ctx.clearTranscript();assert.equal(h.state.detectionHistory.length,0);
 assert.equal(h.state.transcriptLines.length,0);assert.equal(h.state.transcriptGeneration,1);
});
test('cancelling Clear transcript preserves transcript and history',()=>{
 const h=uiHarness();h.line('Ephesians 3:20');h.detect();h.setConfirm(false);h.ctx.clearTranscript();
 assert.equal(h.state.detectionHistory.length,1);assert.equal(h.state.transcriptLines.length,1);
});
test('save abandons an old pending session after an explicit Clear transcript',async()=>{
 const h=uiHarness();let finish;h.ctx.window.AIDetection.flushPending=()=>new Promise(r=>finish=r);
 h.line('Ephesians 3:20');h.detect();const pending=h.ctx.saveTranscriptHistory();h.ctx.clearTranscript();h.line('A new sermon.');finish();await pending;
 assert.equal(h.saved.length,0);
});
test('end-to-end production parser to history survives clear and identical later re-quotation',async()=>{
 const h=uiHarness(),engine=harness();await engine.ready;fillReferences(engine,['Ephesians 3:20','Ephesians 3:21','Romans 8:26']);
 await engine.ai.init('',h.ctx.handleDetection,{getTranslation:()=> 'TEST'});h.ctx.window.AIDetection=engine.ai;
 function send(text){const line=h.line(text);engine.line(text,1500,line);}
 send('Ephesians 3:20');send('And 21. Amen.');h.ctx.clearDetections();send('Romans chapter eight. Verse 26.');send('Ephesians 3:20');
 await h.ctx.saveTranscriptHistory();assert.deepEqual(Array.from(h.saved[0].detectedVerses),['Ephesians 3:20','Romans 8:26','Ephesians 3:21','Ephesians 3:20']);
 assert.equal(h.saved[0].detectionEvents.length,4);
});
test('a failed permanent save cannot delete the recovery file',async()=>{
 const h=uiHarness();h.line('Ephesians 3:20');h.detect();h.ctx.window.electronAPI.saveTranscript=async()=>({success:false,error:'Test write failure'});
 await assert.rejects(h.ctx.saveTranscriptHistory(),/Test write failure/);assert.equal(h.cleared(),0);
});
test('a failed recovery save retains the original recovery file',async()=>{
 const h=uiHarness();h.ctx.window.electronAPI.checkTranscriptAutosave=async()=>({found:true,data:{text:'Recovered words',detectedVerses:['Ephesians 3:20']}});
 h.ctx.window.electronAPI.saveTranscript=async()=>({success:false,error:'Test write failure'});
 await h.ctx._checkTranscriptAutosaveOnStartup();assert.equal(h.cleared(),0);
});
test('a save completing during a new active recording preserves that recovery buffer',async()=>{
 const h=uiHarness();h.line('Ephesians 3:20');h.detect();h.state.isRecording=true;
 assert.equal(await h.ctx.saveTranscriptHistory(),true);assert.equal(h.cleared(),0);
});
