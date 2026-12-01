'use strict';
const test=require('node:test'),assert=require('node:assert/strict'),fs=require('node:fs'),fsp=fs.promises,path=require('node:path'),os=require('node:os'),vm=require('node:vm');
const {execFileSync,spawnSync}=require('node:child_process');
const {RecorderService,MAX_CHUNK,install}=require('../src/sermon-audio-recorder');
const {loadPreload}=require('./preload-test-harness.cjs');
const Policy=require('../src/renderer/js/detection-policy'),root=path.resolve(__dirname,'..');
let encoder=process.env.AUDIO_TEST_FFMPEG||(process.platform==='linux'&&fs.existsSync('/usr/bin/ffmpeg')?'/usr/bin/ffmpeg':null);
if(!encoder)try{encoder=require('../src/sermon-audio-recorder').bundledEncoder();}catch(_){}
// ffmpeg-static provides the app encoder, but not the test-only ffprobe tool.
const probeCommand=process.env.AUDIO_TEST_FFPROBE||'ffprobe';
const probeAvailable=!!encoder&&spawnSync(probeCommand,['-version'],{stdio:'ignore',timeout:5000,windowsHide:true}).status===0;
const nativeProbeSkip=!encoder?'FFmpeg unavailable; set AUDIO_TEST_FFMPEG to run native audio tests':!probeAvailable?'ffprobe unavailable; install FFmpeg tools or set AUDIO_TEST_FFPROBE':false;
function tone(seconds,rate=48000){const b=Buffer.alloc(Math.floor(seconds*rate)*2);for(let i=0;i<b.length/2;i++)b.writeInt16LE(Math.round(10000*Math.sin(2*Math.PI*440*i/rate)),i*2);return b;}
async function fixture(t){const directory=await fsp.mkdtemp(path.join(os.tmpdir(),'ac-audio-'));t.after(()=>fsp.rm(directory,{recursive:true,force:true}));return new RecorderService({directory,encoder:()=>encoder});}
for(const threshold of [.6,.75,.85]){
 for(const state of ['queued','held','cancelled','present-failed','present-dispatched'])test(`Confirmed colour survives age and ${state} at threshold ${threshold}`,()=>{const d={confirmation:'reference',confidence:.97,autoEligible:true,sourceTime:Date.now()-600000,presentationState:state};assert.equal(Policy.indicator(d,{confidenceThreshold:threshold}).className,'high');assert.equal(Policy.eligible(d,{confidenceThreshold:threshold}).reason,'stale-evidence');});
 test(`Selected threshold ${threshold} is inclusive`,()=>{const d={confirmation:'quotation',confidence:threshold,autoEligible:true};assert.equal(Policy.indicator(d,{confidenceThreshold:threshold}).className,'high');assert.equal(Policy.indicator({...d,confidence:threshold-.01},{confidenceThreshold:threshold}).className,'low');});
}
test('Suggestion remains amber at 99%',()=>assert.equal(Policy.indicator({confidence:.99,confirmation:'suggestion',autoEligible:false},{}).className,'med'));
test('Rejected reference is not green',()=>assert.equal(Policy.indicator({confidence:.97,confirmation:'reference',status:'rejected'},{}).className,'low'));
test('Canvas removes recorded matches but keeps passages and history',()=>{const s=fs.readFileSync(path.join(root,'src/renderer/js/app.js'),'utf8'),r=s.slice(s.indexOf('function renderDetections()'),s.indexOf('function clearDetections()'));assert(!r.includes("evidence.className='det-evidence'"));assert(!r.includes('recorded ${'));assert(r.includes('Expand passage'));assert(s.includes('function getTranscriptDetectionEvents()'));assert(s.includes('State.detectionHistory'));});
test('Both shipped preloads route recorder commands and release event subscriptions', async () => {
 for(const relativePath of ['preload.js','src/preload.js']) {
  const h=loadPreload(relativePath),api=h.api.sermonAudio,payload={id:'recording-session',sequence:0,pcm:Buffer.alloc(8)};
  for(const [method,channel] of [['begin','begin'],['append','append'],['finish','finish'],['saveCopy','save-copy']]) {
   await api[method](payload);assert.deepEqual(h.calls.pop(),['sermon-audio:'+channel,payload]);
  }
  for(const [method,channel] of [['info','info'],['permission','permission'],['openFolder','open-folder']]) {
   await api[method]();assert.deepEqual(h.calls.pop(),['sermon-audio:'+channel]);
  }
  let stops=0,fault=null;
  const stop=api.onStopRequest(()=>stops++),unsubscribe=api.onFault(value=>fault=value);
  h.ipcRenderer.emit('sermon-audio-stop-request');h.ipcRenderer.emit('sermon-audio-fault',{},'Encoder stopped');
  assert.equal(stops,1);assert.equal(fault,'Encoder stopped');
  stop();unsubscribe();assert.equal(h.ipcRenderer.listenerCount('sermon-audio-stop-request'),0);assert.equal(h.ipcRenderer.listenerCount('sermon-audio-fault'),0);
 }
});
function worklet(){let Klass;class Processor{constructor(){this.messages=[];this.port={postMessage:m=>this.messages.push(m)};}}vm.runInNewContext(fs.readFileSync(path.join(root,'src/renderer/js/sermon-audio-worklet.js'),'utf8'),{AudioWorkletProcessor:Processor,registerProcessor:(_n,c)=>Klass=c,Int16Array,Math});return new Klass();}
test('Worklet excludes paused samples and outputs silence',()=>{const w=worklet(),input=new Float32Array(128).fill(.25),out=new Float32Array(128).fill(1);w.process([[input]],[[out]]);assert(out.every(x=>x===0));w.port.onmessage({data:{type:'pause',value:true}});w.process([[input]],[[out]]);w.port.onmessage({data:{type:'pause',value:false}});w.process([[input]],[[out]]);w.port.onmessage({data:{type:'stop'}});assert.equal(w.messages.filter(m=>m.type==='pcm').reduce((s,m)=>s+m.pcm.byteLength/2,0),256);assert.equal(w.messages.at(-1).type,'flushed');});
test('Worklet stops before unbounded buffers accumulate',()=>{const w=worklet();for(let i=0;i<100;i++)w.process([[new Float32Array(8192)]],[]);assert.equal(w.messages.filter(m=>m.type==='pcm').length,32);assert.equal(w.messages.filter(m=>m.type==='fault').length,1);});
test('Worklet mixes stereo, clips safely to Int16',()=>{const w=worklet();w.process([[new Float32Array([2,-2]),new Float32Array([2,-2])]],[]);w.port.onmessage({data:{type:'stop'}});assert.deepEqual([...new Int16Array(w.messages.find(m=>m.type==='pcm').pcm)],[32767,-32768]);});
test('Native streaming produces a decodable 128 kbps mono MP3',{skip:nativeProbeSkip},async t=>{const s=await fixture(t),a=await s.begin({sampleRate:48000}),pcm=tone(3);let sequence=0;for(let i=0;i<pcm.length;i+=16384)await s.append({id:a.id,sequence:sequence++,pcm:pcm.subarray(i,i+16384)});const r=await s.finish({id:a.id});assert(r.saved&&!r.interrupted);assert.equal(r.seconds,3);assert(r.bytes>40000);assert.equal(s.active,null);const probe=JSON.parse(execFileSync(probeCommand,['-v','error','-show_streams','-show_format','-of','json',r.path],{encoding:'utf8'}));assert.equal(probe.streams[0].codec_name,'mp3');assert.equal(probe.streams[0].channels,1);assert.equal(probe.streams[0].sample_rate,'44100');assert.equal(probe.streams[0].bit_rate,'128000');assert(Math.abs(Number(probe.format.duration)-3)<.2);const decoded=execFileSync(encoder,['-v','error','-i',r.path,'-f','s16le','-ac','1','pipe:1']);let energy=0;for(let i=0;i<decoded.length;i+=2)energy+=decoded.readInt16LE(i)**2;assert(Math.sqrt(energy/(decoded.length/2))>1000);assert.equal((await s.list()).length,1);await assert.rejects(s.sourceFile('../secret.txt'),/Invalid/);});
test('Invalid sessions, chunk order, size and types rejected',{skip:!encoder},async t=>{const s=await fixture(t),a=await s.begin();await assert.rejects(s.begin(),/already/);await assert.rejects(s.append({id:'other',sequence:0,pcm:Buffer.alloc(8)}),/matching/);await assert.rejects(s.append({id:a.id,sequence:1,pcm:Buffer.alloc(8)}),/order/);await assert.rejects(s.append({id:a.id,sequence:0,pcm:Buffer.alloc(MAX_CHUNK+2)}),/length/);await assert.rejects(s.append({id:a.id,sequence:0,pcm:[1,2]}),/binary/);await s.finish({id:a.id});});
test('Empty capture is not reported as a saved sermon',{skip:!encoder},async t=>{const s=await fixture(t),a=await s.begin(),r=await s.finish({id:a.id});assert(r.empty&&!r.saved);assert.equal((await s.list()).length,0);});
test('Interrupted recording preserves written MP3',{skip:!encoder},async t=>{const s=await fixture(t),a=await s.begin();await s.append({id:a.id,sequence:0,pcm:tone(.5)});const r=await s.finish({id:a.id,interrupted:true});assert(r.saved&&r.interrupted);assert(r.name.endsWith('.interrupted.mp3'));});
test('Missing encoder gives error and releases state',async t=>{const s=await fixture(t);s.encoder=()=>path.join(s.directory,'no-encoder');await assert.rejects(s.begin(),/ENOENT/);assert.equal(s.busy,false);});
test('Invalid sample rate rejected',async t=>{const s=await fixture(t);await assert.rejects(s.begin({sampleRate:NaN}),/sample rate/);await assert.rejects(s.begin({sampleRate:192001}),/sample rate/);});
test('Saved recording export rejects symlinks',{skip:process.platform==='win32'},async t=>{const s=await fixture(t),name='Sermon-20261015-123456-'+'a'.repeat(32)+'.mp3',outside=path.join(s.directory,'private.txt');await fsp.writeFile(outside,'x'.repeat(300));await fsp.symlink(outside,path.join(s.directory,name));assert.equal((await s.list()).length,0);await assert.rejects(s.sourceFile(name),/not ready/);});
test('Native IPC denies foreign windows, subframes and non-app URL',async t=>{
 const {EventEmitter}=require('node:events'),directory=await fsp.mkdtemp(path.join(os.tmpdir(),'ac-ipc-'));t.after(()=>fsp.rm(directory,{recursive:true,force:true}));const app=new EventEmitter();app.getPath=()=>directory;const handlers=new Map(),frame={url:'http://127.0.0.1:12345/index.html'},wc={mainFrame:frame,send(){}},win={webContents:wc,isDestroyed:()=>false};
 install({app,ipcMain:{handle:(n,f)=>handlers.set(n,f)},dialog:{},shell:{},powerSaveBlocker:{},getMainWindow:()=>win,getRendererPort:()=>12345});
 const fn=handlers.get('sermon-audio:info');assert(!(await fn({sender:{mainFrame:frame},senderFrame:frame})).success);assert(!(await fn({sender:wc,senderFrame:{...frame}})).success);frame.url='https://evil.example/index.html';assert(!(await fn({sender:wc,senderFrame:frame})).success);frame.url='http://127.0.0.1:12345/index.html';assert((await fn({sender:wc,senderFrame:frame})).success);
});
