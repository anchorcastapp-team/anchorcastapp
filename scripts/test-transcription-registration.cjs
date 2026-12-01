'use strict';
// Tests extract patched production functions; no native Electron, microphone,
// credentials, SMTP service or speech provider is needed.
const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');
const root = path.resolve(__dirname, '..');
const main = fs.readFileSync(path.join(root, 'src/main.js'), 'utf8');
const app = fs.readFileSync(path.join(root, 'src/renderer/js/app.js'), 'utf8');
function section(source, start, end) {
  const a = source.indexOf(start), b = source.indexOf(end, a + start.length);
  assert(a >= 0 && b > a, 'Missing production section: ' + start);
  return source.slice(a, b);
}
function mainHarness(status = false) {
  let registered = status;
  const handlers = new Map(), calls = { fetches: [], emitted: [], starts: [] };
  const ctx = vm.createContext({
    Buffer, Int16Array, Date, FormData, Blob, AbortSignal,
    isRegistered() { if (registered instanceof Error) throw registered; return registered; },
    ipcMain: { handle: (name, fn) => handlers.set(name, fn) },
    mainWindow: { webContents: { send: (...args) => calls.emitted.push(args) } },
    WHISPER_URL: 'http://127.0.0.1:9999', WHISPER_SECRET: 'test-only',
    currentSettings: { openAiKey: 'test-key' }, whisperSource: 'local', whisperReady: true, whisperModel: 'small.en',
    startWhisperServer: async (model) => { calls.starts.push(model); return true; },
    stopWhisperServer() {}, buildWav: () => Buffer.from('test-only-wav'),
    normalizeTranscriptText: t => t, shouldEmitTranscript: () => true,
    fetch: async (url) => { calls.fetches.push(url); return { ok: true, json: async () => ({ text: 'Test verse text.' }), text: async () => 'Test verse text.' }; },
    console: { log() {}, warn() {} },
  });
  vm.runInContext(section(main, 'function requiresRegistration(', '// ─── END REGISTRATION SYSTEM'), ctx);
  vm.runInContext(section(main, "ipcMain.handle('whisper-status'", '// List all models'), ctx);
  vm.runInContext(section(main, 'let pcmChunks ', '\nfunction normalizeTranscriptText('), ctx);
  return { ctx, calls, handlers, setRegistration: value => { registered = value; }, eval: s => vm.runInContext(s, ctx) };
}
const flush = async () => { for (let i = 0; i < 15; i++) await Promise.resolve(); };
for (const provider of ['local', 'cloud', 'deepgram']) {
  test(`unregistered ${provider}: direct audio IPC denied before parsing or buffering`, async () => {
    const h = mainHarness(); h.ctx.whisperSource = provider;
    h.eval('pcmChunks=[new Int16Array(2)];pcmOverlap=new Int16Array(2);pcmTotalSamples=2;pcmQueue=[new Int16Array(2)]');
    const res = await h.handlers.get('push-audio-pcm')({}, { get length() { throw Error('Must not parse'); } });
    assert.equal(res.blocked, true); assert.equal(res.code, 'REGISTRATION_REQUIRED');
    assert.deepEqual(Array.from(h.eval('[pcmChunks.length,pcmOverlap.length,pcmTotalSamples,pcmQueue.length]')), [0, 0, 0, 0]);
    assert.equal(h.calls.fetches.length, 0);
  });
}
test('main-process registration verification errors deny access', async () => {
  const h = mainHarness(new Error('Unreadable registration'));
  const r = await h.handlers.get('push-audio-pcm')({}, new ArrayBuffer(2));
  assert.equal(r.blocked, true); assert.equal(r.code, 'REGISTRATION_STATUS_UNAVAILABLE');
});
test('unregistered ready Whisper model cannot process queued audio', async () => {
  const h = mainHarness(); h.eval('pcmQueue=[new Int16Array(80000).fill(2000)]');
  await h.ctx.processNextChunk(); assert.equal(h.calls.fetches.length, 0); assert.equal(h.eval('pcmQueue.length'), 0);
});
test('Whisper IPC remains registration gated; registered model start works', async () => {
  const h = mainHarness(); const start = h.handlers.get('whisper-start');
  assert.equal((await start({}, 'small')).blocked, true); assert.equal(h.calls.starts.length, 0);
  h.setRegistration(true); assert.equal((await start({}, 'small')).ready, true); assert.deepEqual(h.calls.starts, ['small.en']);
});
test('Whisper reinforcement is denied before network requests', async () => {
  const h = mainHarness(); assert.equal((await h.handlers.get('whisper-reinforce')({}, { text: 'Test' })).blocked, true);
  assert.equal(h.calls.fetches.length, 0);
});
for (const provider of ['local', 'cloud']) {
  test(`registered ${provider}: audio IPC processes and emits a transcript`, async () => {
    const h = mainHarness(true); h.ctx.whisperSource = provider;
    await h.handlers.get('push-audio-pcm')({}, new Int16Array(80000).fill(2000).buffer);
    await flush(); assert.equal(h.calls.fetches.length, 1); assert(h.calls.emitted.some(x => x[0] === 'transcript-result'));
    assert(h.calls.fetches[0].includes(provider === 'cloud' ? '/audio/transcriptions' : '/transcribe'));
  });
}
test('revoked registration drops an in-flight result and queued audio', async () => {
  const h = mainHarness(true); let finish;
  h.ctx.fetch = () => new Promise(r => { finish = r; });
  h.eval('pcmQueue=[new Int16Array(80000).fill(2000)]'); const task = h.ctx.processNextChunk();
  h.setRegistration(false); h.eval('pcmQueue.push(new Int16Array(2))');
  finish({ ok: true, json: async () => ({ text: 'Must not emit' }) }); await task;
  assert.equal(h.calls.emitted.length, 0); assert.equal(h.eval('pcmQueue.length'), 0); assert.equal(h.eval('pcmTranscribing'), false);
});
test('registration becomes effective without restart on the next audio request', async () => {
  const h = mainHarness(); const push = h.handlers.get('push-audio-pcm');
  assert((await push({}, new ArrayBuffer(2))).blocked); h.setRegistration(true);
  await push({}, new Int16Array(80000).fill(2000).buffer); await flush(); assert.equal(h.calls.fetches.length, 1);
});
function rendererHarness(initialStatus = { registered: false }, provider = 'local') {
  let status = initialStatus;
  const calls = { prompts: [], mic: 0, auto: 0, sessions: 0, sockets: [], toast: [], stops: 0, files: 0 };
  const nodes = new Map();
  function node(id) {
    if (!nodes.has(id)) nodes.set(id, { textContent: id === 'recordBtn' ? '▶ Start Transcript' : '', value: '', classList: { add() {}, remove() {} }, querySelector: () => null, style: {} });
    return nodes.get(id);
  }
  const State = { isRecording: false, whisperLocalReady: true, whisperSource: provider, transcriptLines: [{ text: 'Saved text stays here' }], settings: { deepgramKey: 'test-key', openAiKey: 'test-key' } };
  const ctx = vm.createContext({
    State, Date, URLSearchParams, Int16Array, Float32Array, ArrayBuffer,
    setTimeout, clearTimeout, setInterval, clearInterval,
    console: { log() {}, warn() {} }, document: { getElementById: node, querySelectorAll: () => [] },
    window: { electronAPI: {
      getRegistrationStatus: async () => { if (status instanceof Error) throw status; return status; },
      pushAudioPcm: async () => {},
    } },
    navigator: { mediaDevices: { getUserMedia: async () => { calls.mic++; return { getTracks: () => [{ stop: () => calls.stops++ }] }; } } },
    _startTranscriptAutosave: () => calls.auto++, _showWhisperSetupBanner: () => calls.toast.push('setup'),
    toast: text => calls.toast.push(text), removeInterim() {}, updateSrcToggleUI() {},
    stopRecording: () => { State.isRecording = false; calls.stops++; vm.runInContext('++_recordingStartGeneration;++_pcmCaptureGeneration', ctx); },
    startPcmCapture: async () => { calls.mic++; },
    WebSocket: class { constructor(url) { this.url=url; this.readyState=0;calls.sockets.push(this); } close() {} send() {} static OPEN=1; },
    pushTranscriptLine() {}, updateInterim() {},
  });
  vm.runInContext(section(app, '// TRANSCRIPTION_REGISTRATION_UI_BEGIN', '// TRANSCRIPTION_REGISTRATION_UI_END'), ctx);
  ctx.showTranscriptionRegistrationPrompt = unavailable => calls.prompts.push(unavailable);
  vm.runInContext(section(app, 'function toggleRecording()', '// ── AudioWorklet PCM'), ctx);
  vm.runInContext(section(app, 'async function transcribeAudioFile(', '\nfunction stopRecording('), ctx);
  vm.runInContext('let _deepgramStartGeneration=0,deepgramSocket=null,deepgramConnected=false,dgQuickFailCount=0;', ctx);
  vm.runInContext(section(app, 'async function startDeepgramStream()', '// Send PCM to Deepgram socket'), ctx);
  return { ctx, State, calls, node, setStatus: value => { status=value; }, eval: s => vm.runInContext(s, ctx) };
}
for (const provider of ['local', 'deepgram', 'cloud']) {
  test(`unregistered ${provider}: Start Transcript prompts without microphone or autosave`, async () => {
    const h=rendererHarness({registered:false},provider);await h.ctx.startRecording();
    assert.equal(h.State.isRecording,false);assert.equal(h.calls.mic,0);assert.equal(h.calls.auto,0);
    assert.equal(h.calls.prompts.length,1);assert.equal(h.node('recordBtn').textContent,'▶ Start Transcript');
    assert.equal(h.State.transcriptLines[0].text,'Saved text stays here');
  });
  test(`registered ${provider}: Start Transcript keeps normal recording behavior`, async () => {
    const h=rendererHarness({registered:true},provider);await h.ctx.startRecording();
    assert.equal(h.State.isRecording,true);assert.equal(h.calls.mic,1);assert.equal(h.calls.auto,1);assert.equal(h.calls.prompts.length,0);
  });
}
test('pending email does not count as activated registration', async () => {
  const h=rendererHarness({registered:false,emailSent:true,pendingEmail:'test@example.test'});await h.ctx.startRecording();assert.equal(h.calls.mic,0);assert.equal(h.calls.prompts.length,1);
});
for (const status of [null, {}, { registered:'true' }, new Error('IPC down')]) {
  test(`renderer denies unknown/failed registration status: ${JSON.stringify(status)}`, async () => {
    const h=rendererHarness(status);await h.ctx.startRecording();assert.equal(h.calls.mic,0);assert.deepEqual(h.calls.prompts,[true]);
  });
}
test('missing bridge denies rather than allowing browser-mode transcription', async () => {
  const h=rendererHarness();delete h.ctx.window.electronAPI.getRegistrationStatus;
  await h.ctx.startRecording();assert.equal(h.calls.mic,0);assert.deepEqual(h.calls.prompts,[true]);
});
test('unresolved status check times out without recording or granting access', async () => {
  const h=rendererHarness();let onTimeout;
  h.ctx.window.electronAPI.getRegistrationStatus=()=>new Promise(()=>{});
  h.ctx.setTimeout=fn=>{onTimeout=fn;return 1;};h.ctx.clearTimeout=()=>{};
  const task=h.ctx.startRecording();onTimeout();await task;assert.equal(h.calls.mic,0);assert.deepEqual(h.calls.prompts,[true]);
});
test('next click rechecks registration after activation, without cached denial', async () => {
  const h=rendererHarness();await h.ctx.startRecording();h.setStatus({registered:true});await h.ctx.startRecording();assert.equal(h.calls.mic,1);assert(h.State.isRecording);
});
test('repeated clicks while status is pending start only one capture', async () => {
  const h=rendererHarness();let finish;h.ctx.window.electronAPI.getRegistrationStatus=()=>new Promise(r=>{finish=r;});
  const first=h.ctx.startRecording(),second=h.ctx.startRecording();finish({registered:true});await Promise.all([first,second]);assert.equal(h.calls.mic,1);
});
test('Stop remains usable without registration checks', async () => {
  const h=rendererHarness();h.State.isRecording=true;await h.ctx.toggleRecording();assert.equal(h.calls.stops,1);assert.equal(h.calls.prompts.length,0);
});
test('unregistered direct Deepgram start does not open a WebSocket', async () => {
  const h=rendererHarness({registered:false},'deepgram');h.State.isRecording=true;await h.ctx.startDeepgramStream();assert.equal(h.calls.sockets.length,0);assert(!h.State.isRecording);
});
test('registered Deepgram direct path opens a WebSocket normally', async () => {
  const h=rendererHarness({registered:true},'deepgram');h.State.isRecording=true;await h.ctx.startDeepgramStream();assert.equal(h.calls.sockets.length,1);
});
test('Stop invalidates a Deepgram start that is awaiting registration status', async () => {
  const h=rendererHarness({registered:true},'deepgram');let finish;h.State.isRecording=true;
  h.ctx.window.electronAPI.getRegistrationStatus=()=>new Promise(r=>finish=r);
  const task=h.ctx.startDeepgramStream();h.ctx.stopDeepgramSocket();h.State.isRecording=false;finish({registered:true});await task;assert.equal(h.calls.sockets.length,0);
});
test('audio-file transcription is rejected before reading the selected file', async () => {
  const h=rendererHarness();await h.ctx.transcribeAudioFile({arrayBuffer(){h.calls.files++;throw Error('Must not read');}});assert.equal(h.calls.files,0);assert(!h.State.isRecording);
});
test('PCM capture cannot open microphone directly while unregistered', async () => {
  const h=rendererHarness();vm.runInContext(section(app,'async function startPcmCapture()', 'let _silenceDetectionTimer'),h.ctx);h.State.isRecording=true;
  await h.ctx.startPcmCapture();assert.equal(h.calls.mic,0);assert(!h.State.isRecording);
});
test('microphone permission resolving after Stop releases its tracks', async () => {
  const h=rendererHarness({registered:true});vm.runInContext(section(app,'async function startPcmCapture()', 'let _silenceDetectionTimer'),h.ctx);
  h.State.isRecording=true;let finish;h.ctx.navigator.mediaDevices.getUserMedia=()=>new Promise(r=>finish=r);
  const task=h.ctx.startPcmCapture();await flush();assert(finish);h.ctx.stopRecording();finish({getTracks:()=>[{stop:()=>h.calls.stops++}]});await task;assert.equal(h.calls.stops,2);
});
test('legacy speech and demo start paths do not bypass the registration check', async () => {
  const h=rendererHarness();vm.runInContext(section(app,'async function startSpeechAPI()', '// ── Audio file transcription'),h.ctx);
  h.State.isRecording=true;await h.ctx.startSpeechAPI();await h.ctx.startDemoMode();assert.equal(h.calls.mic,0);assert.equal(h.calls.prompts.length,2);
});
test('blocked PCM response stops capture, preserves transcript, and prompts', () => {
  const h=rendererHarness();h.State.isRecording=true;assert(h.ctx.handleTranscriptionRegistrationBlock({blocked:true,code:'REGISTRATION_REQUIRED'}));assert(!h.State.isRecording);assert.equal(h.calls.prompts.length,1);assert.equal(h.State.transcriptLines.length,1);
});
