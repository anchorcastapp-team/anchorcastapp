'use strict';
const test = require('node:test'), assert = require('node:assert/strict');
const fs = require('node:fs'), fsp = fs.promises, path = require('node:path'), os = require('node:os'), crypto = require('node:crypto');
const { execFileSync } = require('node:child_process'), { EventEmitter } = require('node:events');
const C = require('../src/recording-branding-config');
const { BrandingService, requestSpeech, runEncoder, wavDuration } = require('../src/recording-branding');
const { RecorderService } = require('../src/sermon-audio-recorder');
const { install, isTrusted } = require('../src/recording-branding-bridge');
const { loadPreload } = require('./preload-test-harness.cjs');
const root = path.resolve(__dirname, '..');
let encoder = process.env.AUDIO_TEST_FFMPEG;
if (!encoder && process.platform === 'linux' && fs.existsSync('/usr/bin/ffmpeg')) encoder = '/usr/bin/ffmpeg';
if (!encoder) try { encoder = require('../src/sermon-audio-recorder').bundledEncoder(); } catch (_) {}
const hash = b => crypto.createHash('sha256').update(b).digest('hex');
async function fixture(t) {
  const dir = await fsp.mkdtemp(path.join(os.tmpdir(), 'ac-brand-')); t.after(() => fsp.rm(dir, { recursive: true, force: true }));
  const recordings = new RecorderService({ directory: path.join(dir, 'Recordings'), encoder: () => encoder });
  await fsp.mkdir(recordings.directory, { recursive: true });
  return { dir, recordings, service: new BrandingService({ directory: path.join(dir, 'Branding'), recordings, encoder: () => encoder }) };
}
function tone(file, frequency = 440, duration = 1) {
  execFileSync(encoder, ['-v', 'error', '-f', 'lavfi', '-i', `sine=frequency=${frequency}:duration=${duration}:sample_rate=44100`, '-ac', '1', '-c:a', 'libmp3lame', '-b:a', '128k', '-y', file]); return file;
}
function duration(file) { const pcm = execFileSync(encoder, ['-v', 'error', '-i', file, '-ac', '1', '-ar', '44100', '-f', 's16le', 'pipe:1'], { maxBuffer: 64 * 1024 * 1024 }); return pcm.length / 2 / 44100; }
async function save(s, changes = {}) { const d = await s.state(); return s.save({ revision: d.revision, config: { ...d.config, ...changes } }); }
async function imported(t, { music = 'none' } = {}) {
  const f = await fixture(t); await save(f.service, { introText: 'Welcome to this message.', outroText: 'Thank you for listening.', music, gapSeconds: .2 });
  await f.service.importVoice({ slot: 'intro', input: tone(path.join(f.dir, 'intro.mp3'), 220), revision: (await f.service.state()).revision });
  await f.service.importVoice({ slot: 'outro', input: tone(path.join(f.dir, 'outro.mp3'), 880), revision: (await f.service.state()).revision });
  f.name = 'Sermon-20261015-123456-' + 'a'.repeat(32) + '.mp3'; f.raw = tone(path.join(f.recordings.directory, f.name), 440, 2); return f;
}
test('Generic scripts and default male/formal preset are present', () => { const c = C.defaults(); assert(c.introText.startsWith('Welcome,')); assert(!c.introText.includes('Lighthouse Fremont')); assert(c.outroText.startsWith('Thank you for listening.')); assert(!c.outroText.includes('[phone number]')); assert.equal(c.voice, 'onyx'); assert(c.instructions.includes('formal, warm male')); });
test('All unfilled contact placeholders are blocked before speech generation', () => assert.throws(() => C.speechPayload({ ...C.defaults(), outroText: 'Contact [phone number], [email address], [platform] @[handle].' }, 'outro'), /phone number/));
test('Filled phone/email/platform/handle resolve without duplicating @', () => { const c = C.validate({ ...C.defaults(), outroText: 'Contact [phone number], [email address], [platform] @[handle].', phone: '510 555 0100', email: 'info@example.test', platform: 'YouTube', handle: '@lighthouse-test' }); const p = C.speechPayload(c, 'outro'); assert(!p.input.includes('[')); assert(p.input.includes('@lighthouse-test')); assert(!p.input.includes('@@')); assert.equal(p.input, 'Contact 510 555 0100, info@example.test, YouTube @lighthouse-test.'); });
test('Generated introduction reads only the user script, with no injected announcement', () => { const c = C.defaults(), p = C.speechPayload(c, 'intro'); assert.equal(p.input, c.introText); assert.equal(p.model, 'gpt-4o-mini-tts'); assert.equal(p.response_format, 'mp3'); });
test('No arbitrary model, key or file field is accepted as configuration', () => { const c = C.validate({ ...C.defaults(), apiKey: 'secret', model: 'injected', file: '../../x' }); assert(!('apiKey' in c)); assert(!('model' in c)); assert(!('file' in c)); });
for (const [key, value] of [['musicVolume', 36], ['musicVolume', -1], ['speed', NaN], ['speed', 2], ['gapSeconds', 3], ['leadSeconds', -1], ['tailSeconds', 6], ['voice', 'unknown'], ['music', 'http://example.test/file.mp3'], ['introText', 'x'.repeat(3501)]]) test('Invalid setting rejected: ' + key + ' ' + value, () => assert.throws(() => C.validate({ ...C.defaults(), [key]: value })));
test('Import can use a blank script; cloud generation cannot', () => { const c = { ...C.defaults(), introText: '' }; assert(C.textSignature(c, 'intro', true)); assert.throws(() => C.speechPayload(c, 'intro'), /text/); });
test('Imported voice ignores synthetic voice choice but detects text edits', () => { const c = C.defaults(); assert.equal(C.textSignature(c, 'intro', true), C.textSignature({ ...c, voice: 'cedar' }, 'intro', true)); assert.notEqual(C.textSignature(c, 'intro', true), C.textSignature({ ...c, introText: 'Different' }, 'intro', true)); });
test('Background settings do not change paid voice signature', () => { const c = C.defaults(); assert.equal(C.textSignature(c, 'intro'), C.textSignature({ ...c, musicVolume: 30, music: 'none' }, 'intro')); });
test('WAV parser rejects non-audio and truncated chunks', () => { assert.throws(() => wavDuration(Buffer.from('This is not audio.'))); const b = Buffer.alloc(20); b.write('RIFF'); b.write('WAVE', 8); b.write('data', 12); b.writeUInt32LE(10000, 16); assert.throws(() => wavDuration(b), /incomplete/); });
function requestStub({ status = 200, type = 'audio/mpeg', data = Buffer.alloc(1024, 1), wait = false } = {}) {
  let capture;
  const request = (opts, cb) => { const req = new EventEmitter(); capture = { opts }; req.setTimeout = (_ms, fn) => { capture.timeout = fn; }; req.destroy = () => { capture.destroyed = true; }; req.end = body => { capture.payload = JSON.parse(body.toString()); if (wait) return; const res = new EventEmitter(); res.statusCode = status; res.headers = { 'content-type': type }; res.destroy = () => {}; queueMicrotask(() => { cb(res); if (status === 200) { res.emit('data', data); res.emit('end'); } }); }; return req; };
  return { request, get: () => capture };
}
test('TTS request uses only official HTTPS endpoint and specified script', async () => { const stub = requestStub(), payload = C.speechPayload(C.defaults(), 'intro'); const b = await requestSpeech({ key: 'test-key', payload, request: stub.request }); assert(b.length); assert.equal(stub.get().opts.hostname, 'api.openai.com'); assert.equal(stub.get().opts.path, '/v1/audio/speech'); assert.equal(stub.get().opts.port, 443); assert.deepEqual(stub.get().payload, payload); });
for (const status of [401, 403, 429, 500]) test('Provider HTTP ' + status + ' produces safe actionable error', async () => { const stub = requestStub({ status }); await assert.rejects(requestSpeech({ key: 'test-secret', payload: {}, request: stub.request }), e => !e.message.includes('test-secret')); });
test('Non-audio service response is rejected', async () => { const s = requestStub({ type: 'application/json' }); await assert.rejects(requestSpeech({ key: 'key', payload: {}, request: s.request }), /instead of audio/); });
test('Cancelled provider request releases resources without secret disclosure', async () => { const s = requestStub({ wait: true }), c = new AbortController(), p = requestSpeech({ key: 'secret', payload: {}, request: s.request, signal: c.signal }); c.abort(); await assert.rejects(p, /cancelled/); assert(s.get().destroyed); });
test('Total TTS deadline is bounded', async () => { const s = requestStub({ wait: true }); await assert.rejects(requestSpeech({ key: 'key', payload: {}, request: s.request, timeoutMs: 10 }), /exceeded/); assert(s.get().destroyed); });
test('Header-injection key rejected before requesting', async () => { let called = false; await assert.rejects(requestSpeech({ key: 'abc\r\nX-Foo:evil', payload: {}, request() { called = true; } })); assert.equal(called, false); });
test('Settings persist and concurrent stale writes are rejected', async t => { const { service: s, recordings, dir } = await fixture(t); const d = await s.state(); await s.save({ revision: d.revision, config: { ...d.config, music: 'none' } }); await assert.rejects(s.save({ revision: d.revision, config: d.config }), /changed/); const next = new BrandingService({ directory: path.join(dir, 'Branding'), recordings }); assert.equal((await next.state()).config.music, 'none'); });
test('Damaged configuration is not silently overwritten', async t => { const { service: s } = await fixture(t); await fsp.mkdir(s.assets, { recursive: true }); await fsp.writeFile(s.configFile, '{bad'); await assert.rejects(s.state(), /not replaced/); assert.equal(await fsp.readFile(s.configFile, 'utf8'), '{bad'); });
test('Consent and placeholders rejected before any provider call', async t => { const { service: s } = await fixture(t); let requests = 0; s.speak = async () => { requests++; }; await save(s, {outroText: 'Please contact [phone number].'}); const r = (await s.state()).revision; await assert.rejects(s.generate({ slot: 'intro', consent: false, revision: r }, 'key'), /Confirm/); await assert.rejects(s.generate({ slot: 'outro', consent: true, revision: r }, 'key'), /placeholder/); assert.equal(requests, 0); });
test('Missing API key does not create voice or alter saved text', async t => { const { service: s } = await fixture(t); await assert.rejects(s.generate({ slot: 'intro', consent: true, revision: 0 }, ''), /API key/); assert.equal((await s.state()).clips.intro.exists, false); });
test('Asset path traversal and symlinks are rejected', { skip: process.platform === 'win32' }, async t => { const { service: s, dir } = await fixture(t); await s.load(); await assert.rejects(s.asset('../../x')); const outer = path.join(dir, 'private.txt'); await fsp.writeFile(outer, 'secret'); const name = 'voice-' + 'b'.repeat(32) + '.wav'; await fsp.symlink(outer, path.join(s.assets, name)); await assert.rejects(s.asset(name), /regular/); });
test('Native frame trust only admits actual main/settings windows', () => { const frame = { url: 'http://127.0.0.1:54321/settings.html' }, wc = { mainFrame: frame }, w = { webContents: wc, isDestroyed: () => false }; const e = { sender: wc, senderFrame: frame }; assert(isTrusted(e, [[w, 'settings.html']], 54321)); assert(!isTrusted({ ...e, senderFrame: { ...frame } }, [[w, 'settings.html']], 54321)); assert(!isTrusted(e, [[w, 'index.html']], 54321)); frame.url = 'https://evil.test/settings.html'; assert(!isTrusted(e, [[w, 'settings.html']], 54321)); });
test('Native compose rejects a Settings caller and arbitrary foreign frames', async t => { const { service, recordings, dir } = await fixture(t); const mainFrame = { url: 'http://127.0.0.1:1234/index.html' }, settingsFrame = { url: 'http://127.0.0.1:1234/settings.html' }; const wc = f => ({ mainFrame: f, send() {} }); const main = { webContents: wc(mainFrame), isDestroyed: () => false }, settings = { webContents: wc(settingsFrame), isDestroyed: () => false }; const handlers = new Map(), app = new EventEmitter(); app.getPath = () => dir; install({ app, ipcMain: { handle: (k,v) => handlers.set(k,v) }, dialog: {}, shell: {}, powerSaveBlocker: {}, getMainWindow: () => main, getSettingsWindow: () => settings, getRendererPort: () => 1234, getSettings: () => ({}), recordings, service, openRecordingSettings() {} }); const r = await handlers.get('audio-branding:compose')({ sender: settings.webContents, senderFrame: settingsFrame }, { name: '../../private' }); assert.equal(r.success, false); });
test('Real voice import creates reusable MP3 with no cloud request', { skip: !encoder }, async t => { const f = await imported(t); f.service.speak = () => { throw Error('Network should not be called'); }; const s = await f.service.state(); assert(s.clips.intro.ready && s.clips.outro.ready); const preview = await f.service.preview({ slot: 'intro' }); assert(preview.bytes.length > 1000); assert.equal(s.clips.intro.source, 'imported'); });
test('Generated voice pipeline uses mocked provider bytes and prepares a real mix', { skip: !encoder }, async t => { const { service: s, dir } = await fixture(t); let payload, calls = 0; const mp3 = tone(path.join(dir, 'voice.mp3'), 330); s.speak = async p => { payload = p.payload; calls++; return fsp.readFile(mp3); }; const r = await s.generate({ slot: 'intro', consent: true, revision: 0 }, 'test-key'); assert(r.clips.intro.ready); assert.equal(payload.input, C.defaults().introText); assert(!payload.input.includes('AI-narrated')); assert.equal(calls, 1); const body = await fsp.readFile(s.configFile, 'utf8'); assert(!body.includes('test-key')); const mix = await s.asset((await s.load()).clips.intro.mix.file); assert(duration(mix) > 3); });
test('Failed generation keeps a previously prepared clip', { skip: !encoder }, async t => { const f = await imported(t), before = await fsp.readFile(f.service.configFile); f.service.speak = async () => { throw Error('provider unavailable'); }; await assert.rejects(f.service.generate({ slot: 'intro', consent: true, revision: (await f.service.state()).revision }, 'key'), /provider/); assert.deepEqual(await fsp.readFile(f.service.configFile), before); assert((await f.service.state()).clips.intro.ready); });
test('Music changes only require remixing; text changes require fresh narration', { skip: !encoder }, async t => { const { service: s } = await imported(t); await save(s, { music: 'warm', musicVolume: 12 }); let state = await s.state(); assert(state.clips.intro.voiceCurrent && !state.clips.intro.ready); await s.prepare({ slot: 'intro', revision: state.revision }); assert((await s.state()).clips.intro.ready); await save(s, { introText: 'A revised introduction.' }); state = await s.state(); assert(!state.clips.intro.ready && !state.clips.intro.voiceCurrent); await assert.rejects(s.prepare({ slot: 'intro', revision: state.revision }), /current/); });
test('Custom music import is local and stored under a managed generated name', { skip: !encoder }, async t => { const { service: s, dir } = await imported(t); const p = tone(path.join(dir, 'my music.mp3'), 110); await s.importMusic({ input: p, revision: (await s.state()).revision }); const d = await s.state(); assert(d.hasCustomMusic); assert.equal(d.config.music, 'custom'); assert.equal(d.customMusicName, 'my music.mp3'); assert(!d.clips.intro.ready); await s.prepare({ slot: 'intro', revision: d.revision }); assert((await s.state()).clips.intro.ready); });
for (const [intro, outro] of [[true, false], [false, true], [true, true]]) test('Real MP3 assembly, correct duration and immutable original: ' + intro + '/' + outro, { skip: !encoder }, async t => {
  const f = await imported(t), before = hash(await fsp.readFile(f.raw)); let requests = 0; f.service.speak = () => { requests++; throw Error('unexpected'); };
  const r = await f.service.compose({ name: f.name, intro, outro }); assert(r.saved); assert.equal(hash(await fsp.readFile(f.raw)), before); assert.equal(requests, 0);
  const expected = 2 + Number(intro) + Number(outro) + .2 * (Number(intro) + Number(outro)); assert(Math.abs(duration(r.path) - expected) < .2, `duration ${duration(r.path)} expected ${expected}`);
});
test('Intro/sermon/outro order verified from decoded signal frequencies', { skip: !encoder }, async t => {
  const f = await imported(t), r = await f.service.compose({ name: f.name, intro: true, outro: true }); const pcm = execFileSync(encoder, ['-v', 'error', '-i', r.path, '-ar', '8000', '-ac', '1', '-f', 's16le', 'pipe:1']);
  function power(start, frequency) { let re = 0, im = 0; for (let i = 0; i < 2000; i++) { const x = pcm.readInt16LE((Math.floor(start * 8000) + i) * 2), a = 2 * Math.PI * frequency * i / 8000; re += x * Math.cos(a); im += x * Math.sin(a); } return re*re+im*im; }
  for (const [time, freq] of [[.3,220],[1.6,440],[3.6,880]]) for (const other of [220,440,880].filter(x=>x!==freq)) assert(power(time,freq)>power(time,other)*10);
});
test('No selected clips and stale clips cannot create an export', { skip: !encoder }, async t => { const f = await imported(t); await assert.rejects(f.service.compose({ name: f.name }), /Select/); await save(f.service, { outroText: 'Changed closing.' }); await assert.rejects(f.service.compose({ name: f.name, outro: true }), /not ready/); assert(fs.existsSync(f.raw)); });
test('Raw recording path traversal is refused at export', { skip: !encoder }, async t => { const f = await imported(t); await assert.rejects(f.service.compose({ name: '../../private.mp3', intro: true }), /Invalid/); });
test('Failed assembly cleans temporary output and leaves originals/templates usable', { skip: !encoder }, async t => { const f = await imported(t), before = hash(await fsp.readFile(f.raw)); f.service.run = async (_x, args) => { await fsp.writeFile(args.at(-1), 'partial'); throw Error('disk failure'); }; await assert.rejects(f.service.compose({ name: f.name, intro: true }), /disk failure/); assert.equal(hash(await fsp.readFile(f.raw)), before); assert.equal((await fsp.readdir(f.service.exports)).length, 0); assert((await f.service.state()).clips.intro.ready); });
test('Cancellation stops assembly, unlocks settings and preserves original', { skip: !encoder }, async t => { const f = await imported(t), before = hash(await fsp.readFile(f.raw)); let entered; const started = new Promise(r=>entered=r); f.service.run = async (_x,args,{signal}) => { await fsp.writeFile(args.at(-1),'partial'); entered(); await new Promise((_r,reject)=>signal.addEventListener('abort',()=>reject(Error('cancelled')),{once:true})); }; const p = f.service.compose({ name:f.name,intro:true }); await started; const rejection = assert.rejects(p,/cancelled/); await f.service.cancel(); await rejection; assert.equal(f.service.job,null); assert.equal(hash(await fsp.readFile(f.raw)),before); assert.equal((await fsp.readdir(f.service.exports)).length,0); });
test('Long imported audio is rejected instead of silently truncated', { skip: !encoder }, async t => { const {service:s,dir} = await fixture(t); const input=tone(path.join(dir,'long.mp3'),220,181); await assert.rejects(s.importVoice({slot:'intro',input,revision:0}),/three minutes/); assert(!(await s.state()).clips.intro.exists); });
test('Both shipped preloads expose voiceover commands and removable progress listeners', async () => {
  for (const relativePath of ['preload.js', 'src/preload.js']) {
    const h = loadPreload(relativePath), api = h.api.recordingBranding;
    const payload = { slot: 'intro', revision: 3, consent: true };
    for (const [method, channel] of [['save','save'], ['generate','generate'], ['importVoice','import-voice'], ['importMusic','import-music'], ['prepare','prepare'], ['preview','preview'], ['saveExportAs','save-export-as']]) {
      await api[method](payload); assert.deepEqual(h.calls.pop(), ['audio-branding:' + channel, payload]);
    }
    for (const [method, channel] of [['get','get'], ['previewMusic','preview-music'], ['openSettings','open-settings'], ['openExports','open-exports']]) {
      await api[method](); assert.deepEqual(h.calls.pop(), ['audio-branding:' + channel]);
    }
    let progress, changed = 0, opened = 0;
    const off = [api.onProgress(data => { progress = data; }), api.onChanged(() => changed++), api.onOpenRecording(() => opened++)];
    h.ipcRenderer.emit('audio-branding:progress', {}, payload); h.ipcRenderer.emit('audio-branding:changed'); h.ipcRenderer.emit('audio-branding:open-recording');
    assert.equal(progress, payload); assert.equal(changed, 1); assert.equal(opened, 1);
    for (const unsubscribe of off) unsubscribe();
    for (const channel of ['progress','changed','open-recording']) assert.equal(h.ipcRenderer.listenerCount('audio-branding:' + channel), 0);
  }
});

test('Missing encoder is detected before any paid voice request', async t => {
  const {service:s} = await fixture(t); let calls=0;
  s.encoder=()=>{throw Error('MP3 encoder missing');}; s.speak=async()=>{calls++; return Buffer.alloc(1000);};
  await assert.rejects(s.generate({slot:'intro',consent:true,revision:0},'test-key'),/encoder missing/);
  assert.equal(calls,0); assert.equal(s.job,null);
});
function guardFixture() {
  const service = new EventEmitter(); service.job={kind:'compose'}; let cancelled=0, quit=0, closed=0, response=0, prompts=0;
  service.cancel=async()=>{cancelled++;service.job=null;return {cancelled:true};};
  const win=new EventEmitter();win.webContents={send(){}};win.isDestroyed=()=>false;win.close=()=>closed++;
  const app=new EventEmitter();app.quit=()=>quit++;const recordings={busy:false};
  install({app,ipcMain:{handle(){}},dialog:{showMessageBoxSync(){prompts++;return response;}},shell:{},powerSaveBlocker:{},
    getMainWindow:()=>win,getSettingsWindow:()=>null,getRendererPort:()=>1234,getSettings:()=>({}),recordings,service,openRecordingSettings(){}});
  app.emit('browser-window-created',{},win);
  return {service,recordings,app,win,setResponse:v=>response=v,counts:()=>({cancelled,quit,closed,prompts}),event:()=>({defaultPrevented:false,preventDefault(){this.defaultPrevented=true;}})};
}
test('Quit during export keeps app open when cancellation is declined',()=>{
 const f=guardFixture(),e=f.event();f.app.emit('before-quit',e);assert(e.defaultPrevented);assert.equal(f.counts().cancelled,0);assert.equal(f.counts().quit,0);
});
test('Confirmed quit awaits job cancellation before requesting quit',async()=>{
 const f=guardFixture(),e=f.event();f.setResponse(1);f.app.emit('before-quit',e);assert(e.defaultPrevented);await new Promise(r=>setImmediate(r));assert.deepEqual(f.counts(),{cancelled:1,quit:1,closed:0,prompts:1});
});
test('Main-window Close protects a pending mix as well as application Quit',async()=>{
 const f=guardFixture(),e=f.event();f.setResponse(1);f.win.emit('close',e);assert(e.defaultPrevented);await new Promise(r=>setImmediate(r));assert.equal(f.counts().closed,1);assert.equal(f.counts().quit,0);assert.equal(f.service.job,null);
});
test('Raw recorder close protection keeps priority over optional branding',()=>{
 const f=guardFixture(),e=f.event();f.recordings.busy=true;f.app.emit('before-quit',e);assert.equal(f.counts().prompts,0);assert(!e.defaultPrevented);
});
test('Already-prevented close does not open a second confirmation',()=>{
 const f=guardFixture(),e=f.event();e.defaultPrevented=true;f.app.emit('before-quit',e);assert.equal(f.counts().prompts,0);
});

test('Resolved contacts cannot exceed the speech API input limit',()=>{const c=C.validate({...C.defaults(),introText:'[phone number] '.repeat(150),phone:'9'.repeat(100)});assert.throws(()=>C.speechPayload(c,'intro'),/too long/);});

// Shared audio assets: accept either supported on-disk folder spelling.
const { bundledMusicFile } = require('../src/recording-branding');
const shippedMusicFile = ['audio', 'Audio'].map(folder => path.join(root, 'assets', folder, 'warm-welcome.mp3')).find(file => fs.existsSync(file));
async function assetLayout(t, folder = 'audio', suffix = 'project') {
  const dir = await fsp.mkdtemp(path.join(os.tmpdir(), 'ac-audio-path-'));
  t.after(() => fsp.rm(dir, { recursive: true, force: true }));
  const project = path.join(dir, suffix), source = path.join(project, 'src');
  const audio = path.join(project, 'assets', folder);
  await fsp.mkdir(source, { recursive: true }); await fsp.mkdir(audio, { recursive: true });
  const file = path.join(audio, 'warm-welcome.mp3');
  await fsp.copyFile(shippedMusicFile, file);
  return { dir, project, source, file };
}
test('Bundled Warm Welcome resolves to the shipped shared audio folder', () => {
  assert(shippedMusicFile, 'The shared Warm Welcome music must be included');
  assert.equal(bundledMusicFile(), shippedMusicFile);
  assert(fs.statSync(bundledMusicFile()).size > 1000);
});
test('The shipped music bytes are unchanged after moving folders', async () => {
  assert.equal(hash(await fsp.readFile(bundledMusicFile())), 'a2b778c87da2faa7b7853cf2ebdd8159d6d6e080d1c9ddc1ab66d5b7c39e6b28');
  assert(fs.existsSync(path.join(path.dirname(shippedMusicFile), 'warm-welcome.NOTICE.md')));
});
test('Music lookup does not depend on the process working directory', async t => {
  const { dir } = await assetLayout(t);
  const found = execFileSync(process.execPath, ['-e', 'process.stdout.write(require(' + JSON.stringify(path.join(root, 'src/recording-branding.js')) + ').bundledMusicFile())'], { cwd: dir, encoding: 'utf8' });
  assert.equal(found, shippedMusicFile);
});
test('Existing capitalized assets/Audio is supported when the lowercase file is absent', async t => {
  const f = await assetLayout(t, 'Audio');
  const lower = path.join(f.project, 'assets/audio/warm-welcome.mp3');
  // On a case-insensitive filesystem lowercase already resolves to the same file.
  assert.equal(bundledMusicFile(f.source), fs.existsSync(lower) ? lower : f.file);
  assert.equal(hash(await fsp.readFile(bundledMusicFile(f.source))), hash(await fsp.readFile(f.file)));
});
test('Lowercase shared audio path takes priority when both spellings are available', async t => {
  const f = await assetLayout(t);
  const upper = path.join(f.project, 'assets/Audio'); await fsp.mkdir(upper, { recursive: true });
  if (!fs.existsSync(path.join(upper, 'warm-welcome.mp3'))) await fsp.copyFile(f.file, path.join(upper, 'warm-welcome.mp3'));
  assert.equal(bundledMusicFile(f.source), f.file);
});
test('Missing shared bundle does not silently fall back to obsolete audio-assets', async t => {
  const f = await assetLayout(t); await fsp.unlink(f.file);
  const old = path.join(f.source, 'audio-assets'); await fsp.mkdir(old);
  await fsp.writeFile(path.join(old, 'warm-welcome.mp3'), 'obsolete');
  assert.equal(bundledMusicFile(f.source), f.file);
  const service = new BrandingService({ directory: path.join(f.dir, 'Branding'), recordings: { directory: path.join(f.dir, 'Recordings') }, builtin: bundledMusicFile(f.source) });
  const state = await service.load();
  await assert.rejects(service.musicFile(state), /Restore assets\/audio\/warm-welcome\.mp3/);
});
test('Shared music is staged in writable user data and reused without rewriting the bundle', async t => {
  const { service, dir } = await fixture(t), source = await fsp.readFile(bundledMusicFile());
  const d = await service.load(), first = await service.musicFile(d), second = await service.musicFile(d);
  assert.equal(first, second); assert.equal(path.dirname(first), service.assets);
  assert(first.startsWith(dir + path.sep)); assert.notEqual(first, bundledMusicFile());
  assert.deepEqual(await fsp.readFile(first), source);
  assert.deepEqual(await fsp.readFile(bundledMusicFile()), source);
  assert.equal((await fsp.readdir(service.assets)).filter(n => n.startsWith('music-')).length, 1);
});
test('Existing content-addressed music cache is preserved and no narration is regenerated', async t => {
  const { service } = await fixture(t), d = await service.load(), source = await fsp.readFile(bundledMusicFile());
  const cacheName = 'music-' + crypto.createHash('md5').update(source).digest('hex') + '.mp3';
  const cached = path.join(service.assets, cacheName); await fsp.writeFile(cached, source);
  const before = (await fsp.stat(cached)).mtimeMs;
  service.speak = () => { throw Error('No voice request should occur for an asset move'); };
  assert.equal(await service.musicFile(d), cached); assert.equal((await fsp.stat(cached)).mtimeMs, before);
});
test('Packaged resources/app.asar layout resolves root assets and stages a real file (layout simulation)', async t => {
  const f = await assetLayout(t, 'audio', 'App with spaces/resources/app.asar');
  for (const name of ['recording-branding.js', 'recording-branding-config.js', 'sermon-audio-recorder.js', 'recording-trim.js', 'recording-preview.js']) await fsp.copyFile(path.join(root, 'src', name), path.join(f.source, name));
  const packed = require(path.join(f.source, 'recording-branding.js'));
  const s = new packed.BrandingService({ directory: path.join(f.dir, 'userData/AudioBranding'), recordings: { directory: path.join(f.dir, 'userData/Recordings') } });
  assert.equal(s.builtin, f.file); const music = await s.musicFile(await s.load());
  assert(!music.includes('app.asar')); assert.deepEqual(await fsp.readFile(music), await fsp.readFile(f.file));
});
test('Real Linux/native test encoder reads and decodes music staged from assets/audio', { skip: !encoder }, async t => {
  const { service } = await fixture(t); const file = await service.musicFile(await service.load());
  assert(Math.abs(duration(file) - 48) < .25);
  const preview = await service.previewMusic(); assert.equal(preview.mime, 'audio/mpeg');
  assert.deepEqual(Buffer.from(preview.bytes), await fsp.readFile(bundledMusicFile()));
});
test('Music reproduction script targets the shared audio folder and contains no old output path', () => {
  const script = fs.readFileSync(path.join(root, 'scripts/make-warm-welcome.py'), 'utf8');
  assert(script.includes("ROOT/'assets/audio'")); assert(!script.includes("ROOT/'src/audio-assets"));
});
test('All desktop packaging variants include the encoder and shared audio resources', () => {
  const configs = fs.readdirSync(root).filter(name => /^electron-builder-(mac|win)-.*\.json$/.test(name));
  assert.equal(configs.length, 8, 'Check every maintained desktop installer configuration');
  for (const name of configs) {
    const config = JSON.parse(fs.readFileSync(path.join(root, name), 'utf8'));
    assert(config.files.includes('assets/**/*') || config.files.includes('assets/audio/**/*'), name + ': shared music inclusion');
    for (const rule of ['!src/audio-assets/**', '!audio-assets/**', 'node_modules/ffmpeg-static/**/*']) assert(config.files.includes(rule), name + ': ' + rule);
    assert(config.asarUnpack.includes('node_modules/ffmpeg-static/**'), name + ': executable encoder unpacking');
    if (config.mac) assert(config.mac.extendInfo?.NSMicrophoneUsageDescription, name + ': microphone permission description');
  }
});
