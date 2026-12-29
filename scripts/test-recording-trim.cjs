'use strict';
const test = require('node:test'), assert = require('node:assert/strict');
const fs = require('node:fs'), fsp = fs.promises, path = require('node:path'), os = require('node:os'), crypto = require('node:crypto');
const http = require('node:http'), { EventEmitter } = require('node:events'), { execFileSync } = require('node:child_process');
const { validateTrim, fileIdentity, validateRequestId } = require('../src/recording-trim');
const { RecordingPreview, byteRange } = require('../src/recording-preview');
const { BrandingService, runEncoder } = require('../src/recording-branding');
const { RecorderService } = require('../src/sermon-audio-recorder');
const { loadPreload } = require('./preload-test-harness.cjs');
const root = path.resolve(__dirname, '..');
let encoder = process.env.AUDIO_TEST_FFMPEG;
if (!encoder && process.platform === 'linux' && fs.existsSync('/usr/bin/ffmpeg')) encoder = '/usr/bin/ffmpeg';
if (!encoder) try { encoder = require('../src/sermon-audio-recorder').bundledEncoder(); } catch (_) {}
const delay = ms => new Promise(r => setTimeout(r, ms));
const hash = file => crypto.createHash('sha256').update(fs.readFileSync(file)).digest('hex');
function encode(file, segments = [[220, 1], [440, 4], [880, 1]], piped = false) {
  const samples = segments.reduce((n, [, d]) => n + Math.round(d * 44100), 0), pcm = Buffer.alloc(samples * 2); let offset = 0;
  for (const [frequency, d] of segments) for (let i = 0; i < Math.round(d * 44100); i++) pcm.writeInt16LE(Math.round(9000 * Math.sin(2 * Math.PI * frequency * i / 44100)), (offset++) * 2);
  const args = ['-v', 'error', '-f', 's16le', '-ar', '44100', '-ac', '1', '-i', 'pipe:0', '-c:a', 'libmp3lame', '-b:a', '128k'];
  if (piped) fs.writeFileSync(file, execFileSync(encoder, [...args, '-f', 'mp3', 'pipe:1'], { input: pcm }));
  else execFileSync(encoder, [...args, '-y', file], { input: pcm });
}
function decode(file) { return execFileSync(encoder, ['-v', 'error', '-i', file, '-ar', '44100', '-ac', '1', '-f', 's16le', 'pipe:1'], { maxBuffer: 64 * 1024 * 1024 }); }
function freq(buffer, at, span = .25) {
  let crossings = 0; const first = Math.round(at * 44100), last = Math.min(buffer.length / 2 - 1, first + Math.round(span * 44100));
  for (let i = first + 1; i < last; i++) if (buffer.readInt16LE((i - 1) * 2) < 0 && buffer.readInt16LE(i * 2) >= 0) crossings++;
  return crossings * 44100 / (last - first);
}
async function fixture(t, piped = false) {
  const dir = await fsp.mkdtemp(path.join(os.tmpdir(), 'anchorcast-trim-'));
  const recordings = new RecorderService({ directory: path.join(dir, 'Recordings'), encoder: () => encoder });
  await fsp.mkdir(recordings.directory);
  const service = new BrandingService({ directory: path.join(dir, 'Branding'), recordings, encoder: () => encoder });
  t.after(async () => { await service.dispose(); await fsp.rm(dir, { recursive: true, force: true }); });
  const name = 'Sermon-20261015-120000-' + crypto.randomBytes(16).toString('hex') + '.mp3', raw = path.join(recordings.directory, name);
  encode(raw, undefined, piped);
  return { dir, recordings, service, name, raw };
}
async function clips(f) {
  const s = await f.service.state(); await f.service.save({ revision: s.revision, config: { ...s.config, music: 'none', gapSeconds: .2, introText: 'Welcome.', outroText: 'Thank you.' } });
  for (const [slot, frequency] of [['intro', 110], ['outro', 1760]]) {
    const file = path.join(f.dir, slot + '.mp3'); encode(file, [[frequency, .8]]);
    await f.service.importVoice({ slot, input: file, revision: (await f.service.state()).revision });
  }
}
function get(url, options = {}) {
  return new Promise((resolve, reject) => { const req = http.request(url, options, res => { const parts = []; res.on('data', c => parts.push(c)); res.on('end', () => resolve({ status: res.statusCode, headers: res.headers, body: Buffer.concat(parts) })); res.on('error', reject); }); req.on('error', reject); req.end(); });
}
test('Default selection is the complete original, without creating a trim', () => assert.deepEqual(validateTrim(null, 60), { startSeconds: 0, endSeconds: 60, keptSeconds: 60, changed: false }));
test('Valid fractional selection reports retained duration', () => assert.deepEqual(validateTrim({ startSeconds: 1.125, endSeconds: 4.875 }, 6), { startSeconds: 1.125, endSeconds: 4.875, keptSeconds: 3.75, changed: true }));
test('Only display-rounding at EOF is accommodated', () => { assert.equal(validateTrim({ startSeconds: 0, endSeconds: 6.001 }, 6).endSeconds, 6); assert.throws(() => validateTrim({ startSeconds: 0, endSeconds: 6.01 }, 6)); });
for (const value of [NaN, Infinity, -1, 0]) test('Invalid original duration ' + value + ' rejected', () => assert.throws(() => validateTrim({ startSeconds: 0, endSeconds: 1 }, value)));
for (const [startSeconds, endSeconds] of [[-1, 3], [3, 3], [4, 3], [6, 7], [0, 7], [0, Infinity], [NaN, 3], ['1', 3], [true, 3], [null, 3], [0, .01]]) test('Invalid trim ' + String(startSeconds) + ' to ' + endSeconds + ' rejected', () => assert.throws(() => validateTrim({ startSeconds, endSeconds }, 6)));
for (const value of [[], '1,2', true, {}]) test('Invalid selection structure ' + JSON.stringify(value), () => assert.throws(() => validateTrim(value, 6)));
test('Operation identifiers are bounded and validated', () => { assert.equal(validateRequestId('trim-request-123'), 'trim-request-123'); assert.equal(validateRequestId(null), null); for (const v of ['', 1, '../x', 'x'.repeat(101)]) assert.throws(() => validateRequestId(v)); });
for (const [header, expected] of [[null, { start: 0, end: 99, partial: false }], ['bytes=0-9', { start: 0, end: 9, partial: true }], ['bytes=90-', { start: 90, end: 99, partial: true }], ['bytes=-10', { start: 90, end: 99, partial: true }], ['bytes=0-999', { start: 0, end: 99, partial: true }]]) test('MP3 preview range: ' + header, () => assert.deepEqual(byteRange(header, 100), expected));
for (const header of ['bytes=100-', 'bytes=-0', 'bytes=10-1', 'bytes=0-1,5-8', 'bytes=9007199254740992-', 'bytes=-', 'garbage', 'bytes=NaN-2']) test('Invalid byte range rejected: ' + header, () => assert.equal(byteRange(header, 100), null));
test('Inspect reads actual decoded duration and reuses unchanged source cache', { skip: !encoder }, async t => {
  const f = await fixture(t); let runs = 0; f.service.run = (...args) => { runs++; return runEncoder(...args); };
  const a = await f.service.recordingInfo({ name: f.name, requestId: 'inspect-001' });
  assert(Math.abs(a.seconds - decode(f.raw).length / 88200) < .001); assert(a.seconds >= 5.999 && a.seconds <= 6.001);
  assert.match(a.previewURL, /^http:\/\/127\.0\.0\.1:/); assert.equal(a.sourceIdentity, fileIdentity(await fsp.stat(f.raw)));
  const b = await f.service.recordingInfo({ name: f.name, requestId: 'inspect-002' }); assert.equal(runs, 1); assert.equal(b.seconds, a.seconds);
  f.service.releaseRecordingPreview(a); f.service.releaseRecordingPreview(b);
});
test('Original pipe-written recorder MP3 duration is decoded rather than assumed from a missing header', { skip: !encoder }, async t => {
  const f = await fixture(t, true), info = await f.service.recordingInfo({ name: f.name });
  assert(Math.abs(info.seconds - decode(f.raw).length / 88200) < .001);
});
test('Preview supports real browser MP3 ranges, HEAD and token revocation', { skip: !encoder }, async t => {
  const f = await fixture(t), info = await f.service.recordingInfo({ name: f.name }), before = hash(f.raw);
  const head = await get(info.previewURL, { method: 'HEAD' }); assert.equal(head.status, 200); assert.equal(head.body.length, 0); assert.equal(Number(head.headers['content-length']), fs.statSync(f.raw).size);
  const bytes = await get(info.previewURL, { headers: { Range: 'bytes=100-199' } }); assert.equal(bytes.status, 206); assert.equal(bytes.body.length, 100); assert.deepEqual(bytes.body, fs.readFileSync(f.raw).subarray(100, 200));
  assert.equal((await get(info.previewURL, { headers: { Range: 'bytes=99999999-' } })).status, 416);
  assert.equal((await get(info.previewURL, { method: 'POST' })).status, 405);
  assert.equal((await get(info.previewURL, { headers: { Host: 'evil.test' } })).status, 403);
  assert.equal((await get(info.previewURL.replace(info.previewToken, '0'.repeat(64)))).status, 404);
  f.service.releaseRecordingPreview(info); assert.equal((await get(info.previewURL)).status, 404); assert.equal(hash(f.raw), before);
});
test('Preview never serves a source replaced after inspection', { skip: !encoder }, async t => {
  const f = await fixture(t), info = await f.service.recordingInfo({ name: f.name }); await fsp.appendFile(f.raw, 'changed');
  assert.equal((await get(info.previewURL)).status, 409);
});
test('Expired preview tokens cannot be used', { skip: !encoder }, async t => {
  const f = await fixture(t); const server = new RecordingPreview({ leaseMs: 10 }); t.after(() => server.dispose());
  const p = await server.open(f.raw, await fsp.stat(f.raw)); await delay(25); assert.equal((await get(p.previewURL)).status, 404);
});
test('Inspection only accepts managed recordings and does not return arbitrary local files', { skip: !encoder }, async t => { const f = await fixture(t); await assert.rejects(f.service.recordingInfo({ name: '../../private.mp3' }), /Invalid recording/); assert.equal(f.service.job, null); });
test('Source symlink is rejected before inspection', { skip: !encoder || process.platform === 'win32' }, async t => {
  const f = await fixture(t), target = path.join(f.dir, 'target.mp3'); await fsp.rename(f.raw, target); await fsp.symlink(target, f.raw);
  await assert.rejects(f.service.recordingInfo({ name: f.name }), /not ready/);
});
for (const [intro, outro] of [[false, false], [true, false], [false, true], [true, true]]) test('Trim + intro=' + intro + ', closing=' + outro + ' produces correct duration/order and immutable original', { skip: !encoder }, async t => {
  const f = await fixture(t); await clips(f); const info = await f.service.recordingInfo({ name: f.name }), before = hash(f.raw);
  const clipState = await f.service.state(); const clipHashes = [...Object.values((await f.service.load()).clips)].map(c => hash(path.join(f.service.assets, c.mix.file)));
  f.service.speak = () => { throw Error('No cloud request permitted'); };
  const result = await f.service.compose({ name: f.name, intro, outro, trim: { startSeconds: 1, endSeconds: 5 }, sourceIdentity: info.sourceIdentity, requestId: 'export-native-001' });
  assert(result.saved && result.trim.changed); assert.equal(result.trim.keptSeconds, 4); assert.notEqual(result.path, f.raw);
  const pcm = decode(result.path), prefix = intro ? clipState.clips.intro.seconds + .2 : 0, expected = 4 + prefix + (outro ? .2 + clipState.clips.outro.seconds : 0);
  assert(Math.abs(pcm.length / 88200 - expected) < .08, 'output duration');
  for (const position of [.25, 1.5, 3.6]) assert(Math.abs(freq(pcm, prefix + position) - 440) < 8, 'only kept sermon middle');
  if (intro) assert(Math.abs(freq(pcm, .2) - 110) < 8, 'intro first');
  if (outro) assert(Math.abs(freq(pcm, prefix + 4 + .35) - 1760) < 8, 'closing last');
  assert.equal(hash(f.raw), before); assert.deepEqual([...Object.values((await f.service.load()).clips)].map(c => hash(path.join(f.service.assets, c.mix.file))), clipHashes);
  assert((await fsp.readdir(f.service.exports)).every(n => !n.includes('.tmp')));
});
test('Fractional trim uses decoded-sample boundaries, not MP3 stream-copy cuts', { skip: !encoder }, async t => {
  const f = await fixture(t), r = await f.service.compose({ name: f.name, trim: { startSeconds: 1.125, endSeconds: 4.875 } });
  const pcm = decode(r.path); assert(Math.abs(pcm.length / 88200 - 3.75) < .04); assert(Math.abs(freq(pcm, .5) - 440) < 8);
});
test('Invalid selection is rejected without creating an output', { skip: !encoder }, async t => {
  const f = await fixture(t), before = hash(f.raw); await assert.rejects(f.service.compose({ name: f.name, trim: { startSeconds: 5, endSeconds: 2 } }), /after start/);
  assert.equal(hash(f.raw), before); assert(!fs.existsSync(f.service.exports));
});
test('Unchanged full selection alone does not duplicate an original', { skip: !encoder }, async t => {
  const f = await fixture(t); await assert.rejects(f.service.compose({ name: f.name, trim: { startSeconds: 0, endSeconds: 6 } }), /change the trim/);
});
test('Source identity rejects a stale editor before exporting a changed file', { skip: !encoder }, async t => {
  const f = await fixture(t), info = await f.service.recordingInfo({ name: f.name }); await fsp.appendFile(f.raw, 'changed');
  await assert.rejects(f.service.compose({ name: f.name, trim: { startSeconds: 1, endSeconds: 5 }, sourceIdentity: info.sourceIdentity }), /changed since preview/);
});
test('Cancel during duration scan aborts only the matching operation', { skip: !encoder }, async t => {
  const f = await fixture(t), before = hash(f.raw); let entered;
  const ready = new Promise(r => { entered = r; });
  f.service.run = async (_e, _a, { signal }) => { entered(); await new Promise((_r, reject) => signal.addEventListener('abort', () => reject(Error('cancelled')), { once: true })); };
  const p = f.service.recordingInfo({ name: f.name, requestId: 'duration-scan-001' }); const rejection = assert.rejects(p, /cancelled/); await ready;
  assert.equal((await f.service.cancel({ requestId: 'some-other-job' })).cancelled, false); assert(f.service.job);
  assert.equal((await f.service.cancel({ requestId: 'duration-scan-001' })).cancelled, true); await rejection;
  assert.equal(hash(f.raw), before); assert.equal(f.service.previewServer.leases.size, 0); assert.equal(f.service.job, null);
});
test('Cancel kills a real paced FFmpeg export and removes only the partial derivative', { skip: !encoder }, async t => {
  const f = await fixture(t), info = await f.service.recordingInfo({ name: f.name }), before = hash(f.raw);
  f.service.run = (executable, args, options) => runEncoder(executable, ['-re', ...args], options);
  const p = f.service.compose({ name: f.name, trim: { startSeconds: 1, endSeconds: 5 }, sourceIdentity: info.sourceIdentity, requestId: 'real-cancel-001' });
  const rejection = assert.rejects(p, /cancelled/); await delay(180); await f.service.cancel({ requestId: 'real-cancel-001' }); await rejection;
  assert.equal(f.service.job, null); assert.equal(hash(f.raw), before); assert.deepEqual(await fsp.readdir(f.service.exports), []);
});
test('Export failure cleans partial derivative, preserves a previous export and permits retry', { skip: !encoder }, async t => {
  const f = await fixture(t), first = await f.service.compose({ name: f.name, trim: { startSeconds: 1, endSeconds: 4 } }), previousHash = hash(first.path), before = hash(f.raw), run = f.service.run;
  f.service.run = async (_e, args) => { await fsp.writeFile(args.at(-1), 'partial'); throw Error('simulated disk failure'); };
  await assert.rejects(f.service.compose({ name: f.name, trim: { startSeconds: 2, endSeconds: 4 } }), /disk failure/);
  assert.equal(hash(first.path), previousHash); assert.equal(hash(f.raw), before); assert.deepEqual(await fsp.readdir(f.service.exports), [first.name]);
  f.service.run = run; const r = await f.service.compose({ name: f.name, trim: { startSeconds: 2, endSeconds: 4 } }); assert.notEqual(r.name, first.name);
});
test('Cancel after successful commit keeps the original and finished output', { skip: !encoder }, async t => {
  const f = await fixture(t), r = await f.service.compose({ name: f.name, trim: { startSeconds: 1, endSeconds: 4 }, requestId: 'already-done-001' }), before = hash(r.path);
  assert.equal((await f.service.cancel({ requestId: 'already-done-001' })).cancelled, false); assert.equal(hash(r.path), before); assert(fs.existsSync(f.raw));
});
test('Raw preview IPC is main-frame-only and cancellation carries a scoped request id', async () => {
  const service = new EventEmitter(), handlers = new Map(), app = new EventEmitter(); let seen = null;
  service.recordingInfo = async d => { seen = d; return { seconds: 6 }; }; service.cancel = async d => { seen = d; return { cancelled: true }; };
  const frame = file => ({ url: 'http://127.0.0.1:9876/' + file });
  const mainFrame = frame('index.html'), settingsFrame = frame('settings.html');
  const win = f => ({ webContents: { mainFrame: f, send() {} }, isDestroyed: () => false }); const main = win(mainFrame), settings = win(settingsFrame);
  require('../src/recording-branding-bridge').install({ app, service, recordings: {}, ipcMain: { handle: (n, fn) => handlers.set(n, fn) }, getMainWindow: () => main, getSettingsWindow: () => settings, getRendererPort: () => 9876, getSettings: () => ({}), dialog: {}, shell: {}, powerSaveBlocker: {} });
  const invoke = (channel, w, data, senderFrame = w.webContents.mainFrame) => handlers.get('audio-branding:' + channel)({ sender: w.webContents, senderFrame }, data);
  assert.equal((await invoke('recording-info', settings, {})).success, false); assert.equal(seen, null);
  assert.equal((await invoke('recording-info', main, {}, { ...mainFrame })).success, false);
  assert.equal((await invoke('recording-info', main, { name: 'valid' })).success, true);
  await invoke('cancel', main, { requestId: 'main-export-001' }); assert.equal(seen.requestId, 'main-export-001');
});
test('Both shipped preloads preserve trim, preview and scoped cancellation payloads', async () => {
  for (const relativePath of ['preload.js', 'src/preload.js']) {
    const h = loadPreload(relativePath), api = h.api.recordingBranding;
    const payload = { name: 'managed-recording.mp3', requestId: 'trim-export-001', sourceIdentity: 'source-id', trim: { startSeconds: 1.125, endSeconds: 4.875 } };
    for (const [method, channel] of [['recordingInfo','recording-info'], ['releaseRecordingPreview','release-recording-preview'], ['compose','compose'], ['cancel','cancel']]) {
      await api[method](payload); assert.deepEqual(h.calls.pop(), ['audio-branding:' + channel, payload]);
    }
  }
});
