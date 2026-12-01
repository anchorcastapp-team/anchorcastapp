'use strict';
// Synthetic-audio test fixture only. Never loaded by the application.
const fs = require('node:fs'), path = require('node:path'), crypto = require('node:crypto');
const { execFileSync } = require('node:child_process'), readline = require('node:readline');
const { BrandingService, runEncoder } = require('../src/recording-branding');
const { RecorderService } = require('../src/sermon-audio-recorder');
const dir = process.argv[2], encoder = process.env.AUDIO_TEST_FFMPEG || '/usr/bin/ffmpeg';
const recordings = new RecorderService({ directory: path.join(dir, 'Recordings'), encoder: () => encoder });
fs.mkdirSync(recordings.directory, { recursive: true });
const name = 'Sermon-20261015-120000-' + 'c'.repeat(32) + '.mp3', raw = path.join(recordings.directory, name);
function tone(file, hz, seconds) { execFileSync(encoder, ['-v', 'error', '-f', 'lavfi', '-i', `sine=frequency=${hz}:duration=${seconds}`, '-ar', '44100', '-ac', '1', '-b:a', '128k', '-c:a', 'libmp3lame', '-y', file]); }
tone(raw, 440, 6);
let slow = false, fail = false;
const service = new BrandingService({ directory: path.join(dir, 'Branding'), recordings, encoder: () => encoder,
 run: async (e, args, opts) => {
  const exportJob = args.at(-1).includes(path.sep + 'Exports' + path.sep);
  if (exportJob && fail) { fail = false; fs.writeFileSync(args.at(-1), 'partial'); throw Error('Simulated export failure'); }
  return runEncoder(e, exportJob && slow ? ['-re', ...args] : args, opts);
 }
});
const hash = file => crypto.createHash('sha256').update(fs.readFileSync(file)).digest('hex');
const originalHash = hash(raw);
async function seed() {
 const state = await service.state(); await service.save({ revision: state.revision, config: { ...state.config, music: 'none', gapSeconds: .2, introText: 'Welcome.', outroText: 'Thank you.' } });
 for (const [slot, hz] of [['intro', 220], ['outro', 880]]) { const file = path.join(dir, slot + '.mp3'); tone(file, hz, .8); await service.importVoice({ slot, input: file, revision: (await service.state()).revision }); }
}
const ready = seed();
readline.createInterface({ input: process.stdin, crlfDelay: Infinity }).on('line', line => {
 void (async () => { let id; try {
  const request = JSON.parse(line); id = request.id; const { method, data = {} } = request; await ready; let result;
  if (method === 'fixture') result = { name, originalHash };
  else if (method === 'testRawBytes') result = { bytes: Array.from(fs.readFileSync(raw)) };
  else if (method === 'get') result = await service.state();
  else if (method === 'recordingInfo') result = await service.recordingInfo(data);
  else if (method === 'releaseRecordingPreview') result = service.releaseRecordingPreview(data);
  else if (method === 'compose') result = await service.compose(data);
  else if (method === 'cancel') result = await service.cancel(data);
  else if (method === 'preview') { result = await service.preview(data); result.bytes = Array.from(result.bytes); }
  else if (method === 'testControl') { slow = !!data.slow; fail = !!data.fail; result = {}; }
  else if (method === 'testState') result = { originalIntact: hash(raw) === originalHash, exports: fs.existsSync(service.exports) ? fs.readdirSync(service.exports) : [], previewLeases: service.previewServer.leases.size, job: service.job?.kind || null };
  else if (method === 'openExports' || method === 'openSettings') result = {};
  else if (method === 'saveExportAs') result = { cancelled: true };
  else if (method === 'dispose') { await service.dispose(); result = {}; }
  else throw Error('Unknown fixture method');
  console.log(JSON.stringify({ id, result: { success: true, ...result } }));
 } catch (e) { console.log(JSON.stringify({ id, result: { success: false, error: e.message } })); } })();
});
process.on('SIGTERM', () => { void service.dispose().finally(() => process.exit(0)); });
