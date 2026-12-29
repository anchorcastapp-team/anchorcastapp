'use strict';
// Progress timestamps are not an audio-length oracle. These tests deliberately
// disagree with them while supplying a known number of decoded PCM samples.
const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs'), fsp = fs.promises;
const path = require('node:path'), os = require('node:os');
const { EventEmitter } = require('node:events');
const { BrandingService, runEncoder } = require('../src/recording-branding');
const { RecorderService } = require('../src/sermon-audio-recorder');

const BYTES_PER_SECOND = 44100 * 2;
const sixSeconds = Buffer.alloc(BYTES_PER_SECOND * 6, 0x7f);
const nextTurn = () => new Promise(resolve => setImmediate(resolve));

function emitDecoded(options, chunks = [sixSeconds], reportedSeconds = 5.98) {
  // Optional access also lets the original implementation run, demonstrating
  // its dependence on the wrong duration without failing on a missing method.
  options.progress?.(reportedSeconds);
  for (const chunk of chunks) options.onStdout?.(chunk);
}

async function fixture(t, run) {
  const directory = await fsp.mkdtemp(path.join(os.tmpdir(), 'anchorcast-duration-'));
  const recordings = new RecorderService({ directory: path.join(directory, 'Recordings'), encoder: () => 'test-ffmpeg' });
  await fsp.mkdir(recordings.directory);
  const service = new BrandingService({ directory: path.join(directory, 'Branding'), recordings, encoder: () => 'test-ffmpeg', run });
  const name = 'Sermon-20261130-120000-' + 'a'.repeat(32) + '.mp3';
  const raw = path.join(recordings.directory, name);
  // Decoding is supplied by the test; source-file identity and preview handling
  // still use the real managed-recording service and filesystem.
  await fsp.writeFile(raw, Buffer.alloc(512, 0x55));
  t.after(async () => { await service.dispose(); await fsp.rm(directory, { recursive: true, force: true }); });
  return { service, recordings, name, raw };
}

for (const reported of [5.98, 0, 60, NaN]) {
  test('Recording duration follows decoded samples despite progress=' + reported, async t => {
    let runs = 0;
    const f = await fixture(t, async (_executable, _args, options) => {
      runs++;
      // Odd-sized chunks must be accumulated before sample alignment is checked.
      emitDecoded(options, [sixSeconds.subarray(0, 1), sixSeconds.subarray(1, 1002), sixSeconds.subarray(1002)], reported);
    });
    const a = await f.service.recordingInfo({ name: f.name });
    assert.equal(a.seconds, 6, 'the complete decoded sample count is authoritative');
    const b = await f.service.recordingInfo({ name: f.name });
    assert.equal(b.seconds, 6);
    assert.equal(runs, 1, 'a successfully measured, unchanged recording can reuse its duration');
  });
}

test('A full-length selection is a no-op even when encoder progress ends early', async t => {
  const f = await fixture(t, async (_executable, _args, options) => emitDecoded(options));
  await assert.rejects(f.service.compose({ name: f.name, trim: { startSeconds: 0, endSeconds: 6 } }), /change the trim/);
  assert.equal(fs.existsSync(f.service.exports), false);
  assert.deepEqual(await fsp.readFile(f.raw), Buffer.alloc(512, 0x55));
});

test('An oversized progress timestamp cannot authorize a trim past decoded EOF', async t => {
  const f = await fixture(t, async (_executable, _args, options) => emitDecoded(options, [sixSeconds], 60));
  await assert.rejects(f.service.compose({ name: f.name, trim: { startSeconds: 0, endSeconds: 7 } }), /beyond the original recording/);
  assert.equal(fs.existsSync(f.service.exports), false);
});

for (const [label, chunks] of [['empty', []], ['incomplete sample', [Buffer.alloc(3)]]]) {
  test('An ' + label + ' PCM stream cannot be cached as a valid recording duration', async t => {
    let runs = 0;
    const f = await fixture(t, async (_executable, _args, options) => {
      runs++;
      emitDecoded(options, runs === 1 ? chunks : [sixSeconds], 6);
    });
    await assert.rejects(f.service.recordingInfo({ name: f.name }), /duration|decoded|audio|sample/i);
    assert.equal(f.service.previewServer.leases.size, 0);
    assert.equal(f.service.job, null);
    assert.equal((await f.service.recordingInfo({ name: f.name })).seconds, 6);
    assert.equal(runs, 2, 'retry must decode again after an invalid stream');
  });
}

test('A failed decode does not cache its partial sample count and can be retried', async t => {
  let runs = 0;
  const f = await fixture(t, async (_executable, _args, options) => {
    runs++;
    emitDecoded(options, [sixSeconds], 6);
    if (runs === 1) throw Error('Decoder exited unsuccessfully after producing samples');
  });
  await assert.rejects(f.service.recordingInfo({ name: f.name }), /exited unsuccessfully/);
  assert.equal(f.service.previewServer.leases.size, 0);
  assert.equal(f.service.job, null);
  assert.equal((await f.service.recordingInfo({ name: f.name })).seconds, 6);
  assert.equal(runs, 2);
});

test('Cancelling a duration scan discards samples even if the decoder then resolves', async t => {
  let entered, runs = 0;
  const started = new Promise(resolve => { entered = resolve; });
  const f = await fixture(t, async (_executable, _args, options) => {
    runs++;
    emitDecoded(options, [sixSeconds], 6);
    if (runs === 1) {
      entered();
      await new Promise(resolve => options.signal.addEventListener('abort', resolve, { once: true }));
    }
  });
  const pending = f.service.recordingInfo({ name: f.name, requestId: 'duration-cancel-001' });
  const rejected = assert.rejects(pending, /cancelled/);
  await started;
  assert.equal((await f.service.cancel({ requestId: 'duration-cancel-001' })).cancelled, true);
  await rejected;
  assert.equal(f.service.previewServer.leases.size, 0);
  assert.equal(f.service.job, null);
  assert.equal((await f.service.recordingInfo({ name: f.name })).seconds, 6);
  assert.equal(runs, 2);
});

test('Source replacement during sample counting invalidates the duration and forces a rescan', async t => {
  let runs = 0, f;
  f = await fixture(t, async (_executable, _args, options) => {
    runs++;
    emitDecoded(options, [sixSeconds], 6);
    if (runs === 1) await fsp.appendFile(f.raw, 'changed');
  });
  await assert.rejects(f.service.recordingInfo({ name: f.name }), /changed while/);
  assert.equal(f.service.previewServer.leases.size, 0);
  assert.equal((await f.service.recordingInfo({ name: f.name })).seconds, 6);
  assert.equal(runs, 2);
});

function processFixture(t) {
  const child = new EventEmitter();
  child.stdout = new EventEmitter();
  child.stderr = new EventEmitter();
  let killed = 0, command = null;
  child.kill = () => { killed++; return true; };
  t.after(() => child.emit('close', 1));
  return {
    child,
    spawnProcess: (executable, args, options) => { command = { executable, args, options }; return child; },
    get killed() { return killed; },
    get command() { return command; },
  };
}

test('Raw encoder output preserves binary bytes and cannot be parsed as progress text', async t => {
  const f = processFixture(t), chunks = [], progress = [];
  const pending = runEncoder('test-ffmpeg', ['-f', 's16le', 'pipe:1'], {
    spawnProcess: f.spawnProcess, onStdout: chunk => chunks.push(chunk), progress: seconds => progress.push(seconds),
  });
  const source = Buffer.from([0xff, 0x00, 0x80, 0x0a, ...Buffer.from('out_time_us=9000000\r\nprogress=end\r\n'), 0xfe]);
  f.child.stdout.emit('data', source.subarray(0, 7));
  f.child.stdout.emit('data', source.subarray(7));
  f.child.stderr.emit('data', Buffer.from('diagnostic out_time_us=123456\n'));
  f.child.emit('close', 0);
  await pending;
  assert.deepEqual(Buffer.concat(chunks), source);
  assert.deepEqual(progress, []);
  assert.equal(f.command.args.includes('-progress'), false, 'progress must not contaminate binary stdout');
});

test('Ordinary encoder jobs still report progress across split Windows line endings', async t => {
  const f = processFixture(t), progress = [];
  const pending = runEncoder('test-ffmpeg', ['-f', 'mp3', 'output.mp3'], { spawnProcess: f.spawnProcess, progress: seconds => progress.push(seconds) });
  f.child.stdout.emit('data', Buffer.from('out_ti'));
  f.child.stdout.emit('data', Buffer.from('me_us=1250000\r'));
  f.child.stdout.emit('data', Buffer.from('\nout_time_us=N/A\r\nout_time_us=2500000\r\nprogress=end\r\n'));
  f.child.emit('close', 0);
  await pending;
  assert.deepEqual(progress, [1.25, 2.5]);
});

test('A raw-output consumer failure kills the encoder and rejects after it closes', async t => {
  const f = processFixture(t);
  const pending = runEncoder('test-ffmpeg', ['-f', 's16le', 'pipe:1'], {
    spawnProcess: f.spawnProcess, onStdout() { throw Error('Sample counter failed'); },
  });
  let settled = false;
  const observed = pending.then(() => { settled = true; }, () => { settled = true; });
  const rejected = assert.rejects(pending, /Sample counter failed/);
  assert.doesNotThrow(() => f.child.stdout.emit('data', Buffer.alloc(2)));
  await nextTurn();
  assert.equal(f.killed, 1);
  assert.equal(settled, false, 'do not release the job until its child has closed');
  f.child.emit('close', 1);
  await rejected;
  await observed;
});

test('A raw decoder exit failure is not successful merely because bytes arrived', async t => {
  const f = processFixture(t);
  let bytes = 0;
  const pending = runEncoder('test-ffmpeg', ['-f', 's16le', 'pipe:1'], {
    spawnProcess: f.spawnProcess, onStdout: chunk => { bytes += chunk.byteLength; },
  });
  const rejected = assert.rejects(pending, /Audio processing failed/);
  f.child.stdout.emit('data', Buffer.alloc(100));
  f.child.emit('close', 1);
  await rejected;
  assert.equal(bytes, 100);
});
