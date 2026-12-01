'use strict';

const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const os = require('node:os');
const { EventEmitter } = require('node:events');
const { PassThrough } = require('node:stream');
const {
  createWhisperSetup, buildPythonCandidates, runProcess, runtimeEnvironment,
  setupGuidance, isModelInstalled, PROBE_MARKER, READY_MARKER,
} = require('../src/whisper-setup');

const MODELS = [{ id: 'tiny.en', folder: 'models--Systran--faster-whisper-tiny.en' }];
function touch(file, content = 'fixture') {
  fs.mkdirSync(path.dirname(file), { recursive: true });
  fs.writeFileSync(file, content);
}
function modelFiles(root) {
  const snapshot = path.join(root, MODELS[0].folder, 'snapshots', 'revision-one');
  touch(path.join(root, MODELS[0].folder, 'refs', 'main'), 'revision-one');
  for (const name of ['model.bin', 'config.json', 'tokenizer.json']) touch(path.join(snapshot, name));
  return snapshot;
}
function fixture(t) {
  const root = fs.mkdtempSync(path.join(os.tmpdir(), 'anchorcast-whisper-test-'));
  t.after(() => fs.rmSync(root, { recursive: true, force: true }));
  const resourcesPath = path.join(root, 'AnchorCast Test.app', 'Contents', 'Resources');
  // POSIX hosts exercise injected macOS behavior; Windows keeps native paths
  // for filesystem tests. Pure discovery above still covers both path dialects.
  const platform = process.platform === 'win32' ? 'win32' : 'darwin';
  const python = path.join(resourcesPath, 'python', ...(platform === 'win32' ? ['python.exe'] : ['bin', 'python3']));
  const userDataPath = path.join(root, "User's Application Support", 'AnchorCast');
  const modelDir = path.join(userDataPath, 'AnchorCastData', 'WhisperModels');
  const cacheFile = path.join(userDataPath, 'AnchorCastData', 'Data', 'whisper_python.txt');
  touch(python);
  return { root, resourcesPath, python, userDataPath, modelDir, cacheFile, platform, arch: 'arm64', models: MODELS };
}
function managedPath(f) {
  return path.join(f.userDataPath, 'WhisperRuntime', `${f.platform}-arm64-py3.12`, ...(f.platform === 'win32' ? ['Scripts', 'python.exe'] : ['bin', 'python3']));
}
function probeResult(command, data = {}) {
  return { stdout: PROBE_MARKER + JSON.stringify({ executable: command, version: [3, 12, 9], arch: 'arm64', hasWhisper: true, hasPip: true, hasVenv: true, hasEnsurepip: true, ...data }) + '\n', code: 0 };
}
function fakeSpawn(handler) {
  const calls = [];
  const spawn = (command, args, options) => {
    const child = new EventEmitter();
    child.stdout = new PassThrough();
    child.stderr = new PassThrough();
    child.killed = false;
    child.kill = signal => {
      child.killed = true;
      queueMicrotask(() => child.emit('close', null, signal));
      return true;
    };
    const call = { command, args, options, child };
    calls.push(call);
    queueMicrotask(async () => {
      try {
        const result = await handler(call);
        if (child.killed) return;
        if (!result) {
          child.emit('error', Object.assign(new Error(`spawn ${command} ENOENT`), { code: 'ENOENT' }));
          child.emit('close', -2, null);
          return;
        }
        if (result.error) child.emit('error', result.error);
        if (result.stdout) child.stdout.write(result.stdout);
        if (result.stderr) child.stderr.write(result.stderr);
        child.emit('exit', result.code ?? 0, null);
        child.emit('close', result.code ?? 0, null);
      } catch (error) {
        child.emit('error', error);
        child.emit('close', -1, null);
      }
    });
    return child;
  };
  return { spawn, calls };
}
function isProbe(args) { return args.some(arg => typeof arg === 'string' && arg.includes(PROBE_MARKER)); }
function isDownload(args) { return args.some(arg => typeof arg === 'string' && arg.includes(READY_MARKER)); }

test('macOS discovers bundled executable paths and never proposes a Windows program', () => {
  const candidates = buildPythonCandidates({ platform: 'darwin', resourcesPath: '/Applications/AnchorCast.app/Contents/Resources', appPath: '/project' });
  assert(candidates.some(c => c.command === '/Applications/AnchorCast.app/Contents/Resources/python/bin/python3'));
  assert(candidates.some(c => c.command === '/opt/homebrew/opt/python@3.12/bin/python3.12'));
  assert(candidates.some(c => c.command === '/Library/Frameworks/Python.framework/Versions/3.12/bin/python3.12'));
  assert(!candidates.some(c => /\.exe$|\.bat$/i.test(c.command)));
});

test('Windows candidates retain real Windows separators and py launcher version arguments', () => {
  const candidates = buildPythonCandidates({ platform: 'win32', resourcesPath: 'C:\\Program Files\\AnchorCast\\resources', env: { LOCALAPPDATA: 'C:\\Users\\Tester\\AppData\\Local' } });
  assert(candidates.some(c => c.command === 'C:\\Program Files\\AnchorCast\\resources\\python\\python.exe'));
  assert(candidates.some(c => c.command === 'py' && c.args[0] === '-3'));
  assert(candidates.some(c => c.command === 'py' && c.args[0] === '-3.12'));
  assert(!candidates.some(c => c.command === 'cmd.exe'));
});

test('a real asynchronous ENOENT rejects safely instead of crashing the application', async () => {
  await assert.rejects(runProcess(path.join(os.tmpdir(), 'anchorcast-nonexistent-python-executable'), [], { timeoutMs: 2000 }), { code: 'ENOENT' });
});

test('cancellation terminates an owned live child process and returns CANCELLED', async () => {
  const controller = new AbortController();
  const running = runProcess(process.execPath, ['-e', 'setInterval(() => {}, 1000)'], { signal: controller.signal, timeoutMs: 5000 });
  controller.abort();
  await assert.rejects(running, { code: 'CANCELLED' });
});

test('a hung child times out and cannot leave setup permanently pending', async () => {
  await assert.rejects(runProcess(process.execPath, ['-e', 'setInterval(() => {}, 1000)'], { timeoutMs: 50, killGraceMs: 20 }), { code: 'TIMEOUT' });
});

test('an already cancelled task never starts an executable', async () => {
  const controller = new AbortController(); controller.abort();
  let spawned = false;
  await assert.rejects(runProcess('python3', [], { signal: controller.signal, spawn: () => { spawned = true; } }), { code: 'CANCELLED' });
  assert.equal(spawned, false);
});

test('a native bundled runtime is reused without pip or any shell', async t => {
  const f = fixture(t);
  const child = fakeSpawn(({ command, args }) => {
    if (command === f.python && isProbe(args)) return probeResult(command);
    if (command === f.python && isDownload(args)) { modelFiles(f.modelDir); return { stdout: READY_MARKER + '\n', code: 0 }; }
  });
  const service = createWhisperSetup({ ...f, spawn: child.spawn });
  const result = await service.ensureModel('tiny.en');
  assert.equal(result.ok, true);
  assert.equal(result.command, f.python);
  assert.deepEqual(result.args, ['-I', '-B', '-u']);
  assert(child.calls.every(c => c.options.shell === false && c.command === f.python));
  assert(!child.calls.some(c => c.args.includes('pip')));
  assert.equal(fs.readFileSync(f.cacheFile, 'utf8'), f.python);
  assert.equal(fs.existsSync(path.join(f.resourcesPath, 'whisper_setup_complete.flag')), false);
});

test('paths containing spaces and apostrophes are passed as separate literal arguments', async t => {
  const f = fixture(t);
  let downloadArgs;
  const child = fakeSpawn(({ command, args }) => {
    if (command === f.python && isProbe(args)) return probeResult(command);
    if (command === f.python && isDownload(args)) { downloadArgs = args; modelFiles(f.modelDir); return { stdout: READY_MARKER + '\n' }; }
  });
  assert.equal((await createWhisperSetup({ ...f, spawn: child.spawn }).ensureModel('tiny.en')).ok, true);
  assert(downloadArgs.includes(f.modelDir));
  assert(!downloadArgs.find(arg => arg.includes(READY_MARKER)).includes(f.modelDir));
});

test('the Python launcher resolves to its actual executable with no lost -3 argument', async t => {
  const f = fixture(t);
  const executable = 'C:\\Users\\Test\\Python312\\python.exe';
  const child = fakeSpawn(({ command, args }) => command === 'py' && args[0] === '-3.12' ? probeResult(executable, { arch: 'AMD64' }) : undefined);
  const service = createWhisperSetup({ userDataPath: 'C:\\Users\\Test\\AppData\\Roaming\\AnchorCast', modelDir: 'C:\\Models', platform: 'win32', arch: 'x64', models: MODELS, spawn: child.spawn, env: {} });
  const result = await service.discover();
  assert.equal(result.ok, true);
  assert.equal(result.command, executable);
  assert.deepEqual(result.args, ['-I', '-B', '-u']);
});

test('missing packages are installed into a private environment, never the signed bundle', async t => {
  const f = fixture(t);
  const managedPython = managedPath(f);
  const child = fakeSpawn(({ command, args }) => {
    if (command === f.python && isProbe(args)) return probeResult(command, { hasWhisper: false, packageError: "ModuleNotFoundError: No module named 'faster_whisper'" });
    if (command === f.python && args.includes('venv')) { touch(managedPython); return { code: 0 }; }
    if (command === managedPython && args.includes('pip')) return { code: 0 };
    if (command === managedPython && isProbe(args)) return probeResult(command);
    if (command === managedPython && isDownload(args)) { modelFiles(f.modelDir); return { stdout: READY_MARKER + '\n' }; }
  });
  const result = await createWhisperSetup({ ...f, spawn: child.spawn }).ensureModel('tiny.en');
  assert.equal(result.ok, true);
  const pip = child.calls.find(c => c.args.includes('pip'));
  assert.equal(pip.command, managedPython);
  assert(pip.args.includes('--only-binary=:all:'));
  assert(child.calls.find(c => c.args.includes('venv')).args.includes('--copies'));
  assert.equal(fs.readFileSync(f.cacheFile, 'utf8'), managedPython);
});

test('a failed package install preserves the model cache and allows retry', async t => {
  const f = fixture(t);
  const saved = path.join(f.modelDir, 'keep-existing-model.bin'); touch(saved, 'existing');
  const managedPython = managedPath(f);
  const child = fakeSpawn(({ command, args }) => {
    if (command === f.python && isProbe(args)) return probeResult(command, { hasWhisper: false });
    if (command === f.python && args.includes('venv')) { touch(managedPython); return { code: 0 }; }
    if (command === managedPython && args.includes('pip')) return { code: 1, stderr: 'Could not connect to package index' };
  });
  const service = createWhisperSetup({ ...f, spawn: child.spawn });
  const result = await service.ensureModel('tiny.en');
  assert.equal(result.ok, false);
  assert.match(result.error, /connect to package index/);
  assert.equal(service.hasActiveTask(), false);
  assert.equal(fs.readFileSync(saved, 'utf8'), 'existing');
});

test('an incomplete managed environment is repaired without trying to recreate itself', async t => {
  const f = fixture(t);
  const managedPython = managedPath(f);
  touch(managedPython);
  let packagesReady = false;
  const child = fakeSpawn(({ command, args }) => {
    if (command === managedPython && isProbe(args)) return probeResult(command, { hasWhisper: packagesReady });
    if (command === f.python && isProbe(args)) return probeResult(command, { hasWhisper: false });
    if (command === managedPython && args.includes('pip')) { packagesReady = true; return { code: 0 }; }
    if (command === managedPython && isDownload(args)) { modelFiles(f.modelDir); return { stdout: READY_MARKER + '\n' }; }
  });
  assert.equal((await createWhisperSetup({ ...f, spawn: child.spawn }).ensureModel('tiny.en')).ok, true);
  assert(!child.calls.some(c => c.args.includes('venv')));
});

test('missing Python produces setup instructions instead of trying a command shell', async t => {
  const f = fixture(t);
  const child = fakeSpawn(() => undefined);
  const result = await createWhisperSetup({ ...f, spawn: child.spawn }).ensureModel('tiny.en');
  assert.equal(result.ok, false);
  assert.equal(result.reason, 'no_python');
  assert.match(result.guidance, f.platform === 'darwin' ? /universal2/ : /Python 3.12/);
  assert(!child.calls.some(c => /cmd\.exe|\.bat$|powershell/i.test(c.command)));
});

test('a cached interpreter without packages does not hide a working bundled interpreter', async t => {
  const f = fixture(t);
  const old = path.join(f.root, 'old-python'); touch(old); touch(f.cacheFile, old);
  const child = fakeSpawn(({ command, args }) => isProbe(args) && command === old ? probeResult(command, { hasWhisper: false }) : isProbe(args) && command === f.python ? probeResult(command) : undefined);
  const result = await createWhisperSetup({ ...f, spawn: child.spawn }).discover();
  assert.equal(result.ok, true);
  assert.equal(result.command, f.python);
});

test('an installed full Python is preferred for setup over a bundled runtime without venv', async t => {
  const f = fixture(t);
  const installed = path.join(f.root, 'full-python'); touch(installed);
  const child = fakeSpawn(({ command, args }) => {
    if (command === f.python && isProbe(args)) return probeResult(command, { hasWhisper: false, hasPip: false, hasVenv: false, hasEnsurepip: false });
    if (command === 'python3' && isProbe(args)) return probeResult(installed, { hasWhisper: false });
  });
  const result = await createWhisperSetup({ ...f, spawn: child.spawn }).discover({ requireWhisper: false });
  assert.equal(result.ok, true);
  assert.equal(result.command, installed);
});

test('native arm64 runtime wins over a cached working Intel interpreter', async t => {
  const f = fixture(t);
  const intel = path.join(f.root, 'intel-python'); touch(intel); touch(f.cacheFile, intel);
  const child = fakeSpawn(({ command, args }) => isProbe(args) && command === intel ? probeResult(command, { arch: 'x86_64' }) : isProbe(args) && command === f.python ? probeResult(command) : undefined);
  const result = await createWhisperSetup({ ...f, spawn: child.spawn }).discover();
  assert.equal(result.command, f.python);
});

test('a functioning Rosetta installation is preserved when no native runtime is available', async t => {
  if (process.platform === 'win32') { t.skip('macOS-specific Rosetta behavior'); return; }
  const f = fixture(t);
  const child = fakeSpawn(({ command, args }) => command === f.python && isProbe(args) ? probeResult(command, { arch: 'x86_64' }) : undefined);
  const result = await createWhisperSetup({ ...f, spawn: child.spawn }).discover();
  assert.equal(result.ok, true);
  assert.equal(result.arch, 'x64');
  assert.match(result.architectureWarning, /native/);
});

test('a mismatched runtime without working packages is not used to install wrong-architecture wheels', async t => {
  const f = fixture(t);
  const child = fakeSpawn(({ command, args }) => command === f.python && isProbe(args) ? probeResult(command, { arch: 'x86_64', hasWhisper: false }) : undefined);
  const result = await createWhisperSetup({ ...f, spawn: child.spawn }).ensureModel('tiny.en');
  assert.equal(result.reason, 'wrong_architecture');
  assert(!child.calls.some(c => c.args.includes('pip')));
});

test('working newer Python versions are accepted and old Python receives an accurate message', async t => {
  const f = fixture(t);
  let version = [3, 13, 4];
  const child = fakeSpawn(({ command, args }) => command === f.python && isProbe(args) ? probeResult(command, { version }) : undefined);
  const service = createWhisperSetup({ ...f, spawn: child.spawn });
  assert.equal((await service.discover()).ok, true);
  version = [3, 8, 20];
  const result = await service.discover();
  assert.equal(result.reason, 'wrong_version');
  assert.match(result.error, /3.9 or newer/);
});

test('a printed success marker cannot override a failing process exit', async t => {
  const f = fixture(t);
  const child = fakeSpawn(({ command, args }) => {
    if (command === f.python && isProbe(args)) return probeResult(command);
    if (command === f.python && isDownload(args)) { modelFiles(f.modelDir); return { stdout: READY_MARKER + '\n', stderr: 'model load failed', code: 1 }; }
  });
  const result = await createWhisperSetup({ ...f, spawn: child.spawn }).ensureModel('tiny.en');
  assert.equal(result.ok, false);
  assert.match(result.error, /model load failed/);
});

test('a zero exit without complete cache files does not report model success', async t => {
  const f = fixture(t);
  const child = fakeSpawn(({ command, args }) => {
    if (command === f.python && isProbe(args)) return probeResult(command);
    if (command === f.python && isDownload(args)) return { stdout: READY_MARKER + '\n', code: 0 };
  });
  const result = await createWhisperSetup({ ...f, spawn: child.spawn }).ensureModel('tiny.en');
  assert.equal(result.ok, false);
  assert.match(result.error, /complete, usable model/);
});

test('existing complete models are loaded locally without forcing a network download', async t => {
  const f = fixture(t); modelFiles(f.modelDir);
  let download;
  const child = fakeSpawn(({ command, args }) => {
    if (command === f.python && isProbe(args)) return probeResult(command);
    if (command === f.python && isDownload(args)) { download = args; return { stdout: READY_MARKER + '\n' }; }
  });
  const result = await createWhisperSetup({ ...f, spawn: child.spawn }).ensureModel('tiny.en');
  assert.equal(result.ok, true);
  assert.equal(result.already, true);
  assert.equal(download.at(-1), '1');
});

test('concurrent setup is rejected, cancellation settles, and a later retry succeeds', async t => {
  const f = fixture(t);
  let hold = true;
  let modelStarted;
  const started = new Promise(resolve => { modelStarted = resolve; });
  const child = fakeSpawn(({ command, args }) => {
    if (command === f.python && isProbe(args)) return probeResult(command);
    if (command === f.python && isDownload(args)) {
      modelStarted();
      if (hold) return new Promise(() => {});
      modelFiles(f.modelDir); return { stdout: READY_MARKER + '\n' };
    }
  });
  const service = createWhisperSetup({ ...f, spawn: child.spawn });
  const first = service.ensureModel('tiny.en');
  await started;
  assert.equal((await service.ensureModel('tiny.en')).reason, 'busy');
  assert.equal(service.cancel(), true);
  assert.equal((await first).reason, 'cancelled');
  assert.equal(service.hasActiveTask(), false);
  hold = false;
  assert.equal((await service.ensureModel('tiny.en')).ok, true);
});

test('model install checks reject arbitrary .bin files and accept complete snapshots', t => {
  const f = fixture(t);
  touch(path.join(f.modelDir, MODELS[0].folder, 'partial.bin'));
  assert.equal(isModelInstalled(f.modelDir, MODELS[0]), false);
  const snapshot = modelFiles(f.modelDir);
  assert.equal(isModelInstalled(f.modelDir, MODELS[0]), true);
  fs.writeFileSync(path.join(snapshot, 'model.bin'), '');
  assert.equal(isModelInstalled(f.modelDir, MODELS[0]), false);
});

test('an abandoned complete snapshot does not hide an incomplete active model revision', t => {
  const f = fixture(t);
  modelFiles(f.modelDir);
  touch(path.join(f.modelDir, MODELS[0].folder, 'refs', 'main'), 'new-incomplete-revision');
  touch(path.join(f.modelDir, MODELS[0].folder, 'snapshots', 'new-incomplete-revision', 'model.bin'));
  assert.equal(isModelInstalled(f.modelDir, MODELS[0]), false);
  fs.unlinkSync(path.join(f.modelDir, MODELS[0].folder, 'refs', 'main'));
  assert.equal(isModelInstalled(f.modelDir, MODELS[0]), false);
});

test('Hugging Face internal blob symlinks work but links outside the model cache do not', t => {
  const f = fixture(t);
  const snapshot = modelFiles(f.modelDir);
  const file = path.join(snapshot, 'model.bin');
  const blob = path.join(f.modelDir, MODELS[0].folder, 'blobs', 'blob-one'); touch(blob);
  fs.unlinkSync(file);
  try { fs.symlinkSync(blob, file); } catch (_) { t.skip('Symlink creation unavailable'); return; }
  assert.equal(isModelInstalled(f.modelDir, MODELS[0]), true);
  fs.unlinkSync(file);
  const outside = path.join(f.root, 'outside-model.bin'); touch(outside);
  fs.symlinkSync(outside, file);
  assert.equal(isModelInstalled(f.modelDir, MODELS[0]), false);
});

test('unknown model IDs are refused before subprocesses or files are created', async t => {
  const f = fixture(t);
  const child = fakeSpawn(() => { throw new Error('must not execute'); });
  const result = await createWhisperSetup({ ...f, spawn: child.spawn }).ensureModel('../not-a-model');
  assert.equal(result.reason, 'unknown_model');
  assert.equal(child.calls.length, 0);
  assert.equal(fs.existsSync(f.modelDir), false);
});

test('runtime environment avoids package contamination and bundle bytecode writes', () => {
  const env = runtimeEnvironment({ PATH: '/bin', PYTHONPATH: '/other', PYTHONHOME: '/wrong', VIRTUAL_ENV: '/venv' });
  assert.equal(env.PATH, '/bin');
  assert.equal(env.PYTHONPATH, undefined);
  assert.equal(env.PYTHONHOME, undefined);
  assert.equal(env.VIRTUAL_ENV, undefined);
  assert.equal(env.PYTHONDONTWRITEBYTECODE, '1');
  assert.match(setupGuidance('darwin', 'arm64'), /Python 3.12/);
});
