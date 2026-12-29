'use strict';

// Run the production main-process coordinator/functions in an isolated VM.
// Electron windows, network health responses and Python children are controlled
// boundaries; the setup/start/stop/IPC implementation itself is not duplicated.
const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');
const { EventEmitter } = require('node:events');
const { PassThrough } = require('node:stream');
const main = fs.readFileSync(path.join(__dirname, '..', 'src', 'main.js'), 'utf8');

function between(start, end) {
  const from = main.indexOf(start), to = main.indexOf(end, from);
  assert(from >= 0 && to > from, 'Production Whisper integration markers are present');
  return main.slice(from, to);
}
const production = [
  between('// WHISPER_SETUP_COORDINATOR_BEGIN', '// WHISPER_SETUP_COORDINATOR_END'),
  between("function startWhisperServer(model = 'small.en')", "ipcMain.handle('whisper-status'"),
  between('// WHISPER_SETUP_IPC_BEGIN', '// WHISPER_SETUP_IPC_END'),
  between('function saveSettings(s){', 'function defaultSettings(){'),
].join('\n');

function deferred() {
  let resolve, reject;
  const promise = new Promise((res, rej) => { resolve = res; reject = rej; });
  return { promise, resolve, reject };
}
async function flush() { await new Promise(resolve => setImmediate(resolve)); }

function harness(t, options = {}) {
  const events = [], handlers = new Map(), children = [], calls = { discovery: 0, ensure: 0, cancel: 0, health: [] };
  let clock = 0, serviceOptions, active = false;
  const timers = new Set();
  const frame = name => ({ url: `http://127.0.0.1:4321/${name}.html` });
  const window = name => {
    const result = { destroyed: false, isDestroyed() { return this.destroyed; } };
    result.webContents = { mainFrame: frame(name), isDestroyed: () => result.destroyed, send: (channel, data) => events.push({ window: name, channel, data }) };
    return result;
  };
  const mainWindow = window('index'), settingsWindow = window('settings');
  const service = {
    hasActiveTask: () => active,
    getDiagnostics: () => ({ guidance: 'Install a compatible Python and retry.', busy: active }),
    inspect: async () => ({ ok: true, ready: true, reason: 'ready' }),
    async discover(args) {
      calls.discovery++;
      if (options.discover) return options.discover(args, calls.discovery);
      return { ok: true, command: '/native/python3', args: ['-I', '-B', '-u'], guidance: 'Retry setup.' };
    },
    async ensureModel(model) {
      calls.ensure++; active = true;
      try { return options.ensure ? await options.ensure(model) : { ok: true, modelId: model }; }
      finally { active = false; }
    },
    cancel() { calls.cancel++; options.cancel?.(); active = false; return true; },
  };
  const context = {
    console: { log() {}, warn() {}, error() {} },
    URL, AbortController, AbortSignal,
    path, require,
    __dirname: path.join(__dirname, '..', 'src'),
    process: { platform: 'darwin', arch: 'arm64', resourcesPath: '/resources', stdout: { write() {} } },
    fs: {
      existsSync: file => file === '/app/whisper_server.py',
      mkdirSync() {}, writeFileSync() {},
      promises: { mkdir: async () => {}, cp: async () => {} },
    },
    app: { getAppPath: () => '/app' }, UD: '/user/AnchorCast', WHISPER_CACHE: '/user/python-cache',
    WHISPER_MODEL_DIR: '/user/models', WHISPER_SCRIPT: '/app/whisper_server.py',
    WHISPER_PORT: 7777, WHISPER_URL: 'http://127.0.0.1:7777', WHISPER_SECRET: 'current-instance',
    WHISPER_MODELS: [{ id: 'tiny.en', folder: 'tiny' }, { id: 'small.en', folder: 'small' }],
    whisperProc: null, whisperReady: false, whisperModel: 'tiny.en',
    currentSettings: { whisperModel: 'tiny.en' }, rendererPort: 4321,
    SETTINGS_FILE: '/user/settings.json', defaultSettings: () => ({}),
    restrictNetworkFeatureSettings: value => value, isRemoteAuthRequired: () => true,
    normalizeRemotePinValue: value => value || '123456', hashAllPins() {},
    startHttpServer() {}, stopNdi() {}, startNdi() {},
    mainWindow, settingsWindow,
    isModelInstalled: model => options.installed ? options.installed(model) : true,
    whisperModelFilesInstalled: () => false,
    resolveRuntimeResource: () => '/bundle/models',
    whisperRuntimeEnvironment: () => ({ PYTHONDONTWRITEBYTECODE: '1' }),
    createWhisperSetup: opts => { serviceOptions = opts; return service; },
    ipcMain: { handle: (channel, fn) => { assert(!handlers.has(channel)); handlers.set(channel, fn); } },
    Date: { now: () => clock },
    setTimeout: (fn, milliseconds) => {
      const timer = setTimeout(() => { timers.delete(timer); clock += milliseconds; fn(); }, 1);
      timers.add(timer); return timer;
    },
    clearTimeout: timer => { timers.delete(timer); clearTimeout(timer); },
    async fetch(url, request) {
      calls.health.push({ url, request });
      return options.health ? options.health(url, request, calls.health.length) : { ok: true, json: async () => ({ status: 'ok', authenticated: true, model: context.whisperModel }) };
    },
    spawn(command, args, spawnOptions) {
      const child = new EventEmitter();
      child.stdout = new PassThrough(); child.stderr = new PassThrough();
      child.kills = []; child.command = command; child.args = args; child.options = spawnOptions;
      child.kill = signal => { child.kills.push(signal); if (!options.manualClose) queueMicrotask(() => child.emit('close', 0)); return true; };
      children.push(child);
      options.spawn?.(child, children.length);
      return child;
    },
  };
  vm.createContext(context);
  vm.runInContext(production + `\nglobalThis.hooks = {
    start: startWhisperServer, stop: stopWhisperServer, check: checkWhisperRunning,
    setup: runWhisperSetup, send: sendWhisperEvent, trusted: trustedWhisperSetupSender,
    getService: getWhisperSetup, save: saveSettings,
    state: () => ({ child: whisperProc, ready: whisperReady, model: whisperModel, setup: _whisperSetupTask, start: _whisperStartTask }),
  };`, context);
  t.after(() => { context.hooks.stop(); for (const timer of timers) clearTimeout(timer); });
  const eventFor = win => ({ sender: win.webContents, senderFrame: win.webContents.mainFrame });
  return {
    context, hooks: context.hooks, events, children, calls, service, handlers, mainWindow, settingsWindow,
    mainEvent: () => eventFor(mainWindow), settingsEvent: () => eventFor(settingsWindow),
    progress(data) { context.hooks.getService(); serviceOptions.onProgress(data); },
    invoke(channel, event, data) { return handlers.get(channel)(event, data); },
  };
}

test('setup IPC accepts only actual main/settings main frames on the renderer origin', t => {
  const h = harness(t);
  assert.equal(h.hooks.trusted(h.mainEvent()), true);
  assert.equal(h.hooks.trusted(h.settingsEvent()), true);
  assert.equal(h.hooks.trusted({ sender: {}, senderFrame: { url: 'http://127.0.0.1:4321/index.html' } }), false);
  assert.equal(h.hooks.trusted({ sender: h.mainWindow.webContents, senderFrame: { url: h.mainWindow.webContents.mainFrame.url } }), false);
  h.mainWindow.webContents.mainFrame.url = 'https://example.com/index.html';
  assert.equal(h.hooks.trusted(h.mainEvent()), false);
  h.mainWindow.webContents.mainFrame.url = 'http://127.0.0.1:4321/remote.html';
  assert.equal(h.hooks.trusted(h.mainEvent()), false);
});

test('untrusted setup, download and cancel cannot start or stop subprocess work', async t => {
  const h = harness(t);
  for (const channel of ['run-whisper-setup', 'download-whisper-model', 'cancel-whisper-setup']) {
    assert.equal((await h.invoke(channel, { sender: {}, senderFrame: {} }, 'tiny.en')).ok, false);
  }
  assert.equal(h.calls.ensure, 0);
  assert.equal(h.calls.cancel, 0);
  assert.equal(h.children.length, 0);
});

test('setup progress reaches both windows and tolerates a closed Settings window', t => {
  const h = harness(t);
  h.progress({ modelId: 'tiny.en', line: 'Downloading', phase: 'download' });
  assert.deepEqual(h.events.map(e => e.window), ['index', 'settings']);
  h.settingsWindow.destroyed = true;
  assert.doesNotThrow(() => h.progress({ modelId: 'tiny.en', line: 'Finishing', phase: 'verify' }));
  assert.equal(h.events.at(-1).window, 'index');
});

test('setup success waits for authenticated model readiness and never promises a restart', async t => {
  const health = deferred(), called = deferred();
  const h = harness(t, { health: () => { called.resolve(); return health.promise; } });
  let settled = false;
  const running = h.invoke('run-whisper-setup', h.settingsEvent(), 'tiny.en').then(result => { settled = true; return result; });
  await called.promise;
  assert.equal(settled, false);
  assert(!h.events.some(e => e.channel === 'whisper-setup-result'));
  health.resolve({ ok: true, json: async () => ({ status: 'ok', authenticated: true, model: 'tiny.en' }) });
  const result = await running;
  assert.equal(result.ok, true);
  assert.equal(result.ready, true);
  assert.match(result.message, /No restart/);
  const messages = h.events.filter(e => e.channel === 'whisper-setup-result');
  assert.equal(messages.length, 2);
  assert(messages.every(e => e.data.success === true));
  assert.equal(h.children[0].options.shell, false);
  assert(h.children[0].args.includes('--local-files-only'));
  assert.equal(h.calls.health[0].request.headers['X-Whisper-Secret'], 'current-instance');
});

test('successful model download followed by Python spawn failure reports setup failure', async t => {
  const h = harness(t, { spawn: child => queueMicrotask(() => child.emit('error', Object.assign(new Error('ENOENT'), { code: 'ENOENT' }))) });
  const result = await h.invoke('run-whisper-setup', h.mainEvent(), 'tiny.en');
  assert.equal(h.calls.ensure, 1);
  assert.equal(result.ok, false);
  assert.equal(result.reason, 'server_start_failed');
  assert(h.events.filter(e => e.channel === 'whisper-setup-result').every(e => e.data.success === false));
  assert.equal(h.hooks.state().ready, false);
});

test('an unrelated or old service on the port cannot be mistaken for this model server', async t => {
  let body = { status: 'ok', model: 'tiny.en' };
  const h = harness(t, { health: async () => ({ ok: true, json: async () => body }) });
  assert.equal(await h.hooks.check('tiny.en'), false);
  assert.equal(h.calls.health.length, 0);
  h.context.whisperProc = new EventEmitter();
  assert.equal(await h.hooks.check('tiny.en'), false);
  body = { status: 'ok', authenticated: true, model: 'small.en' };
  assert.equal(await h.hooks.check('tiny.en'), false);
  body = { status: 'ok', authenticated: true, model: 'tiny.en' };
  assert.equal(await h.hooks.check('tiny.en'), true);
  h.context.whisperProc = null;
});

test('concurrent starts of the same model share one discovery and child', async t => {
  const discovery = deferred(), entered = deferred();
  const h = harness(t, { discover: () => { entered.resolve(); return discovery.promise; } });
  const first = h.hooks.start('tiny.en');
  const second = h.hooks.start('tiny.en');
  assert.equal(first, second);
  await entered.promise;
  discovery.resolve({ ok: true, command: '/native/python3', args: ['-I', '-B', '-u'] });
  assert.equal(await first, true);
  assert.equal(h.calls.discovery, 1);
  assert.equal(h.children.length, 1);
});

test('stopping during discovery prevents a delayed old startup from spawning over its replacement', async t => {
  const oldDiscovery = deferred(), entered = deferred();
  const h = harness(t, { discover: (_, count) => {
    if (count === 1) { entered.resolve(); return oldDiscovery.promise; }
    return { ok: true, command: '/native/python3', args: ['-I', '-B', '-u'] };
  } });
  const old = h.hooks.start('tiny.en');
  await entered.promise;
  await h.hooks.stop();
  assert.equal(await h.hooks.start('small.en'), true);
  const replacement = h.hooks.state().child;
  oldDiscovery.resolve({ ok: true, command: '/native/python3', args: ['-I', '-B', '-u'] });
  assert.equal(await old, false);
  assert.equal(h.children.length, 1);
  assert.equal(h.hooks.state().child, replacement);
  assert.equal(h.hooks.state().ready, true);
});

test('a delayed close from a stopped child cannot clear the replacement model', async t => {
  const h = harness(t, { manualClose: true });
  assert.equal(await h.hooks.start('tiny.en'), true);
  const old = h.children[0];
  // Force the bounded wait to finish; emulate an OS close arriving afterward.
  const changing = h.hooks.start('small.en');
  await new Promise(resolve => setTimeout(resolve, 15));
  assert.equal(await changing, true);
  const replacement = h.hooks.state().child;
  old.emit('close', 1);
  assert.equal(h.hooks.state().child, replacement);
  assert.equal(h.hooks.state().ready, true);
  assert(old.kills.includes('SIGTERM'));
});

test('a late error from a failed old child cannot announce replacement failure', async t => {
  const h = harness(t, { spawn: (child, count) => {
    if (count === 1) queueMicrotask(() => child.emit('error', new Error('ENOENT')));
  } });
  assert.equal(await h.hooks.start('tiny.en'), false);
  const old = h.children[0];
  assert.equal(await h.hooks.start('tiny.en'), true);
  const replacement = h.hooks.state().child;
  h.events.length = 0;
  old.emit('error', new Error('late cleanup error'));
  assert.equal(h.hooks.state().child, replacement);
  assert.equal(h.hooks.state().ready, true);
  assert(!h.events.some(e => e.channel === 'whisper-status' && e.data.ready === false));
});

test('cancel setup waits for the active operation and allows a clean retry', async t => {
  const download = deferred(), entered = deferred();
  let hold = true;
  const h = harness(t, { ensure: () => { entered.resolve(); return hold ? download.promise : { ok: true }; }, cancel: () => download.resolve({ ok: false, reason: 'cancelled' }) });
  const first = h.invoke('run-whisper-setup', h.mainEvent(), 'tiny.en');
  await entered.promise;
  assert.equal((await h.invoke('run-whisper-setup', h.settingsEvent(), 'tiny.en')).reason, 'busy');
  const cancelled = await h.invoke('cancel-whisper-setup', h.mainEvent());
  assert.equal(cancelled.cancelled, true);
  assert.equal((await first).reason, 'cancelled');
  assert.equal(h.hooks.state().setup, null);
  assert.equal(h.children.length, 0);
  hold = false;
  assert.equal((await h.invoke('run-whisper-setup', h.mainEvent(), 'tiny.en')).ok, true);
});

test('cancel while model server is starting suppresses late readiness and success', async t => {
  const health = deferred(), entered = deferred();
  const h = harness(t, { health: () => { entered.resolve(); return health.promise; } });
  const running = h.invoke('run-whisper-setup', h.mainEvent(), 'tiny.en');
  await entered.promise;
  const cancelling = h.invoke('cancel-whisper-setup', h.settingsEvent());
  await flush();
  health.resolve({ ok: true, json: async () => ({ status: 'ok', authenticated: true, model: 'tiny.en' }) });
  assert.equal((await cancelling).cancelled, true);
  assert.equal((await running).reason, 'cancelled');
  assert.equal(h.hooks.state().ready, false);
  assert(h.events.filter(e => e.channel === 'whisper-setup-result').every(e => !e.data.success));
});

test('unknown models are rejected before any discovery, download or subprocess', async t => {
  const h = harness(t);
  assert.equal(await h.hooks.start('../../unexpected'), false);
  assert.equal((await h.invoke('download-whisper-model', h.mainEvent(), '../../unexpected')).reason, 'unknown_model');
  assert.equal(h.calls.discovery, 0);
  assert.equal(h.calls.ensure, 0);
  assert.equal(h.children.length, 0);
});

test('retry replaces an owned unhealthy engine instead of staying stuck on it', async t => {
  let healthCalls = 0;
  const h = harness(t, { health: async () => {
    healthCalls++;
    return { ok: true, json: async () => ({ status: 'ok', authenticated: healthCalls !== 2, model: 'tiny.en' }) };
  } });
  assert.equal(await h.hooks.start('tiny.en'), true);
  const old = h.hooks.state().child;
  assert.equal(await h.hooks.start('tiny.en'), true);
  assert.notEqual(h.hooks.state().child, old);
  assert(old.kills.includes('SIGTERM'));
  assert.equal(h.children.length, 2);
});

test('rapid consecutive Settings model changes start only the most recent model', async t => {
  const h = harness(t);
  h.hooks.save({ whisperModel: 'small.en' });
  h.hooks.save({ whisperModel: 'tiny.en' });
  assert.equal(await h.hooks.start('tiny.en'), true);
  assert.equal(h.children.length, 1);
  const args = h.children[0].args;
  assert.equal(args[args.indexOf('--model') + 1], 'tiny.en');
  assert.equal(h.hooks.state().model, 'tiny.en');
});

test('saving a different model cancels a previous setup and ignores its late completion', async t => {
  const pending = deferred(), entered = deferred();
  const h = harness(t, { ensure: () => { entered.resolve(); return pending.promise; }, cancel: () => pending.resolve({ ok: true }) });
  const old = h.invoke('run-whisper-setup', h.mainEvent(), 'tiny.en');
  await entered.promise;
  h.hooks.save({ whisperModel: 'small.en' });
  assert.equal((await old).reason, 'cancelled');
  assert.equal(await h.hooks.start('small.en'), true);
  assert.equal(h.calls.cancel, 1);
  assert.equal(h.hooks.state().model, 'small.en');
  assert.equal(h.children.length, 1);
});

test('saving the original model cancels an unsaved different-model setup too', async t => {
  const pending = deferred(), entered = deferred();
  const h = harness(t, { ensure: () => { entered.resolve(); return pending.promise; }, cancel: () => pending.resolve({ ok: true }) });
  const old = h.invoke('run-whisper-setup', h.mainEvent(), 'small.en');
  await entered.promise;
  h.hooks.save({ whisperModel: 'tiny.en' });
  // A setup for the unsaved dropdown must be cancelled even if the persisted
  // Settings value is already tiny.en. Resolve fixture if this regresses so
  // the assertion fails without leaving a hanging test.
  pending.resolve({ ok: true });
  assert.equal((await old).reason, 'cancelled');
  assert.equal(await h.hooks.start('tiny.en'), true);
  assert.equal(h.calls.cancel, 1);
  assert.equal(h.hooks.state().model, 'tiny.en');
});
