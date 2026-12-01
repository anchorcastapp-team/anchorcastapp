'use strict';
// Production UI callbacks with an explicit minimal DOM fixture. This is NOT a
// Chromium, layout, accessibility-tree, or native Electron test. The companion
// Python suite exercises these paths in a real browser when one is available.
const { test, after } = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');
const crypto = require('node:crypto');
const root = path.resolve(__dirname, '..');
const paths = ['src/renderer/js/whisper-setup-ui.js', 'src/renderer/js/app.js', 'src/renderer/settings.html'];
const sources = Object.fromEntries(paths.map(name => [name, fs.readFileSync(path.join(root, name), 'utf8')]));
function section(source, start, end) {
  const a = source.indexOf(start), b = source.indexOf(end, a + start.length);
  assert(a >= 0 && b > a, 'Production integration markers must exist');
  return source.slice(a, b);
}
const banner = section(sources[paths[1]], 'let _whisperSetupPanel = null;', 'function setupElectronEvents()');
const settings = section(sources[paths[2]], 'let _whisperSettingsPanel = null;', 'let _displayModeDirty=false;');
const settingsEvents = section(sources[paths[2]], "  window.electronAPI?.on?.('whisper-model-progress',", "  ['nurseryAlertBgOpacity'");
const tick = () => new Promise(resolve => setImmediate(resolve));
function deferred() { let resolve, reject; const promise = new Promise((a, b) => { resolve = a; reject = b; }); return { promise, resolve, reject }; }

class Element {
  constructor(tagName, document) {
    this.tagName = tagName.toUpperCase(); this.ownerDocument = document;
    this.parentNode = null; this.childNodes = []; this.attributes = {}; this.dataset = {};
    this.style = {}; this.listeners = new Map(); this.hidden = false; this.disabled = false;
    this.className = ''; this.id = ''; this._value = ''; this.selected = false;
  }
  get children() { return this.childNodes.filter(child => child instanceof Element); }
  appendChild(child) { child.remove?.(); child.parentNode = this; this.childNodes.push(child); return child; }
  remove() { if (this.parentNode) this.parentNode.childNodes = this.parentNode.childNodes.filter(child => child !== this); this.parentNode = null; }
  setAttribute(name, value) {
    this.attributes[name] = String(value);
    if (name === 'id') this.id = String(value);
    if (name === 'class') this.className = String(value);
    if (name === 'value') this._value = String(value);
    if (name === 'hidden') this.hidden = true;
    if (name.startsWith('data-')) this.dataset[name.slice(5).replace(/-([a-z])/g, (_, c) => c.toUpperCase())] = String(value);
  }
  getAttribute(name) { return this.attributes[name] ?? null; }
  get textContent() { return this.childNodes.map(child => typeof child === 'string' ? child : child.textContent).join(''); }
  set textContent(value) { this.childNodes.forEach(child => { if (child instanceof Element) child.parentNode = null; }); this.childNodes = [String(value)]; }
  set innerHTML(html) {
    this.childNodes = []; const stack = [this];
    // Parse only the static HTML subset used by these production components.
    // Unlike a browser this fixture does not execute script/event attributes.
    for (const token of String(html).match(/<[^>]*>|[^<]+/g) || []) {
      if (token.startsWith('</')) { if (stack.length > 1) stack.pop(); continue; }
      if (token.startsWith('<')) {
        const match = token.match(/^<([a-z][a-z0-9-]*)\b([^>]*)>/i); if (!match) continue;
        const element = this.ownerDocument.createElement(match[1]);
        for (const attr of match[2].matchAll(/([a-zA-Z_:][\w:.-]*)(?:\s*=\s*(?:"([^"]*)"|'([^']*)'|([^\s>]+)))?/g)) element.setAttribute(attr[1], attr[2] ?? attr[3] ?? attr[4] ?? '');
        stack.at(-1).appendChild(element);
        if (!/^(?:img|input|br|hr|meta|link)$/i.test(match[1]) && !token.endsWith('/>')) stack.push(element);
      } else stack.at(-1).childNodes.push(token);
    }
  }
  matches(selector) {
    const attr = selector.match(/^\[([\w-]+)(?:="([^"]*)")?\]$/);
    if (attr) return attr[2] === undefined ? this.getAttribute(attr[1]) !== null : this.getAttribute(attr[1]) === attr[2];
    if (selector.startsWith('.')) return this.className.split(/\s+/).includes(selector.slice(1));
    // In CSS, #wm-btn-tiny.en means id wm-btn-tiny plus class en. It must
    // NOT accidentally match id wm-btn-tiny.en in this regression fixture.
    const id = selector.match(/^#([\w-]+)(?:\.([\w-]+))?$/);
    if (id) return this.id === id[1] && (!id[2] || this.className.split(/\s+/).includes(id[2]));
    return this.tagName.toLowerCase() === selector.toLowerCase();
  }
  querySelectorAll(selector) { const nodes = []; for (const child of this.children) { if (child.matches(selector)) nodes.push(child); nodes.push(...child.querySelectorAll(selector)); } return nodes; }
  querySelector(selector) { return this.querySelectorAll(selector)[0] || null; }
  addEventListener(name, fn) { if (!this.listeners.has(name)) this.listeners.set(name, []); this.listeners.get(name).push(fn); }
  click() { if (this.disabled) return Promise.resolve(); return Promise.all((this.listeners.get('click') || []).map(fn => fn({ target: this }))); }
  get options() { return this.children.filter(child => child.tagName === 'OPTION'); }
  get value() { return this.tagName === 'SELECT' ? (this.options.find(option => option.selected) || this.options[0])?.value || '' : this._value; }
  set value(value) { this._value = String(value); if (this.tagName === 'SELECT') this.options.forEach(option => { option.selected = option.value === this._value; }); }
}
class Document {
  constructor() { this.body = new Element('body', this); }
  createElement(name) { return new Element(name, this); }
  getElementById(id) { return [this.body, ...this.all()].find(node => node.id === id) || null; }
  all(node = this.body) { return node.children.flatMap(child => [child, ...this.all(child)]); }
}

function harness(mode = 'module') {
  const document = new Document();
  for (const id of ['host', 'whisperSetupControls', 'whisperModelManager']) { const node = document.createElement('div'); node.id = id; document.body.appendChild(node); }
  const select = document.createElement('select'); select.id = 'whisperModel'; document.body.appendChild(select);
  const option = document.createElement('option'); option.value = 'small.en'; select.appendChild(option);
  const calls = { setup: [], downloads: [], cancels: 0, opened: [], unsubscribe: 0, success: [], toasts: [] };
  const setupJobs = [], downloadJobs = [], cancelJobs = [], listeners = new Map();
  const state = { selected: 'small.en', diagnostics: { reason: 'no_python', guidance: 'Install Python 3.12 using the macOS universal2 installer.' },
    models: ['tiny.en', 'base.en', 'small.en'].map(id => ({ id, name: id, size: 'test size', tag: 'Balanced', installed: false })) };
  const api = {
    platform: 'darwin',
    on(name, fn) { if (!listeners.has(name)) listeners.set(name, new Set()); listeners.get(name).add(fn); return () => { calls.unsubscribe++; listeners.get(name).delete(fn); }; },
    runWhisperSetup(model) { calls.setup.push(model); const job = deferred(); setupJobs.push(job); return job.promise; },
    cancelWhisperSetup() { calls.cancels++; const job = deferred(); cancelJobs.push(job); return job.promise; },
    downloadWhisperModel(model) { calls.downloads.push(model); const job = deferred(); downloadJobs.push(job); return job.promise; },
    async openExternal(url) { calls.opened.push(url); },
    async getWhisperModels() { return state.models.map(model => ({ ...model })); },
    async whisperDiagnostics() { return state.diagnostics; },
  };
  const context = vm.createContext({ window: { electronAPI: api }, document, console, setTimeout, clearTimeout,
    toast(message) { calls.toasts.push(message); } });
  vm.runInContext(sources[paths[0]], context, { filename: paths[0] });
  if (mode === 'banner') vm.runInContext(banner, context, { filename: paths[1] });
  if (mode === 'settings') vm.runInContext(settings + '\n' + settingsEvents, context, { filename: paths[2] });
  return { document, api, calls, state, context, setupJobs, downloadJobs, cancelJobs, listeners,
    node: name => document.all().find(node => node.dataset.whisper === name),
    emit: (name, data) => [...(listeners.get(name) || [])].forEach(fn => fn(data)),
    mount(initial = {}, dismiss = false) { return context.window.WhisperSetupUI.mount({ host: document.getElementById('host'), api, model: () => state.selected, initial, dismiss, onSuccess: value => calls.success.push(value) }); },
  };
}

const results = [];
function check(name, fn) { test(name, async () => { try { await fn(); results.push({ name, passed: true }); } catch (error) { results.push({ name, passed: false, error: error.message }); throw error; } }); }
after(() => {
  const out = path.join(root, 'test-results/maintenance-ui'); fs.mkdirSync(out, { recursive: true });
  fs.writeFileSync(path.join(out, 'state-results.json'), JSON.stringify({ kind: 'Production JS callbacks in Node VM with minimal DOM fixture; NOT Chromium or layout testing',
    browserTested: false, nativeElectronTested: false, total: results.length, passed: results.filter(result => result.passed).length,
    failed: results.filter(result => !result.passed).length, checks: results,
    sourceSha256: Object.fromEntries(paths.map(name => [name, crypto.createHash('sha256').update(sources[name]).digest('hex')])) }, null, 2) + '\n');
});

check('Mac missing-Python guidance uses the official macOS installer link', async () => {
  const h = harness(); h.mount(h.state.diagnostics); assert.match(h.node('detail').textContent, /macOS.*Apple Silicon/);
  assert.match(h.node('guidance').textContent, /Python 3.12/); assert.equal(h.node('run').textContent, 'Check Again');
  await h.node('help').click(); assert.deepEqual(h.calls.opened, ['https://www.python.org/downloads/macos/']);
});
check('Windows runtime link is offered only on Windows', async () => {
  const mac = harness(); mac.mount({ reason: 'missing_vcredist' }); assert.equal(mac.node('help').hidden, true);
  const win = harness(); win.api.platform = 'win32'; win.mount({ reason: 'missing_vcredist' }); await win.node('help').click();
  assert.deepEqual(win.calls.opened, ['https://aka.ms/vs/17/release/vc_redist.x64.exe']);
});
check('Setup click invokes the selected model once and disables duplicate submission', async () => {
  const h = harness(); h.state.selected = 'tiny.en'; h.mount(); const task = h.node('run').click(); await h.node('run').click();
  assert.deepEqual(h.calls.setup, ['tiny.en']); assert.equal(h.node('run').disabled, true); assert.equal(h.node('cancel').hidden, false);
  h.setupJobs[0].resolve({ ok: false, error: 'Fixture finished.' }); await task;
});
check('Rejected setup IPC shows the native error and enables another attempt', async () => {
  const h = harness(); h.mount(); const task = h.node('run').click(); h.setupJobs[0].reject(Error('IPC connection closed during setup')); await task;
  assert.match(h.node('progress').textContent, /IPC connection closed/); assert.equal(h.node('run').disabled, false); assert.equal(h.node('run').textContent, 'Retry Setup');
  const retry = h.node('run').click(); assert.equal(h.calls.setup.length, 2); h.setupJobs[1].resolve({ ok: false, reason: 'cancelled' }); await retry;
});
check('Missing preload setup method produces an actionable error without a stuck button', async () => {
  const h = harness(); delete h.api.runWhisperSetup; h.mount(); await h.node('run').click();
  assert.match(h.node('progress').textContent, /setup bridge is missing.*complete app update/); assert.equal(h.node('run').disabled, false);
});
check('Progress and failure values stay text instead of creating markup', async () => {
  const h = harness(); h.mount(); const task = h.node('run').click(); const text = '<img id="untrusted" src="https://example.test/x">';
  h.emit('whisper-model-progress', { modelId: 'small.en', line: text }); assert.equal(h.node('progress').textContent, text); assert.equal(h.node('progress').children.length, 0);
  h.setupJobs[0].resolve({ ok: false, error: text, guidance: text }); await task; assert.equal(h.document.getElementById('untrusted'), null); assert.equal(h.node('guidance').textContent, text);
});
check('A different model cannot replace the active progress message', async () => {
  const h = harness(); h.mount(); const task = h.node('run').click(); const before = h.node('progress').textContent;
  h.emit('whisper-model-progress', { modelId: 'base.en', line: 'Other task' }); assert.equal(h.node('progress').textContent, before);
  h.setupJobs[0].resolve({ ok: false }); await task;
});
check('Cancellation waits for native acknowledgement before exposing Retry', async () => {
  const h = harness(); h.mount(); const task = h.node('run').click(), cancel = h.node('cancel').click();
  assert.equal(h.node('run').disabled, true); assert.equal(h.node('cancel').disabled, true); assert.equal(h.node('progress').textContent, 'Cancelling setup…');
  h.cancelJobs[0].resolve({ ok: true, cancelled: true }); await cancel; assert.equal(h.node('title').textContent, 'Setup cancelled'); assert.equal(h.node('run').disabled, false);
  h.setupJobs[0].resolve({ ok: false, reason: 'cancelled' }); await task; assert.equal(h.calls.success.length, 0);
});
check('A request not yet cancelled stays busy until the original operation settles', async () => {
  const h = harness(); h.mount(); const task = h.node('run').click(), cancel = h.node('cancel').click();
  h.cancelJobs[0].resolve({ ok: true, cancelled: false }); await cancel; assert.equal(h.node('run').disabled, true);
  h.setupJobs[0].resolve({ ok: true, ready: true }); await task; assert.equal(h.node('title').textContent, 'Local Whisper is ready');
});
check('A late cancellation response cannot replace a successful completed setup', async () => {
  const h = harness(); h.mount(); const task = h.node('run').click(), cancel = h.node('cancel').click();
  h.setupJobs[0].resolve({ ok: true, ready: true, message: 'Engine loaded.' }); await task;
  h.cancelJobs[0].resolve({ ok: true, cancelled: true }); await cancel;
  assert.equal(h.node('title').textContent, 'Local Whisper is ready'); assert.equal(h.node('progress').textContent, 'Engine loaded.'); assert.equal(h.calls.success.length, 1);
});
check('Cancellation failure restores its button but keeps the active setup busy', async () => {
  const h = harness(); h.mount(); const task = h.node('run').click(), cancel = h.node('cancel').click();
  h.cancelJobs[0].reject(Error('Native cancellation failed')); await cancel;
  assert.equal(h.node('cancel').disabled, false); assert.equal(h.node('run').disabled, true); assert.match(h.node('progress').textContent, /Native cancellation failed/);
  h.setupJobs[0].resolve({ ok: false }); await task;
});
check('Model installation is distinguished from a loaded Whisper server', async () => {
  const h = harness(); h.mount(); const task = h.node('run').click(); h.setupJobs[0].resolve({ ok: true, ready: false }); await task;
  assert.equal(h.node('title').textContent, 'Whisper model installed'); assert.match(h.node('detail').textContent, /Start local transcription/);
});
check('Dismiss unsubscribes and rejects a late operation result', async () => {
  const h = harness(); h.mount({}, true); const task = h.node('run').click(); await h.node('dismiss').click();
  assert.equal(h.calls.unsubscribe, 2); assert.equal([...h.listeners.values()].reduce((sum, list) => sum + list.size, 0), 0);
  h.setupJobs[0].resolve({ ok: true, ready: true }); await task; assert.equal(h.calls.success.length, 0); assert.equal(h.node('run'), undefined);
});
check('Production main banner retries the latest requested model with one panel', async () => {
  const h = harness('banner'); h.context._showWhisperSetupBanner({ model: 'small.en' }); h.context._showWhisperSetupBanner({ modelId: 'base.en' });
  assert.equal(h.document.all().filter(node => node.className === 'whisper-setup-panel').length, 1);
  const task = h.node('run').click(); assert.deepEqual(h.calls.setup, ['base.en']); h.setupJobs[0].resolve({ ok: true, ready: false }); await task;
  assert.deepEqual(h.calls.toasts, ['Whisper model installed.']);
});
check('Production main banner only toasts ready for a native-ready result', async () => {
  const h = harness('banner'); h.context._showWhisperSetupBanner({ model: 'small.en' }); const task = h.node('run').click();
  h.setupJobs[0].resolve({ ok: true, ready: true }); await task; assert.deepEqual(h.calls.toasts, ['Local Whisper is ready.']);
});
for (const modelId of ['tiny.en', 'base.en', 'small.en']) check(`Production Settings Download attaches for ${modelId}`, async () => {
  const h = harness('settings'); await h.context._loadWhisperModelManager(); const button = h.document.getElementById('wm-btn-' + modelId);
  assert(button); assert.equal(button.parentNode.querySelector('#wm-btn-' + modelId), null, 'Unescaped CSS dot must not match a literal dotted ID');
  const task = button.click(); assert.deepEqual(h.calls.downloads, [modelId]); assert.equal(button.disabled, true);
  h.downloadJobs[0].resolve({ ok: false, error: 'Fixture ended.' }); await task; assert.equal(button.disabled, false);
});
check('Settings shows actual native failure and restores Download', async () => {
  const h = harness('settings'); await h.context._loadWhisperModelManager(); const button = h.document.getElementById('wm-btn-tiny.en'); const task = button.click();
  h.downloadJobs[0].resolve({ ok: false, error: 'PermissionError: model folder is not writable.', guidance: 'Check user folder permissions.' }); await task;
  const text = h.document.getElementById('wm-progress-tiny.en').textContent;
  assert.match(text, /PermissionError/); assert.match(text, /Check user folder permissions/); assert.doesNotMatch(text, /Network error/); assert.equal(button.disabled, false);
});
check('Settings restores Download after a rejected IPC call', async () => {
  const h = harness('settings'); await h.context._loadWhisperModelManager(); const button = h.document.getElementById('wm-btn-tiny.en'); const task = button.click();
  h.downloadJobs[0].reject(Error('IPC download handler rejected')); await task;
  assert.match(h.document.getElementById('wm-progress-tiny.en').textContent, /IPC download handler rejected/); assert.equal(button.disabled, false);
});
check('Settings progress uses literal dotted IDs and text-only logs', async () => {
  const h = harness('settings'); await h.context._loadWhisperModelManager(); const text = '<img id="unsafe-log" src="https://example.test/x">';
  h.emit('whisper-model-progress', { modelId: 'tiny.en', line: text });
  assert.equal(h.document.getElementById('wm-progress-tiny.en').textContent, text); assert.equal(h.document.getElementById('unsafe-log'), null);
});
check('Settings setup uses the current selection and a single shared panel', async () => {
  const h = harness('settings'); h.state.models[0].installed = h.state.models[1].installed = true;
  await h.context._loadWhisperModelManager(); h.document.getElementById('whisperModel').value = 'base.en';
  await h.context._loadWhisperSetupControls(); await h.context._loadWhisperSetupControls();
  assert.equal(h.document.all().filter(node => node.className === 'whisper-setup-panel').length, 1);
  const task = h.node('run').click(); assert.deepEqual(h.calls.setup, ['base.en']); h.setupJobs[0].resolve({ ok: false }); await task;
});
check('Settings diagnostics rejection shows an actionable retry', async () => {
  const h = harness('settings'); h.api.whisperDiagnostics = async () => { throw Error('Unavailable'); };
  await h.context._loadWhisperSetupControls(); assert.match(h.node('progress').textContent, /Setup status could not be checked/); assert.equal(h.node('run').disabled, false);
});
