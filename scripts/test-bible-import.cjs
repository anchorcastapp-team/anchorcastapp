'use strict';
// Run with node --test scripts/test-bible-import.cjs. No Electron or user data required.
const { test } = require('node:test');
const assert = require('node:assert/strict');
const { File } = require('node:buffer');
const fs = require('node:fs');
const os = require('node:os');
const path = require('node:path');
const vm = require('node:vm');
const src = path.resolve(__dirname, '../src');
const read = file => fs.readFileSync(path.join(src, file), 'utf8');
const renderer = file => read('renderer/' + file);
const main = read('main.js');
const quiet = { log() {}, warn() {} };

// Exercise the production conversion, save, inventory and reload handlers against
// a fresh temporary directory without starting a GUI or opening the real profile.
function section(begin, end) {
  const a = main.indexOf(begin), b = main.indexOf(end, a + begin.length);
  assert.ok(a >= 0 && b > a, 'Could not find handler block starting at ' + begin);
  return main.slice(a, b);
}
function desktop(t) {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'anchorcast-bibles-'));
  t.after(() => fs.rmSync(dir, { recursive: true, force: true }));
  const handlers = new Map(), events = [];
  let blocked = false;
  vm.runInNewContext([
    section('function resolveBibleRuntimeResource(', 'function ensureBundledKjv('),
    section('function sanitizeBibleTranslation(', 'function sanitizeFileName('),
    section("ipcMain.handle('load-bible-data'", 'function _httpsGetBuffer('),
    section('const _HTML_ENTITIES =', "ipcMain.handle('bible-fetch-catalog'"),
  ].join('\n'), {
    fs, path, console: quiet, BIBLE_DIR: dir, LEGACY_BIBLE_DIR: path.join(dir, 'data'),
    __dirname: path.join(dir, 'src'), process: { resourcesPath: dir, cwd: () => dir },
    app: { getAppPath: () => dir }, ipcMain: { handle: (id, fn) => handlers.set(id, fn) },
    requiresRegistration: () => blocked ? { reason: 'Registration required' } : null,
    mainWindow: { webContents: { send: (...args) => events.push(args) } },
  });
  return {
    dir, events, block: value => { blocked = value; },
    getInstalledVersions: () => handlers.get('get-installed-versions')({}),
    loadBibleData: () => handlers.get('load-bible-data')({}),
    flattenBibleJson: data => handlers.get('bible-flatten-json')({}, data),
    importTranslation: ({ abbrev, data }) => handlers.get('save-bible-version')({}, abbrev, data),
  };
}

function element() {
  return {
    value: '', children: [], events: {}, classList: { add() {}, remove() {} },
    setAttribute() {}, removeAttribute() {}, querySelector() { return null; },
    addEventListener(name, fn) { this.events[name] = fn; },
    click() { return this.events.click?.(); },
    appendChild(child) { this.children.push(child); },
    replaceChildren(...children) { this.children = children; },
    set innerHTML(html) { this.html = html; this.children = []; },
    get innerHTML() { return this.html; },
  };
}
function page(filename, api) {
  const html = renderer(filename);
  assert.match(html, /<script defer src="js\/bible-import\.js"><\/script>/);
  const els = Object.fromEntries([...html.matchAll(/\bid="([\w-]+)"/g)].map(m => [m[1], element()]));
  const document = { getElementById: id => els[id] || null, createElement: element };
  const ctx = vm.createContext({ document, setTimeout, clearTimeout, addEventListener() {}, console: quiet });
  ctx.window = ctx;
  // As in a browser, text inside a script with src is not executable. Set
  // electronAPI after inline setup so unrelated device initialization is skipped.
  for (const [,attrs,code] of html.matchAll(/<script\b([^>]*)>([\s\S]*?)<\/script>/gi)) {
    if (!/\bsrc\s*=/.test(attrs)) vm.runInContext(code, ctx, { filename });
  }
  ctx.electronAPI = api;
  vm.runInContext(renderer('js/electron-shim.js'), ctx);
  vm.runInContext(renderer('js/bible-import.js'), ctx);
  const makeFile = (id, data) => new File([typeof data === 'string' ? data : JSON.stringify(data)], id + '.json');
  return {
    ctx, els,
    choose(id, data) {
      els.fileInput.value = id;
      els.fileInput.files = [makeFile(id, data)];
      return els.fileInput.events.change();
    },
    drop: (id, data) => els.uploadZone.events.drop({ preventDefault() {}, dataTransfer: { files: [makeFile(id,data)] } }),
    paste(id, data) {
      els.customAbbrev.value = id;
      els.customJson.value = JSON.stringify(data);
      return els.importCustomButton.click();
    },
    status: () => els.uploadStatus.children[0].textContent,
  };
}
const flat = [{ b: 1, c: 1, v: 1, t: 'Δοκιμή' }];
const nested = { books: [{ chapters: [{ verses: [{ text: 'First<br>line' }, { text: 'Second' }] }] }] };
for (const view of ['bible-manager.html', 'settings.html']) {
  test(view + ' — file, drop and paste save, refresh and reload', async t => {
    const api = desktop(t), ui = page(view, api);
    await ui.choose('flat', flat);
    assert.match(ui.status(), /FLAT.*1 verse\)/);
    assert.ok(ui.els.bvmGrid.children.some(c => c.className.includes('installed') && c.innerHTML.includes('>FLAT<')));
    assert.ok(ui.els.translation.children.some(c => c.value === 'FLAT'));
    await ui.drop('nested', nested);
    assert.match(ui.status(), /NESTED.*2 verses/);
    await ui.paste('alt', { verses: [{ book: 43, chapter: 3, verse: 16, text: 'Custom text' }] });
    assert.match(ui.els.customStatus.children[0].textContent, /ALT.*1 verse\)/);
    assert.deepEqual({ ...await api.getInstalledVersions() }, { FLAT: 1, NESTED: 2, ALT: 1 });
    assert.deepEqual(api.events.map(([name, info]) => [name, info.justImported]),
      ['FLAT', 'NESTED', 'ALT'].map(id => ['bible-versions-updated', id]));
    const window = { electronAPI: api };
    vm.runInNewContext(renderer('js/bible.js'), { window, console: quiet });
    await window.BibleDB.ready;
    for (const [id, book, chapter, verse, text] of [
      ['FLAT',0,1,1,'Δοκιμή'], ['NESTED',0,1,1,'First\nline'], ['ALT',42,3,16,'Custom text'],
    ]) {
      const actual = window.BibleDB.getVerseDetails(book, chapter, verse, id);
      assert.equal(actual.fallback, false);
      assert.equal(actual.text, text);
    }
  });
  test(view + ' — invalid or blocked input never leaves Processing or writes a file', async t => {
    const api = desktop(t), ui = page(view, api);
    for (const value of ['', '{', [], {}, [{ b: 88, c: 1, v: 1, t: 'Invalid' }], [{ b: 1, c: 1, v: 1, t: ' ' }]]) {
      await ui.choose('test', value);
      assert.match(ui.status(), /⚠/);
      assert.equal(ui.els.fileInput.value, '');
      assert.equal(ui.els.fileInput.disabled, false);
    }
    api.block(true);
    await ui.choose('test', flat);
    assert.match(ui.status(), /Registration required/);
    assert.deepEqual(fs.readdirSync(api.dir), []);
    api.block(false);
    await ui.choose('test', flat);
    assert.match(ui.status(), /TEST.*1 verse\)/);
  });
}

test('A picker code applies once, even if cancelled. Later imports keep separate files.', async t => {
  const api = desktop(t), ui = page('bible-manager.html', api);
  ui.ctx.promptUpload('WEB');
  await ui.choose('other', flat);
  ui.ctx.promptUpload('ASV');
  ui.els.fileInput.events.cancel();
  await ui.choose('alt', nested);
  assert.deepEqual({ ...await api.getInstalledVersions() }, { WEB: 1, ALT: 2 });
});

test('Conversion errors, missing bridge and storage errors are displayed as plain text', async t => {
  const api = desktop(t), ui = page('bible-manager.html', api);
  api.importTranslation = undefined;
  await ui.choose('new', flat);
  assert.match(ui.status(), /unavailable/);
  api.importTranslation = async () => { throw Error('Cannot write <example>'); };
  await ui.choose('new', flat);
  assert.match(ui.status(), /Cannot write <example>/);
  assert.equal(ui.els.uploadStatus.children[0].innerHTML, undefined);
  api.flattenBibleJson = async () => ({ success: false, error: 'Unsupported file' });
  await ui.choose('new', flat);
  assert.match(ui.status(), /Unsupported file/);
});

test('Slow conversion cannot save late. An unanswered save advises checking the inventory.', async t => {
  const api = desktop(t), ui = page('bible-manager.html', api);
  ui.ctx.setTimeout = fn => setTimeout(fn, 5);
  const flatten = api.flattenBibleJson;
  let finish;
  api.flattenBibleJson = () => new Promise(resolve => { finish = resolve; });
  await ui.choose('late', flat);
  assert.match(ui.status(), /timed out/);
  finish({ success: true, data: flat });
  await new Promise(resolve => setImmediate(resolve));
  assert.deepEqual(fs.readdirSync(api.dir), []);
  api.flattenBibleJson = flatten;
  api.importTranslation = () => new Promise(() => {});
  await ui.choose('late', flat);
  assert.match(ui.status(), /Check Installed Translations/);
  assert.equal(ui.els.fileInput.disabled, false);
});

test('Failed refresh after a confirmed save is distinguished from a failed write', async t => {
  const api = desktop(t), ui = page('settings.html', api);
  api.getInstalledVersions = async () => { throw Error('Refresh failed'); };
  await ui.choose('saved', flat);
  assert.match(ui.status(), /SAVED saved.*Reopen Bible Manager/);
  assert.equal((await api.loadBibleData()).SAVED[0].t, 'Δοκιμή');
});

test('Re-entrant drop during an import does not overwrite status or save a second file', async t => {
  const api = desktop(t), ui = page('bible-manager.html', api);
  const first = ui.choose('first', flat);
  await ui.drop('second', nested);
  await first;
  assert.deepEqual({ ...await api.getInstalledVersions() }, { FIRST: 1 });
  assert.match(ui.status(), /FIRST/);
});

test('Numeric references survive extra book labels. Unsupported names cannot become incorrect numbers.', async t => {
  const api = desktop(t), ui = page('bible-manager.html', api);
  await ui.choose('label', [{ book: '1 John', b: 62, c: 1, v: 1, t: 'Test' }, { book: 'John', b: 43, c: 3, v: 16, t: 'Second' }]);
  const rows = (await api.loadBibleData()).LABEL;
  assert.equal(rows[0].b, 62);
  assert.equal(rows[1].b, 43);
  await ui.choose('other', [{ book: '1 John', chapter: 1, verse: 1, text: 'Missing numeric ID' }]);
  assert.match(ui.status(), /numeric book IDs/);
  assert.equal((await api.getInstalledVersions()).OTHER, undefined);
});

test('A manual code clears after success. Cancelling replacement preserves the installed file.', async t => {
  const api = desktop(t), ui = page('bible-manager.html', api);
  ui.els.customAbbrev.value = 'MINE';
  await ui.choose('generic', flat);
  assert.equal(ui.els.customAbbrev.value, '');
  await ui.choose('other', nested);
  ui.ctx.confirm = () => false;
  await ui.choose('mine', nested);
  assert.match(ui.status(), /cancelled/);
  assert.deepEqual({ ...await api.getInstalledVersions() }, { MINE: 1, OTHER: 2 });
  ui.ctx.confirm = () => true;
  await ui.choose('mine', nested);
  assert.deepEqual({ ...await api.getInstalledVersions() }, { MINE: 2, OTHER: 2 });
});

test('A blank first row is reported and cannot hide the remaining valid verse', async t => {
  const api = desktop(t), ui = page('bible-manager.html', api);
  await ui.choose('mixed', [{ b: 1, c: 1, v: 2, t: ' ' }, ...flat]);
  assert.match(ui.status(), /Skipped 1/);
  assert.equal((await api.getInstalledVersions()).MIXED, 1);
});

test('31,102 synthetic Unicode verse records round-trip through a file and a fresh inventory', async t => {
  const api = desktop(t), ui = page('bible-manager.html', api);
  const records = Array.from({length:31102}, (_,i) => ({
    b: 1 + Math.floor(i / 500), c: 1 + Math.floor(i % 500 / 25), v: 1 + i % 25,
    t: 'Δοκιμή ' + i + ' ' + 'Synthetic text '.repeat(8).trim(),
  }));
  await ui.choose('full', records);
  assert.match(ui.status(), /FULL saved/);
  assert.equal((await api.getInstalledVersions()).FULL, records.length);
  assert.equal((await api.loadBibleData()).FULL.at(-1).t, records.at(-1).t);
});
