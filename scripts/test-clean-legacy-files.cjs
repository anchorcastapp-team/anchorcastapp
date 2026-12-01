'use strict';
const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const os = require('node:os');
const path = require('node:path');
const { cleanup, digest } = require('./clean-legacy-files.cjs');
function fixture(t, rows = [{ path: 'OLD_PATCH.md', content: 'Original patch notes\n' }]) {
  const parent = fs.mkdtempSync(path.join(os.tmpdir(), 'anchorcast-cleanup-test-'));
  t.after(() => fs.rmSync(parent, { recursive: true, force: true }));
  const root = path.join(parent, 'project'); fs.mkdirSync(root);
  fs.writeFileSync(path.join(root, 'package.json'), JSON.stringify({ name: 'anchorcast', version: '1.9.0' }));
  const list = { schemaVersion: 1, appVersion: '1.9.0', files: [] };
  for (const row of rows) {
    const file = path.join(root, row.path); fs.mkdirSync(path.dirname(file), { recursive: true });
    fs.writeFileSync(file, row.content);
    list.files.push({ path: row.path, sha256: digest(Buffer.from(row.content), true), text: true });
  }
  return { parent, root, list };
}
test('Cleanup preview leaves matching files and local edits untouched', t => {
  const f = fixture(t, [{ path: 'OLD_PATCH.md', content: 'original' }, { path: 'OLD_TEST_RESULTS.json', content: '{}' }]);
  fs.writeFileSync(path.join(f.root, 'OLD_TEST_RESULTS.json'), '{"local":"notes"}');
  const result = cleanup(f.root, { list: f.list });
  assert.deepEqual(result.results.map(row => row.status), ['eligible', 'preserved']);
  assert.equal(result.backup, null);
  assert.equal(fs.readFileSync(path.join(f.root, 'OLD_PATCH.md'), 'utf8'), 'original');
  assert.deepEqual(fs.readdirSync(f.parent), ['project']);
});
test('Cleanup backs up exact legacy files outside the project and is repeatable', t => {
  const f = fixture(t, [{ path: 'OLD_PATCH.md', content: 'original' }, { path: 'scripts/verify-old.cjs', content: '// old\n' }]);
  const result = cleanup(f.root, { list: f.list, apply: true });
  assert.equal(path.dirname(result.backup), f.parent);
  assert(result.results.every(row => row.status === 'archived'));
  for (const row of f.list.files) {
    assert.equal(fs.existsSync(path.join(f.root, row.path)), false);
    assert.equal(digest(fs.readFileSync(path.join(result.backup, row.path)), true), row.sha256);
  }
  assert.equal(JSON.parse(fs.readFileSync(path.join(result.backup, 'BACKUP_INDEX.json'))).files.length, 2);
  assert.equal(JSON.parse(fs.readFileSync(path.join(f.root, 'package.json'))).version, '1.9.0');
  const repeat = cleanup(f.root, { list: f.list, apply: true });
  assert.equal(repeat.backup, null); assert(repeat.results.every(row => row.status === 'absent'));
});
test('Windows line endings match without discarding original backup bytes', t => {
  const f = fixture(t); const file = path.join(f.root, 'OLD_PATCH.md');
  fs.writeFileSync(file, 'Original patch notes\r\n');
  const result = cleanup(f.root, { list: f.list, apply: true });
  assert.equal(result.results[0].status, 'archived');
  assert.equal(fs.readFileSync(path.join(result.backup, 'OLD_PATCH.md'), 'utf8'), 'Original patch notes\r\n');
});
test('Locally modified legacy files and unrelated data are preserved during apply', t => {
  const f = fixture(t); fs.writeFileSync(path.join(f.root, 'OLD_PATCH.md'), 'local changes');
  fs.mkdirSync(path.join(f.root, 'python')); fs.writeFileSync(path.join(f.root, 'python', 'runtime.txt'), 'native runtime');
  const result = cleanup(f.root, { list: f.list, apply: true });
  assert.equal(result.results[0].status, 'preserved'); assert.equal(result.backup, null);
  assert.equal(fs.readFileSync(path.join(f.root, 'OLD_PATCH.md'), 'utf8'), 'local changes');
  assert.equal(fs.readFileSync(path.join(f.root, 'python', 'runtime.txt'), 'utf8'), 'native runtime');
});
test('Linked files and linked parent directories are never followed for cleanup', t => {
  const f = fixture(t, [{ path: 'OLD_PATCH.md', content: 'original' }, { path: 'scripts/verify-old.cjs', content: '// old' }]);
  const external = path.join(f.parent, 'outside'); fs.mkdirSync(external);
  fs.writeFileSync(path.join(external, 'OLD_PATCH.md'), 'original');
  fs.writeFileSync(path.join(external, 'verify-old.cjs'), '// old');
  fs.unlinkSync(path.join(f.root, 'OLD_PATCH.md'));
  fs.rmSync(path.join(f.root, 'scripts'), { recursive: true });
  try {
    fs.symlinkSync(path.join(external, 'OLD_PATCH.md'), path.join(f.root, 'OLD_PATCH.md'));
    fs.symlinkSync(external, path.join(f.root, 'scripts'), process.platform === 'win32' ? 'junction' : 'dir');
  } catch (error) {
    if (['EPERM', 'EACCES', 'ENOTSUP'].includes(error.code)) return t.skip('Symlink creation unavailable');
    throw error;
  }
  const result = cleanup(f.root, { list: f.list, apply: true });
  assert(result.results.every(row => row.status === 'preserved'));
  assert.equal(result.backup, null); assert(fs.existsSync(path.join(external, 'verify-old.cjs')));
});
test('Invalid and protected entries abort the complete plan before any removal', t => {
  const f = fixture(t);
  for (const name of ['../outside.md', '/absolute.md', 'src/main.js', 'package.json', 'electron-builder-mac-full.json', '.git/config', 'scripts/../package.json']) {
    const list = { ...f.list, files: [...f.list.files, { path: name, sha256: 'a'.repeat(64), text: true }] };
    assert.throws(() => cleanup(f.root, { list, apply: true }), /Invalid or protected/);
    assert(fs.existsSync(path.join(f.root, 'OLD_PATCH.md')));
  }
  assert.deepEqual(fs.readdirSync(f.parent), ['project']);
});
test('An older checkout cannot be cleaned before copying the current source', t => {
  const f = fixture(t); fs.writeFileSync(path.join(f.root, 'package.json'), JSON.stringify({ name: 'anchorcast', version: '1.8.1' }));
  assert.throws(() => cleanup(f.root, { list: f.list, apply: true }), /Copy the clean v1.9.0/);
  assert(fs.existsSync(path.join(f.root, 'OLD_PATCH.md')));
});
test('Backup failure leaves every original file in place', t => {
  const f = fixture(t, [{ path: 'OLD_PATCH.md', content: 'original' }, { path: 'scripts/verify-old.cjs', content: '// old' }]);
  const copy = fs.copyFileSync; let calls = 0;
  t.mock.method(fs, 'copyFileSync', (...args) => { if (++calls === 2) throw Error('simulated backup storage failure'); return copy(...args); });
  assert.throws(() => cleanup(f.root, { list: f.list, apply: true }), /simulated backup storage failure/);
  for (const row of f.list.files) assert(fs.existsSync(path.join(f.root, row.path)));
});
test('A file edited after its backup is preserved in the checkout', t => {
  const f = fixture(t); const copy = fs.copyFileSync;
  t.mock.method(fs, 'copyFileSync', (source, destination, flags) => { copy(source, destination, flags); fs.writeFileSync(source, 'new local edit'); });
  const result = cleanup(f.root, { list: f.list, apply: true });
  assert.equal(result.results[0].status, 'preserved');
  assert.equal(fs.readFileSync(path.join(f.root, 'OLD_PATCH.md'), 'utf8'), 'new local edit');
  assert.equal(fs.readFileSync(path.join(result.backup, 'OLD_PATCH.md'), 'utf8'), 'Original patch notes\n');
});
