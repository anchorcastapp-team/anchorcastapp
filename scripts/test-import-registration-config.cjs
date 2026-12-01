'use strict';

const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const os = require('node:os');
const path = require('node:path');
const crypto = require('node:crypto');
const { importRegistrationConfig } = require('./import-registration-config.cjs');

const template = { endpoint: '', publicKeys: {} };
function keyPair() {
  const pair = crypto.generateKeyPairSync('ed25519');
  const id = crypto.createHash('sha256').update(pair.publicKey.export({ type: 'spki', format: 'der' })).digest('hex').slice(0, 24);
  return { ...pair, id, pem: pair.publicKey.export({ type: 'spki', format: 'pem' }) };
}
function fixture(t) {
  const base = fs.mkdtempSync(path.join(os.tmpdir(), 'anchorcast-public-config-'));
  t.after(() => fs.rmSync(base, { recursive: true, force: true }));
  const from = path.join(base, 'Original project');
  const root = path.join(base, 'New project');
  for (const project of [from, root]) fs.mkdirSync(path.join(project, 'src'), { recursive: true });
  const source = path.join(from, 'src', 'registration-service.json');
  const destination = path.join(root, 'src', 'registration-service.json');
  const keys = [keyPair(), keyPair()];
  const config = { endpoint: 'https://registration.example.test/api/register', publicKeys: Object.fromEntries(keys.map(key => [key.id, key.pem])) };
  fs.writeFileSync(source, JSON.stringify(config));
  fs.writeFileSync(destination, JSON.stringify(template));
  return { from, root, source, destination, config, keys };
}

test('copies every public key without changing signing identity or opening private files', t => {
  const f = fixture(t);
  fs.writeFileSync(path.join(f.from, 'registration-service.env'), 'This file must never be opened.');
  fs.writeFileSync(path.join(f.from, 'registration-private-key.pem'), 'This file must never be opened.');
  const opened = [];
  const io = { ...fs, readFileSync(file, ...rest) { opened.push(file); return fs.readFileSync(file, ...rest); } };
  const result = importRegistrationConfig({ ...f, expectedKeyId: f.keys[1].id }, io);
  assert.equal(result.status, 'imported');
  assert.deepEqual(JSON.parse(fs.readFileSync(f.destination)), f.config);
  assert.deepEqual(result.keyIds, f.keys.map(key => key.id).sort());
  assert(opened.every(file => file === f.source || file === f.destination));
  const installed = JSON.parse(fs.readFileSync(f.destination));
  for (const key of f.keys) {
    const message = Buffer.from('existing registration signature');
    assert(crypto.verify(null, message, installed.publicKeys[key.id], crypto.sign(null, message, key.privateKey)));
  }
  assert.deepEqual(fs.readdirSync(path.join(f.root, 'src')), ['registration-service.json']);
});

test('a repeated import is idempotent, including reordered public keys', t => {
  const f = fixture(t);
  importRegistrationConfig(f);
  fs.utimesSync(f.destination, new Date('2000-01-01'), new Date('2000-01-01'));
  const before = fs.readFileSync(f.destination);
  const mtime = fs.statSync(f.destination).mtimeMs;
  const reordered = { ...f.config, publicKeys: Object.fromEntries(Object.entries(f.config.publicKeys).reverse()) };
  fs.writeFileSync(f.source, JSON.stringify(reordered));
  assert.equal(importRegistrationConfig(f).status, 'unchanged');
  assert.deepEqual(fs.readFileSync(f.destination), before);
  assert.equal(fs.statSync(f.destination).mtimeMs, mtime);
});

test('refuses a different configured endpoint or key set without overwriting it', t => {
  const f = fixture(t);
  for (const other of [
    { ...f.config, endpoint: 'https://other.example.test/api/register' },
    { ...f.config, publicKeys: { [f.keys[0].id]: f.keys[0].pem } },
  ]) {
    const before = JSON.stringify(other);
    fs.writeFileSync(f.destination, before);
    assert.throws(() => importRegistrationConfig(f), /different registration configuration/);
    assert.equal(fs.readFileSync(f.destination, 'utf8'), before);
  }
});

test('refuses private material, unknown fields, invalid public keys and mismatched fingerprints', t => {
  const f = fixture(t);
  const privatePem = f.keys[0].privateKey.export({ type: 'pkcs8', format: 'pem' });
  const cases = [
    { ...f.config, SMTP_PASS: 'controlled-test-secret' },
    { ...f.config, extra: {} },
    { ...f.config, publicKeys: [] },
    { ...f.config, publicKeys: { ...f.config.publicKeys, [f.keys[0].id]: privatePem } },
    { ...f.config, publicKeys: { ...f.config.publicKeys, [f.keys[0].id]: 'invalid-public-key' } },
    { ...f.config, publicKeys: { ['0'.repeat(24)]: f.keys[0].pem } },
    { ...f.config, publicKeys: { ...f.config.publicKeys, invalid: f.keys[0].pem } },
    template,
  ];
  for (const value of cases) {
    fs.writeFileSync(f.source, JSON.stringify(value));
    assert.throws(() => importRegistrationConfig(f));
    assert.deepEqual(JSON.parse(fs.readFileSync(f.destination)), template);
  }
  fs.writeFileSync(f.source, '{"endpoint":PRIVATE_SECRET');
  assert.throws(() => importRegistrationConfig(f), error => /not valid JSON/.test(error.message) && !error.message.includes('PRIVATE_SECRET'));
});

test('refuses unsafe endpoints and the wrong expected production key ID', t => {
  const f = fixture(t);
  for (const endpoint of [
    'http://registration.example.test/api/register',
    'https://user:pass@registration.example.test/api/register',
    'https://registration.example.test/api/register?token=secret',
    'https://registration.example.test/api/register#fragment',
    'https://registration.example.test/unrelated',
  ]) {
    fs.writeFileSync(f.source, JSON.stringify({ ...f.config, endpoint }));
    assert.throws(() => importRegistrationConfig(f), /endpoint must be an HTTPS URL/);
  }
  fs.writeFileSync(f.source, JSON.stringify(f.config));
  assert.throws(() => importRegistrationConfig({ ...f, expectedKeyId: '0'.repeat(24) }), /expected public key ID/);
  assert.deepEqual(JSON.parse(fs.readFileSync(f.destination)), template);
});

test('failed atomic replacement preserves the previous file and removes temporary output', t => {
  const f = fixture(t);
  const before = fs.readFileSync(f.destination);
  const io = { ...fs, renameSync() { const error = new Error('controlled failure'); error.code = 'EACCES'; throw error; } };
  assert.throws(() => importRegistrationConfig(f, io), /Could not save the public configuration/);
  assert.deepEqual(fs.readFileSync(f.destination), before);
  assert.deepEqual(fs.readdirSync(path.join(f.root, 'src')), ['registration-service.json']);
});

test('a destination change during import is preserved and the import can be retried safely', t => {
  const f = fixture(t);
  const replacement = JSON.stringify({ ...f.config, endpoint: 'https://other.example.test/api/register' });
  const io = { ...fs, fsyncSync(fd) { fs.fsyncSync(fd); fs.writeFileSync(f.destination, replacement); } };
  assert.throws(() => importRegistrationConfig(f, io), /destination changed during import/);
  assert.equal(fs.readFileSync(f.destination, 'utf8'), replacement);
  assert.deepEqual(fs.readdirSync(path.join(f.root, 'src')), ['registration-service.json']);
});

test('refuses a symbolic-link configuration instead of following it', t => {
  const f = fixture(t);
  const original = path.join(f.from, 'public-config.json');
  fs.renameSync(f.source, original);
  try { fs.symlinkSync(original, f.source); }
  catch (error) {
    if (['EPERM', 'EACCES', 'ENOTSUP'].includes(error.code)) return t.skip('Symbolic-link creation is unavailable');
    throw error;
  }
  assert.throws(() => importRegistrationConfig(f), /symbolic links are refused/);
  assert.deepEqual(JSON.parse(fs.readFileSync(f.destination)), template);
});
