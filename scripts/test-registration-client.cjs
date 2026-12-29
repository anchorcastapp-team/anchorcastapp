'use strict';
// No provider credentials, real emails, or external network are used.
const test = require('node:test');
const assert = require('node:assert/strict');
const crypto = require('node:crypto');
const fs = require('node:fs');
const path = require('node:path');
const os = require('node:os');
const vm = require('node:vm');
const { EventEmitter } = require('node:events');
const { createRegistrationService, registrationFailure, postJson, normalizeRegistration } = require('../src/registration-service');
const { createRegistrationStore } = require('../src/registration-store');
const { parseActivationLink } = require('../src/renderer/js/registration-link');
const { configure } = require('./configure-registration-service.cjs');
const { assertRegistrationBuild } = require('./verify-registration-service.cjs');
const pair = crypto.generateKeyPairSync('ed25519');
const pub = pair.publicKey.export({ type: 'spki', format: 'pem' });
const keyId = crypto.createHash('sha256').update(pair.publicKey.export({ type: 'spki', format: 'der' })).digest('hex').slice(0, 24);
const now = Date.UTC(2026, 10, 30, 12);
const hwId = 'GP-1234-ABCD-5678-90EF';
const input = { fullName: '100% Grace <Church>', email: 'test@example.test', churchName: 'A & B', hwId };
const clientConfig = { endpoint: 'https://registration.example.test/api/register', publicKeys: { [keyId]: pub } };

// Test certificates implement only the public wire format. A fresh in-memory
// key signs them; the real desktop module performs all verification below.
function fixtureToken(data = input, issuedAt = now) {
  const payload = { v: 2, scope: 'anchorcast-registration', keyId, ...data, issuedAt };
  const encoded = Buffer.from(JSON.stringify(payload)).toString('base64url');
  const signature = crypto.sign(null, Buffer.from('ac2.' + encoded), pair.privateKey).toString('base64url');
  return 'ac2.' + encoded + '.' + signature;
}
const token = fixtureToken();

function fakeRequestResponse(options = {}) {
  let request, response;
  const transport = { request(url, args, cb) {
    request = new EventEmitter(); request.destroy = () => { request.destroyed = true; };
    request.end = bytes => { request.bytes = bytes; queueMicrotask(() => {
      if (options.requestError) { request.emit('error', Object.assign(new Error('private diagnostics'), { code: options.requestError })); return; }
      if (options.silent) return;
      response = new EventEmitter(); response.statusCode = options.status || 202;
      response.destroy = () => { response.destroyed = true; }; cb(response);
      if (options.aborted) return response.emit('aborted');
      if (options.responseError) return response.emit('error', Error('private transport details'));
      response.emit('data', Buffer.from(options.raw ?? JSON.stringify(options.body || { success: true, keyId })));
      response.emit('end');
    }); };
    return request;
  } };
  return { transport, get request() { return request; }, get response() { return response; } };
}
function temporary(t) {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'anchorcast-registration-test-'));
  t.after(() => fs.rmSync(dir, { recursive: true, force: true })); return dir;
}
function client(options = {}) { return createRegistrationService({ config: clientConfig, now: () => now, ...options }); }

test('unconfigured build fails before any network request', async () => {
  let calls = 0;
  const c = createRegistrationService({ config: {}, postJson: () => { calls++; } });
  assert.equal(c.configured, false);
  await assert.rejects(c.requestRegistrationEmail(input), { code: 'REGISTRATION_NOT_CONFIGURED' });
  assert.equal(calls, 0);
});
test('client sends normalized request and never forwards an activation token', async () => {
  let sent;
  const c = client({ postJson: async (url, data) => { sent = data; assert.equal(url.protocol, 'https:'); return { status: 202, body: { success: true, keyId, token: 'must-not-reach-renderer' } }; } });
  assert.deepEqual(await c.requestRegistrationEmail({ ...input, email: ' TEST@example.test ' }), { success: true });
  assert.equal(sent.email, 'test@example.test'); assert.equal(sent.protocolVersion, 2); assert.deepEqual(sent.keyIds, [keyId]); assert(!sent.token);
});
test('invalid name, header-injected email and wrong device ID are rejected', () => {
  for (const change of [{ email: 'test@example.test\r\nBcc:someone@example.test' }, { fullName: 'a\nb' }, { fullName: '' }, { hwId: '../anything' }, { churchName: 'x'.repeat(241) }]) {
    assert.throws(() => normalizeRegistration({ ...input, ...change }), { code: 'REGISTRATION_INVALID_INPUT' });
  }
});
test('client will not send to HTTP or use a private key as desktop public config', async () => {
  const privatePem = pair.privateKey.export({ type: 'pkcs8', format: 'pem' });
  for (const config of [{ ...clientConfig, endpoint: 'http://example.test/api/register' }, { ...clientConfig, publicKeys: { [keyId]: privatePem } }]) {
    await assert.rejects(createRegistrationService({ config }).requestRegistrationEmail(input), { code: 'REGISTRATION_NOT_CONFIGURED' });
  }
});
for (const [status, body, code] of [
  [429, {}, 'REGISTRATION_RATE_LIMIT'], [503, { code: 'REGISTRATION_SERVICE_CONFIG', error: 'secret' }, 'REGISTRATION_SERVICE_CONFIG'],
  [409, { code: 'REGISTRATION_KEY_MISMATCH' }, 'REGISTRATION_KEY_MISMATCH'], [202, { success: true, keyId: 'unknown' }, 'REGISTRATION_KEY_MISMATCH'],
  [500, { error: 'secret' }, 'REGISTRATION_DELIVERY_FAILED'], [202, { success: false }, 'REGISTRATION_DELIVERY_FAILED'],
]) {
  test(`client maps service response ${status}/${code} without remote error text`, async () => {
    const c = client({ postJson: async () => ({ status, body }) });
    const error = await c.requestRegistrationEmail(input).catch(e => e);
    assert.equal(error.code, code); assert(!registrationFailure(error).error.includes('secret'));
  });
}
test('HTTPS asynchronous request errors reject and destroy request', async () => {
  const h = fakeRequestResponse({ requestError: 'ENOTFOUND' });
  await assert.rejects(postJson(new URL(clientConfig.endpoint), {}, { transport: h.transport }), { code: 'REGISTRATION_UNAVAILABLE' });
  assert(h.request.destroyed);
  h.request.emit('error', Error('late duplicate event'));
});
test('HTTPS total deadline ends a stalled send and leaves retries possible', async () => {
  const h = fakeRequestResponse({ silent: true });
  await assert.rejects(postJson(new URL(clientConfig.endpoint), {}, { transport: h.transport, timeoutMs: 10 }), { code: 'REGISTRATION_TIMEOUT' });
  assert(h.request.destroyed);
  const retry = fakeRequestResponse();
  assert.equal((await postJson(new URL(clientConfig.endpoint), {}, { transport: retry.transport })).status, 202);
});
for (const [options, code] of [[{ aborted: true }, 'REGISTRATION_UNAVAILABLE'], [{ responseError: true }, 'REGISTRATION_UNAVAILABLE'], [{ raw: 'invalid' }, 'REGISTRATION_BAD_RESPONSE'], [{ raw: 'x'.repeat(16385) }, 'REGISTRATION_BAD_RESPONSE'], [{ status: 302 }, 'REGISTRATION_BAD_RESPONSE']]) {
  test(`HTTPS rejects ${JSON.stringify(options).slice(0, 60)}`, async () => {
    const h = fakeRequestResponse(options);
    await assert.rejects(postJson(new URL(clientConfig.endpoint), {}, { transport: h.transport }), { code });
  });
}
test('signed protocol fixture verifies only matching device/email and pinned key', () => {
  assert.equal(client().verifySignedRegistration(token, ' TEST@example.test ', hwId).fullName, input.fullName);
  assert.equal(client().verifySignedRegistration(token, 'other@example.test', hwId), null);
  assert.equal(client().verifySignedRegistration(token, input.email, 'GP-0000-0000-0000-0000'), null);
  const altered = token.slice(0, -2) + (token.endsWith('AA') ? 'BB' : 'AA');
  assert.equal(client().verifySignedRegistration(altered, input.email, hwId), null);
  assert.equal(createRegistrationService({ config: { ...clientConfig, publicKeys: {} } }).verifySignedRegistration(token, input.email, hwId), null);
});
test('perpetual signed registration survives future offline startup; future-issued tokens rejected', () => {
  assert(client({ now: () => now + 3650 * 86400000 }).verifySignedRegistration(token, input.email, hwId));
  const future = fixtureToken(input, now + 2 * 86400000);
  assert.equal(client().verifySignedRegistration(future, input.email, hwId), null);
});
test('successful activation persists to an independent store without trusting link name', t => {
  const filePath = path.join(temporary(t), 'registration.json');
  const options = { filePath, getHardwareId: () => hwId, verifyToken: client().verifySignedRegistration, now: () => now };
  const store = createRegistrationStore(options);
  const result = store.activateRegistration('Tampered name', input.email, token, 'Tampered church');
  assert(result.success);
  const independent = createRegistrationStore(options).getRegistrationStatus();
  assert.equal(independent.registered, true); assert.equal(independent.fullName, input.fullName); assert.equal(independent.churchName, input.churchName);
});
test('failed activation write never grants registration', t => {
  const filePath = path.join(temporary(t), 'registration.json');
  const fsImpl = Object.create(fs); fsImpl.renameSync = () => { throw Object.assign(Error('denied'), { code: 'EACCES' }); };
  const store = createRegistrationStore({ filePath, getHardwareId: () => hwId, verifyToken: client().verifySignedRegistration, fsImpl });
  const result = store.activateRegistration(input.fullName, input.email, token, input.churchName);
  assert.equal(result.success, false); assert.equal(result.code, 'REGISTRATION_SAVE_FAILED'); assert.equal(store.getRegistrationStatus().registered, false);
  assert.deepEqual(fs.readdirSync(path.dirname(filePath)), []);
});
test('atomic replacement failure preserves existing registration file', t => {
  const filePath = path.join(temporary(t), 'registration.json');
  const previous = JSON.stringify({ emailSent: true, pendingEmail: input.email }); fs.writeFileSync(filePath, previous);
  const fsImpl = Object.create(fs); fsImpl.renameSync = () => { throw Error('replacement denied'); };
  const store = createRegistrationStore({ filePath, getHardwareId: () => hwId, verifyToken: client().verifySignedRegistration, fsImpl });
  assert.equal(store.activateRegistration(input.fullName, input.email, token, '').success, false);
  assert.equal(fs.readFileSync(filePath, 'utf8'), previous); assert.deepEqual(fs.readdirSync(path.dirname(filePath)), ['registration.json']);
});
test('corrupt registration is preserved instead of silently overwritten', t => {
  const filePath = path.join(temporary(t), 'registration.json'); fs.writeFileSync(filePath, '{bad');
  const store = createRegistrationStore({ filePath, getHardwareId: () => hwId, verifyToken: client().verifySignedRegistration });
  assert.equal(store.activateRegistration(input.fullName, input.email, token, '').code, 'REGISTRATION_STATE_CORRUPT');
  assert.equal(fs.readFileSync(filePath, 'utf8'), '{bad');
});
test('pending email state is persistent but never claims registered', t => {
  const filePath = path.join(temporary(t), 'registration.json');
  const options = { filePath, getHardwareId: () => hwId, verifyToken: client().verifySignedRegistration };
  const store = createRegistrationStore(options); store.saveEmailSentState(input.fullName, input.email, input.churchName);
  const reload = createRegistrationStore(options);
  assert.equal(reload.getEmailSentState().sent, true); assert.equal(reload.getRegistrationStatus().registered, false);
});
test('production legacy verifier still reopens an existing hardware-bound registration', t => {
  const source = fs.readFileSync(path.join(__dirname, '../src/main.js'), 'utf8');
  const start = source.indexOf('function generateRegToken(');
  const end = source.indexOf('const registrationStore =', start);
  assert(start >= 0 && end > start);
  const context = vm.createContext({ crypto, Buffer, REG_SECRET: 'anchorcast-registration-2025-hmac-token', registrationService: client() });
  vm.runInContext(source.slice(start, end), context);
  const legacyToken = crypto.createHmac('sha256', 'anchorcast-registration-2025-hmac-token').update(input.email + '|' + hwId).digest('hex');
  assert.equal(context.verifyRegToken(legacyToken, input.email, hwId), true);
  assert.equal(context.verifyRegToken(legacyToken, 'other@example.test', hwId), false);
  assert.equal(context.verifyRegToken(legacyToken + '00', input.email, hwId), false);
  const filePath = path.join(temporary(t), 'registration.json');
  fs.writeFileSync(filePath, JSON.stringify({ registered: true, token: legacyToken, email: input.email, fullName: input.fullName }));
  const status = createRegistrationStore({ filePath, getHardwareId: () => hwId, verifyToken: context.verifyRegToken }).getRegistrationStatus();
  assert.equal(status.registered, true); assert.equal(status.fullName, input.fullName);
});
test('manual activation link accepts percent names once, rejects foreign URL schemes', () => {
  const link = 'anchorcast://register?' + new URLSearchParams({ token, email: input.email, hwId, name: '100% Faith' });
  assert.equal(parseActivationLink(link).fullName, '100% Faith');
  assert.throws(() => parseActivationLink('javascript:alert(1)'));
  assert.throws(() => parseActivationLink('https://example.test/other?token=' + token));
});
test('configuration setup keeps private keys outside app and refuses key replacement', t => {
  const dir = temporary(t); const root = path.join(dir, 'app'); const privateDir = path.join(dir, 'private');
  fs.mkdirSync(path.join(root, 'src'), { recursive: true }); fs.writeFileSync(path.join(root, 'src/registration-service.json'), '{"endpoint":"","publicKeys":{}}');
  assert.throws(() => configure({ root, privateDir: path.join(root, 'secrets'), endpoint: clientConfig.endpoint }), /outside/);
  const created = configure({ root, privateDir, endpoint: clientConfig.endpoint });
  const publicConfig = fs.readFileSync(created.configFile, 'utf8');
  assert(!publicConfig.includes('PRIVATE KEY')); assert(fs.readFileSync(created.keyFile, 'utf8').includes('PRIVATE KEY'));
  assert(createRegistrationService({ config: JSON.parse(publicConfig) }).configured);
  assert.throws(() => configure({ root, privateDir, endpoint: clientConfig.endpoint }), /already exist/);
  const privateBefore = fs.readFileSync(created.keyFile, 'utf8');
  const envBefore = fs.readFileSync(created.envFile, 'utf8');
  // Recovery after a lost/failed public-config write reuses the exact key.
  fs.writeFileSync(created.configFile, '{"endpoint":"","publicKeys":{}}');
  const recovered = configure({ root, privateDir, endpoint: clientConfig.endpoint, reuseExisting: true });
  assert.equal(recovered.keyId, created.keyId);
  assert.equal(fs.readFileSync(created.keyFile, 'utf8'), privateBefore);
  assert.equal(fs.readFileSync(created.envFile, 'utf8'), envBefore);
  assert.deepEqual(Object.keys(JSON.parse(fs.readFileSync(created.configFile, 'utf8')).publicKeys), [created.keyId]);
});
test('installer build guard rejects missing endpoint/key and accepts public configuration only', t => {
  const root = temporary(t); fs.mkdirSync(path.join(root, 'src'));
  fs.writeFileSync(path.join(root, 'src/main.js'), "const service = require('./registration-service').createRegistrationService(); registrationService.requestRegistrationEmail();");
  const file = path.join(root, 'src/registration-service.json'); fs.writeFileSync(file, '{}');
  assert.throws(() => assertRegistrationBuild(root), /Registration build check failed/);
  fs.writeFileSync(file, JSON.stringify(clientConfig)); assert.equal(assertRegistrationBuild(root), true);
  fs.writeFileSync(file, JSON.stringify({ ...clientConfig, privateKey: pair.privateKey.export({ type: 'pkcs8', format: 'pem' }) }));
  assert.throws(() => assertRegistrationBuild(root), /no private key/);
});
test('registration status import verifies parsed file through native activation before showing success', async () => {
  const html = fs.readFileSync(path.join(__dirname, '../src/renderer/registration-status.html'), 'utf8');
  const inline = [...html.matchAll(/<script>([\s\S]*?)<\/script>/g)].at(-1)[1];
  const nodes = new Map();
  const node = id => {
    if (!nodes.has(id)) nodes.set(id, { textContent: '', innerHTML: '', disabled: false, style: {}, handlers: {}, addEventListener(name, fn) { this.handlers[name] = fn; } });
    return nodes.get(id);
  };
  let activated = 0, registered = false, mode = 'ok';
  const api = {
    getRegistrationStatus: async () => ({ registered, hwId, fullName: input.fullName, email: input.email }),
    getHardwareId: async () => hwId, on() {},
    importLicenseFile: async () => ({ success: true, ...input, hardwareId: mode === 'other-device' ? 'GP-0000-0000-0000-0000' : hwId, token }),
    activateRegistration: async (name, email, actualToken) => {
      activated++; assert.equal(actualToken, token);
      if (mode === 'save-failed') return { success: false, error: 'Could not save registration.' };
      registered = true; return { success: true };
    },
  };
  const context = vm.createContext({ window: { electronAPI: api }, document: { getElementById: node }, URLSearchParams, Date, setTimeout, console });
  vm.runInContext(inline, context); await context.init();
  mode = 'other-device'; await node('importLicenseBtn').handlers.click();
  assert.equal(activated, 0); assert.match(node('regStatus').textContent, /another computer/);
  mode = 'save-failed'; await node('importLicenseBtn').handlers.click();
  assert.equal(activated, 1); assert.equal(registered, false); assert.match(node('regStatus').textContent, /Could not save/); assert.equal(node('importLicenseBtn').disabled, false);
  mode = 'ok'; await node('importLicenseBtn').handlers.click();
  assert.equal(activated, 2); assert.equal(registered, true); assert.match(node('mainBody').innerHTML, /Active/);
  assert(!node('mainBody').innerHTML.includes('<Church>'));
});
