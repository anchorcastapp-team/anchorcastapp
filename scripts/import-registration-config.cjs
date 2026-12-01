'use strict';

// Copy the public desktop configuration from an existing project. This helper
// never opens a private key or environment file and never contacts a server.
const fs = require('node:fs');
const path = require('node:path');
const crypto = require('node:crypto');
const { normalizeConfig } = require('../src/registration-service');

const MAX_CONFIG_BYTES = 65536;
const KEY_ID = /^[a-f0-9]{24}$/;
const PUBLIC_PEM = /^-----BEGIN PUBLIC KEY-----\r?\n[A-Za-z0-9+/=\r\n]+-----END PUBLIC KEY-----\r?\n?$/;

function validateConfig(value, { allowEmpty = false } = {}) {
  if (!value || typeof value !== 'object' || Array.isArray(value) ||
      Object.keys(value).length !== 2 || !Object.hasOwn(value, 'endpoint') ||
      !Object.hasOwn(value, 'publicKeys') || typeof value.endpoint !== 'string' ||
      !value.publicKeys || typeof value.publicKeys !== 'object' || Array.isArray(value.publicKeys)) {
    throw new Error('The configuration must contain only endpoint and publicKeys. Do not use a server environment or private-key file.');
  }
  const entries = Object.entries(value.publicKeys);
  if (allowEmpty && value.endpoint === '' && entries.length === 0) return { empty: true };
  if (entries.length < 1 || entries.length > 8) throw new Error('The configuration must contain between one and eight public verification keys.');
  const normalized = normalizeConfig(value);
  if (value.endpoint !== value.endpoint.trim() || !normalized.endpoint ||
      !normalized.endpoint.pathname.endsWith('/api/register')) {
    throw new Error('The endpoint must be an HTTPS URL ending in /api/register, without credentials, query parameters or a fragment.');
  }
  for (const [id, pem] of entries) {
    if (!KEY_ID.test(id) || typeof pem !== 'string' || pem.length > 4096 ||
        !PUBLIC_PEM.test(pem) || !Object.hasOwn(normalized.publicKeys, id)) {
      throw new Error('Every key must be an Ed25519 PUBLIC KEY with its 24-character fingerprint as the key ID. Private or invalid key material is refused.');
    }
    const fingerprint = crypto.createHash('sha256')
      .update(normalized.publicKeys[id].export({ type: 'spki', format: 'der' }))
      .digest('hex').slice(0, 24);
    if (id !== fingerprint) throw new Error('A public key does not match its key ID. Copy the original public configuration without editing its keys.');
  }
  const keyIds = entries.map(([id]) => id).sort();
  return {
    empty: false,
    config: value,
    endpoint: normalized.endpoint.href,
    keyIds,
    identity: JSON.stringify([normalized.endpoint.href, keyIds]),
  };
}

function readConfig(file, io, options) {
  let bytes;
  try {
    const stat = io.lstatSync(file);
    if (!stat.isFile() || stat.size > MAX_CONFIG_BYTES) throw new Error('invalid-file');
    bytes = io.readFileSync(file);
    if (bytes.length > MAX_CONFIG_BYTES) throw new Error('oversized-file');
  } catch (_) {
    throw new Error('Could not read a regular src/registration-service.json file of at most 64 KiB. Check the project folder; symbolic links are refused.');
  }
  let value;
  try { value = JSON.parse(bytes.toString('utf8')); }
  catch (_) { throw new Error('The public registration configuration is not valid JSON. No files were changed.'); }
  return { ...validateConfig(value, options), bytes };
}

function importRegistrationConfig({ from, root = path.resolve(__dirname, '..'), expectedKeyId } = {}, io = fs) {
  if (typeof from !== 'string' || !from.trim()) throw new Error('Use --from=/path/to/your/existing/anchorcastapp project.');
  if (expectedKeyId != null && (typeof expectedKeyId !== 'string' || !KEY_ID.test(expectedKeyId))) {
    throw new Error('--expected-key-id must be a 24-character hexadecimal public key ID.');
  }
  const source = path.join(path.resolve(from), 'src', 'registration-service.json');
  const destination = path.join(path.resolve(root), 'src', 'registration-service.json');
  const incoming = readConfig(source, io);
  if (expectedKeyId && !incoming.keyIds.includes(expectedKeyId)) {
    throw new Error('The source does not contain the expected public key ID. No files were changed.');
  }
  const result = status => ({ status, endpoint: incoming.endpoint, keyIds: incoming.keyIds });
  function checkDestination() {
    const current = readConfig(destination, io, { allowEmpty: true });
    if (!current.empty && current.identity !== incoming.identity) {
      throw new Error('The destination already has a different registration configuration. It was not overwritten.');
    }
    return current;
  }
  if (!checkDestination().empty) return result('unchanged');

  const lock = destination + '.import.lock';
  let lockHandle, temp, tempHandle;
  try {
    try { lockHandle = io.openSync(lock, 'wx', 0o600); }
    catch (_) { throw new Error('Could not acquire the configuration import lock. Check write permissions and whether another import is running.'); }
    const current = checkDestination();
    if (!current.empty) return result('unchanged');
    temp = destination + '.' + crypto.randomBytes(8).toString('hex') + '.tmp';
    tempHandle = io.openSync(temp, 'wx', 0o644);
    io.writeFileSync(tempHandle, JSON.stringify(incoming.config, null, 2) + '\n');
    io.fsyncSync(tempHandle);
    io.closeSync(tempHandle);
    tempHandle = undefined;
    if (!readConfig(destination, io, { allowEmpty: true }).bytes.equals(current.bytes)) {
      throw new Error('The destination changed during import. Retry after reviewing that change.');
    }
    io.renameSync(temp, destination);
    temp = undefined;
    return result('imported');
  } catch (error) {
    if (error?.code) throw new Error('Could not save the public configuration (' + error.code + '). The existing configuration was not replaced.');
    throw error;
  } finally {
    if (tempHandle !== undefined) { try { io.closeSync(tempHandle); } catch (_) {} }
    if (temp) { try { io.unlinkSync(temp); } catch (_) {} }
    if (lockHandle !== undefined) {
      try { io.closeSync(lockHandle); } catch (_) {}
      try { io.unlinkSync(lock); } catch (_) {}
    }
  }
}

if (require.main === module) {
  try {
    const args = Object.create(null);
    for (const arg of process.argv.slice(2)) {
      const match = /^--(from|expected-key-id)=(.+)$/.exec(arg);
      if (!match || Object.hasOwn(args, match[1])) throw new Error('Usage: node scripts/import-registration-config.cjs --from=/path/to/existing/anchorcastapp [--expected-key-id=PUBLIC_KEY_ID]');
      args[match[1]] = match[2];
    }
    const result = importRegistrationConfig({ from: args.from, expectedKeyId: args['expected-key-id'] });
    console.log(result.status === 'imported' ? 'Imported public registration configuration.' : 'Public registration configuration already matches; no changes made.');
    console.log('Endpoint:', result.endpoint);
    console.log('Public key IDs:', result.keyIds.join(', '));
  } catch (error) {
    console.error('FAIL:', error.message);
    process.exitCode = 1;
  }
}

module.exports = { importRegistrationConfig };
