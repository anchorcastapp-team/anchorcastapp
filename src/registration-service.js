'use strict';

// The desktop contains verification keys only. Mail and signing credentials stay
// on the registration service; they must never be packaged with AnchorCast.
const crypto = require('node:crypto');
const fs = require('node:fs');
const path = require('node:path');
const https = require('node:https');

const MAX_RESPONSE_BYTES = 16384;
const MAX_TOKEN_LENGTH = 8192;
const EMAIL = /^[^\s@<>\x00-\x1f\x7f]+@[^\s@<>\x00-\x1f\x7f]+\.[^\s@<>\x00-\x1f\x7f]+$/;
const HARDWARE_ID = /^GP-(?:[A-F0-9]{4}-){3}[A-F0-9]{4}$/;

function problem(code) {
  const error = new Error(code);
  error.code = code;
  return error;
}

function normalizeRegistration(input) {
  if (!input || typeof input !== 'object') throw problem('REGISTRATION_INVALID_INPUT');
  for (const field of ['fullName', 'email', 'hwId']) {
    if (typeof input[field] !== 'string') throw problem('REGISTRATION_INVALID_INPUT');
  }
  if (input.churchName != null && typeof input.churchName !== 'string') throw problem('REGISTRATION_INVALID_INPUT');
  const data = {
    fullName: input.fullName.trim(), email: input.email.trim().toLowerCase(),
    churchName: (input.churchName || '').trim(), hwId: input.hwId.trim(),
  };
  if (!data.fullName || data.fullName.length > 160 || data.churchName.length > 240 ||
      data.email.length > 254 || !EMAIL.test(data.email) || !HARDWARE_ID.test(data.hwId) ||
      /[\x00-\x1f\x7f]/.test(data.fullName + data.churchName)) {
    throw problem('REGISTRATION_INVALID_INPUT');
  }
  return data;
}

function readConfig(file) {
  try { return JSON.parse(fs.readFileSync(file, 'utf8')); }
  catch (_) { return {}; }
}

function normalizeConfig(value) {
  const publicKeys = Object.create(null);
  if (value?.publicKeys && typeof value.publicKeys === 'object') {
    for (const [id, pem] of Object.entries(value.publicKeys)) {
      if (!/^[A-Za-z0-9_-]{1,64}$/.test(id) || typeof pem !== 'string' || pem.length > 4096) continue;
      try {
        const key = crypto.createPublicKey(pem);
        if (key.asymmetricKeyType === 'ed25519' && !/PRIVATE KEY/.test(pem)) publicKeys[id] = key;
      } catch (_) { /* Invalid keys cannot enable registration. */ }
    }
  }
  let endpoint = null;
  try {
    const u = new URL(value?.endpoint || '');
    if (u.protocol === 'https:' && !u.username && !u.password && !u.hash && !u.search) endpoint = u;
  } catch (_) {}
  return { endpoint, publicKeys };
}

function postJson(endpoint, payload, options = {}) {
  const transport = options.transport || https;
  const timeoutMs = options.timeoutMs || 30000;
  const bytes = Buffer.from(JSON.stringify(payload));
  return new Promise((resolve, reject) => {
    let settled = false, request, response, timer;
    const finish = (error, value) => {
      if (settled) return;
      settled = true;
      clearTimeout(timer);
      if (error) {
        request?.destroy();
        response?.destroy();
        reject(error);
      } else resolve(value);
    };
    timer = setTimeout(() => finish(problem('REGISTRATION_TIMEOUT')), timeoutMs);
    try {
      request = transport.request(endpoint, {
        method: 'POST', headers: {
          'Content-Type': 'application/json', 'Accept': 'application/json',
          'Content-Length': bytes.length, 'User-Agent': 'AnchorCast Registration/2',
        },
      }, res => {
        response = res;
        let size = 0;
        const chunks = [];
        res.on('error', () => finish(problem('REGISTRATION_UNAVAILABLE')));
        res.on('aborted', () => finish(problem('REGISTRATION_UNAVAILABLE')));
        res.on('data', chunk => {
          size += chunk.length;
          if (size > MAX_RESPONSE_BYTES) return finish(problem('REGISTRATION_BAD_RESPONSE'));
          chunks.push(Buffer.from(chunk));
        });
        res.on('end', () => {
          if (settled) return;
          if (res.statusCode >= 300 && res.statusCode < 400) return finish(problem('REGISTRATION_BAD_RESPONSE'));
          let body;
          try { body = JSON.parse(Buffer.concat(chunks).toString('utf8')); }
          catch (_) { return finish(problem('REGISTRATION_BAD_RESPONSE')); }
          finish(null, { status: res.statusCode, body });
        });
      });
      request.on('error', error => finish(problem(/CERT|TLS|SSL/.test(error.code || '') ? 'REGISTRATION_TLS_ERROR' : 'REGISTRATION_UNAVAILABLE')));
      request.end(bytes);
    } catch (_) { finish(problem('REGISTRATION_UNAVAILABLE')); }
  });
}

function registrationFailure(error) {
  const known = {
    REGISTRATION_NOT_CONFIGURED: 'Registration is not configured in this build. Please contact AnchorCast support for an updated installer.',
    REGISTRATION_INVALID_INPUT: 'Enter a valid full name and email address, then try again.',
    REGISTRATION_TIMEOUT: 'The registration service did not respond in time. Check your connection and try again.',
    REGISTRATION_UNAVAILABLE: 'The registration service could not be reached. Check your connection or try again later.',
    REGISTRATION_TLS_ERROR: 'A secure connection to the registration service could not be established.',
    REGISTRATION_BAD_RESPONSE: 'The registration service returned an unexpected response. Please contact AnchorCast support.',
    REGISTRATION_SERVICE_CONFIG: 'The registration email service needs attention from AnchorCast support. Your email password is not needed.',
    REGISTRATION_KEY_MISMATCH: 'This installer and the registration service need to be updated together. Please contact AnchorCast support.',
    REGISTRATION_RATE_LIMIT: 'Too many registration requests were made. Please wait before trying again.',
    REGISTRATION_DELIVERY_FAILED: 'The registration email could not be accepted for delivery. Please try again later or contact AnchorCast support.',
    REGISTRATION_SAVE_FAILED: 'AnchorCast could not save registration on this computer. Check that your user data folder is writable, then try again.',
    REGISTRATION_STATE_CORRUPT: 'The saved registration file could not be read. Please contact AnchorCast support to repair it.',
  };
  const code = Object.hasOwn(known, error?.code) ? error.code : 'REGISTRATION_UNAVAILABLE';
  return { success: false, code, error: known[code] + ' You can continue using basic features without registering.' };
}

function createRegistrationService(options = {}) {
  const config = normalizeConfig(options.config || readConfig(options.configPath || path.join(__dirname, 'registration-service.json')));
  const send = options.postJson || ((url, payload) => postJson(url, payload, options));
  const now = options.now || Date.now;

  function verifySignedRegistration(token, email, hwId) {
    try {
      if (typeof token !== 'string' || token.length > MAX_TOKEN_LENGTH) return null;
      const parts = token.split('.');
      if (parts.length !== 3 || parts[0] !== 'ac2' || !/^[A-Za-z0-9_-]+$/.test(parts[1]) || !/^[A-Za-z0-9_-]+$/.test(parts[2])) return null;
      const signature = Buffer.from(parts[2], 'base64url');
      if (signature.length !== 64 || signature.toString('base64url') !== parts[2]) return null;
      const body = Buffer.from(parts[1], 'base64url');
      if (body.toString('base64url') !== parts[1]) return null;
      const payload = JSON.parse(body.toString('utf8'));
      if (payload.v !== 2 || payload.scope !== 'anchorcast-registration' || typeof payload.keyId !== 'string') return null;
      const key = config.publicKeys[payload.keyId];
      if (!key || !crypto.verify(null, Buffer.from('ac2.' + parts[1]), key, signature)) return null;
      const normalized = normalizeRegistration(payload);
      if (normalized.email !== String(email).trim().toLowerCase() || normalized.hwId !== hwId) return null;
      if (!Number.isSafeInteger(payload.issuedAt) || payload.issuedAt < 0 || payload.issuedAt > now() + 300000) return null;
      // These device-specific registration certificates are perpetual, matching
      // the existing free registration policy. No network is needed at startup.
      return { ...normalized, keyId: payload.keyId, issuedAt: payload.issuedAt };
    } catch (_) { return null; }
  }

  async function requestRegistrationEmail(input) {
    const data = normalizeRegistration(input);
    const keyIds = Object.keys(config.publicKeys);
    if (!config.endpoint || !keyIds.length) throw problem('REGISTRATION_NOT_CONFIGURED');
    const response = await send(config.endpoint, { ...data, protocolVersion: 2, keyIds, requestId: crypto.randomUUID() });
    if (response.status === 429) throw problem('REGISTRATION_RATE_LIMIT');
    if (response.body?.code === 'REGISTRATION_KEY_MISMATCH') throw problem('REGISTRATION_KEY_MISMATCH');
    if (response.body?.code === 'REGISTRATION_SERVICE_CONFIG') throw problem('REGISTRATION_SERVICE_CONFIG');
    if (response.status < 200 || response.status >= 300 || response.body?.success !== true) throw problem('REGISTRATION_DELIVERY_FAILED');
    if (!Object.hasOwn(config.publicKeys, response.body.keyId)) throw problem('REGISTRATION_KEY_MISMATCH');
    // Do not pass arbitrary server fields or any activation token to a renderer.
    return { success: true };
  }

  return { requestRegistrationEmail, verifySignedRegistration, configured: Boolean(config.endpoint && Object.keys(config.publicKeys).length) };
}

module.exports = { createRegistrationService, registrationFailure, normalizeRegistration, normalizeConfig, postJson, problem };
