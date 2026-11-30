'use strict';

// Standalone Node service. It does not import desktop code or contain secrets.
const crypto = require('node:crypto');
const net = require('node:net');
const { withDeadline, unavailable } = require('./deadline');
const { getGmailConfig, isMailbox, deliverGmail } = require('./gmail-smtp');

const HWID = /^GP-(?:[A-F0-9]{4}-){3}[A-F0-9]{4}$/;
const UUID = /^[a-f0-9]{8}-[a-f0-9]{4}-4[a-f0-9]{3}-[89ab][a-f0-9]{3}-[a-f0-9]{12}$/i;
const LIMIT_SCRIPT = `
local wait = 0
for i, key in ipairs(KEYS) do
  if tonumber(redis.call('GET', key) or '0') >= tonumber(ARGV[i * 2 - 1]) then
    wait = math.max(wait, redis.call('TTL', key), 1)
  end
end
if wait > 0 then return {0, wait} end
for i, key in ipairs(KEYS) do
  local count = redis.call('INCR', key)
  if count == 1 then redis.call('EXPIRE', key, tonumber(ARGV[i * 2])) end
end
return {1, 0}
`;

function serviceError(code, status = 503) { return Object.assign(new Error(code), { code, status }); }
function httpsUrl(value) {
  const url = new URL(value);
  if (url.protocol !== 'https:' || url.username || url.password || url.search || url.hash) throw new Error('HTTPS URL required');
  return url;
}
function keyIdFor(publicKey) {
  return crypto.createHash('sha256').update(publicKey.export({ type: 'spki', format: 'der' })).digest('hex').slice(0, 24);
}
function getConfig(env) {
  try {
    const privateKey = crypto.createPrivateKey(Buffer.from(env.ANCHORCAST_REGISTRATION_PRIVATE_KEY || '', 'base64').toString('utf8'));
    if (privateKey.asymmetricKeyType !== 'ed25519') throw new Error('Ed25519 required');
    const publicKey = crypto.createPublicKey(privateKey);
    const activationUrl = httpsUrl(env.ANCHORCAST_ACTIVATION_URL || '');
    const rateUrl = httpsUrl(env.UPSTASH_REDIS_REST_URL || '');
    const rateToken = env.UPSTASH_REDIS_REST_TOKEN || '';
    // Fresh configurations use Gmail. Preserve an existing Resend-only service
    // until its owner explicitly chooses a provider or supplies SMTP credentials.
    const provider = String(env.ANCHORCAST_REGISTRATION_MAIL_PROVIDER ||
      (env.RESEND_API_KEY && !env.SMTP_USER ? 'resend' : 'gmail')).trim().toLowerCase();
    if (!['gmail', 'resend'].includes(provider) || !rateToken) throw new Error('Missing configuration');
    let apiKey, from, smtp;
    if (provider === 'gmail') {
      smtp = getGmailConfig(env);
      from = `${smtp.fromName} <${smtp.user}>`;
    } else {
      apiKey = env.RESEND_API_KEY || '';
      from = env.ANCHORCAST_REGISTRATION_FROM || '';
      if (!apiKey || !from || from.length > 320 || /[\r\n]/.test(from) || !from.includes('@')) throw new Error('Missing configuration');
    }
    const maxDaily = Number(env.ANCHORCAST_REGISTRATION_MAX_DAILY || 200);
    if (!Number.isSafeInteger(maxDaily) || maxDaily < 1 || maxDaily > 10000) throw new Error('Invalid daily limit');
    return { privateKey, publicKey, keyId: keyIdFor(publicKey), activationUrl, rateUrl, rateToken, provider, apiKey, smtp, from, maxDaily };
  } catch (_) { throw serviceError('REGISTRATION_SERVICE_CONFIG'); }
}

function validateRequest(body) {
  if (!body || typeof body !== 'object' || Array.isArray(body) || body.protocolVersion !== 2) throw serviceError('REGISTRATION_INVALID_INPUT', 400);
  for (const field of ['fullName', 'email', 'hwId', 'requestId']) if (typeof body[field] !== 'string') throw serviceError('REGISTRATION_INVALID_INPUT', 400);
  if (body.churchName != null && typeof body.churchName !== 'string') throw serviceError('REGISTRATION_INVALID_INPUT', 400);
  const data = { fullName: body.fullName.trim(), email: body.email.trim().toLowerCase(),
    churchName: (body.churchName || '').trim(), hwId: body.hwId.trim(), requestId: body.requestId };
  if (!data.fullName || data.fullName.length > 160 || data.churchName.length > 240 ||
      !isMailbox(data.email) || !HWID.test(data.hwId) || !UUID.test(data.requestId) ||
      /[\x00-\x1f\x7f]/.test(data.fullName + data.churchName) || !Array.isArray(body.keyIds) ||
      !body.keyIds.length || body.keyIds.length > 8 || body.keyIds.some(id => typeof id !== 'string' || !/^[A-Za-z0-9_-]{1,64}$/.test(id))) {
    throw serviceError('REGISTRATION_INVALID_INPUT', 400);
  }
  return { ...data, keyIds: body.keyIds };
}

async function jsonFetch(url, options, fetchImpl = globalThis.fetch, signal) {
  let response;
  try {
    const boundedSignal = signal ? AbortSignal.any([signal, AbortSignal.timeout(10000)]) : AbortSignal.timeout(10000);
    response = await fetchImpl(url, { ...options, redirect: 'error', signal: boundedSignal });
    if (Number(response.headers?.get?.('content-length') || 0) > 65536) throw new Error('Response too large');
    const text = await response.text();
    if (Buffer.byteLength(text) > 65536) throw new Error('Response too large');
    return { status: response.status, ok: response.ok, body: JSON.parse(text) };
  } catch (_) { throw serviceError('REGISTRATION_UNAVAILABLE'); }
}

function clientIp(req, env) {
  // Vercel replaces this header at its ingress. Outside Vercel, do not trust a
  // caller-supplied proxy header; use the actual socket peer address instead.
  const value = env.VERCEL === '1' ? req.headers?.['x-forwarded-for'] : req.socket?.remoteAddress;
  const address = typeof value === 'string' ? value.split(',')[0].trim() : '';
  return net.isIP(address) ? address : 'unknown';
}

async function consumeLimit(config, data, ip, fetchImpl, signal) {
  const hash = value => crypto.createHash('sha256').update(value).digest('hex');
  const prefix = '{anchorcast-registration}:';
  const keys = [prefix + 'email:' + hash(data.email), prefix + 'device:' + hash(data.hwId),
    prefix + 'ip:' + hash(ip), prefix + 'daily'];
  const response = await jsonFetch(config.rateUrl, {
    method: 'POST', headers: { Authorization: 'Bearer ' + config.rateToken, 'Content-Type': 'application/json' },
    body: JSON.stringify(['EVAL', LIMIT_SCRIPT, keys.length, ...keys, 3, 3600, 5, 3600, 20, 3600, config.maxDaily, 86400]),
  }, fetchImpl, signal);
  const result = response.body?.result;
  if (!response.ok || !Array.isArray(result) || result.length !== 2 || ![0, 1].includes(result[0])) throw serviceError('REGISTRATION_SERVICE_CONFIG');
  if (!result[0]) {
    const error = serviceError('REGISTRATION_RATE_LIMIT', 429);
    error.retryAfter = Math.min(86400, Math.max(1, Number(result[1]) || 3600));
    throw error;
  }
}

function makeToken(config, data, now) {
  // A daily timestamp keeps retry payloads identical for the same request ID.
  // A certificate is perpetual; the desktop still requires this email/device.
  const issuedAt = Math.floor(now / 86400000) * 86400000;
  const payload = { v: 2, scope: 'anchorcast-registration', keyId: config.keyId,
    email: data.email, hwId: data.hwId, fullName: data.fullName, churchName: data.churchName, issuedAt };
  const message = 'ac2.' + Buffer.from(JSON.stringify(payload)).toString('base64url');
  return message + '.' + crypto.sign(null, Buffer.from(message), config.privateKey).toString('base64url');
}

function emailMessage(config, data, token) {
  const url = new URL(config.activationUrl);
  // Fragment values are not sent to the web host or in a Referer header.
  url.hash = new URLSearchParams({ token, name: data.fullName, email: data.email,
    church: data.churchName, hwId: data.hwId }).toString();
  const link = url.toString();
  const escape = value => String(value).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
  return {
    from: config.from, to: [data.email], subject: 'Complete your AnchorCast registration',
    text: `Hi ${data.fullName},\n\nUse this link on the computer where you requested registration:\n${link}\n\nHardware ID: ${data.hwId}\n\nIf you did not request this, you can ignore this email.\nAnchorCast registration is free.`,
    html: `<h2>Register AnchorCast</h2><p>Hi ${escape(data.fullName)},</p><p>Open this link on the computer where you requested registration.</p><p><a href="${escape(link)}">Complete Registration</a></p><p>Hardware ID: ${escape(data.hwId)}</p><p>If you did not request this, you can ignore this email. AnchorCast registration is free.</p>`,
  };
}

async function readBody(req, signal) {
  if (signal?.aborted) throw unavailable();
  const limit = 8192;
  if (Number(req.headers?.['content-length'] || 0) > limit) throw serviceError('REGISTRATION_INVALID_INPUT', 413);
  if (req.body !== undefined) {
    try {
      const raw = typeof req.body === 'string' || Buffer.isBuffer(req.body) ? req.body.toString() : JSON.stringify(req.body);
      if (Buffer.byteLength(raw) > limit) throw new Error('Too large');
      return JSON.parse(raw);
    } catch (_) { throw serviceError('REGISTRATION_INVALID_INPUT', 400); }
  }
  return new Promise((resolve, reject) => {
    let size = 0, settled = false;
    const chunks = [];
    const finish = (error, value) => {
      if (settled) return;
      settled = true; clearTimeout(timer);
      req.removeListener('data', onData); req.removeListener('end', onEnd);
      req.removeListener('error', onError); req.removeListener('aborted', onError);
      signal?.removeEventListener('abort', onCancel);
      error ? reject(error) : resolve(value);
    };
    const onData = chunk => {
      size += chunk.length;
      if (size > limit) return finish(serviceError('REGISTRATION_INVALID_INPUT', 413));
      chunks.push(Buffer.from(chunk));
    };
    const onEnd = () => {
      try { finish(null, JSON.parse(Buffer.concat(chunks).toString('utf8'))); }
      catch (_) { finish(serviceError('REGISTRATION_INVALID_INPUT', 400)); }
    };
    const onError = () => finish(serviceError('REGISTRATION_INVALID_INPUT', 400));
    const onCancel = () => finish(unavailable());
    const timer = setTimeout(() => finish(serviceError('REGISTRATION_INVALID_INPUT', 408)), 10000);
    req.on('data', onData); req.on('end', onEnd);
    req.on('error', onError); req.on('aborted', onError);
    signal?.addEventListener('abort', onCancel, { once: true });
  });
}

function createHandler({ env = process.env, fetchImpl = globalThis.fetch, now = Date.now, rateLimiter = consumeLimit,
  createSmtpTransport, requestTimeoutMs = 25000, smtpTimeoutMs = 15000 } = {}) {
  return async function registrationHandler(req, res) {
    res.setHeader('Content-Type', 'application/json; charset=utf-8');
    res.setHeader('Cache-Control', 'no-store');
    res.setHeader('X-Content-Type-Options', 'nosniff');
    const send = (status, body) => { res.statusCode = status; res.end(JSON.stringify(body)); };
    try {
      if (!['GET', 'POST'].includes(req.method)) {
        res.setHeader('Allow', 'GET, POST'); return send(405, { success: false, code: 'METHOD_NOT_ALLOWED' });
      }
      const config = getConfig(env);
      if (req.method === 'GET') return send(200, { configured: true, protocolVersion: 2, keyId: config.keyId });
      if (!/^application\/json(?:\s*;|$)/i.test(req.headers?.['content-type'] || '')) throw serviceError('REGISTRATION_INVALID_INPUT', 415);
      await withDeadline(async signal => {
        const data = validateRequest(await readBody(req, signal));
        if (!data.keyIds.includes(config.keyId)) throw serviceError('REGISTRATION_KEY_MISMATCH', 409);
        await rateLimiter(config, data, clientIp(req, env), fetchImpl, signal);
        if (signal.aborted) throw unavailable();
        const time = now();
        const token = makeToken(config, data, time);
        const message = emailMessage(config, data, token);
        if (config.provider === 'gmail') {
          await deliverGmail(config, message, { signal, requestId: data.requestId, day: Math.floor(time / 86400000),
            createTransport: createSmtpTransport, timeoutMs: smtpTimeoutMs });
        } else {
          const response = await jsonFetch('https://api.resend.com/emails', {
            method: 'POST', headers: { Authorization: 'Bearer ' + config.apiKey, 'Content-Type': 'application/json',
              'Idempotency-Key': `anchorcast-registration/${data.requestId}/${Math.floor(time / 86400000)}` },
            body: JSON.stringify(message),
          }, fetchImpl, signal);
          if ([401, 403, 422].includes(response.status)) throw serviceError('REGISTRATION_SERVICE_CONFIG');
          if (response.status === 429) throw serviceError('REGISTRATION_RATE_LIMIT', 429);
          if (!response.ok || typeof response.body?.id !== 'string' || !response.body.id) throw serviceError('REGISTRATION_DELIVERY_FAILED', 502);
        }
      }, { timeoutMs: Math.min(25000, Math.max(1, requestTimeoutMs)) });
      // The certificate is only delivered to the supplied email address.
      // Never include it, the link, provider response, or a secret in this reply.
      return send(202, { success: true, keyId: config.keyId });
    } catch (error) {
      const allowed = new Set(['REGISTRATION_INVALID_INPUT', 'REGISTRATION_KEY_MISMATCH', 'REGISTRATION_SERVICE_CONFIG',
        'REGISTRATION_RATE_LIMIT', 'REGISTRATION_UNAVAILABLE', 'REGISTRATION_DELIVERY_FAILED']);
      const code = allowed.has(error.code) ? error.code : 'REGISTRATION_UNAVAILABLE';
      if (code === 'REGISTRATION_RATE_LIMIT') res.setHeader('Retry-After', String(error.retryAfter || 60));
      return send(error.status || 503, { success: false, code });
    }
  };
}

module.exports = { createHandler, getConfig, keyIdFor, makeToken, emailMessage, validateRequest, consumeLimit, clientIp, LIMIT_SCRIPT };
