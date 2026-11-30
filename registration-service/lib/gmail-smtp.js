'use strict';

const { withDeadline } = require('./deadline');
const MAX_DELIVERY_MS = 15000;

function smtpFailure(code) {
  return Object.assign(new Error(code), { code, status: code === 'REGISTRATION_DELIVERY_FAILED' ? 502 : 503 });
}

// Accept one unquoted mailbox only. Commas, comments, quoted address lists and
// controls must not be reinterpreted by an SMTP address parser.
function isMailbox(value) {
  if (typeof value !== 'string' || value.length > 254 || value !== value.trim()) return false;
  const at = value.indexOf('@');
  if (at < 1 || at > 64 || at !== value.lastIndexOf('@')) return false;
  const local = value.slice(0, at), domain = value.slice(at + 1);
  if (!/^[A-Za-z0-9.!#$%&'*+/=?^_`{|}~-]+$/.test(local) || local.startsWith('.') || local.endsWith('.') || local.includes('..')) return false;
  const labels = domain.split('.');
  return labels.length > 1 && labels.every(label => /^[A-Za-z0-9](?:[A-Za-z0-9-]{0,61}[A-Za-z0-9])?$/.test(label));
}

function getGmailConfig(env) {
  const host = String(env.SMTP_HOST || 'smtp.gmail.com').trim().toLowerCase();
  const portValue = String(env.SMTP_PORT || '465').trim();
  const port = Number(portValue);
  const user = String(env.SMTP_USER || '').trim().toLowerCase();
  // Google's App Password page groups the sixteen characters with spaces.
  const pass = String(env.SMTP_PASS || '').replace(/\s/g, '');
  const rawFrom = String(env.SMTP_FROM || '').trim();
  if (host !== 'smtp.gmail.com' || !/^\d+$/.test(portValue) || ![465, 587].includes(port) ||
      !isMailbox(user) || !/^[A-Za-z0-9]{16}$/.test(pass) || rawFrom.length > 320 || /[\x00-\x1f\x7f]/.test(rawFrom)) {
    throw smtpFailure('REGISTRATION_SERVICE_CONFIG');
  }
  let fromName = 'AnchorCast', fromAddress = user;
  if (rawFrom) {
    const named = /^([^<>]*)<([^<>]+)>$/.exec(rawFrom);
    if (named) {
      fromName = named[1].trim().replace(/^"(.*)"$/, '$1');
      fromAddress = named[2].trim().toLowerCase();
    } else {
      fromName = 'AnchorCast'; fromAddress = rawFrom.toLowerCase();
    }
    if (fromName.length > 128 || !isMailbox(fromAddress) || fromAddress !== user) throw smtpFailure('REGISTRATION_SERVICE_CONFIG');
  }
  return { host, port, user, pass, fromName, fromAddress };
}

function transportOptions(smtp) {
  return {
    host: smtp.host, port: smtp.port, secure: smtp.port === 465,
    requireTLS: true, ignoreTLS: false, opportunisticTLS: false, forceAuth: true,
    auth: { user: smtp.user, pass: smtp.pass },
    tls: { servername: 'smtp.gmail.com', minVersion: 'TLSv1.2', rejectUnauthorized: true },
    pool: false, maxRecipients: 1,
    connectionTimeout: 8000, greetingTimeout: 5000, socketTimeout: 8000,
    dnsTimeout: 5000, socketCloseTimeout: 500,
    logger: false, debug: false, transactionLog: false,
    disableFileAccess: true, disableUrlAccess: true,
  };
}

function smtpErrorCategory(error) {
  const code = String(error?.code || '');
  if (code === 'EAUTH' || [534, 535, 538].includes(error?.responseCode)) return 'authentication';
  if (code === 'ECONFIG' || code === 'REGISTRATION_SERVICE_CONFIG' || code === 'MODULE_NOT_FOUND') return 'configuration';
  if (code === 'ETLS' || /CERT|TLS|SSL/.test(code) || /CERT|TLS|SSL/.test(String(error?.originalCode || ''))) return 'tls';
  if (code === 'EABORT' || code === 'ETIMEDOUT' || code === 'REGISTRATION_UNAVAILABLE') return 'timeout';
  if (['EDNS', 'ECONNECTION', 'ESOCKET', 'ECONNRESET', 'ECONNREFUSED', 'ENOTFOUND', 'EAI_AGAIN', 'ENETUNREACH'].includes(code)) return 'connection';
  return 'delivery';
}

function sanitizedSmtpError(error) {
  const category = smtpErrorCategory(error);
  return smtpFailure(['authentication', 'configuration'].includes(category) ? 'REGISTRATION_SERVICE_CONFIG' :
    ['connection', 'timeout', 'tls'].includes(category) ? 'REGISTRATION_UNAVAILABLE' : 'REGISTRATION_DELIVERY_FAILED');
}

async function deliverGmail(config, message, { signal, requestId, day, createTransport, timeoutMs = MAX_DELIVERY_MS } = {}) {
  const recipient = Array.isArray(message.to) && message.to.length === 1 ? message.to[0] : '';
  if (!isMailbox(recipient)) throw smtpFailure('REGISTRATION_INVALID_INPUT');
  const smtp = config.smtp;
  if (!smtp || !isMailbox(smtp.user)) throw smtpFailure('REGISTRATION_SERVICE_CONFIG');
  const factory = createTransport || (options => require('nodemailer').createTransport(options));
  return withDeadline(async deliverySignal => {
    let transport, closed = false;
    const close = () => {
      if (!closed && transport) { closed = true; try { transport.close(); } catch (_) {} }
    };
    try {
      transport = factory(transportOptions(smtp));
      deliverySignal.addEventListener('abort', close, { once: true });
      const info = await transport.sendMail({
        from: { name: smtp.fromName, address: smtp.user }, to: [{ address: recipient }],
        // Explicit envelope ensures exactly the mailbox checked above is used.
        envelope: { from: smtp.user, to: [recipient] },
        subject: message.subject, text: message.text, html: message.html,
        messageId: `<anchorcast-${requestId}-${day}@${smtp.user.split('@')[1]}>`,
        disableFileAccess: true, disableUrlAccess: true, signal: deliverySignal,
      });
      const accepted = (info?.accepted || []).map(address => typeof address === 'string' ? address.toLowerCase() : address?.address?.toLowerCase());
      if (accepted.length !== 1 || accepted[0] !== recipient.toLowerCase() ||
          (info?.rejected || []).length || (info?.pending || []).length) {
        throw smtpFailure('REGISTRATION_DELIVERY_FAILED');
      }
      // A resolved sendMail means the SMTP transaction's final DATA reply was
      // accepted. It does not promise inbox delivery or wait for a QUIT reply.
      return { accepted: true };
    } catch (error) { throw sanitizedSmtpError(error); }
    finally { deliverySignal.removeEventListener('abort', close); close(); }
  }, { timeoutMs: Math.min(MAX_DELIVERY_MS, Math.max(1, timeoutMs)), signal });
}

module.exports = { MAX_DELIVERY_MS, isMailbox, getGmailConfig, transportOptions, deliverGmail, smtpErrorCategory };
