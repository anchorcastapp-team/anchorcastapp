'use strict';

// This command authenticates only. It never calls sendMail, signs a token, or
// consumes registration quotas. A worker process bounds the verify() socket too.
const { spawn } = require('node:child_process');
const { getGmailConfig, transportOptions, smtpErrorCategory } = require('../lib/gmail-smtp');
const CATEGORIES = new Set(['configuration', 'authentication', 'tls', 'connection', 'timeout', 'delivery']);

async function performVerification({ env = process.env, createTransport } = {}) {
  let transport;
  try {
    const config = getGmailConfig(env);
    const factory = createTransport || (options => require('nodemailer').createTransport(options));
    transport = factory(transportOptions(config));
    await transport.verify();
    return { ok: true };
  } catch (error) { return { ok: false, category: smtpErrorCategory(error) }; }
  finally { try { transport?.close(); } catch (_) {} }
}

function verifyWithWorker({ spawnImpl = spawn, timeoutMs = 15000 } = {}) {
  return new Promise(resolve => {
    let child, finished = false, output = '';
    const finish = result => {
      if (finished) return;
      finished = true; clearTimeout(timer);
      try { child?.kill('SIGKILL'); } catch (_) {}
      resolve(result);
    };
    const timer = setTimeout(() => finish({ ok: false, category: 'timeout' }), Math.min(15000, Math.max(1, timeoutMs)));
    try {
      child = spawnImpl(process.execPath, [__filename, '--verify-worker'], {
        env: process.env, stdio: ['ignore', 'pipe', 'ignore'], windowsHide: true, shell: false,
      });
      child.once('error', () => finish({ ok: false, category: 'connection' }));
      child.stdout.on('data', chunk => {
        output += chunk.toString();
        if (output.length > 1024) finish({ ok: false, category: 'connection' });
      });
      child.once('close', code => {
        try {
          const value = JSON.parse(output);
          if (code === 0 && value.ok === true) return finish({ ok: true });
          if (value.ok === false && CATEGORIES.has(value.category)) return finish({ ok: false, category: value.category });
        } catch (_) {}
        finish({ ok: false, category: 'connection' });
      });
    } catch (_) { finish({ ok: false, category: 'connection' }); }
  });
}

if (require.main === module) {
  if (process.argv.includes('--verify-worker')) {
    performVerification().then(result => {
      process.stdout.write(JSON.stringify(result), () => process.exit(result.ok ? 0 : 1));
    });
  } else {
    verifyWithWorker().then(result => {
      if (result.ok) {
        console.log('PASS Gmail SMTP connection, TLS and authentication. No email was sent.');
        console.log('This does not test message acceptance, inbox delivery, the hosted endpoint, or activation.');
      } else {
        const messages = {
          configuration: 'Check SMTP_USER, the 16-character Google App Password in SMTP_PASS, smtp.gmail.com and port 465 or 587. SMTP_FROM must use the authenticated mailbox.',
          authentication: 'Google rejected SMTP authentication. Use a valid App Password for the sender account, confirm 2-Step Verification and check any Google account or Workspace policy block.',
          tls: 'The TLS connection could not be verified. Check server connectivity and trusted certificates; keep certificate verification enabled.',
          connection: 'The host could not connect to Gmail SMTP. Check DNS and outbound access to port 465 or 587.',
          timeout: 'Gmail SMTP verification exceeded the 15-second deadline. Check connectivity and hosting SMTP restrictions.',
          delivery: 'Gmail SMTP verification did not complete. Check the sender account and hosting configuration.',
        };
        console.error('FAIL Gmail SMTP (' + result.category + '). ' + messages[result.category]);
        console.error('No email was sent. Credential values and SMTP responses are not printed.');
        process.exitCode = 1;
      }
    });
  }
}

module.exports = { performVerification, verifyWithWorker };
