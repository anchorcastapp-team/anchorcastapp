'use strict';

const fs = require('node:fs');
const path = require('node:path');
const crypto = require('node:crypto');

function isWithin(child, parent) {
  const rel = path.relative(parent, child);
  return rel === '' || (!rel.startsWith('..' + path.sep) && rel !== '..' && !path.isAbsolute(rel));
}
function realDestination(destination) {
  let current = path.resolve(destination);
  const tail = [];
  while (!fs.existsSync(current)) { tail.unshift(path.basename(current)); current = path.dirname(current); }
  return path.join(fs.realpathSync(current), ...tail);
}
function configure({ root, privateDir, endpoint, activationUrl, mailProvider = 'gmail', reuseExisting = false }) {
  if (!privateDir || !endpoint) throw new Error('Use --private-dir with a directory outside the project and --endpoint with your HTTPS /api/register URL.');
  if (!['gmail', 'resend'].includes(mailProvider)) throw new Error('Use --mail-provider=gmail or --mail-provider=resend.');
  const url = new URL(endpoint);
  if (url.protocol !== 'https:' || url.username || url.password || url.search || url.hash || !url.pathname.endsWith('/api/register')) throw new Error('Endpoint must be an HTTPS URL ending in /api/register.');
  const activation = new URL(activationUrl || new URL('../activate.html', url));
  if (activation.protocol !== 'https:' || activation.username || activation.password || activation.search || activation.hash) throw new Error('Activation page must be an HTTPS URL without parameters.');
  const privateRoot = realDestination(privateDir);
  if (isWithin(privateRoot, fs.realpathSync(root))) throw new Error('Private keys must be stored outside the AnchorCast project.');
  const configFile = path.join(root, 'src', 'registration-service.json');
  const existing = JSON.parse(fs.readFileSync(configFile, 'utf8'));
  if (Object.keys(existing.publicKeys || {}).length && !reuseExisting) throw new Error('Registration keys already exist in this project. Keep them for existing users; do not regenerate on each build.');
  const keyFile = path.join(privateRoot, 'registration-private-key.pem');
  const envFile = path.join(privateRoot, 'registration-service.env');
  if (!reuseExisting && (fs.existsSync(keyFile) || fs.existsSync(envFile))) throw new Error('The destination already contains registration secrets. Use --reuse-existing to restore the public configuration from that key.');
  if (reuseExisting && !fs.existsSync(keyFile)) throw new Error('No existing private key was found. Check --private-dir; no replacement key was generated.');
  const privateKey = reuseExisting ? crypto.createPrivateKey(fs.readFileSync(keyFile)) : crypto.generateKeyPairSync('ed25519').privateKey;
  if (privateKey.asymmetricKeyType !== 'ed25519') throw new Error('The existing key must be Ed25519.');
  const publicKey = crypto.createPublicKey(privateKey);
  const keyId = crypto.createHash('sha256').update(publicKey.export({ type: 'spki', format: 'der' })).digest('hex').slice(0, 24);
  const privatePem = privateKey.export({ type: 'pkcs8', format: 'pem' });
  const publicPem = publicKey.export({ type: 'spki', format: 'pem' });
  fs.mkdirSync(privateRoot, { recursive: true, mode: 0o700 });
  if (!reuseExisting) fs.writeFileSync(keyFile, privatePem, { flag: 'wx', mode: 0o600 });
  if (!fs.existsSync(envFile)) fs.writeFileSync(envFile, [
    '# Server environment only. Never add this file to the app, repository, or installer.',
    'ANCHORCAST_REGISTRATION_PRIVATE_KEY=' + Buffer.from(privatePem).toString('base64'),
    'ANCHORCAST_ACTIVATION_URL=' + activation.href,
    'ANCHORCAST_REGISTRATION_MAIL_PROVIDER=' + mailProvider,
    ...(mailProvider === 'gmail' ? [
      'SMTP_HOST=smtp.gmail.com', 'SMTP_PORT=465', 'SMTP_USER=',
      '# Use a Google App Password generated with 2-Step Verification enabled.',
      'SMTP_PASS=', '# Optional: leave blank to use AnchorCast <SMTP_USER>.', 'SMTP_FROM=',
    ] : [
      'ANCHORCAST_REGISTRATION_FROM=AnchorCast <registration@anchorcastapp.com>', 'RESEND_API_KEY=',
    ]),
    'UPSTASH_REDIS_REST_URL=', 'UPSTASH_REDIS_REST_TOKEN=',
    'ANCHORCAST_REGISTRATION_MAX_DAILY=200', '',
  ].join('\n'), { flag: 'wx', mode: 0o600 });
  const tmp = configFile + '.' + crypto.randomBytes(8).toString('hex') + '.tmp';
  try {
    fs.writeFileSync(tmp, JSON.stringify({ endpoint: url.href, publicKeys: { ...(existing.publicKeys || {}), [keyId]: publicPem } }, null, 2) + '\n', { flag: 'wx' });
    fs.renameSync(tmp, configFile);
  } finally { try { fs.unlinkSync(tmp); } catch (_) {} }
  return { configFile, keyFile, envFile, keyId };
}

if (require.main === module) {
  try {
    const args = Object.fromEntries(process.argv.slice(2).map(arg => {
      if (arg === '--reuse-existing') return ['reuse-existing', true];
      const i = arg.indexOf('=');
      if (!arg.startsWith('--') || i < 3) throw new Error('Use --name=value arguments.');
      return [arg.slice(2, i), arg.slice(i + 1)];
    }));
    const result = configure({ root: path.resolve(__dirname, '..'), privateDir: args['private-dir'], endpoint: args.endpoint, activationUrl: args['activation-url'], mailProvider: args['mail-provider'] || 'gmail', reuseExisting: args['reuse-existing'] === true });
    console.log('Configured registration signing keys. Secret values were not printed.');
    console.log('Desktop public configuration:', result.configFile);
    console.log('Private server key:', result.keyFile);
    console.log('Private server environment:', result.envFile);
    console.log('Public key ID:', result.keyId);
    console.log('Keep the private files outside all source archives and installers. Configure the service, then run scripts/verify-registration-service.cjs.');
  } catch (error) { console.error('FAIL:', error.message); console.error('If key creation succeeded before a later write failed, rerun with the same arguments and --reuse-existing. Existing private keys are never overwritten.'); process.exitCode = 1; }
}
module.exports = { configure };
