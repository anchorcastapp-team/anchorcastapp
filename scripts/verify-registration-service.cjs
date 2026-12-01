'use strict';
const fs = require('node:fs');
const path = require('node:path');
const { spawnSync } = require('node:child_process');
const { normalizeConfig } = require('../src/registration-service');
const defaultRoot = path.resolve(__dirname, '..');

function inspectRegistrationBuild(root = defaultRoot, { syntax = true, sourceOnly = false } = {}) {
  const checks = [];
  const check = (name, ok, detail = '') => checks.push({ name, ok: Boolean(ok), detail });
  // The HTTPS service is maintained in its own repository. Validate only the
  // desktop client and activation code required by this application checkout.
  if (syntax) for (const file of ['src/registration-service.js', 'src/registration-store.js',
    'src/renderer/js/registration-link.js']) {
    const result = spawnSync(process.execPath, ['--check', path.join(root, file)], { encoding: 'utf8' });
    check(file + ' syntax', result.status === 0);
  }
  let main = '', config = '', parsed = {};
  try { main = fs.readFileSync(path.join(root, 'src/main.js'), 'utf8'); } catch (_) {}
  try { config = fs.readFileSync(path.join(root, 'src/registration-service.json'), 'utf8'); parsed = JSON.parse(config); } catch (_) {}
  check('Main process uses HTTPS registration service', main.includes("require('./registration-service').createRegistrationService()") && main.includes('registrationService.requestRegistrationEmail'));
  check('Desktop SMTP sender removed', !main.includes('function sendSmtpEmail(') && !/const\s+SMTP_(USER|PASS)\s*=/.test(main));
  check('Desktop configuration has no private key', config && !config.includes('PRIVATE KEY') && !/RESEND_API_KEY|UPSTASH_REDIS_REST_TOKEN|SMTP_(?:PASS|USER)|ANCHORCAST_REGISTRATION_PRIVATE_KEY/.test(config));
  if (!sourceOnly) {
    const normalized = normalizeConfig(parsed);
    const keys = Object.keys(normalized.publicKeys);
    check('HTTPS endpoint and public verification key configured', normalized.endpoint && keys.length > 0 && keys.length <= 8,
      'Import src/registration-service.json from your working project before building. The template deliberately contains no production keys.');
  }
  return checks;
}

function assertRegistrationBuild(root = defaultRoot) {
  const failures = inspectRegistrationBuild(root, { syntax: false }).filter(check => !check.ok);
  if (failures.length) {
    throw new Error('Registration build check failed: ' + failures.map(check => check.name).join('; ') + '. Import the public configuration with scripts/import-registration-config.cjs --from=/path/to/existing/anchorcastapp, then run node scripts/verify-registration-service.cjs.');
  }
  return true;
}

if (require.main === module) {
  const sourceOnly = process.argv.includes('--source-only');
  const checks = inspectRegistrationBuild(defaultRoot, { sourceOnly });
  for (const check of checks) console.log((check.ok ? 'PASS ' : 'FAIL ') + check.name + (!check.ok && check.detail ? ' — ' + check.detail : ''));
  if (sourceOnly) console.log('SKIP Deployed-service configuration — source-only check; registration email delivery is not verified.');
  console.log('No email was sent. Test one actual registration and activation on the intended installers before release.');
  process.exitCode = checks.some(check => !check.ok) ? 1 : 0;
}

module.exports = { inspectRegistrationBuild, assertRegistrationBuild };
