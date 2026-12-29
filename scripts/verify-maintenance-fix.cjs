'use strict';
const fs = require('node:fs');
const path = require('node:path');
const crypto = require('node:crypto');
const vm = require('node:vm');
const { spawnSync } = require('node:child_process');
const root = path.resolve(__dirname, '..');
let failures = 0, manifest;
function check(name, fn) {
  try { fn(); console.log('PASS ' + name); }
  catch (error) { failures++; console.error('FAIL ' + name + ' — ' + error.message); }
}
console.log('AnchorCast 1.9.0 — registration, Whisper setup and detection maintenance');
check('Application and lockfile version', () => {
  for (const file of ['package.json', 'package-lock.json']) {
    const data = JSON.parse(fs.readFileSync(path.join(root, file)));
    if (data.version !== '1.9.0' || (data.packages?.[''] && data.packages[''].version !== '1.9.0')) throw new Error('This source package targets AnchorCast 1.9.0. Review release version changes explicitly.');
  }
});
check('Maintenance manifest', () => {
  manifest = JSON.parse(fs.readFileSync(path.join(root, 'MAINTENANCE_PATCH_MANIFEST.json'), 'utf8'));
  if (manifest.appVersion !== '1.9.0' || manifest.revision !== 'anchorcastapp-clean-source-v1.9.0-r2' || !manifest.files) throw new Error('Copy the public-project manifest with its matching files.');
});
for (const [name, entry] of Object.entries(manifest?.files || {})) check(name, () => {
  if (path.isAbsolute(name) || name.includes('\\') || name.includes(':') || name.split('/').some(piece => !piece || piece === '.' || piece === '..')) throw new Error('Invalid manifest path.');
  const file = path.join(root, name), bytes = fs.readFileSync(file);
  if (entry.configurable) {
    JSON.parse(bytes.toString('utf8'));
    return; // Endpoint/public keys are deliberately configured after applying.
  }
  const data = entry.text ? Buffer.from(bytes.toString('utf8').replace(/\r\n/g, '\n')) : bytes;
  if (crypto.createHash('sha256').update(data).digest('hex') !== entry.sha256) throw new Error('File differs from the clean source manifest. Review intentional edits and update the corresponding manifest entry.');
  if (/\.(?:js|cjs|mjs)$/.test(name)) {
    const result = spawnSync(process.execPath, ['--check', file], { encoding: 'utf8', timeout: 15000 });
    if (result.error || result.status !== 0) throw new Error(result.error?.message || result.stderr.trim());
  }
  if (name.endsWith('.html')) {
    for (const [index, match] of [...bytes.toString('utf8').matchAll(/<script\b([^>]*)>([\s\S]*?)<\/script>/gi)].entries()) {
      if (/\bsrc\s*=/.test(match[1]) || !match[2].trim()) continue;
      new vm.Script(match[2], { filename: name + ':inline-' + index });
    }
  }
});
check('Both preload copies match', () => {
  if (!fs.readFileSync(path.join(root, 'preload.js')).equals(fs.readFileSync(path.join(root, 'src/preload.js')))) throw new Error('Copy both preload files from the same patch.');
});
check('Bundled PDF renderer remains complete', () => require('./check-pdf-renderer-build.cjs').verifyBundle(root));
const sourceOnly = process.argv.includes('--source-only');
for (const item of require('./verify-registration-service.cjs').inspectRegistrationBuild(root, { syntax: false, sourceOnly })) {
  check(item.name, () => { if (!item.ok) throw new Error(item.detail || 'Registration configuration needs attention.'); });
}
if (sourceOnly) console.log('SKIP Production registration configuration — source-only verification does not establish email delivery.');
console.log(failures ? 'Resolve the listed failures before building.' : 'Source checks passed. Native installer, microphone/model download and live email checks still need to pass on the intended build.');
process.exitCode = failures ? 1 : 0;
