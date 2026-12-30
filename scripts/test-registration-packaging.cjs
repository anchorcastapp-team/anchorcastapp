'use strict';

// Fixture paths exercise real glob matching without downloading Electron or
// building an installer. Exclusion-only files lists retain the default **/*;
// positive lists replace it, as documented by electron-builder:
// https://www.electron.build/v26/docs/contents/#the-files-option
const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const root = path.resolve(__dirname, '..');
const read = name => JSON.parse(fs.readFileSync(path.join(root, name), 'utf8'));
const pkg = read('package.json');
const lock = read('package-lock.json');

// minimatch is already an electron-builder dependency. Newer Node versions
// also provide a native matcher, allowing source-only checks before npm ci.
let matchGlob;
try {
  const minimatch = require('minimatch');
  const match = typeof minimatch === 'function' ? minimatch : minimatch.minimatch;
  matchGlob = (file, pattern) => match(file, pattern, { dot: true });
} catch (_) {
  if (typeof path.matchesGlob === 'function') {
    matchGlob = (file, pattern) => path.matchesGlob(file, pattern);
  }
}

const desktopFiles = [
  'src/main.js', 'src/preload.js', 'src/registration-service.js',
  'src/registration-service.json', 'src/renderer/registration.html',
  'src/whisper-setup.js', 'src/renderer/js/ai-detection.js',
  'src/renderer/bible-manager.html', 'src/renderer/settings.html',
  'src/renderer/js/bible-import.js', 'data/kjv.json',
  'src/pdf-renderer/render.mjs', 'assets/pdfjs/build/pdf.mjs',
  'assets/certificates/public-root.pem',
];
const backendFiles = [
  'registration-service/package.json',
  'registration-service/package-lock.json',
  'registration-service/api/register.js',
  'registration-service/lib/registration.js',
  'registration-service/.env',
  'registration-service/.env.production',
  'registration-service/registration-service.env',
  'registration-service/registration-private-key.pem',
  'registration-service/node_modules/nodemailer/lib/nodemailer.js',
  'admin-dashboard/api/admin.js',
  'admin-dashboard/lib/auth.js',
  'admin-dashboard/.env',
  'admin-dashboard/admin-dashboard.env',
];
const configNames = [
  'electron-builder-mac-full.json', 'electron-builder-mac-light.json',
  'electron-builder-mac-update-arm.json', 'electron-builder-mac-update-x64.json',
  'electron-builder-mac-update.json', 'electron-builder-win-full.json',
  'electron-builder-win-light.json', 'electron-builder-win-update.json',
];

function usableMatcher(t) {
  if (matchGlob) return true;
  t.skip('Run npm ci for electron-builder/minimatch, or use Node 22.5+ for native glob matching.');
  return false;
}
function ancestors(file) {
  const parts = file.split('/'), result = [];
  while (parts.length > 1) { parts.pop(); result.push(parts.join('/')); }
  return result;
}
function isIncluded(file, patterns = []) {
  assert(Array.isArray(patterns) && patterns.every(item => typeof item === 'string'), 'This fixture expects string file patterns');
  const positive = patterns.filter(pattern => !pattern.startsWith('!'));
  const negative = patterns.filter(pattern => pattern.startsWith('!')).map(pattern => pattern.slice(1));
  // A directory excluded by the traversal excludes its dotfiles too. This
  // matters when using Node's matcher, whose wildcard default omits dotfiles.
  return (positive.length === 0 || positive.some(pattern => matchGlob(file, pattern))) &&
    !negative.some(pattern => [file, ...ancestors(file)].some(candidate => matchGlob(candidate, pattern)));
}
function resourceWouldInclude(file, entry) {
  if (typeof entry === 'string') {
    return [file, ...ancestors(file)].some(candidate => matchGlob(candidate, entry));
  }
  assert(entry && typeof entry.from === 'string', 'Each copied resource needs a source');
  const from = entry.from.replace(/\\/g, '/').replace(/^\.\//, '').replace(/\/$/, '');
  if (file === from) return true;
  if (from !== '.' && !file.startsWith(from + '/')) return false;
  const relative = from === '.' ? file : file.slice(from.length + 1);
  const filter = entry.filter == null ? [] : Array.isArray(entry.filter) ? entry.filter : [entry.filter];
  return isIncluded(relative, filter);
}

test('generic builder exclusions retain default source inclusion', () => {
  assert(Array.isArray(pkg.build.files) && pkg.build.files.length > 0);
  assert(pkg.build.files.every(pattern => pattern.startsWith('!')));
});

test('generic builds retain desktop, Whisper, PDF and public certificate files while excluding backend fixtures', t => {
  if (!usableMatcher(t)) return;
  for (const file of desktopFiles) assert.equal(isIncluded(file, pkg.build.files), true, file);
  for (const file of backendFiles) assert.equal(isIncluded(file, pkg.build.files), false, file);
});

test('generated private filenames are excluded at root or in copied subdirectories without excluding other certificates', t => {
  if (!usableMatcher(t)) return;
  for (const prefix of ['', 'backup/', 'src/copied-config/']) {
    for (const file of ['registration-service.env', 'registration-private-key.pem', 'admin-dashboard.env', '.env', '.env.production', 'signing.p12', 'signing.pfx', 'signing.key']) {
      assert.equal(isIncluded(prefix + file, pkg.build.files), false, prefix + file);
    }
  }
  assert.equal(isIncluded('assets/certificates/public-root.pem', pkg.build.files), true);
  assert.equal(isIncluded('src/registration-service.json', pkg.build.files), true);
});

for (const name of configNames) test(`${name}: explicit app files and resources exclude the standalone mail service`, t => {
  if (!usableMatcher(t)) return;
  const config = read(name);
  for (const file of desktopFiles) assert.equal(isIncluded(file, config.files), true, `${name}: ${file}`);
  for (const file of backendFiles) assert.equal(isIncluded(file, config.files), false, `${name}: ${file}`);
  for (const file of ['src/.env', 'src/registration-private-key.pem', 'src/admin-dashboard.env', 'assets/signing.p12']) {
    assert.equal(isIncluded(file, config.files), false, `${name}: private fixture ${file}`);
  }
  const entries = [config, config.mac, config.win, config.linux].filter(Boolean)
    .flatMap(section => [...(section.extraFiles || []), ...(section.extraResources || [])]);
  for (const entry of entries) for (const file of backendFiles) {
    assert.equal(resourceWouldInclude(file, entry), false, `${name}: resource would copy ${file}`);
  }
});

test('desktop dependencies and lockfile remain aligned without a desktop Nodemailer dependency', () => {
  assert.equal(pkg.dependencies?.nodemailer, undefined);
  assert.equal(pkg.devDependencies?.nodemailer, undefined);
  assert.equal(pkg.version, lock.version);
  assert.equal(pkg.version, lock.packages[''].version);
  assert.deepEqual(pkg.dependencies, lock.packages[''].dependencies);
  assert.deepEqual(pkg.devDependencies, lock.packages[''].devDependencies);
});
