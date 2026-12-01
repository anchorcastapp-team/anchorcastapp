#!/usr/bin/env node
'use strict';
// Optional migration after copying the clean source into an older checkout.
// Only listed, byte-matching legacy files are archived. Default: preview.
const fs = require('node:fs');
const path = require('node:path');
const crypto = require('node:crypto');
const LIST = 'documentation/maintenance/legacy-files.json';
const protectedRoots = new Set([
  'package.json', 'package-lock.json', 'README.md', 'CHANGELOG.md', 'LICENSE',
  'CONTRIBUTING.md', 'DISCLAIMER.md', 'GITHUB_UPDATE_GUIDE.md',
  'RELEASE_NOTE_v1.9.0.md', 'V1.9.0_RELEASE_UPDATE_README.md',
  'MAINTENANCE_PATCH_MANIFEST.json', 'PRESENTATIONS_PATCH_MANIFEST.json',
  'SOURCE_PROVENANCE.json', 'COMPLETE_PROJECT_TEST_RESULTS.json',
  'preload.js', 'server.js', 'whisper_server.py', 'setup_whisper.bat',
  'setup_whisper.sh', 'install-dependencies.bat', 'installer.nsh',
  'installer-update.nsh', 'start.bat', 'start.sh',
]);
function digest(bytes, text) {
  const value = text ? Buffer.from(bytes.toString('utf8').replace(/\r\n/g, '\n')) : bytes;
  return crypto.createHash('sha256').update(value).digest('hex');
}
function validateList(list) {
  if (list?.schemaVersion !== 1 || list.appVersion !== '1.9.0' || !Array.isArray(list.files)) {
    throw new Error('Invalid legacy cleanup list. Use the list supplied with the clean v1.9.0 source.');
  }
  const seen = new Set();
  for (const entry of list.files) {
    const name = entry?.path;
    if (typeof name !== 'string' || !name || name.includes('\\') || name.includes(':') ||
        path.posix.isAbsolute(name) || name.split('/').some(p => !p || p.startsWith('.') || p === '..') ||
        !(name.split('/').length === 1 || name.startsWith('scripts/')) ||
        protectedRoots.has(name) || name.startsWith('electron-builder-') ||
        name.startsWith('scripts/clean-legacy-files') || name.startsWith('scripts/test-clean-legacy-files') ||
        !/^[a-f0-9]{64}$/.test(entry.sha256 || '') || typeof entry.text !== 'boolean' || seen.has(name)) {
      throw new Error('Invalid or protected legacy cleanup entry. No files were removed.');
    }
    seen.add(name);
  }
}
function inspectFile(root, entry) {
  const pieces = entry.path.split('/');
  let file = root;
  for (let i = 0; i < pieces.length; i++) {
    file = path.join(file, pieces[i]);
    let stat;
    try { stat = fs.lstatSync(file); }
    catch (error) {
      if (error.code === 'ENOENT') return { ...entry, status: 'absent' };
      return { ...entry, status: 'preserved', reason: 'Could not inspect file: ' + error.code };
    }
    if (stat.isSymbolicLink()) return { ...entry, status: 'preserved', reason: 'Symbolic link or linked parent directory' };
    if (i < pieces.length - 1 && !stat.isDirectory()) return { ...entry, status: 'preserved', reason: 'Parent is not a directory' };
    if (i === pieces.length - 1 && !stat.isFile()) return { ...entry, status: 'preserved', reason: 'Not a regular file' };
  }
  try {
    if (digest(fs.readFileSync(file), entry.text) !== entry.sha256) {
      return { ...entry, status: 'preserved', reason: 'Local content differs from the supplied legacy file' };
    }
    return { ...entry, status: 'eligible' };
  } catch (error) {
    return { ...entry, status: 'preserved', reason: 'Could not read file: ' + error.code };
  }
}
function cleanup(projectRoot, { apply = false, list } = {}) {
  const root = fs.realpathSync(projectRoot);
  const pkg = JSON.parse(fs.readFileSync(path.join(root, 'package.json'), 'utf8'));
  if (pkg.name !== 'anchorcast' || pkg.version !== '1.9.0') {
    throw new Error('Copy the clean v1.9.0 source into this AnchorCast checkout before running cleanup.');
  }
  list ||= JSON.parse(fs.readFileSync(path.join(root, LIST), 'utf8'));
  validateList(list);
  const results = list.files.map(entry => inspectFile(root, entry));
  const eligible = results.filter(row => row.status === 'eligible');
  if (!apply || !eligible.length) return { apply, backup: null, results };

  // Back up every eligible file before removing any original. A failed backup
  // stops this operation; permission/space failures never justify deleting it.
  const backup = fs.mkdtempSync(path.join(path.dirname(root), path.basename(root) + '-legacy-backup-'));
  try {
    for (const row of eligible) {
      if (inspectFile(root, row).status !== 'eligible') throw new Error('A legacy file changed during backup. Run the preview again.');
      const source = path.join(root, row.path), destination = path.join(backup, row.path);
      fs.mkdirSync(path.dirname(destination), { recursive: true });
      fs.copyFileSync(source, destination, fs.constants.COPYFILE_EXCL);
      if (digest(fs.readFileSync(destination), row.text) !== row.sha256) {
        throw new Error('Backup verification failed. No original has been removed.');
      }
    }
    const journal = { projectRoot: root, files: eligible.map(row => ({ path: row.path, sha256: row.sha256, text: row.text })) };
    fs.writeFileSync(path.join(backup, 'BACKUP_INDEX.json'), JSON.stringify(journal, null, 2) + '\n', { flag: 'wx' });
    for (const row of eligible) {
      const current = inspectFile(root, row);
      if (current.status !== 'eligible') {
        row.status = 'preserved'; row.reason = 'File changed after backup; original retained';
        continue;
      }
      fs.unlinkSync(path.join(root, row.path));
      row.status = 'archived';
    }
    return { apply, backup, results };
  } catch (error) {
    error.message += '\nBackup folder: ' + backup;
    throw error;
  }
}
if (require.main === module) {
  try {
    const args = process.argv.slice(2);
    if (args.includes('--help')) {
      console.log('Usage: node scripts/clean-legacy-files.cjs [--apply]\nDefault previews exact legacy matches. --apply backs them up outside the project, then removes only those matches. Modified or linked files are preserved.');
    } else {
      if (args.some(arg => arg !== '--apply') || args.length > 1) throw new Error('Usage: node scripts/clean-legacy-files.cjs [--apply]');
      const result = cleanup(path.resolve(__dirname, '..'), { apply: args.includes('--apply') });
      for (const row of result.results.filter(row => row.status !== 'absent')) {
        console.log((row.status === 'eligible' ? 'WOULD ARCHIVE' : row.status.toUpperCase()) + ' ' + row.path + (row.reason ? ' — ' + row.reason : ''));
      }
      const count = status => result.results.filter(row => row.status === status).length;
      console.log(`${count('eligible')} eligible; ${count('archived')} archived; ${count('preserved')} preserved; ${count('absent')} already absent.`);
      if (result.backup) console.log('Backup: ' + result.backup);
      if (!result.apply && count('eligible')) console.log('Preview only. Run with --apply to archive these unchanged legacy files.');
      if (count('preserved')) process.exitCode = 2;
    }
  } catch (error) { console.error('Cleanup stopped: ' + error.message); process.exitCode = 1; }
}
module.exports = { cleanup, digest, validateList };
