'use strict';

// Read-only check of this Mac's inputs. It does not download a model, alter
// registration, sign an app, submit notarization or publish a release.
const fs = require('node:fs');
const path = require('node:path');
const { spawnSync } = require('node:child_process');
const root = path.resolve(__dirname, '..');
const args = Object.create(null);
for (const arg of process.argv.slice(2)) {
  const match = /^--(arch|variant)=(.+)$/.exec(arg);
  if (!match || Object.hasOwn(args, match[1])) {
    console.error('Usage: node scripts/verify-mac-build-inputs.cjs --arch=arm64|x64 --variant=full|light');
    process.exit(1);
  }
  args[match[1]] = match[2];
}
const arch = args.arch || process.arch;
const variant = args.variant || 'light';
if (process.platform !== 'darwin' || !['arm64', 'x64'].includes(arch) || !['full', 'light'].includes(variant)) {
  console.error('Run this check on the intended Mac with --arch=arm64|x64 and --variant=full|light.');
  process.exit(1);
}
let failures = 0;
function check(name, fn) {
  try { fn(); console.log('PASS ' + name); }
  catch (error) { failures++; console.error('FAIL ' + name + ' — ' + error.message); }
}
function command(executable, argv, env = process.env) {
  const result = spawnSync(executable, argv, { cwd: root, shell: false, encoding: 'utf8', timeout: 30000, env });
  if (result.error || result.status !== 0) throw new Error('Command did not complete successfully: ' + path.basename(executable) + (result.error?.code ? ' (' + result.error.code + ')' : ''));
  return result.stdout.trim();
}
function file(relative) {
  const absolute = path.join(root, relative);
  if (!fs.existsSync(absolute) || !fs.statSync(absolute).isFile()) throw new Error('Missing ' + relative + '. Restore the matching input from your working Mac project.');
  return absolute;
}
function native(relative) {
  const absolute = file(relative);
  command('/usr/bin/lipo', [absolute, '-verify_arch', arch === 'x64' ? 'x86_64' : arch]);
  return absolute;
}
console.log('AnchorCast ' + require('../package.json').version + ' — Mac ' + arch + ' ' + variant + ' build inputs');
check('Public registration configuration', () => require('./verify-registration-service.cjs').assertRegistrationBuild(root));
check('Bundled PDF resources', () => require('./check-pdf-renderer-build.cjs').verifyBundle(root));
check('Mac application icon', () => file('assets/icon.icns'));
let electron;
check('Installed Electron target', () => {
  electron = require('electron');
  const actual = command(electron, ['-p', 'process.platform + "/" + process.arch'], { ...process.env, ELECTRON_RUN_AS_NODE: '1' });
  if (actual !== 'darwin/' + arch) throw new Error('Installed Electron reports ' + actual + '; install dependencies for darwin/' + arch + '.');
});
check('NDI addon architecture', () => native('ndi-addon/build/Release/ndi_sender.node'));
check('NDI runtime architecture', () => native('ndi-addon/build/Release/libndi.dylib'));
check('NDI loads in Electron', () => {
  if (!electron) throw new Error('Install Electron first.');
  command(electron, ['-e', 'require(process.argv[1])', file('ndi-addon/build/Release/ndi_sender.node')], { ...process.env, ELECTRON_RUN_AS_NODE: '1' });
});
check('Bundled Python and Whisper packages', () => {
  const candidate = ['python/bin/python3', 'python/bin/python3.12'].find(name => fs.existsSync(path.join(root, name)));
  if (!candidate) throw new Error('Missing python/bin/python3. Both existing Full and Light configurations bundle Python. Restore your Mac runtime.');
  const executable = native(candidate);
  const actual = command(executable, ['-I', '-B', '-c', 'import json,platform,sys,faster_whisper,ctranslate2; print(json.dumps({"arch":platform.machine(),"version":list(sys.version_info[:2])}))']);
  let info;
  try { info = JSON.parse(actual); } catch (_) { throw new Error('Python did not report a valid architecture/version.'); }
  if (info.arch !== (arch === 'x64' ? 'x86_64' : 'arm64') || info.version[0] !== 3 || info.version[1] < 9) throw new Error('Bundled Python must run as ' + arch + ' with Python 3.9 or newer and the Whisper packages.');
});
check('FFmpeg executable', () => native('node_modules/ffmpeg-static/ffmpeg'));
if (variant === 'full') check('Bundled small.en model', () => {
  const model = { id: 'small.en', folder: 'models--Systran--faster-whisper-small.en' };
  if (!require('../src/whisper-setup').isModelInstalled(path.join(root, 'models'), model)) {
    throw new Error('Full requires a complete small.en Hugging Face cache under models/. Use Light if the model should download in the app.');
  }
});
console.log(failures ? 'Resolve the missing or incompatible build inputs before building.' : 'Build inputs passed. The produced installer still needs installed-app, signing and notarization verification.');
process.exitCode = failures ? 1 : 0;
