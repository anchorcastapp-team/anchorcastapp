'use strict';

// Exercise the locked builder's real target selection without compiling an app.
// A target.arch array can add a second architecture despite an npm --arm64 flag.
const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const { normalizeOptions } = require('electron-builder/out/builder');
const { computeArchToTargetNamesMap } = require('app-builder-lib/out/targets/targetFactory');
const { Platform } = require('app-builder-lib/out/core');
const { Arch } = require('builder-util');

const root = path.resolve(__dirname, '..');
const scripts = JSON.parse(fs.readFileSync(path.join(root, 'package.json'), 'utf8')).scripts;

function effectiveTargets(scriptName) {
  const command = scripts[scriptName];
  assert.equal(typeof command, 'string', 'Missing npm script: ' + scriptName);
  const configMatch = command.match(/--config\s+(\S+)/);
  assert(configMatch, 'Build script must name its configuration');
  const config = JSON.parse(fs.readFileSync(path.join(root, configMatch[1]), 'utf8'));
  // These npm commands run on macOS. Selecting mac explicitly makes that same
  // target resolution testable on Linux/Windows without changing process.platform.
  const cli = { mac: [] };
  for (const arch of ['arm64', 'x64', 'universal']) {
    if (new RegExp('(?:^|\\s)--' + arch + '(?:\\s|$)').test(command)) cli[arch] = true;
  }
  const raw = normalizeOptions(cli).targets.get(Platform.MAC);
  const selected = computeArchToTargetNamesMap(raw, {
    platformSpecificBuildOptions: config.mac,
    defaultTarget: ['zip', 'dmg'],
  }, Platform.MAC);
  return new Map([...selected].map(([arch, targets]) => [Arch[arch], targets]));
}

for (const [edition, formats] of [['full', ['dmg', 'zip']], ['light', ['dmg']]]) {
  for (const [suffix, architecture] of [['arm', 'arm64'], ['x64', 'x64']]) {
    test(`macOS ${edition} ${architecture} npm command selects only the requested architecture`, () => {
      const selected = effectiveTargets(`build:mac:${edition}:${suffix}`);
      assert.deepEqual([...selected.keys()], [architecture]);
      assert.deepEqual([...selected.get(architecture)].sort(), formats);
    });
  }
}

for (const [suffix, architecture] of [['arm', 'arm64'], ['x64', 'x64']]) {
  test(`macOS ${architecture} update configuration remains architecture-specific`, () => {
    const selected = effectiveTargets(`build:mac:update:${suffix}`);
    assert.deepEqual([...selected.keys()], [architecture]);
    assert.deepEqual(selected.get(architecture), ['dmg']);
  });
}

// Use the locked builder to check the filenames the installed updater requests.
// Synthetic file metadata keeps this test offline and independent of the host OS.
const { createUpdateInfoTasks } = require('app-builder-lib/out/publish/updateInfoBuilder');
for (const [suffix, targetArch] of [['arm', 'arm64'], ['x64', 'x64'], ['win', 'x64']]) {
  const windows = suffix === 'win';
  test((windows ? 'Windows' : 'macOS ' + targetArch) + ' update metadata names match the installed client', async () => {
    const configName = windows ? 'electron-builder-win-update.json' : 'electron-builder-mac-update-' + suffix + '.json';
    const config = JSON.parse(fs.readFileSync(path.join(root, configName)));
    const version = require('../package.json').version;
    const platform = windows ? Platform.WINDOWS : Platform.MAC;
    const spec = windows ? config.win : config.mac;
    const file = spec.artifactName.replace('${version}', version).replace('${ext}', windows ? 'exe' : 'dmg');
    const expected = windows ? 'latest.yml' : 'latest-' + targetArch + '-mac.yml';
    assert.equal(file, 'AnchorCastUpdate_v' + version + (windows ? '.exe' : '_' + targetArch + '.dmg'));
    if (!windows) {
      const client = fs.readFileSync(path.join(root, 'src/main.js'), 'utf8');
      assert.ok(client.includes("'" + expected.slice(0, -4) + "'"));
    }
    const packager = {
      platform, config, platformSpecificBuildOptions: spec,
      appInfo: { version }, getResource: async () => null,
    };
    const tasks = await createUpdateInfoTasks({
      packager, arch: Arch[targetArch], file, target: { outDir: 'dist' }, updateInfo: { sha512: 'fixture' },
    }, config.publish);
    assert.deepEqual(tasks.map(t => path.basename(t.file)), [expected]);
    assert.equal(tasks[0].info.version, version);
    assert.equal(tasks[0].info.path, file);
  });
}
