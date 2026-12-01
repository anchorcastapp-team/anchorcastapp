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
