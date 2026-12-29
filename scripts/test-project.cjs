'use strict';
// Run all retained Node regression suites, including audio, timers and packaging.
const fs = require('node:fs');
const path = require('node:path');
const { spawn } = require('node:child_process');
const runners = new Set(['test-project.cjs', 'test-maintenance-fix.cjs']);
const tests = fs.readdirSync(__dirname)
  .filter(name => /^test-.+\.cjs$/.test(name) && !runners.has(name))
  .sort().map(name => path.join(__dirname, name));
if (!tests.length) throw new Error('No regression suites were found.');
const child = spawn(process.execPath, ['--test', '--test-concurrency=4', ...tests], {
  cwd: path.resolve(__dirname, '..'), shell: false, stdio: 'inherit',
});
child.on('error', error => {
  console.error('Could not run project tests:', error.message);
  process.exitCode = 1;
});
child.on('close', code => { process.exitCode = code === 0 ? 0 : 1; });
