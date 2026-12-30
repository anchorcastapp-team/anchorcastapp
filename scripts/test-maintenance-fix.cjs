'use strict';
// Focused regression runner. No SMTP mail, remote deployment or ML download.
const path = require('node:path');
const { spawn } = require('node:child_process');
const tests = [
  'test-bible-import.cjs',
  'test-registration-fix.cjs', 'test-registration-client.cjs',
  'test-import-registration-config.cjs', 'test-registration-packaging.cjs',
  'test-transcription-registration.cjs', 'test-network-registration.cjs',
  'test-whisper-setup.cjs', 'test-whisper-integration.cjs', 'test-maintenance-ui-state.cjs',
  'test-pending-reference-lifecycle.cjs', 'test-scripture-detection.cjs',
  'test-detection-history.cjs', 'test-v1.7.2-detection.cjs', 'test-detection-grouping.cjs', 'test-detection-order.cjs',
  'test-presentation-persistence.cjs', 'test-bundled-pdf.cjs',
  'test-pdf-renderer-lifecycle.cjs', 'test-pdf-fix-verifiers.cjs',
];
const child = spawn(process.execPath, ['--test', ...tests.map(file => path.join(__dirname, file))], {
  cwd: path.resolve(__dirname, '..'), shell: false, stdio: 'inherit',
});
child.on('error', error => { console.error('Could not run the maintenance tests:', error.message); process.exitCode = 1; });
child.on('close', code => { process.exitCode = code === 0 ? 0 : 1; });
