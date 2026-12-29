'use strict';

// The desktop application calls Python directly on every platform. In
// particular, a missing macOS runtime must never fall through to cmd.exe.
const fs = require('node:fs');
const path = require('node:path');
const os = require('node:os');
const { spawn } = require('node:child_process');

const PROBE_MARKER = 'ANCHORCAST_PYTHON:';
const READY_MARKER = 'ANCHORCAST_MODEL_READY';
const MIN_PYTHON_MINOR = 9;
const PROBE_CODE = `
import sys, json, platform, importlib.util
result = {'executable': sys.executable, 'version': list(sys.version_info[:3]), 'arch': platform.machine(), 'hasWhisper': False, 'hasPip': importlib.util.find_spec('pip') is not None, 'hasVenv': importlib.util.find_spec('venv') is not None, 'hasEnsurepip': importlib.util.find_spec('ensurepip') is not None}
if sys.version_info.major == 3 and sys.version_info.minor >= 9:
    try:
        from faster_whisper import WhisperModel
        import numpy, ctranslate2
        supported = ctranslate2.get_supported_compute_types('cpu')
        result['computeType'] = 'int8' if 'int8' in supported else 'float32'
        result['hasWhisper'] = True
    except Exception as error:
        result['packageError'] = type(error).__name__ + ': ' + str(error)
print('${PROBE_MARKER}' + json.dumps(result), flush=True)
`.trim();

const MODEL_CODE = `
import sys, os
from faster_whisper import WhisperModel
import ctranslate2
model_id, destination, local_only = sys.argv[1:4]
os.makedirs(destination, exist_ok=True)
supported = ctranslate2.get_supported_compute_types('cpu')
compute = 'int8' if 'int8' in supported else 'float32'
print(('Checking ' if local_only == '1' else 'Downloading ') + model_id + '...', flush=True)
model = WhisperModel(model_id, device='cpu', compute_type=compute, download_root=destination, local_files_only=(local_only == '1'))
print('${READY_MARKER}', flush=True)
`.trim();

function normalizeArch(value) {
  const arch = String(value || '').toLowerCase();
  if (['arm64', 'aarch64'].includes(arch)) return 'arm64';
  if (['x64', 'x86_64', 'amd64'].includes(arch)) return 'x64';
  if (['ia32', 'i386', 'i686', 'x86'].includes(arch)) return 'ia32';
  return arch;
}

function runtimeEnvironment(env = process.env) {
  const result = { ...env };
  // Avoid accidentally importing a user's unrelated Python environment, and
  // never write .pyc files into a signed application bundle.
  delete result.PYTHONHOME;
  delete result.PYTHONPATH;
  delete result.VIRTUAL_ENV;
  return {
    ...result, PYTHONNOUSERSITE: '1', PYTHONDONTWRITEBYTECODE: '1',
    PYTHONUNBUFFERED: '1', HF_HUB_DISABLE_SYMLINKS_WARNING: '1',
    TOKENIZERS_PARALLELISM: 'false',
  };
}

function setupGuidance(platform = process.platform, arch = process.arch) {
  if (platform === 'darwin') {
    return `Install Python 3.12 from python.org/downloads/macos/ (the universal2 installer supports Apple silicon and Intel), then click Retry setup. ` +
      `For ${normalizeArch(arch) === 'arm64' ? 'M1/M2/M3/M4 or later Apple silicon' : 'an Intel or Rosetta'} AnchorCast, use a ${normalizeArch(arch) === 'arm64' ? 'native arm64 or universal2' : 'compatible x86_64 or universal2'} Python. ` +
      'AnchorCast will put Whisper packages and models in your user account. No Terminal command or Windows program is needed.';
  }
  if (platform === 'win32') {
    return 'Install 64-bit Python 3.12 from python.org/downloads/windows/ with the Python launcher enabled, then click Retry setup. AnchorCast installs Whisper packages and models in your user account. If the engine reports a missing DLL, install the Microsoft Visual C++ x64 Redistributable and retry.';
  }
  return 'Install Python 3.12 with its venv and pip support using your system package manager, then click Retry setup. AnchorCast installs Whisper packages and models in your user account.';
}

function buildPythonCandidates(options = {}) {
  const platform = options.platform || process.platform;
  const p = platform === 'win32' ? path.win32 : path.posix;
  const env = options.env || process.env;
  const candidates = [];
  const add = (command, args = [], source = 'system') => {
    if (command && !candidates.some(c => c.command === command && JSON.stringify(c.args) === JSON.stringify(args))) {
      candidates.push({ command, args, source });
    }
  };
  if (options.cachedPython) add(options.cachedPython, [], 'cached');
  for (const managed of options.managedPythons || []) add(managed, [], 'managed');
  for (const root of [options.resourcesPath, options.appPath, options.projectRoot]) {
    if (!root) continue;
    if (platform === 'win32') add(p.join(root, 'python', 'python.exe'), [], 'bundled');
    else {
      for (const name of ['python3', 'python3.12', 'python3.11', 'python3.13']) add(p.join(root, 'python', 'bin', name), [], 'bundled');
      add(p.join(root, 'python', 'python3'), [], 'bundled');
    }
  }
  if (platform === 'darwin') {
    for (const v of ['3.12', '3.11', '3.13', '3.10', '3.9']) {
      add(`/Library/Frameworks/Python.framework/Versions/${v}/bin/python${v}`);
      add(`/opt/homebrew/opt/python@${v}/bin/python${v}`);
      add(`/usr/local/opt/python@${v}/bin/python${v}`);
    }
    add('/opt/homebrew/bin/python3');
    add('/usr/local/bin/python3');
  }
  if (platform === 'win32') {
    for (const v of ['312', '311', '313', '310', '39']) {
      if (env.LOCALAPPDATA) add(p.join(env.LOCALAPPDATA, 'Programs', 'Python', `Python${v}`, 'python.exe'));
      if (env.ProgramFiles) add(p.join(env.ProgramFiles, `Python${v}`, 'python.exe'));
    }
    for (const arg of ['-3.12', '-3.11', '-3']) add('py', [arg]);
  } else {
    for (const v of ['3.12', '3.11', '3.13']) add(`python${v}`);
  }
  add('python3');
  add('python');
  return candidates;
}

function containsPath(root, target) {
  const relative = path.relative(root, target);
  return relative === '' || (!relative.startsWith('..' + path.sep) && relative !== '..' && !path.isAbsolute(relative));
}

// A partial blob is not an installed model. Hugging Face snapshot files may be
// symlinks into the cache's blobs directory; accept those only inside this cache.
function isModelInstalled(modelDir, model, filesystem = fs) {
  if (!model || !/^[a-zA-Z0-9._-]+$/.test(String(model.folder || ''))) return false;
  try {
    const cacheRoot = filesystem.realpathSync(modelDir);
    const modelRoot = path.join(modelDir, model.folder);
    const realModel = filesystem.realpathSync(modelRoot);
    if (!containsPath(cacheRoot, realModel)) return false;
    const snapshots = path.join(modelRoot, 'snapshots');
    if (!containsPath(cacheRoot, filesystem.realpathSync(snapshots))) return false;
    // WhisperModel(model_id, local_files_only=True) resolves refs/main. A
    // complete abandoned revision must not hide an incomplete active revision.
    const ref = path.join(modelRoot, 'refs', 'main');
    if (!containsPath(cacheRoot, filesystem.realpathSync(ref))) return false;
    const revision = filesystem.readFileSync(ref, 'utf8').trim();
    if (!/^[a-zA-Z0-9_-]{1,200}$/.test(revision)) return false;
    const snapshot = path.join(snapshots, revision);
    if (!containsPath(cacheRoot, filesystem.realpathSync(snapshot))) return false;
    return ['model.bin', 'config.json', 'tokenizer.json'].every(name => {
      const file = path.join(snapshot, name);
      const real = filesystem.realpathSync(file);
      if (!containsPath(cacheRoot, real)) return false;
      const stat = filesystem.statSync(file);
      return stat.isFile() && stat.size > 0;
    });
  } catch (_) { return false; }
}

function processFailure(code, message) {
  const error = new Error(message);
  error.code = code;
  return error;
}

// Listen to asynchronous spawn errors, not only synchronous exceptions. All
// completion paths settle once; cancellation waits for the child to stop.
function runProcess(command, args, options = {}) {
  const spawnProcess = options.spawn || spawn;
  if (options.signal?.aborted) return Promise.reject(processFailure('CANCELLED', 'Whisper setup cancelled.'));
  return new Promise((resolve, reject) => {
    let child, settled = false, stdout = '', stderr = '', timer, forceTimer, stopTimer, stopError;
    const finish = (error, code, signal) => {
      if (settled) return;
      settled = true;
      clearTimeout(timer); clearTimeout(forceTimer); clearTimeout(stopTimer);
      options.signal?.removeEventListener('abort', abort);
      if (error) { error.stdout = stdout; error.stderr = stderr; reject(error); }
      else resolve({ code, signal, stdout, stderr });
    };
    const stop = error => {
      if (settled || stopError) return;
      stopError = error;
      forceTimer = setTimeout(() => { try { child?.kill('SIGKILL'); } catch (_) {} }, options.killGraceMs ?? 1200);
      stopTimer = setTimeout(() => finish(error), (options.killGraceMs ?? 1200) + 1000);
      try { child?.kill('SIGTERM'); } catch (_) {}
    };
    const abort = () => stop(processFailure('CANCELLED', 'Whisper setup cancelled.'));
    try {
      child = spawnProcess(command, args, {
        shell: false, windowsHide: true, detached: false,
        stdio: ['ignore', 'pipe', 'pipe'], env: runtimeEnvironment(options.env),
      });
      child.on('error', error => finish(stopError || error));
      child.on('close', (code, signal) => finish(stopError, code, signal));
      child.stdout?.on('data', chunk => {
        const text = String(chunk);
        stdout = (stdout + text).slice(-65536);
        try { options.onOutput?.(text, 'stdout'); } catch (_) {}
      });
      child.stderr?.on('data', chunk => {
        const text = String(chunk);
        stderr = (stderr + text).slice(-65536);
        try { options.onOutput?.(text, 'stderr'); } catch (_) {}
      });
      options.signal?.addEventListener('abort', abort, { once: true });
      if (options.signal?.aborted) abort();
      if (!settled) timer = setTimeout(() => stop(processFailure('TIMEOUT', 'Whisper setup timed out. Check your connection and retry.')), options.timeoutMs ?? 20000);
    } catch (error) { finish(error); }
  });
}

function detailFrom(error) {
  return String(error?.stderr || error?.message || error || '').trim().replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f]/g, '').slice(-1800);
}

function createWhisperSetup(options) {
  if (!options?.userDataPath || !options?.modelDir) throw new TypeError('Whisper setup needs userDataPath and modelDir.');
  const platform = options.platform || process.platform;
  const arch = normalizeArch(options.arch || process.arch);
  const p = platform === 'win32' ? path.win32 : path.posix;
  const filesystem = options.fs || fs;
  const userDataPath = options.userDataPath;
  const runtimeRoot = p.join(userDataPath, 'WhisperRuntime');
  const modelDir = options.modelDir;
  const models = options.models || [];
  const guidance = setupGuidance(platform, arch);
  const processOptions = { spawn: options.spawn, env: options.env || process.env };
  let active = null;
  let lastDiagnostics = { platform, arch, busy: false };

  const progress = (modelId, phase, line) => {
    try { options.onProgress?.({ modelId, phase, line: String(line).slice(-4000) }); } catch (_) {}
  };
  const run = async (command, args, extra = {}) => runProcess(command, args, { ...processOptions, ...extra });
  const checked = async (command, args, extra = {}) => {
    const result = await run(command, args, extra);
    if (result.code !== 0) {
      const error = processFailure('PROCESS_FAILED', `Python exited with ${result.signal || ('code ' + result.code)}.`);
      Object.assign(error, result);
      throw error;
    }
    return result;
  };
  const readCache = () => {
    try {
      const value = filesystem.readFileSync(options.cacheFile, 'utf8').trim();
      return value.length <= 4096 && !/[\r\n\u0000]/.test(value) ? value : '';
    } catch (_) { return ''; }
  };
  const writeCache = command => {
    if (!options.cacheFile) return;
    try {
      filesystem.mkdirSync(p.dirname(options.cacheFile), { recursive: true });
      filesystem.writeFileSync(options.cacheFile, command, 'utf8');
    } catch (_) { /* Discovery still works without the optional speed-up cache. */ }
  };
  const managedPythons = () => {
    try {
      return filesystem.readdirSync(runtimeRoot).filter(name => new RegExp(`^${platform}-${arch}-py3\\.\\d+$`).test(name))
        .sort().reverse().map(name => p.join(runtimeRoot, name, ...(platform === 'win32' ? ['Scripts', 'python.exe'] : ['bin', 'python3'])));
    } catch (_) { return []; }
  };
  async function probe(candidate, signal) {
    const output = await checked(candidate.command, [...candidate.args, '-I', '-B', '-u', '-c', PROBE_CODE], { signal, timeoutMs: options.probeTimeoutMs ?? 10000 });
    const line = output.stdout.split(/\r?\n/).find(line => line.startsWith(PROBE_MARKER));
    if (!line) throw processFailure('PROBE_FAILED', 'Python did not return runtime information.');
    const data = JSON.parse(line.slice(PROBE_MARKER.length));
    if (!Array.isArray(data.version) || !data.executable || !p.isAbsolute(data.executable)) throw processFailure('PROBE_FAILED', 'Python returned incomplete runtime information.');
    return { ...data, arch: normalizeArch(data.arch), command: data.executable, args: ['-I', '-B', '-u'], source: candidate.source };
  }
  async function discover({ requireWhisper = true, signal } = {}) {
    const candidates = buildPythonCandidates({ ...options, platform, cachedPython: readCache(), managedPythons: managedPythons() });
    let available, translated, invalidVersion, mismatched;
    const errors = [];
    for (const candidate of candidates) {
      if (signal?.aborted) throw processFailure('CANCELLED', 'Whisper setup cancelled.');
      // Do not spawn dozens of known-missing absolute paths during startup.
      if (p.isAbsolute(candidate.command) && !filesystem.existsSync(candidate.command)) continue;
      try {
        const info = await probe(candidate, signal);
        if (info.version[0] !== 3 || info.version[1] < MIN_PYTHON_MINOR) { invalidVersion ||= info; continue; }
        if (info.arch !== arch) {
          mismatched ||= info;
          // A working x64 interpreter can run under Rosetta. Prefer native, but
          // do not reject an already functioning translated installation.
          if (platform === 'darwin' && info.hasWhisper) translated ||= info;
          continue;
        }
        const setupScore = runtime => !runtime ? 0 :
          containsPath(runtimeRoot, runtime.command) && runtime.hasPip ? 3 :
          runtime.hasVenv && runtime.hasEnsurepip ? 2 : 1;
        if (setupScore(info) > setupScore(available)) available = info;
        if (info.hasWhisper) {
          const result = { ok: true, ...info, guidance };
          writeCache(info.command);
          lastDiagnostics = { ...result, platform, busy: !!active };
          return result;
        }
      } catch (error) {
        if (error.code === 'CANCELLED') throw error;
        errors.push({ command: candidate.command, error: detailFrom(error) });
      }
    }
    if (translated) {
      const result = { ok: true, ...translated, guidance, architectureWarning: `Using a working ${translated.arch} Python with ${arch} AnchorCast. A matching native Python is preferred.` };
      writeCache(translated.command);
      lastDiagnostics = { ...result, platform, busy: !!active };
      return result;
    }
    if (available && !requireWhisper) {
      const result = { ok: true, ...available, guidance };
      lastDiagnostics = { ...result, platform, busy: !!active };
      return result;
    }
    const reason = available ? 'no_faster_whisper' : mismatched ? 'wrong_architecture' : invalidVersion ? 'wrong_version' : 'no_python';
    const error = available ? `The Whisper engine is not ready. ${available.packageError || ''}`.trim()
      : mismatched ? `Python is ${mismatched.arch}; this AnchorCast build requires a working ${arch} runtime.`
      : invalidVersion ? `Python ${invalidVersion.version.join('.')} is too old. Whisper requires Python 3.9 or newer.`
      : 'No usable Python 3 interpreter was found in bundled or installed locations.';
    const result = { ok: false, reason, error, guidance, platform, arch, attempts: errors.slice(-8) };
    lastDiagnostics = { ...result, busy: !!active };
    return result;
  }

  async function inspect(modelId = 'small.en') {
    const runtime = await discover({ requireWhisper: true });
    if (!runtime.ok) return { ...runtime, setupAvailable: true };
    const installed = isModelInstalled(modelDir, models.find(model => model.id === modelId), filesystem);
    return { ...runtime, ready: installed, modelId, reason: installed ? 'ready' : 'model_not_found', setupAvailable: true };
  }

  async function ensureModel(modelId = 'small.en') {
    const model = models.find(model => model.id === modelId);
    if (!model) return { ok: false, reason: 'unknown_model', error: 'Choose one of the supported Whisper models.' };
    if (active) return { ok: false, reason: 'busy', error: 'A Whisper setup or model download is already running.' };
    const controller = new AbortController();
    const task = { modelId, controller };
    active = task;
    const signal = controller.signal;
    const output = phase => text => progress(modelId, phase, text.trim());
    let phase = 'discover';
    try {
      progress(modelId, phase, 'Checking the Python runtime and Whisper engine…');
      let runtime = await discover({ requireWhisper: false, signal });
      if (!runtime.ok) return runtime;
      if (!runtime.hasWhisper) {
        phase = 'environment';
        const destination = p.join(runtimeRoot, `${platform}-${arch}-py${runtime.version[0]}.${runtime.version[1]}`);
        const managedPython = p.join(destination, ...(platform === 'win32' ? ['Scripts', 'python.exe'] : ['bin', 'python3']));
        filesystem.mkdirSync(runtimeRoot, { recursive: true });
        progress(modelId, phase, 'Preparing a private Python environment in your user account…');
        // --copies keeps our executable out of the application bundle. The base
        // Python still must remain installed; a later discovery repairs a moved
        // or removed base runtime instead of reporting a false ready state.
        if (!containsPath(destination, runtime.command)) {
          await checked(runtime.command, [...runtime.args, '-m', 'venv', '--copies', destination], { signal, timeoutMs: options.environmentTimeoutMs ?? 120000, onOutput: output(phase) });
        } else if (!runtime.hasPip) {
          await checked(runtime.command, [...runtime.args, '-m', 'ensurepip', '--upgrade'], { signal, timeoutMs: options.environmentTimeoutMs ?? 120000, onOutput: output(phase) });
        }
        phase = 'packages';
        progress(modelId, phase, 'Installing Whisper packages. An internet connection is required…');
        await checked(managedPython, ['-I', '-B', '-u', '-m', 'pip', '--isolated', 'install', '--disable-pip-version-check', '--no-input', '--only-binary=:all:', 'faster-whisper>=1.2,<2'], { signal, timeoutMs: options.installTimeoutMs ?? 15 * 60 * 1000, onOutput: output(phase) });
        runtime = await probe({ command: managedPython, args: [], source: 'managed' }, signal);
        if (!runtime.hasWhisper || runtime.arch !== arch) throw processFailure('ENGINE_UNAVAILABLE', runtime.packageError || 'The installed Whisper engine could not be loaded by this Python.');
      }
      writeCache(runtime.command);
      filesystem.mkdirSync(modelDir, { recursive: true });
      const installed = isModelInstalled(modelDir, model, filesystem);
      phase = installed ? 'verify' : 'download';
      progress(modelId, phase, installed ? 'Loading the installed model to check it is usable…' : 'Downloading the speech model. Keep AnchorCast open; you can cancel and retry.');
      const result = await checked(runtime.command, [...runtime.args, '-c', MODEL_CODE, modelId, modelDir, installed ? '1' : '0'], { signal, timeoutMs: options.modelTimeoutMs ?? 20 * 60 * 1000, onOutput: output(phase) });
      if (!result.stdout.split(/\r?\n/).includes(READY_MARKER) || !isModelInstalled(modelDir, model, filesystem)) {
        throw processFailure('MODEL_INCOMPLETE', 'The model download did not produce a complete, usable model.');
      }
      const final = { ok: true, modelId, command: runtime.command, args: runtime.args, source: runtime.source, arch: runtime.arch, already: installed };
      lastDiagnostics = { ...final, platform, busy: false };
      progress(modelId, 'complete', 'The Whisper engine and model are installed.');
      return final;
    } catch (error) {
      const reason = error.code === 'CANCELLED' ? 'cancelled' : error.code === 'TIMEOUT' ? 'timeout' : phase === 'download' || phase === 'verify' ? 'model_download_failed' : 'setup_failed';
      const detail = ['CANCELLED', 'TIMEOUT'].includes(error.code) ? error.message : detailFrom(error);
      const result = { ok: false, modelId, reason, error: detail || 'Whisper setup could not finish.', guidance, phase };
      lastDiagnostics = { ...result, platform, arch, busy: false };
      return result;
    } finally {
      if (active === task) active = null;
    }
  }

  return {
    discover, inspect, ensureModel,
    cancel() { if (!active) return false; active.controller.abort(); return true; },
    hasActiveTask() { return !!active; },
    getDiagnostics() { return { ...lastDiagnostics, busy: !!active, activeModel: active?.modelId || null, runtimeRoot, modelDir, guidance }; },
  };
}

module.exports = { createWhisperSetup, buildPythonCandidates, runProcess, runtimeEnvironment, setupGuidance, isModelInstalled, normalizeArch, PROBE_MARKER, READY_MARKER };
