/* Shared in-app Whisper setup controls. No shell commands or downloads run in a renderer. */
(function (root, factory) {
  const api = factory();
  if (typeof module === 'object' && module.exports) module.exports = api;
  else root.WhisperSetupUI = api;
})(typeof window === 'undefined' ? globalThis : window, function () {
  'use strict';
  const PYTHON_URL = 'https://www.python.org/downloads/';
  const MAC_PYTHON_URL = 'https://www.python.org/downloads/macos/';
  const VC_URL = 'https://aka.ms/vs/17/release/vc_redist.x64.exe';
  function description(data = {}, platform = '') {
    const reason = String(data.reason || data.code || '');
    const guidance = Array.isArray(data.guidance) ? data.guidance.join('\n') : String(data.guidance || '');
    let title = 'Set up local transcription';
    let detail = 'Install the Whisper engine and a speech model once. After setup, local transcription works offline. Internet access is required during setup.';
    let action = 'Set Up Whisper', link = '';
    if (data.ready) {
      title = 'Local Whisper is ready';
      detail = 'The speech model is loaded. Start transcription from the main window.';
      action = 'Check Setup';
    } else if (reason === 'no_python' || reason === 'wrong_version' || reason.startsWith('wrong_version:') || reason === 'wrong_architecture') {
      title = reason === 'wrong_architecture' ? 'Compatible Python needed' : 'Python setup needed';
      detail = platform === 'darwin'
        ? 'Install a supported Python 3 version for macOS (the universal2 installer supports Apple Silicon and Intel). Reopen AnchorCast, then choose Check Again.'
        : 'Install a supported Python 3 version, then reopen AnchorCast and choose Check Again. You can also use an AnchorCast installer that includes Python.';
      action = 'Check Again';
      link = platform === 'darwin' ? MAC_PYTHON_URL : PYTHON_URL;
    } else if (reason === 'no_faster_whisper' || reason === 'packages_missing') {
      title = 'Whisper engine setup needed';
      detail = 'AnchorCast will install the speech engine into a private folder for your user account, then download the selected model.';
    } else if (reason === 'model_not_found') {
      title = 'Download the speech model';
      detail = 'The Whisper engine is installed. Download a model to enable local transcription; the download size is shown beside each model in Settings.';
      action = 'Download Model';
    } else if (reason === 'missing_vcredist' && platform === 'win32') {
      title = 'Microsoft Visual C++ Runtime needed';
      detail = 'Install the Microsoft Visual C++ 2015–2022 x64 Runtime, restart AnchorCast, then choose Check Again.';
      action = 'Check Again'; link = VC_URL;
    }
    return { title, detail, action, guidance, link };
  }

  function mount({ host, api, model = () => 'small.en', platform = api?.platform || '', initial = {}, dismiss = false, onSuccess = () => {} }) {
    if (!host || !api) return null;
    const doc = host.ownerDocument;
    const panel = doc.createElement('section');
    panel.className = 'whisper-setup-panel';
    panel.style.cssText = 'padding:14px;border:1px solid #64748b;border-radius:10px;background:#1e293b;color:#e2e8f0;font:13px/1.5 -apple-system,BlinkMacSystemFont,"Segoe UI",sans-serif;text-align:left;';
    panel.innerHTML = '<div data-whisper="title" style="font-weight:700;color:#fbbf24"></div>' +
      '<div data-whisper="detail" style="margin-top:5px"></div>' +
      '<div data-whisper="guidance" style="white-space:pre-wrap;overflow-wrap:anywhere;margin-top:6px;color:#cbd5e1"></div>' +
      '<div data-whisper="progress" role="status" aria-live="polite" style="white-space:pre-wrap;overflow-wrap:anywhere;max-height:110px;overflow:auto;margin-top:8px"></div>' +
      '<div style="display:flex;flex-wrap:wrap;gap:8px;margin-top:10px">' +
      '<button type="button" data-whisper="run"></button><button type="button" data-whisper="cancel" hidden>Cancel Setup</button>' +
      '<button type="button" data-whisper="help" hidden>Python Download Page</button>' +
      (dismiss ? '<button type="button" data-whisper="dismiss">Dismiss</button>' : '') + '</div>';
    host.appendChild(panel);
    const nodes = Object.fromEntries([...panel.querySelectorAll('[data-whisper]')].map(n => [n.dataset.whisper, n]));
    for (const button of panel.querySelectorAll('button')) button.style.cssText = 'border:1px solid #94a3b8;border-radius:6px;background:#334155;color:#f8fafc;padding:7px 11px;cursor:pointer;font:inherit;';
    nodes.run.style.background = '#a16207';
    let state = initial, busy = false, disposed = false, activeModel = '', operation = 0, link = '';
    const unsubscribers = [];
    function setBusy(value) {
      busy = value; nodes.run.disabled = value;
      nodes.run.style.opacity = value ? '.65' : '1';
      nodes.cancel.hidden = !value; nodes.cancel.disabled = false;
      panel.setAttribute('aria-busy', String(value));
    }
    function update(data = {}) {
      if (disposed || busy) return;
      state = data;
      const view = description(data, platform);
      nodes.title.textContent = view.title; nodes.detail.textContent = view.detail;
      nodes.guidance.textContent = view.guidance; nodes.guidance.hidden = !view.guidance;
      nodes.run.textContent = view.action; link = view.link;
      nodes.help.hidden = !link;
      nodes.help.textContent = link === VC_URL ? 'Microsoft Runtime Download' : 'Python Download Page';
    }
    function finish(result = {}) {
      if (disposed) return;
      setBusy(false);
      const ok = result.ok === true || result.success === true;
      if (ok) {
        update({ ready: result.ready === true });
        if (result.ready !== true) {
          nodes.title.textContent = 'Whisper model installed';
          nodes.detail.textContent = 'The engine and model are installed. Start local transcription to load the model.';
        }
        nodes.progress.textContent = result.message || 'Whisper setup completed.';
        onSuccess(result);
      } else {
        update(result);
        nodes.title.textContent = result.cancelled || result.reason === 'cancelled' ? 'Setup cancelled' : 'Whisper setup needs attention';
        nodes.progress.textContent = String(result.error || result.message || 'Setup could not finish. Check the instructions above and retry.');
        if (!link) nodes.run.textContent = 'Retry Setup';
      }
    }
    async function run() {
      if (busy || disposed) return;
      const id = ++operation;
      activeModel = String(model() || 'small.en');
      setBusy(true); nodes.title.textContent = 'Setting up Whisper';
      nodes.detail.textContent = 'AnchorCast is checking Python, installing any missing speech-engine packages, and preparing the model. This can take several minutes.';
      nodes.guidance.hidden = true; nodes.help.hidden = true;
      nodes.run.textContent = 'Setting up…'; nodes.progress.textContent = 'Checking the local speech engine…';
      try {
        if (typeof api.runWhisperSetup !== 'function') throw new Error('The Whisper setup bridge is missing. Install the complete app update and reopen AnchorCast.');
        const result = await api.runWhisperSetup(activeModel);
        if (!disposed && id === operation) finish(result);
      } catch (error) {
        if (!disposed && id === operation) finish({ error: error?.message || 'Whisper setup could not start.' });
      }
    }
    nodes.run.addEventListener('click', run);
    nodes.cancel.addEventListener('click', async () => {
      nodes.cancel.disabled = true; nodes.progress.textContent = 'Cancelling setup…';
      try {
        if (typeof api.cancelWhisperSetup !== 'function') throw new Error('Reopen the updated app to enable cancellation.');
        const result = await api.cancelWhisperSetup();
        if (result?.ok === false) throw new Error(result.error || 'Could not cancel setup.');
        // The native handler waits for the owned child to stop. A completion
        // racing this click must keep its actual result instead of becoming a
        // false cancellation.
        if (result?.cancelled === true && busy) {
          operation++; finish({ cancelled: true, error: 'Setup cancelled. You can retry when ready.' });
        } else if (busy) {
          nodes.progress.textContent = 'Finishing the current setup request…';
          nodes.cancel.disabled = false;
        }
      } catch (error) {
        nodes.cancel.disabled = false; nodes.progress.textContent = error.message || 'Could not cancel setup.';
      }
    });
    nodes.help.addEventListener('click', () => {
      if (link) Promise.resolve(api.openExternal?.(link)).catch(() => { nodes.progress.textContent = 'Open this address in your browser: ' + link; });
    });
    function listen(name, listener) {
      const off = api.on?.(name, listener); if (typeof off === 'function') unsubscribers.push(off);
    }
    listen('whisper-model-progress', data => {
      if (disposed || (data?.modelId && data.modelId !== (activeModel || String(model() || 'small.en')))) return;
      nodes.progress.textContent = String(data?.line || '').slice(-1600);
    });
    listen('whisper-setup-result', data => {
      if (disposed || (data?.modelId && data.modelId !== (activeModel || String(model() || 'small.en')))) return;
      // The initiating panel settles from invoke(), including rejected IPC calls.
      // Other windows can still reflect the result without starting another task.
      if (!busy) finish(data);
    });
    function destroy() {
      if (disposed) return; disposed = true; operation++;
      for (const off of unsubscribers) off(); panel.remove();
    }
    nodes.dismiss?.addEventListener('click', destroy);
    update(initial);
    return { element: panel, update, run, finish, destroy, get busy() { return busy; }, get disposed() { return disposed; } };
  }
  return { description, mount };
});
