"""Run production Whisper controls and their app/Settings integrations in Chromium.

The Electron preload is an explicit test double. No Python install, model
download, email, or external browser navigation is performed. These tests check
real DOM events and async UI transitions, not native installer behavior.

Run: python3 scripts/test-maintenance-ui.py
Requires Python Playwright and Chromium (or CHROMIUM_EXECUTABLE).
"""
import hashlib
import json
import os
import shutil
import sys
from pathlib import Path

from playwright.sync_api import sync_playwright

ROOT = Path(__file__).resolve().parents[1]
OUT = ROOT / "test-results" / "maintenance-ui"
OUT.mkdir(parents=True, exist_ok=True)
SOURCES = {
    name: (ROOT / name).read_text(encoding="utf-8")
    for name in (
        "src/renderer/js/whisper-setup-ui.js",
        "src/renderer/js/app.js",
        "src/renderer/settings.html",
    )
}


def section(source, start, end):
    a = source.index(start)
    b = source.index(end, a + len(start))
    return source[a:b]


BANNER = section(SOURCES["src/renderer/js/app.js"], "let _whisperSetupPanel = null;", "function setupElectronEvents()")
SETTINGS = section(SOURCES["src/renderer/settings.html"], "let _whisperSettingsPanel = null;", "let _displayModeDirty=false;")
SETTINGS_EVENTS = section(
    SOURCES["src/renderer/settings.html"],
    "  window.electronAPI?.on?.('whisper-model-progress',",
    "  ['nurseryAlertBgOpacity'",
)

FIXTURE = """<!doctype html><html><head><meta charset="utf-8"><style>
body{background:#101827;color:#eee;margin:20px;font:14px system-ui}
#host,#whisperSetupControls,#whisperModelManager{max-width:540px}
</style></head><body>
<div id="host"></div><div id="whisperSetupControls"></div>
<select id="whisperModel"><option value="small.en">Small English</option></select>
<div id="whisperModelManager"></div>
</body></html>"""
MOCK = """(() => {
  window.__calls={setup:[],downloads:[],cancels:0,opened:[],unsubscribed:0,success:[],toasts:[]};
  window.__setupJobs=[];window.__downloadJobs=[];window.__cancelJobs=[];
  window.__handlers=new Map();window.__selectedModel='small.en';
  window.__models=[
    {id:'tiny.en',name:'Tiny English',size:'~39 MB',tag:'Fastest',installed:false},
    {id:'base.en',name:'Base English',size:'~74 MB',tag:'Balanced',installed:false},
    {id:'small.en',name:'Small English',size:'~244 MB',tag:'Accurate',installed:false}
  ];
  window.__diagnostics={reason:'no_python',platform:'darwin',guidance:'Install Python 3.12 using the universal2 installer, then retry setup.'};
  window.electronAPI={
    platform:'darwin',
    on(name,fn){
      if(!__handlers.has(name))__handlers.set(name,new Set());__handlers.get(name).add(fn);
      return ()=>{__calls.unsubscribed++;__handlers.get(name).delete(fn);};
    },
    runWhisperSetup(model){__calls.setup.push(model);return new Promise((resolve,reject)=>__setupJobs.push({resolve,reject}));},
    cancelWhisperSetup(){__calls.cancels++;return new Promise((resolve,reject)=>__cancelJobs.push({resolve,reject}));},
    downloadWhisperModel(model){__calls.downloads.push(model);return new Promise((resolve,reject)=>__downloadJobs.push({resolve,reject}));},
    async getWhisperModels(){return __models.map(m=>({...m}));},
    async whisperDiagnostics(){return {...__diagnostics};},
    async openExternal(url){__calls.opened.push(url);}
  };
  window.__emit=(name,data)=>{for(const fn of [...(__handlers.get(name)||[])])fn(data);};
  window.toast=text=>__calls.toasts.push(text);
})();"""

CASES = []


def case(name, mode="module"):
    def register(fn):
        CASES.append((name, mode, fn))
        return fn
    return register


def mount(page, initial=None, dismiss=False):
    page.evaluate("""([initial,dismiss])=>{
      window.__panel=WhisperSetupUI.mount({host:document.getElementById('host'),api:electronAPI,
        model:()=>__selectedModel,initial,dismiss,onSuccess:result=>__calls.success.push(result)});
    }""", [initial or {}, dismiss])


def field(page, name):
    return page.locator(f'[data-whisper="{name}"]')


def start(page):
    field(page, "run").click()
    page.wait_for_function("__setupJobs.length===1")


def settled(page):
    page.wait_for_function("document.querySelector('[data-whisper=run]').disabled===false")


@case("macOS missing Python shows in-app setup guidance and opens only the official download link")
def mac_help(page):
    mount(page, {"reason": "no_python", "guidance": "Install Python 3.12 using the universal2 installer, then retry setup."})
    assert "Python setup needed" in field(page, "title").inner_text()
    assert "macOS" in field(page, "detail").inner_text()
    assert "Apple Silicon" in field(page, "detail").inner_text()
    assert "Python 3.12" in field(page, "guidance").inner_text()
    assert field(page, "run").inner_text() == "Check Again"
    field(page, "help").click()
    assert page.evaluate("__calls.opened") == ["https://www.python.org/downloads/macos/"]
    assert page.evaluate("__calls.setup") == []


@case("Wrong-architecture guidance is explicit on Apple Silicon")
def architecture_help(page):
    mount(page, {"reason": "wrong_architecture", "guidance": "Use a native arm64 or universal2 Python for this Mac."})
    assert field(page, "title").inner_text() == "Compatible Python needed"
    assert "arm64" in field(page, "guidance").inner_text()
    assert field(page, "help").is_visible()


@case("Windows DLL guidance opens the Microsoft runtime link only on Windows")
def windows_help(page):
    page.evaluate("electronAPI.platform='win32'")
    mount(page, {"reason": "missing_vcredist"})
    assert "Microsoft Visual C++" in field(page, "title").inner_text()
    field(page, "help").click()
    assert page.evaluate("__calls.opened") == ["https://aka.ms/vs/17/release/vc_redist.x64.exe"]


@case("macOS never gets a Windows redistributable button")
def no_windows_help_on_mac(page):
    mount(page, {"reason": "missing_vcredist"})
    assert not field(page, "help").is_visible()
    assert "Microsoft Visual C++" not in field(page, "title").inner_text()


@case("Starting setup disables repeat submission and shows cancellable progress")
def setup_busy(page):
    mount(page)
    start(page)
    assert field(page, "run").is_disabled()
    assert field(page, "cancel").is_visible()
    assert field(page, "progress").get_attribute("role") == "status"
    assert page.locator(".whisper-setup-panel").get_attribute("aria-busy") == "true"
    page.evaluate("void __panel.run()")
    assert page.evaluate("__calls.setup") == ["small.en"]


@case("Rejected setup IPC shows its real error and restores Retry")
def setup_rejection(page):
    mount(page)
    start(page)
    page.evaluate("__setupJobs[0].reject(new Error('IPC disconnected while preparing Python'))")
    settled(page)
    assert "IPC disconnected" in field(page, "progress").inner_text()
    assert field(page, "run").inner_text() == "Retry Setup"
    assert not field(page, "cancel").is_visible()
    field(page, "run").click()
    assert page.evaluate("__calls.setup") == ["small.en", "small.en"]


@case("A missing native setup method shows an actionable preload mismatch error")
def missing_preload_method(page):
    page.evaluate("delete electronAPI.runWhisperSetup")
    mount(page)
    field(page, "run").click()
    settled(page)
    assert "setup bridge is missing" in field(page, "progress").inner_text()
    assert "complete app update" in field(page, "progress").inner_text()
    assert field(page, "run").is_enabled()


@case("Hostile progress and error messages stay plain text, with no injected elements")
def text_only_messages(page):
    mount(page)
    start(page)
    hostile = '<img id="injected" src="https://example.test/x" onerror="window.__injected=1">'
    page.evaluate("line=>__emit('whisper-model-progress',{modelId:'small.en',line})", hostile)
    assert field(page, "progress").inner_text() == hostile
    assert page.locator("#injected").count() == 0
    page.evaluate("error=>__setupJobs[0].resolve({ok:false,error,guidance:error})", hostile)
    settled(page)
    assert field(page, "progress").inner_text() == hostile
    assert field(page, "guidance").inner_text() == hostile
    assert page.evaluate("typeof window.__injected") == "undefined"


@case("Progress for a different speech model does not overwrite this operation")
def other_model_progress(page):
    mount(page)
    start(page)
    before = field(page, "progress").inner_text()
    page.evaluate("__emit('whisper-model-progress',{modelId:'tiny.en',line:'Wrong model progress'})")
    assert field(page, "progress").inner_text() == before


@case("Cancellation keeps setup busy until native cancellation is confirmed")
def cancellation_pending(page):
    mount(page)
    start(page)
    field(page, "cancel").click()
    assert field(page, "run").is_disabled()
    assert field(page, "cancel").is_disabled()
    assert field(page, "progress").inner_text() == "Cancelling setup…"
    page.evaluate("__cancelJobs[0].resolve({ok:true,cancelled:true})")
    settled(page)
    assert field(page, "title").inner_text() == "Setup cancelled"
    page.evaluate("__setupJobs[0].resolve({ok:false,reason:'cancelled',error:'Native task stopped.'})")
    assert field(page, "title").inner_text() == "Setup cancelled"
    assert page.evaluate("__calls.success.length") == 0


@case("Cancellation request without a stopped child does not enable a competing retry")
def cancellation_not_finished(page):
    mount(page)
    start(page)
    field(page, "cancel").click()
    page.evaluate("__cancelJobs[0].resolve({ok:true,cancelled:false})")
    page.wait_for_function("document.querySelector('[data-whisper=progress]').textContent.includes('Finishing')")
    assert field(page, "run").is_disabled()
    page.evaluate("__setupJobs[0].resolve({ok:true,ready:true})")
    settled(page)
    assert field(page, "title").inner_text() == "Local Whisper is ready"


@case("Successful setup racing a cancel response keeps the actual success")
def cancellation_success_race(page):
    mount(page)
    start(page)
    field(page, "cancel").click()
    page.evaluate("__setupJobs[0].resolve({ok:true,ready:true,message:'The model is loaded.'})")
    settled(page)
    page.evaluate("__cancelJobs[0].resolve({ok:true,cancelled:true})")
    assert field(page, "title").inner_text() == "Local Whisper is ready"
    assert field(page, "progress").inner_text() == "The model is loaded."
    assert page.evaluate("__calls.success.length") == 1


@case("Rejected cancellation remains retryable while the original setup stays active")
def cancellation_rejected(page):
    mount(page)
    start(page)
    field(page, "cancel").click()
    page.evaluate("__cancelJobs[0].reject(new Error('Native cancellation could not be acknowledged'))")
    page.wait_for_function("document.querySelector('[data-whisper=cancel]').disabled===false")
    assert field(page, "run").is_disabled()
    assert "could not be acknowledged" in field(page, "progress").inner_text()


@case("Installed files are not reported as an already loaded transcription server")
def installed_not_ready(page):
    mount(page)
    start(page)
    page.evaluate("__setupJobs[0].resolve({ok:true,ready:false})")
    settled(page)
    assert field(page, "title").inner_text() == "Whisper model installed"
    assert "Start local transcription" in field(page, "detail").inner_text()
    assert "Local Whisper is ready" not in page.locator("body").inner_text()


@case("Dismiss removes subscriptions and ignores a late setup completion")
def dismiss_cleanup(page):
    mount(page, dismiss=True)
    start(page)
    field(page, "dismiss").click()
    assert page.locator(".whisper-setup-panel").count() == 0
    assert page.evaluate("__calls.unsubscribed") == 2
    assert page.evaluate("[...__handlers.values()].reduce((n,s)=>n+s.size,0)") == 0
    page.evaluate("__setupJobs[0].resolve({ok:true,ready:true})")
    assert page.evaluate("__calls.success.length") == 0


@case("Main banner reuses one panel and retries the latest requested model", "banner")
def banner_model_update(page):
    page.evaluate("_showWhisperSetupBanner({reason:'model_not_found',model:'small.en'})")
    page.evaluate("_showWhisperSetupBanner({reason:'model_not_found',modelId:'base.en'})")
    assert page.locator(".whisper-setup-panel").count() == 1
    start(page)
    assert page.evaluate("__calls.setup") == ["base.en"]


@case("Main banner reports installation without claiming the server is ready", "banner")
def banner_install_toast(page):
    page.evaluate("_showWhisperSetupBanner({reason:'model_not_found',model:'tiny.en'})")
    start(page)
    page.evaluate("__setupJobs[0].resolve({ok:true,ready:false})")
    settled(page)
    assert page.evaluate("__calls.toasts") == ["Whisper model installed."]


@case("Main banner reports ready only after native readiness confirmation", "banner")
def banner_ready_toast(page):
    page.evaluate("_showWhisperSetupBanner({reason:'model_not_found',model:'small.en'})")
    start(page)
    page.evaluate("__setupJobs[0].resolve({ok:true,ready:true})")
    settled(page)
    assert page.evaluate("__calls.toasts") == ["Local Whisper is ready."]


@case("Main banner can be dismissed and reopened without duplicate subscriptions", "banner")
def banner_reopen(page):
    page.evaluate("_showWhisperSetupBanner({reason:'no_python'})")
    field(page, "dismiss").click()
    page.evaluate("_showWhisperSetupBanner({reason:'no_faster_whisper',model:'tiny.en'})")
    assert page.locator("#whisperSetupNotice").count() == 1
    assert page.locator(".whisper-setup-panel").count() == 1
    assert page.evaluate("[...__handlers.values()].reduce((n,s)=>n+s.size,0)") == 2


@case("Main banner controls remain reachable at a small window size", "banner")
def banner_small_window(page):
    page.set_viewport_size({"width": 520, "height": 620})
    page.evaluate("_showWhisperSetupBanner({reason:'no_python',guidance:'Install Python 3.12. '.repeat(40)})")
    field(page, "run").scroll_into_view_if_needed()
    box = field(page, "run").bounding_box()
    assert box and 0 <= box["x"] and box["x"] + box["width"] <= 520
    assert 0 <= box["y"] and box["y"] + box["height"] <= 620


for model_id in ("tiny.en", "base.en", "small.en"):
    @case(f"Settings Download listener works for dotted model ID {model_id}", "settings")
    def settings_dotted_id(page, model_id=model_id):
        page.evaluate("_loadWhisperModelManager()")
        button = page.locator(f'[id="wm-btn-{model_id}"]')
        button.click()
        assert page.evaluate("__calls.downloads") == [model_id]
        assert button.is_disabled()
        assert "Downloading" in button.inner_text()


@case("Settings preserves native failure details and restores Download after failure", "settings")
def settings_native_error(page):
    page.evaluate("_loadWhisperModelManager()")
    button = page.locator('[id="wm-btn-tiny.en"]')
    button.click()
    page.evaluate("__downloadJobs[0].resolve({ok:false,error:'PermissionError: the model folder is not writable.',guidance:'Check permissions for the user data folder.'})")
    page.wait_for_function("!document.getElementById('wm-btn-tiny.en').disabled")
    message = page.locator('[id="wm-progress-tiny.en"]').inner_text()
    assert "PermissionError" in message and "Check permissions" in message
    assert "Network error" not in message
    assert button.is_enabled()
    assert page.get_by_role("button", name="Cancel", exact=True).count() == 0


@case("Settings restores a Download button after rejected IPC and permits retry", "settings")
def settings_rejected_ipc(page):
    page.evaluate("_loadWhisperModelManager()")
    button = page.locator('[id="wm-btn-tiny.en"]')
    button.click()
    page.evaluate("__downloadJobs[0].reject(new Error('IPC connection closed during setup'))")
    page.wait_for_function("!document.getElementById('wm-btn-tiny.en').disabled")
    assert "IPC connection closed" in page.locator('[id="wm-progress-tiny.en"]').inner_text()
    button.click()
    assert page.evaluate("__calls.downloads") == ["tiny.en", "tiny.en"]


@case("Settings progress handles dotted IDs and treats hostile logs as plain text", "settings")
def settings_plaintext_progress(page):
    page.evaluate("_loadWhisperModelManager()")
    hostile = '<img id="settings-injected" src="https://example.test/bad" onerror="window.__bad=1">'
    page.evaluate("line=>__emit('whisper-model-progress',{modelId:'tiny.en',line})", hostile)
    assert page.locator('[id="wm-progress-tiny.en"]').inner_text() == hostile
    assert page.locator("#settings-injected").count() == 0
    assert page.evaluate("typeof window.__bad") == "undefined"


@case("Settings success refreshes installed models and the dropdown", "settings")
def settings_success(page):
    page.evaluate("_loadWhisperModelManager()")
    page.locator('[id="wm-btn-tiny.en"]').click()
    page.evaluate("__models[0].installed=true;__downloadJobs[0].resolve({ok:true,modelId:'tiny.en'})")
    page.wait_for_function("document.getElementById('wm-btn-tiny.en')===null")
    assert page.locator("#whisperModel").input_value() == "tiny.en"
    assert "Installed" in page.locator("#whisperModelManager").inner_text()


@case("Settings setup controls use the current selection without duplicating the panel", "settings")
def settings_controls_current_model(page):
    page.evaluate("__models[0].installed=true;__models[1].installed=true;_loadWhisperModelManager()")
    page.locator("#whisperModel").select_option("base.en")
    page.evaluate("_loadWhisperSetupControls()")
    page.evaluate("_loadWhisperSetupControls()")
    assert page.locator(".whisper-setup-panel").count() == 1
    assert "Python setup needed" in field(page, "title").inner_text()
    start(page)
    assert page.evaluate("__calls.setup") == ["base.en"]


@case("Settings diagnostics rejection offers a visible setup retry", "settings")
def settings_diagnostics_error(page):
    page.evaluate("electronAPI.whisperDiagnostics=async()=>{throw new Error('Diagnostics unavailable')}")
    page.evaluate("_loadWhisperSetupControls()")
    assert "Setup status could not be checked" in field(page, "progress").inner_text()
    assert field(page, "run").is_enabled()


def main():
    results = []
    all_errors = []
    attempted_network = []
    with sync_playwright() as playwright:
        try:
            browser = playwright.chromium.launch(
                executable_path=os.environ.get("CHROMIUM_EXECUTABLE") or shutil.which("chromium") or None,
                headless=True, args=["--no-sandbox"],
            )
        except Exception as error:
            reason = "Chromium could not be launched. Install Playwright Chromium or set CHROMIUM_EXECUTABLE to a working browser binary."
            report = {
                "status": "not_run", "kind": "Real Chromium UI tests",
                "reason": reason, "launchError": str(error).splitlines()[0],
                "totalPlanned": len(CASES), "passed": 0, "failed": 0, "notRun": len(CASES),
                "nativeElectronTested": False, "pythonInstalled": False, "modelsDownloaded": False,
                "checks": [{"name": name, "status": "not_run"} for name, _, _ in CASES],
                "sourceSha256": {name: hashlib.sha256(text.encode("utf-8")).hexdigest() for name, text in SOURCES.items()},
            }
            destination = OUT / "browser-results.json"
            destination.write_text(json.dumps(report, indent=2) + "\n", encoding="utf-8")
            print("NOT RUN", reason)
            print(json.dumps({"notRun": len(CASES), "results": str(destination)}))
            return 2
        browser_version = browser.version
        for name, mode, fn in CASES:
            page = browser.new_page(viewport={"width": 1280, "height": 900})
            page.set_default_timeout(4000)
            errors = []
            requests = []
            page.on("pageerror", lambda error: errors.append(str(error)))

            def deny_network(route):
                requests.append(route.request.url)
                route.abort()

            page.route("**/*", deny_network)
            try:
                page.set_content(FIXTURE, wait_until="load")
                page.add_script_tag(content=MOCK)
                page.add_script_tag(content=SOURCES["src/renderer/js/whisper-setup-ui.js"])
                if mode == "banner":
                    page.add_script_tag(content=BANNER)
                elif mode == "settings":
                    page.add_script_tag(content=SETTINGS + "\n" + SETTINGS_EVENTS)
                fn(page)
                assert errors == [], errors
                assert requests == [], requests
                results.append({"name": name, "passed": True})
                print("PASS", name, flush=True)
            except Exception as error:
                results.append({"name": name, "passed": False, "error": str(error)})
                print("FAIL", name, str(error), flush=True)
            finally:
                all_errors.extend({"test": name, "error": e} for e in errors)
                attempted_network.extend({"test": name, "url": url} for url in requests)
                page.close()
        browser.close()
    report = {
        "kind": "Production Whisper UI DOM and async behavior in Chromium with an explicit mock Electron preload",
        "browser": "Chromium " + browser_version,
        "nativeElectronTested": False,
        "pythonInstalled": False,
        "modelsDownloaded": False,
        "total": len(results), "passed": sum(r["passed"] for r in results),
        "failed": sum(not r["passed"] for r in results), "checks": results,
        "pageErrors": all_errors, "networkRequestsAttempted": attempted_network,
        "sourceSha256": {name: hashlib.sha256(text.encode("utf-8")).hexdigest() for name, text in SOURCES.items()},
    }
    destination = OUT / "browser-results.json"
    destination.write_text(json.dumps(report, indent=2) + "\n", encoding="utf-8")
    print(json.dumps({"passed": report["passed"], "failed": report["failed"], "results": str(destination)}))
    return 1 if report["failed"] else 0


if __name__ == "__main__":
    sys.exit(main())
