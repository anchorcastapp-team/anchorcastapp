"""Recorder visual regression using production UI and production app/theme CSS.
Only external font imports are omitted. Microphone/controller/IPC are simulated.
No API, physical microphone or installed Electron window is used.
"""
import json, os, re
from pathlib import Path
from playwright.sync_api import sync_playwright

ROOT = Path(__file__).resolve().parents[1]
OUT = ROOT / 'test-results' / 'recorder-indicator'
OUT.mkdir(parents=True, exist_ok=True)
# Reuse the deterministic recording-state fixture from the existing window tests.
FAKE = (ROOT / 'scripts/test-recorder-window-ui.py').read_text().split("FAKE = r'''", 1)[1].split("'''", 1)[0]
CSS = ROOT / 'src/renderer/css'
JS = ROOT / 'src/renderer/js'
checks, errors = [], []

with sync_playwright() as p:
    browser = p.chromium.launch(executable_path=os.getenv('CHROMIUM_PATH', '/usr/bin/chromium'), headless=True, args=['--no-sandbox'])
    page = browser.new_page(viewport={'width': 1000, 'height': 780})
    page.on('pageerror', lambda e: errors.append(str(e)))
    page.route('**/*', lambda route: route.abort())
    page.set_content('''<!doctype html><html lang="en"><head><title>AnchorCast recorder indicator test</title></head><body>
      <main style="display:flex;height:100vh;gap:28px;padding:16px">
        <aside class="panel" style="width:212px;flex:0 0 212px;display:flex;flex-direction:column;overflow:hidden">
          <header class="panel-header"><span class="panel-title">LIVE TRANSCRIPT</span></header>
          <div style="flex:1;padding:18px 12px;text-align:center;font-size:12px;color:#94a3b8"><p>Press Start Transcript to begin.</p><p>Audio recording is independent.</p></div>
          <footer class="transcript-footer">
            <button id="recordBtn" class="btn-record">▶ Start Transcript</button>
            <button id="sermonAudioBtn" class="btn-sm sermon-audio-launch" type="button">Record Audio</button>
            <button class="btn-sm" id="dummyExport">↓ Export Transcript</button>
          </footer>
        </aside>
        <section style="padding:25px 4px;color:#cbd5e1;max-width:540px">
          <h1 style="font-size:25px;margin-bottom:14px">Sermon Audio Recorder</h1>
          <p>Recording status remains visible when the recorder controls are minimized.</p>
          <p style="color:#94a3b8;margin-top:14px">UI verification • Simulated microphone and save states • Production app and theme styles</p>
        </section>
      </main></body></html>''')
    for name in ['app.css', 'anchorcast-theme.css', 'sermon-audio.css']:
        css = re.sub(r'@import\s+url\(.*?\)\s*;', '', (CSS/name).read_text(), flags=re.S)
        page.add_style_tag(content=css)
    page.add_script_tag(content=FAKE)
    page.add_script_tag(content=(JS/'sermon-audio-ui.js').read_text())
    page.evaluate('document.dispatchEvent(new Event("DOMContentLoaded"))')
    def check(name, expr):
        assert page.evaluate(expr), name
        checks.append(name)
    def btn_style():
        return page.locator('#sermonAudioBtn').evaluate('(b)=>({background:getComputedStyle(b).backgroundColor,border:getComputedStyle(b).borderTopColor,color:getComputedStyle(b).color})')
    def settle(): page.wait_for_timeout(250)
    dot = '#sermonAudioBtn .sermon-audio-record-dot'
    check('No microphone starts on launch', 'calls.start === 0 && r.state === "idle"')
    check('Idle has no REC marker or animation', 'document.querySelector("#sermonAudioBtn").textContent === "Record Audio" && getComputedStyle(document.querySelector("#sermonAudioBtn .sermon-audio-record-dot")).animationName === "none"')
    page.locator('#sermonAudioBtn').click()
    check('Opening controls does not start recording', 'calls.start === 0')
    page.locator('#sermonAudioStart').click(); settle()
    check('Button displays REC and elapsed time', 'document.querySelector("#sermonAudioBtn").textContent === "REC 00:00:41"')
    check('Production theme cannot override red recording background', 'getComputedStyle(document.querySelector("#sermonAudioBtn")).backgroundColor === "rgb(82, 27, 41)"')
    check('Production theme cannot override red recording border', 'getComputedStyle(document.querySelector("#sermonAudioBtn")).borderTopColor === "rgb(248, 113, 113)"')
    check('Recording dot is red and pulsing', 'getComputedStyle(document.querySelector("#sermonAudioBtn .sermon-audio-record-dot")).backgroundColor === "rgb(255, 101, 109)" && getComputedStyle(document.querySelector("#sermonAudioBtn .sermon-audio-record-dot")).animationName === "sermon-record-pulse"')
    check('Recorder dialog has matching recording status and pulse', 'document.querySelector("#sermonAudioState").textContent === "Recording" && getComputedStyle(document.querySelector("#sermonAudioState .sermon-audio-record-dot")).animationName === "sermon-record-pulse"')
    check('Status colour does not rely on the transcript recording flag', 'State.isRecording === true && document.querySelector("#sermonAudioBtn").dataset.recorderState === "recording"')
    page.screenshot(path=str(OUT/'recording-dialog.png'))
    page.locator('#sermonAudioMinimize').click();page.mouse.move(500,400); settle()
    check('Minimize keeps audio running', 'r.state === "recording" && calls.stop === 0 && !document.querySelector("#sermonAudioDialog").open')
    check('REC indicator persists on minimized main button', 'document.querySelector("#sermonAudioBtn").textContent.startsWith("REC ") && getComputedStyle(document.querySelector("#sermonAudioBtn .sermon-audio-record-dot")).animationName === "sermon-record-pulse"')
    check('Restoration is labelled for assistive technology', 'document.querySelector("#sermonAudioBtn").getAttribute("aria-label").includes("Restore recorder") && document.querySelector("#sermonAudioBtn").getAttribute("aria-expanded") === "false"')
    page.evaluate('window.firstDot=document.querySelector("#sermonAudioBtn .sermon-audio-record-dot");window.firstAnimation=firstDot.getAnimations()[0];window.firstStartTime=firstAnimation.startTime;window.firstNotice=document.querySelector("#sermonAudioAnnouncement").textContent;')
    page.wait_for_timeout(350)
    page.evaluate('for(let i=0;i<50;i++){r.peak=i/100;r.emit();} tick(4);')
    check('PCM updates do not replace the dot or restart its animation', 'document.querySelector("#sermonAudioBtn .sermon-audio-record-dot") === firstDot && firstDot.getAnimations()[0] === firstAnimation && firstAnimation.startTime === firstStartTime')
    check('Elapsed time updates in minimized button', 'document.querySelector("#sermonAudioBtn").textContent === "REC 00:00:45"')
    check('Timer updates do not spam the live-region announcement', 'document.querySelector("#sermonAudioAnnouncement").textContent === firstNotice')
    check('Only dot pulses; label and whole button remain fully readable', 'getComputedStyle(document.querySelector("#sermonAudioBtn")).animationName === "none" && getComputedStyle(document.querySelector(".sermon-audio-button-text")).opacity === "1"')
    page.screenshot(path=str(OUT/'recording-minimized.png'))
    page.locator('#sermonAudioBtn').hover();settle()
    check('Hover cannot turn recording button back to theme blue', 'getComputedStyle(document.querySelector("#sermonAudioBtn")).backgroundColor === "rgb(103, 34, 52)" && getComputedStyle(document.querySelector("#sermonAudioBtn")).borderTopColor === "rgb(248, 113, 113)"')
    # The override must work even when a theme stylesheet is injected later.
    page.add_style_tag(content=(CSS/'anchorcast-theme.css').read_text());settle()
    check('A later theme injection cannot hide recording colour', 'getComputedStyle(document.querySelector("#sermonAudioBtn")).borderTopColor === "rgb(248, 113, 113)"')
    page.emulate_media(reduced_motion='reduce')
    check('Reduced-motion preference produces steady recording dot', 'getComputedStyle(firstDot).animationName === "none" && getComputedStyle(firstDot).opacity === "1"')
    page.emulate_media(reduced_motion='no-preference')
    check('Normal-motion preference restores gentle pulse', 'getComputedStyle(firstDot).animationName === "sermon-record-pulse"')
    page.emulate_media(forced_colors='active')
    check('High-contrast mode keeps textual REC and steady marker', 'document.querySelector("#sermonAudioBtn").textContent.startsWith("REC") && getComputedStyle(firstDot).animationName === "none"')
    page.emulate_media(forced_colors='none')
    page.locator('#sermonAudioBtn').click()
    check('Restoring controls preserves elapsed time', 'r.seconds === 45 && calls.start === 1')
    page.locator('#sermonAudioPause').click(); settle()
    check('Pause replaces REC with Paused', 'document.querySelector("#sermonAudioBtn").textContent === "Paused 00:00:45"')
    check('Pause shows amber not recording red', 'getComputedStyle(document.querySelector("#sermonAudioBtn")).borderTopColor === "rgb(251, 191, 36)" && !document.querySelector("#sermonAudioBtn").classList.contains("is-recording")')
    check('Paused markers do not flash in either location', 'getComputedStyle(firstDot).animationName === "none" && getComputedStyle(document.querySelector("#sermonAudioState .sermon-audio-record-dot")).animationName === "none"')
    page.locator('#sermonAudioMinimize').click();page.evaluate('tick(10)')
    check('Minimizing paused controls does not resume or count', 'r.state === "paused" && r.seconds === 45 && calls.pause === 1')
    page.mouse.move(500,400); settle();page.screenshot(path=str(OUT/'paused-minimized.png'))
    page.locator('#sermonAudioBtn').click();page.locator('#sermonAudioPause').click();settle()
    check('Resume restores REC red pulse without a new recording', 'r.state === "recording" && calls.start === 1 && getComputedStyle(firstDot).animationName === "sermon-record-pulse"')
    page.locator('#sermonAudioClose').click()
    check('X retains the recording/save confirmation', 'document.querySelector("#sermonAudioCloseDialog").open && r.state === "recording" && calls.stop === 0')
    page.locator('#sermonAudioCloseCancel').click()
    check('Cancelling Close leaves REC active', 'r.state === "recording" && document.querySelector("#sermonAudioBtn").textContent.startsWith("REC")')
    page.locator('#sermonAudioStop').click();settle()
    check('Finalization says Saving and stops red pulse', 'r.state === "stopping" && document.querySelector("#sermonAudioBtn").textContent === "Saving audio…" && getComputedStyle(firstDot).animationName === "none"')
    check('Saving exposes ARIA busy', 'document.querySelector("#sermonAudioBtn").getAttribute("aria-busy") === "true"')
    page.evaluate('finishSave()');settle()
    check('Saved state clears recording indicator', 'r.state === "saved" && document.querySelector("#sermonAudioState").textContent === "Saved" && document.querySelector("#sermonAudioBtn").textContent === "Record Audio" && !document.querySelector("#sermonAudioBtn").classList.contains("is-recording")')
    page.evaluate('r.state="error";r.message="Microphone disconnected";r.emit()');settle()
    check('Recorder error is attention state, never false REC', 'document.querySelector("#sermonAudioBtn").textContent === "Audio — needs attention" && getComputedStyle(firstDot).animationName === "none" && document.querySelector("#sermonAudioStatus").classList.contains("error")')
    page.evaluate('r.state="starting";r.message="Requesting permission";r.emit()');settle()
    check('Starting microphone is not labelled recording', 'document.querySelector("#sermonAudioBtn").textContent === "Starting audio…" && getComputedStyle(firstDot).animationName === "none"')
    page.evaluate('r.state="recording";r.seconds=3601;r.emit()');page.locator('#sermonAudioMinimize').click()
    check('Recording over one hour displays complete elapsed time', 'document.querySelector("#sermonAudioBtn").textContent === "REC 01:00:01"')
    check('Recording button fits a narrow 184px transcript footer', 'document.querySelector("#sermonAudioBtn").scrollWidth <= document.querySelector("#sermonAudioBtn").clientWidth')
    page.set_viewport_size({'width':360,'height':640});page.locator('#sermonAudioBtn').click();settle()
    check('Recorder dialog fits a small window', 'document.querySelector("#sermonAudioDialog").getBoundingClientRect().width <= 360 && document.querySelector("#sermonAudioMinimize").getBoundingClientRect().right <= 360')
    page.screenshot(path=str(OUT/'recording-small-window.png'))
    page.evaluate('document.dispatchEvent(new Event("DOMContentLoaded"))')
    check('Repeat initialization does not duplicate record dots', 'document.querySelectorAll("#sermonAudioBtn .sermon-audio-record-dot").length === 1 && document.querySelectorAll("#sermonAudioAnnouncement").length === 1')
    check('Patch identity visible in DOM', 'document.querySelector("#sermonAudioBtn").dataset.indicatorRevision === "recorder-indicator-v1"')
    check('No JavaScript errors', 'true')
    assert not errors, errors
    report={'passed':len(checks),'checks':checks,'errors':errors,'scope':'Production UI with production app and theme CSS. Controller/microphone/IPC simulated; no live provider calls.'}
    (OUT/'results.json').write_text(json.dumps(report,indent=2)+'\n')
    print(json.dumps({'passed':len(checks),'errors':errors}))
    browser.close()
