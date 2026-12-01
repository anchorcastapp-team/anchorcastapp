"""Exercise production recorder UI in Chromium with deterministic controller states.
No real microphone or Electron: use test-audio-recorder-ui.py for the separate
production-controller / Linux MP3 integration check.
"""
import json
import os
from pathlib import Path
from playwright.sync_api import sync_playwright

ROOT = Path(__file__).resolve().parents[1]
OUT = ROOT / 'test-results' / 'recorder-window'
OUT.mkdir(parents=True, exist_ok=True)
checks, errors = [], []
FAKE = r'''
const State = {settings:{microphoneId:'default'},isRecording:true};
window.calls={start:0,stop:0,pause:0,finish:0};
window.electronAPI={sermonAudio:{info:async()=>({success:true,available:true,recordings:[]}),onStopRequest(){},onFault(){}}};
window.SermonAudioRecorder=class{
 constructor(o){this.onChange=o.onChange;this.state='idle';this.seconds=0;this.message='';this.saved=null;window.r=this;}
 emit(){this.onChange({state:this.state,seconds:this.seconds,peak:.2,message:this.message,saved:this.saved});}
 start(){calls.start++;this.state='recording';this.saved=null;this.message='Recording locally to MP3';this.seconds=41;this.emit();return Promise.resolve();}
 pause(){calls.pause++;this.state=this.state==='paused'?'recording':'paused';this.emit();}
 stop(){
   if(this.stopPromise)return this.stopPromise;
   calls.stop++;
   if(this.state==='starting'){this.cancelStart=true;return this.startPromise;}
   this.state='stopping';this.message='Finishing and saving MP3…';this.emit();
   this.stopPromise=new Promise(resolve=>{
    window.finishSave=(mode='ok')=>{
     calls.finish++;
     this.saved=mode==='ok'||mode==='interrupted'?{name:'Sermon-test.mp3',saved:true,interrupted:mode==='interrupted'}:null;
     this.state=mode==='error'?'error':mode==='empty'?'idle':'saved';
     this.message=mode==='error'?'Disk full: MP3 finalization failed. Open Recordings.':mode==='interrupted'?'Available audio saved as an interrupted MP3.':mode==='empty'?'No audio was captured.':'Saved: Sermon-test.mp3';
     this.stopPromise=null;this.emit();resolve();
    };
   });return this.stopPromise;
 }
};
window.tick=(n)=>{if(r.state==='recording')r.seconds+=n;r.emit();};
'''

with sync_playwright() as p:
    browser=p.chromium.launch(executable_path=os.getenv('CHROMIUM_PATH','/usr/bin/chromium'),headless=True,args=['--no-sandbox'])
    page=browser.new_page(viewport={'width':1050,'height':860})
    page.on('pageerror',lambda e:errors.append(str(e)))
    page.set_content('''<!doctype html><html lang="en"><head><title>AnchorCast recorder controls — component test</title></head><body><main><h1>AnchorCast · Recorder controls</h1><p>UI test with simulated microphone and save states.</p><div style="width:200px"><button id="sermonAudioBtn" class="sermon-audio-launch">● Record Audio</button></div></main></body></html>''')
    page.add_style_tag(content='body{background:#090d18;color:#e5eaf4;font:14px Arial;margin:24px}button{background:#152035;border:1px solid #576986;color:#e5eaf4;border-radius:8px;padding:9px}h1{font-size:22px}')
    page.add_style_tag(content=(ROOT/'src/renderer/css/sermon-audio.css').read_text())
    page.add_script_tag(content=FAKE)
    page.add_script_tag(content=(ROOT/'src/renderer/js/sermon-audio-ui.js').read_text())
    page.evaluate('document.dispatchEvent(new Event("DOMContentLoaded"))')

    def check(name, expr):
        assert page.evaluate(expr), name
        checks.append(name)

    def open_controls():
        page.locator('#sermonAudioBtn').click()

    def start():
        page.locator('#sermonAudioStart').click()

    check('No automatic microphone start', 'calls.start===0')
    open_controls()
    check('Explicit Minimize and Close are separate keyboard-labelled buttons', '''document.querySelector('#sermonAudioMinimize').getAttribute('aria-label').includes('Minimize') && document.querySelector('#sermonAudioClose').getAttribute('aria-label').includes('Close')''')
    check('Controls expose window patch revision','document.querySelector("#sermonAudioDialog").dataset.uiRevision === "recorder-window-v3-branding"')
    page.locator('#sermonAudioClose').click()
    check('Idle X closes without a stop call or prompt','calls.stop===0 && !document.querySelector("#sermonAudioDialog").open && !document.querySelector("#sermonAudioCloseDialog").open')
    open_controls();page.locator('#sermonAudioMinimize').click()
    check('Idle Minimize never starts recording','calls.start===0 && !document.querySelector("#sermonAudioDialog").open')
    open_controls();start()
    page.locator('#sermonAudioClose').click()
    check('Recording X opens confirmation without stopping','calls.stop===0 && r.state==="recording" && document.querySelector("#sermonAudioCloseDialog").open')
    check('Cancel is the initial focused close-confirmation choice','document.activeElement.id === "sermonAudioCloseCancel"')
    page.screenshot(path=str(OUT/'close-confirmation.png'))
    page.keyboard.press('Enter')
    check('Enter on default Cancel keeps recording and controls open','calls.stop===0 && r.state==="recording" && !document.querySelector("#sermonAudioCloseDialog").open && document.querySelector("#sermonAudioDialog").open')
    page.keyboard.press('Escape')
    check('Escape on active recorder asks instead of hiding','document.querySelector("#sermonAudioCloseDialog").open && calls.stop===0')
    page.keyboard.press('Escape')
    check('Escape on confirmation cancels only the question','!document.querySelector("#sermonAudioCloseDialog").open && document.querySelector("#sermonAudioDialog").open && r.state==="recording"')
    page.mouse.click(5,5)
    check('Backdrop does not stop or hide recording','document.querySelector("#sermonAudioDialog").open && r.state==="recording" && calls.stop===0')
    page.locator('#sermonAudioMinimize').focus();page.keyboard.press('Enter')
    check('Keyboard Minimize hides controls with zero stop calls','!document.querySelector("#sermonAudioDialog").open && r.state==="recording" && calls.stop===0')
    check('Minimize restores main-button focus and collapsed ARIA state','document.activeElement.id==="sermonAudioBtn" && document.querySelector("#sermonAudioBtn").getAttribute("aria-expanded")==="false"')
    page.evaluate('tick(10)')
    check('Elapsed recording and main indicator continue while minimized','document.querySelector("#sermonAudioBtn").textContent.includes("00:00:51") && document.querySelector("#sermonAudioBtn").classList.contains("is-recording")')
    check('Minimized button explains how to restore','document.querySelector("#sermonAudioBtn").title.includes("Restore")')
    open_controls()
    check('Restoring does not restart or reset time','r.seconds===51 && calls.start===1 && document.querySelector("#sermonAudioElapsed").textContent==="00:00:51"')
    page.screenshot(path=str(OUT/'recording-controls.png'))
    page.locator('#sermonAudioPause').click();page.locator('#sermonAudioMinimize').click();page.evaluate('tick(10)');open_controls()
    check('Paused recording remains paused while minimized/restored','r.state==="paused" && r.seconds===51 && calls.pause===1 && document.querySelector("#sermonAudioPause").textContent==="Resume"')
    page.locator('#sermonAudioClose').click()
    check('Paused X clearly asks to save paused recording','document.querySelector("#sermonAudioCloseTitle").textContent.includes("paused") && calls.stop===0')
    page.locator('#sermonAudioCloseCancel').click();page.locator('#sermonAudioPause').click()
    page.locator('#sermonAudioClose').click();page.locator('#sermonAudioCloseSave').click()
    check('Stop Save then Close starts finalization but holds dialog open','calls.stop===1 && r.state==="stopping" && document.querySelector("#sermonAudioDialog").open')
    check('Double submission is disabled while saving','document.querySelector("#sermonAudioCloseSave").disabled')
    page.evaluate('document.querySelector("#sermonAudioCloseSave").click()')
    check('Repeated confirmation cannot start a second save','calls.stop===1')
    page.screenshot(path=str(OUT/'saving-before-close.png'))
    page.evaluate('finishSave()');page.wait_for_function('!document.querySelector("#sermonAudioDialog").open')
    check('Both dialogs close only after successful save','calls.finish===1 && r.state==="saved" && !document.querySelector("#sermonAudioCloseDialog").open')
    check('Closing recorder never stops transcription','State.isRecording === true')
    open_controls()
    check('Opening after save does not start another recording','calls.start===1 && r.state==="saved"')
    page.locator('#sermonAudioClose').click()
    check('Saved-state X closes without another stop','calls.stop===1 && !document.querySelector("#sermonAudioDialog").open')

    # Save failure stays visible; an interrupted MP3 is not reported as a clean save.
    open_controls();start();page.locator('#sermonAudioClose').click();page.locator('#sermonAudioCloseSave').click();page.evaluate('finishSave("error")')
    page.wait_for_function('document.querySelector("#sermonAudioCloseTitle").textContent === "Recording needs attention"')
    check('Save failure leaves error and recorder visible','document.querySelector("#sermonAudioDialog").open && document.querySelector("#sermonAudioCloseMessage").textContent.includes("Disk full")')
    page.locator('#sermonAudioCloseSave').click()
    check('Back to recorder preserves the save error','document.querySelector("#sermonAudioDialog").open && !document.querySelector("#sermonAudioCloseDialog").open && document.querySelector("#sermonAudioStatus").classList.contains("error")')
    start();page.locator('#sermonAudioClose').click();page.locator('#sermonAudioCloseSave').click();page.evaluate('finishSave("interrupted")')
    page.wait_for_function('document.querySelector("#sermonAudioCloseTitle").textContent === "Recording needs attention"')
    check('Interrupted saved file does not silently close controls','document.querySelector("#sermonAudioDialog").open && document.querySelector("#sermonAudioCloseMessage").textContent.includes("interrupted")')
    page.locator('#sermonAudioCloseCancel').click()

    # Saving continues after cancelling *closing*, but controls stay open.
    start();page.locator('#sermonAudioClose').click();page.locator('#sermonAudioCloseSave').click()
    check('Pending close provides Keep controls open','document.querySelector("#sermonAudioCloseCancel").textContent === "Keep controls open"')
    page.locator('#sermonAudioCloseCancel').click();page.evaluate('finishSave()');page.wait_for_timeout(50)
    check('Cancelling close while saving does not restart or hide controls','r.state==="saved" && document.querySelector("#sermonAudioDialog").open && !document.querySelector("#sermonAudioCloseDialog").open')
    start();page.locator('#sermonAudioStop').click();stops=page.evaluate('calls.stop');page.locator('#sermonAudioClose').click()
    check('X while already saving offers Close when saved','document.querySelector("#sermonAudioCloseSave").textContent === "Close when saved"')
    page.locator('#sermonAudioCloseSave').click();assert page.evaluate('calls.stop')==stops;checks.append('X while already saving reuses the existing finalization')
    page.evaluate('finishSave()');page.wait_for_function('!document.querySelector("#sermonAudioDialog").open')

    # Permission can complete later; controls cannot close before cancellation resolves.
    open_controls();page.evaluate('''()=>{r.state="starting";r.message="Requesting microphone access…";r.startPromise=new Promise(resolve=>{window.resolveStartup=()=>{r.state=r.cancelStart?"idle":"recording";r.message=r.cancelStart?"Recording cancelled.":"Recording";r.emit();resolve();};});r.emit();}''')
    page.locator('#sermonAudioClose').click()
    check('Pending startup has a cancellation-specific prompt','document.querySelector("#sermonAudioCloseSave").textContent === "Cancel startup & close"')
    page.locator('#sermonAudioCloseSave').click()
    check('Closing startup waits for resource cancellation','r.cancelStart && document.querySelector("#sermonAudioDialog").open')
    page.evaluate('resolveStartup()');page.wait_for_function('!document.querySelector("#sermonAudioDialog").open')
    check('Cancelled startup ends idle without claiming an MP3','r.state==="idle" && r.message==="Recording cancelled."')

    # Empty capture closes without claiming to save a sermon.
    open_controls();start();page.locator('#sermonAudioClose').click();page.locator('#sermonAudioCloseSave').click();page.evaluate('finishSave("empty")')
    page.wait_for_function('!document.querySelector("#sermonAudioDialog").open')
    check('Empty capture close is not labelled Saved','r.state==="idle" && document.querySelector("#sermonAudioState").textContent==="Ready" && r.message==="No audio was captured."')
    open_controls();page.keyboard.press('Escape')
    check('Idle Escape closes normally','!document.querySelector("#sermonAudioDialog").open')
    page.evaluate('document.dispatchEvent(new Event("DOMContentLoaded"))')
    check('Duplicate initialization does not duplicate controls','document.querySelectorAll("#sermonAudioDialog").length===1 && document.querySelectorAll("#sermonAudioCloseDialog").length===1')
    open_controls();start();page.set_viewport_size({'width':360,'height':650})
    check('Minimize and X fit a narrow viewport','["sermonAudioDialog","sermonAudioMinimize","sermonAudioClose"].every(id=>{const b=document.getElementById(id).getBoundingClientRect();return b.left>=0 && b.right<=innerWidth;})')
    page.screenshot(path=str(OUT/'narrow-controls.png'))
    page.locator('#sermonAudioClose').click()
    check('Confirmation dialog fits a narrow viewport','document.querySelector("#sermonAudioCloseDialog").getBoundingClientRect().right<=innerWidth')
    page.screenshot(path=str(OUT/'narrow-confirmation.png'))
    check('No transcript state changes across all control actions','State.isRecording===true')
    assert not errors,errors
    checks.append('No browser script errors')
    browser.close()

result={'revision':'recorder-window-v3-branding','checks':len(checks),'passed':checks,'limitations':['Recorder state and save completion simulated in this suite','Separate MP3 integration suite uses production controller with synthetic PCM','No physical microphone or native Windows/macOS installer test']}
(OUT/'results.json').write_text(json.dumps(result,indent=2)+'\n')
print(json.dumps({'passed':len(checks),'errors':errors}))
