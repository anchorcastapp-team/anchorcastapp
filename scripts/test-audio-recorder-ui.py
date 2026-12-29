"""Production renderer/controller/worklet logic in Chromium with simulated WebAudio,
permission and Electron IPC. Synthetic PCM is encoded by the actual native recorder
using system Linux FFmpeg via a stdio test bridge. No network or actual mic is used.
"""
import json, os, subprocess, threading
from pathlib import Path
from playwright.sync_api import sync_playwright
ROOT=Path(__file__).resolve().parents[1]
OUT=ROOT/'test-results'/'audio-recorder';OUT.mkdir(parents=True,exist_ok=True)
AUDIO=OUT/'audio';AUDIO.mkdir(exist_ok=True)
for f in AUDIO.glob('*'):f.unlink()
backend=subprocess.Popen(['node',str(ROOT/'scripts/audio-recorder-test-rpc.cjs'),str(AUDIO)],stdin=subprocess.PIPE,stdout=subprocess.PIPE,text=True,bufsize=1)
checks=[];errors=[];lock=threading.Lock()
def rpc(method,data=None):
 with lock:
  backend.stdin.write(json.dumps({'method':method,'data':data or {}})+'\n');backend.stdin.flush()
  return json.loads(backend.stdout.readline())
try:
 with sync_playwright() as p:
  browser=p.chromium.launch(executable_path=os.getenv('CHROMIUM_PATH','/usr/bin/chromium'),headless=True,args=['--no-sandbox'])
  page=browser.new_page(viewport={'width':1200,'height':850});page.on('pageerror',lambda e:errors.append(str(e)))
  page.set_content('''<!doctype html><html lang="en"><body><h1>AnchorCast · Audio recorder component test</h1><p>Synthetic PCM and simulated WebAudio / Electron bridge. Real local MP3 encoding.</p><div style="width:220px"><button id="recordBtn">Start Transcript (fixture)</button><button id="sermonAudioBtn" class="sermon-audio-launch">● Record Audio</button></div></body></html>''')
  page.add_style_tag(content=(ROOT/'src/renderer/css/sermon-audio.css').read_text())
  page.add_style_tag(content='body{background:#0c1220;color:#e5eaf4;font:14px Arial;padding:26px}button{background:#162134;color:#e5eaf4;border:1px solid #506078;border-radius:8px;padding:9px}dialog{color:#e5eaf4}')
  page.expose_function('nativeAudioRPC',rpc)
  page.add_script_tag(content='''const State={settings:{microphoneId:'default'},isRecording:true};
  window.testTrackStops=0;window.nativeFault=null;window.stopRequested=null;
  const bridge={};for(const m of ['info','permission','begin','append','finish','saveCopy','openFolder'])bridge[m]=d=>nativeAudioRPC(m,m==='append'?{...d,pcm:Array.from(d.pcm)}:d);
  bridge.onFault=fn=>{window.nativeFault=fn};bridge.onStopRequest=fn=>{window.stopRequested=fn};window.electronAPI={sermonAudio:bridge};
  window.AudioWorkletProcessor=class{constructor(){this.port={postMessage:data=>this.dispatch?.(data)};}};
  window.registerProcessor=(_name,C)=>{window.TestProcessor=C};
  window.AudioWorkletNode=class{
    constructor(){this.processor=new TestProcessor();this.port={onmessage:null,postMessage:data=>queueMicrotask(()=>this.processor.port.onmessage({data}))};this.processor.dispatch=data=>queueMicrotask(()=>this.port.onmessage?.({data}));this.phase=0;}
    connect(){this.interval=setInterval(()=>{const a=new Float32Array(8192);for(let i=0;i<a.length;i++)a[i]=.25*Math.sin(2*Math.PI*440*this.phase++/48000);this.processor.process([[a]],[[new Float32Array(8192)]]);},171);}
    disconnect(){clearInterval(this.interval);}
  };
  window.AudioContext=class{
    constructor(){this.sampleRate=48000;this.state='running';this.audioWorklet={addModule:async url=>{window.moduleURL=url}};this.destination={};}
    async resume(){this.state='running'}async close(){this.state='closed'}
    createMediaStreamSource(){return {connect(){},disconnect(){}};}
  };
  Object.defineProperty(navigator,'mediaDevices',{configurable:true,value:{getUserMedia:async()=>{const track={onended:null,stop(){testTrackStops++}};window.currentFakeTrack=track;return {getTracks:()=>[track],getAudioTracks:()=>[track]}}}});
  ''')
  for script in ['sermon-audio-worklet.js','sermon-audio.js','sermon-audio-ui.js']:page.add_script_tag(content=(ROOT/'src/renderer/js'/script).read_text())
  page.evaluate('document.dispatchEvent(new Event("DOMContentLoaded"))');page.wait_for_timeout(150)
  def check(name,expr):
   assert page.evaluate(expr),name
   checks.append(name)
  check('No audio starts on app launch','!document.querySelector(".sermon-audio-launch.is-recording")')
  page.locator('#sermonAudioBtn').click();page.wait_for_timeout(100)
  check('Opening controls does not begin recording','document.querySelector("#sermonAudioDialog").open && document.querySelector("#sermonAudioState").textContent === "Ready"')
  page.locator('#sermonAudioStart').click();page.wait_for_function('document.querySelector("#sermonAudioState").textContent.includes("Recording")')
  page.wait_for_timeout(1600)
  check('Meter displays captured synthetic PCM','document.querySelector("#sermonAudioLevel").value > 0')
  check('Worklet source is loaded by recorder','moduleURL === "js/sermon-audio-worklet.js"')
  check('Transcription state is independent','State.isRecording === true')
  check('Cannot start a second simultaneous recording','document.querySelector("#sermonAudioStart").disabled')
  page.screenshot(path=str(OUT/'recording.png'))
  page.locator('#sermonAudioPause').click();page.wait_for_timeout(300);paused=page.locator('#sermonAudioElapsed').inner_text();page.wait_for_timeout(1300)
  assert page.locator('#sermonAudioElapsed').inner_text()==paused;checks.append('Paused time is excluded from elapsed capture')
  check('Pausing audio leaves transcript active','State.isRecording === true')
  page.locator('#sermonAudioPause').click();page.wait_for_timeout(1000)
  page.locator('#sermonAudioMinimize').click();page.wait_for_timeout(700)
  check('Minimizing controls does not stop audio','document.querySelector("#sermonAudioBtn").classList.contains("is-recording") && !document.querySelector("#sermonAudioDialog").open')
  page.locator('#sermonAudioBtn').click();page.locator('#sermonAudioStop').click();page.wait_for_function('document.querySelector("#sermonAudioState").textContent === "Saved"',timeout=25000);page.wait_for_timeout(200)
  check('MP3 is listed after Stop and Save','document.querySelector("#sermonAudioFiles").value.endsWith(".mp3")')
  check('Save MP3 As is enabled','!document.querySelector("#sermonAudioCopy").disabled')
  check('Recording indicator ends','!document.querySelector("#sermonAudioBtn").classList.contains("is-recording")')
  check('Stopping audio does not stop transcript','State.isRecording === true')
  check('Own microphone track is stopped','testTrackStops>0')
  file=next(AUDIO.glob('*.mp3'));probe=json.loads(subprocess.check_output(['ffprobe','-v','error','-show_streams','-show_format','-of','json',str(file)]))
  assert probe['streams'][0]['codec_name']=='mp3' and probe['streams'][0]['channels']==1;checks.append('End-to-end synthetic recording is a real mono MP3')
  duration=float(probe['format']['duration']);assert 2<duration<5;checks.append('MP3 duration excludes pause')
  page.locator('#sermonAudioCopy').click();page.wait_for_timeout(100);assert file.exists();checks.append('Cancelling Save As preserves stored recording')
  page.locator('#sermonAudioFolder').click();page.wait_for_timeout(100);assert rpc('state')['opened']==1;checks.append('Open Recordings invokes folder action')
  page.screenshot(path=str(OUT/'saved.png'))
  # Guarded Close uses the production UI/controller and real local encoder.
  page.locator('#sermonAudioStart').click();page.wait_for_function('document.querySelector("#sermonAudioState").textContent.includes("Recording")');page.wait_for_timeout(700)
  page.locator('#sermonAudioClose').click()
  check('X asks before stopping a real recording','document.querySelector("#sermonAudioDialog").open && document.querySelector("#sermonAudioCloseDialog").open && document.querySelector("#sermonAudioBtn").classList.contains("is-recording")')
  assert rpc('state')['active'];checks.append('X leaves native encoder active before confirmation')
  page.locator('#sermonAudioCloseCancel').click()
  check('Cancel Close preserves the real recording','!document.querySelector("#sermonAudioCloseDialog").open && document.querySelector("#sermonAudioDialog").open')
  page.locator('#sermonAudioClose').click();page.locator('#sermonAudioCloseSave').click()
  page.wait_for_function('!document.querySelector("#sermonAudioDialog").open',timeout=25000)
  check('Confirmed Close waits for saved state','document.querySelector("#sermonAudioState").textContent === "Saved" && !document.querySelector("#sermonAudioCloseDialog").open')
  assert not rpc('state')['active'];checks.append('Confirmed Close finalizes native encoder')
  assert len(list(AUDIO.glob('*.mp3')))==2;checks.append('Stop Save and Close preserves both real MP3 files')
  page.locator('#sermonAudioBtn').click();page.wait_for_timeout(120)
  check('Restore after Close shows Saved without starting microphone','document.querySelector("#sermonAudioState").textContent === "Saved" && !document.querySelector("#sermonAudioBtn").classList.contains("is-recording")')
  page.evaluate('()=>{navigator.mediaDevices.getUserMedia=async()=>{throw new DOMException("Denied","NotAllowedError")}}')
  page.locator('#sermonAudioStart').click();page.wait_for_function('document.querySelector("#sermonAudioState").textContent === "Needs attention"')
  check('Permission failure is actionable and allows retry','document.querySelector("#sermonAudioStatus").textContent.includes("access denied") && !document.querySelector("#sermonAudioStart").disabled')
  assert not rpc('state')['active'];checks.append('Denied permission does not create native recording')
  page.evaluate('()=>{window.lateStopped=0;navigator.mediaDevices.getUserMedia=()=>new Promise(resolve=>window.resolveMic=()=>resolve({getTracks:()=>[{stop:()=>lateStopped++}]}))}')
  page.locator('#sermonAudioStart').click();page.wait_for_function('!!window.resolveMic');page.locator('#sermonAudioStop').click();page.evaluate('resolveMic()');page.wait_for_function('document.querySelector("#sermonAudioState").textContent === "Ready"')
  check('Cancel releases a microphone returned after cancellation','lateStopped > 0');assert not rpc('state')['active'];checks.append('Cancel leaves no native capture running')
  page.set_viewport_size({'width':620,'height':650});page.screenshot(path=str(OUT/'narrow.png'))
  check('Dialog fits narrow viewport','document.querySelector("#sermonAudioDialog").getBoundingClientRect().right<=innerWidth')
  assert not errors,errors;checks.append('No browser script errors')
  browser.close()
finally:
 backend.terminate();backend.wait(timeout=30)
result={'checks':len(checks),'passed':checks,'mp3Probe':probe,'limitations':['Synthetic PCM','WebAudio, microphone permissions and Electron bridge simulated','Real Linux system FFmpeg; npm-downloaded platform binaries not tested','No native Windows/macOS installer or physical microphone/projector test']}
(OUT/'results.json').write_text(json.dumps(result,indent=2));print(json.dumps({'passed':len(checks),'mp3Duration':duration,'errors':errors}))
