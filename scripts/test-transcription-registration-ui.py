"""Isolated Chromium UI checks of the actual recording code and click handlers.
Electron IPC, microphone input, speech providers and unrelated app UI are mocked.
Requires playwright + Chromium for development testing only.
"""
import json
import os
import shutil
from pathlib import Path
from playwright.sync_api import sync_playwright

ROOT = Path(__file__).resolve().parents[1]
OUT = ROOT / 'test-results' / 'transcription-registration'
OUT.mkdir(parents=True, exist_ok=True)
SOURCE = (ROOT / 'src/renderer/js/app.js').read_text()

def section(start, end):
    a = SOURCE.index(start)
    return SOURCE[a:SOURCE.index(end, a + len(start))]

core = section('let recognition = null;', '// ── Client-side Biblical word corrections')
providers = section('let _deepgramStartGeneration = 0;', '// ── Old toggle aliases')
listeners = section('  // Transcript\n', '  // Preview panel\n')
fixture = '''<!doctype html><html lang="en"><head><meta charset="utf-8"><title>AnchorCast transcription gate test</title>
<style>body{background:#10131c;color:#edf1f7;font:15px system-ui;margin:30px}button{font:inherit;padding:10px;margin:4px}button:focus-visible{outline:3px solid #8fcbff;outline-offset:3px}dialog::backdrop{background:#0009}#transcriptBody{border:1px solid #454858;padding:20px}</style></head><body>
<h1>Transcription controls — component test</h1><div id="transcriptBody"><div class="empty-state">Press Start Transcript to begin.</div></div>
<button id="recordBtn">▶ Start Transcript</button><button id="audioUploadBtn">🎵 File</button>
<button id="clearTranscriptBtn">Clear</button><button id="exportTranscriptBtn">Export</button><button id="basicFeatureBtn">Basic feature</button>
<input id="audioFileInput" type="file" hidden><div><input id="manualInput" aria-label="Manual test text"></div><div id="micLevels"></div>
</body></html>'''
mocks = '''(mode) => {
 window.testMode=mode;window.testRegistered=false;window.calls={checks:0,mic:0,tracksStopped:0,sockets:0,pcm:0,autosaves:0,opens:0,files:0,basic:0,toasts:[],lines:[]};
 window.State={isRecording:false,whisperLocalReady:true,whisperSource:'local',settings:{deepgramKey:'test-key',openAiKey:'test-key'},transcriptLines:[{text:'Existing transcript'}]};
 window.electronAPI={
  getRegistrationStatus:async()=>{calls.checks++;if(testMode==='pending')return new Promise(r=>window.finishStatus=r);if(testMode==='error')throw Error('IPC failed');return {registered:testRegistered};},
  openRegistrationWindow:async()=>{calls.opens++;if(testMode==='open-error')return {success:false,error:'Please try Help → Registration.'};return {success:true};},
  pushAudioPcm:async()=>{calls.pcm++;return testRegistered?undefined:{blocked:true,code:'REGISTRATION_REQUIRED'};},
  onTranscript:()=>()=>{},setTranscriptUnsaved:()=>{},setWhisperSource:async()=>({source:State.whisperSource})
 };
 Object.defineProperty(navigator,'mediaDevices',{configurable:true,value:{getUserMedia:async()=>{calls.mic++;return {getTracks:()=>[{stop:()=>calls.tracksStopped++}]};}}});
 window.AudioContext=class {constructor(){this.sampleRate=16000;this.audioWorklet={addModule:async()=>{}};}createMediaStreamSource(){return {connect(){},disconnect(){}};}createAnalyser(){return {fftSize:0,frequencyBinCount:8,getByteTimeDomainData(buf){buf.fill(135);}};}close(){return Promise.resolve();}};
 window.AudioWorkletNode=class {constructor(){window.lastWorklet=this;this.port={};}disconnect(){}};
 window.WebSocket=class {constructor(url){this.url=url;this.readyState=1;calls.sockets++;window.lastSocket=this;}close(){this.readyState=3;}send(){}static OPEN=1;};
 window.toast=t=>calls.toasts.push(t);window.removeInterim=()=>{};window.startMicAnimation=()=>{};window.stopMicAnimation=()=>{};
 window._startTranscriptAutosave=()=>calls.autosaves++;window._stopTranscriptAutosave=()=>{};window.saveTranscriptHistory=async()=>{};
 window._showWhisperSetupBanner=()=>calls.toasts.push('setup');window.pushTranscriptLine=t=>calls.lines.push(t);window.updateInterim=()=>{};
 window.clearTranscript=()=>{};window.exportTranscript=()=>{};
 document.getElementById('audioFileInput').click=()=>calls.files++;
 document.getElementById('basicFeatureBtn').onclick=()=>calls.basic++;
}'''
results = []
def check(name, condition):
    assert condition, name
    results.append({'name': name, 'passed': True})
    print('PASS', name)
with sync_playwright() as p:
    browser = p.chromium.launch(executable_path=os.environ.get('CHROMIUM_EXECUTABLE') or shutil.which('chromium'), headless=True, args=['--no-sandbox'])
    page = browser.new_page(viewport={'width':950,'height':680})
    errors=[]
    page.on('pageerror', lambda e: errors.append(str(e)))
    def load(mode='normal', registered=False, provider='local'):
        page.goto('about:blank')
        page.set_content(fixture)
        page.evaluate(mocks, mode)
        page.evaluate('([r,p])=>{testRegistered=r;State.whisperSource=p;}',[registered,provider])
        page.add_script_tag(content=core+'\n'+providers+'\n'+listeners)
    def state():
        return page.evaluate('({recording:State.isRecording,button:document.getElementById("recordBtn").textContent,calls})')
    for provider in ['local','deepgram','cloud']:
        load(provider=provider)
        page.locator('#recordBtn').click()
        page.locator('#transcriptionRegistrationDialog[open]').wait_for()
        s=state()
        check(f'{provider}: Start click prompts without recording, mic, socket, PCM, or autosave',not s['recording'] and s['calls']['mic']==s['calls']['sockets']==s['calls']['pcm']==s['calls']['autosaves']==0 and s['button']=='▶ Start Transcript')
        check(f'{provider}: Register now is visible, enabled and initially focused',page.locator('#transcriptionRegistrationOpen').is_enabled() and page.evaluate('document.activeElement.id')=='transcriptionRegistrationOpen')
        page.locator('#transcriptionRegistrationDismiss').click()
        check(f'{provider}: Not now closes only the prompt and returns focus',not page.locator('#transcriptionRegistrationDialog').is_visible() and page.evaluate('document.activeElement.id')=='recordBtn')
        page.locator('#basicFeatureBtn').click()
        check(f'{provider}: basic controls remain usable',page.evaluate('calls.basic')==1)
    load();page.locator('#recordBtn').click();page.locator('#transcriptionRegistrationOpen').click()
    check('Register now invokes existing Electron registration window bridge',page.evaluate('calls.opens')==1 and not page.locator('#transcriptionRegistrationDialog').is_visible())
    check('Opening registration does not automatically start the microphone',page.evaluate('calls.mic')==0)
    page.evaluate('testRegistered=true');page.locator('#recordBtn').click();page.wait_for_function('calls.mic===1')
    check('Activation is recognized on next Start click without restarting app',page.evaluate('State.isRecording') and state()['button']=='⏹ Stop Transcript')
    page.locator('#recordBtn').click()
    check('Stop remains usable and releases microphone tracks',not page.evaluate('State.isRecording') and page.evaluate('calls.tracksStopped')==1)
    for provider in ['local','deepgram','cloud']:
        load(registered=True,provider=provider);page.locator('#recordBtn').click();page.wait_for_function('!!(window.lastWorklet && lastWorklet.port.onmessage)')
        check(f'registered {provider}: actual PCM setup starts once',page.evaluate('calls.mic')==1 and page.evaluate('State.isRecording'))
        page.evaluate("lastWorklet.port.onmessage({data:new Float32Array([0.1,0.2])})")
        if provider=='deepgram':
            check('registered Deepgram opens streaming socket and does not send PCM to main',page.evaluate('calls.sockets')==1 and page.evaluate('calls.pcm')==0)
        else:
            check(f'registered {provider}: worklet sends PCM through the existing bridge',page.evaluate('calls.pcm')==1)
        page.locator('#recordBtn').click()
    load('error');page.locator('#recordBtn').click();page.locator('#transcriptionRegistrationDialog[open]').wait_for()
    check('Failed IPC status check is explained without microphone access','Unable to check' in page.locator('#transcriptionRegistrationTitle').inner_text() and page.evaluate('calls.mic')==0)
    page.keyboard.press('Escape')
    check('Escape closes registration prompt and returns focus',not page.locator('#transcriptionRegistrationDialog').is_visible() and page.evaluate('document.activeElement.id')=='recordBtn')
    load('open-error');page.locator('#recordBtn').click();page.locator('#transcriptionRegistrationOpen').click()
    check('Registration-window failure stays visible and retry button is enabled','Help → Registration' in page.locator('#transcriptionRegistrationStatus').inner_text() and page.locator('#transcriptionRegistrationOpen').is_enabled())
    load();page.locator('#audioUploadBtn').click();page.locator('#transcriptionRegistrationDialog[open]').wait_for()
    check('Audio File click is gated before the file chooser opens',page.evaluate('calls.files')==0)
    page.locator('#transcriptionRegistrationDismiss').click();page.locator('#manualInput').fill('Do not erase me');page.locator('#manualInput').press('Enter');page.locator('#transcriptionRegistrationDialog[open]').wait_for()
    check('Manual transcript entry cannot start recording when unregistered',not page.evaluate('State.isRecording') and page.locator('#manualInput').input_value()=='Do not erase me' and page.evaluate('calls.lines.length')==0)
    load('pending');page.locator('#recordBtn').dblclick();page.wait_for_function('typeof window.finishStatus === "function"')
    check('Repeated Start clicks during pending status check do not start anything',page.evaluate('calls.mic')==0 and page.evaluate('calls.checks')==1)
    page.evaluate("testMode='normal';testRegistered=true;finishStatus({registered:true})")
    page.wait_for_function('calls.mic===1')
    check('Only one microphone is opened after pending check resolves',page.evaluate('calls.mic')==1)
    page.locator('#recordBtn').click()
    load(registered=True);page.locator('#recordBtn').click();page.wait_for_function('!!(window.lastWorklet && lastWorklet.port.onmessage)')
    page.evaluate("testRegistered=false;lastWorklet.port.onmessage({data:new Float32Array([0.1,0.2])})")
    page.locator('#transcriptionRegistrationDialog[open]').wait_for()
    check('Blocked backend result stops capture and displays registration prompt',not page.evaluate('State.isRecording') and page.evaluate('calls.tracksStopped')==1)
    check('Existing transcript text remains untouched after block',page.evaluate("State.transcriptLines[0].text")=='Existing transcript')
    load();page.locator('#recordBtn').click();page.locator('#transcriptionRegistrationDialog[open]').wait_for()
    page.locator('#transcriptionRegistrationDialog').screenshot(path=str(OUT/'registration-required.png'))
    page.set_viewport_size({'width':390,'height':700})
    box=page.locator('#transcriptionRegistrationDialog').bounding_box()
    check('Prompt fits small window without horizontal overflow',box['x']>=0 and box['x']+box['width']<=390)
    page.locator('#transcriptionRegistrationDialog').screenshot(path=str(OUT/'registration-required-narrow.png'))
    check('No JavaScript exceptions in isolated UI checks',errors==[])
    browser.close()
(OUT/'ui-results.json').write_text(json.dumps({'total':len(results),'passed':len(results),'errors':errors,'checks':results},indent=2))
