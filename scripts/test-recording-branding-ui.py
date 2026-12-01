"""Chromium UI tests. Voice/IPC/microphone responses are simulated; no real TTS calls.
Exercises the full Settings HTML and the production recorder/finishing dialogs.
"""
import functools, http.server, json, os, subprocess, threading, re
from pathlib import Path
from urllib.parse import urlparse, unquote
import mimetypes
from playwright.sync_api import sync_playwright
ROOT = Path(__file__).resolve().parents[1]
OUT = ROOT/'test-results'/'v8-recording'; OUT.mkdir(parents=True, exist_ok=True)
DEFAULTS=json.loads(subprocess.check_output(['node','-e',"console.log(JSON.stringify(require('./src/recording-branding-config').defaults()))"],cwd=ROOT))
class Quiet(http.server.SimpleHTTPRequestHandler):
    def log_message(self,*args):pass
handler=functools.partial(Quiet,directory=str(ROOT/'src/renderer'))
server=http.server.ThreadingHTTPServer(('127.0.0.1',0),handler); threading.Thread(target=server.serve_forever,daemon=True).start()
checks=[];errors=[]
MOCK=r'''
window.TEST_DEFAULTS=DEFAULTS_JSON;
window.testState={success:true,revision:0,config:structuredClone(TEST_DEFAULTS),keyAvailable:true,samples:{introText:TEST_DEFAULTS.introText,outroText:TEST_DEFAULTS.outroText},clips:{intro:{ready:false,voiceCurrent:false,exists:false,state:'Not prepared'},outro:{ready:false,voiceCurrent:false,exists:false,state:'Not prepared'}},hasCustomMusic:false};
window.calls={get:0,save:0,generate:0,compose:0,prepare:0,settings:0,stop:0};
window.listeners={changed:[],progress:[],open:[]};
const snapshot=()=>structuredClone(testState);
window.brandingBridge={
 get:async()=>{calls.get++;return snapshot()},
 save:async d=>{calls.save++;if(d.revision!==testState.revision)return {success:false,error:'Recording settings changed'};testState.config=structuredClone(d.config);testState.revision++;return snapshot()},
 generate:async d=>{calls.generate++;if(testState.config[d.slot+'Text'].includes('[phone number]')&&!testState.config.phone)return {success:false,error:'Fill in or remove these placeholders: [phone number]'}; if(window.nextGenerateFailure){window.nextGenerateFailure=false;return {success:false,error:'Speech service unavailable. Previous audio retained.'}}testState.clips[d.slot]={exists:true,voiceCurrent:true,ready:true,source:'openai',seconds:32,state:'Ready to reuse'};testState.revision++;return snapshot()},
 prepare:async d=>{calls.prepare++;testState.clips[d.slot].ready=true;testState.clips[d.slot].state='Ready to reuse';testState.revision++;return snapshot()},
 importVoice:async()=>({success:true,cancelled:true}),importMusic:async()=>({success:true,cancelled:true}),
 preview:async()=>({success:true,bytes:new Uint8Array([0,1,2])}),previewMusic:async()=>({success:true,bytes:new Uint8Array([0,1,2])}),
 compose:async d=>{calls.compose++;window.composeArgs=d;return new Promise(resolve=>{window.finishCompose=(ok=true)=>resolve(ok?{success:true,saved:true,name:'Message-fixture.mp3',path:'TEST/Exports/Message-fixture.mp3'}:{success:false,error:'Export cancelled. Original recording unchanged.'})})},
 cancel:async()=>{window.finishCompose?.(false);return {success:true,cancelled:true}},
 openSettings:async()=>{calls.settings++;return {success:true}},openExports:async()=>({success:true}),saveExportAs:async()=>({success:true,cancelled:true}),
 onChanged:f=>listeners.changed.push(f),onProgress:f=>listeners.progress.push(f),onOpenRecording:f=>listeners.open.push(f)
};
const general={confidenceThreshold:.75,displayMode:'manual'};
window.electronAPI=new Proxy({isWeb:false,recordingBranding:brandingBridge,getSettings:async()=>structuredClone(general),saveSettings:async d=>{Object.assign(general,d);return {success:true}},
 getSettingsOpenParams:async()=>null,getAppInfo:async()=>({version:'8.0.0',platform:'win32 (simulated)'}),getInstalledVersions:async()=>({KJV:true}),getNetworkAdapters:async()=>[],getDisplays:async()=>[],getFonts:async()=>[],getSystemFonts:async()=>[],
 getRegistrationStatus:async()=>({registered:false,activated:false}),getRemoteInfo:async()=>({running:false}),getScreenInfo:async()=>[],ndiStatus:async()=>({status:'stopped'}),on:()=>()=>{},loadAdaptiveMemory:async()=>({rules:[],vocab:[],profiles:[],learningQueue:[]})},
 {get(t,k){if(k in t)return t[k];return async()=>({})}});
Object.defineProperty(navigator,'mediaDevices',{value:{enumerateDevices:async()=>[]},configurable:true});
'''.replace('DEFAULTS_JSON',json.dumps(DEFAULTS))
try:
 with sync_playwright() as p:
  browser=p.chromium.launch(executable_path=os.getenv('CHROMIUM_PATH','/usr/bin/chromium'),headless=True,args=['--no-sandbox'])
  page=browser.new_page(viewport={'width':1000,'height':860})
  page.on('pageerror',lambda e:errors.append(str(e)))
  page.route('**/*',lambda r:r.abort())
  page.add_script_tag(content=MOCK)
  html=(ROOT/'src/renderer/settings.html').read_text()
  def inline_script(m):
   file=ROOT/'src/renderer'/m.group(1)
   return '<script>'+file.read_text()+'</script>' if file.exists() else ''
  html=re.sub(r'<script[^>]*src="([^"\s]+)"[^>]*></script>',inline_script,html)
  def inline_style(m):
   file=ROOT/'src/renderer'/m.group(1)
   return '<style>'+file.read_text()+'</style>' if file.exists() else ''
  html=re.sub(r'<link[^>]*href="(css/[^"\s]+)"[^>]*>',inline_style,html)
  page.set_content(html);page.wait_for_selector('#rb-introText',state='attached')
  page.locator('.sidebar-item[data-section="audio"]').click();page.locator('.mod-tab').filter(has_text='Recording').click()
  def check(name,expr):
   assert page.evaluate(expr), name
   checks.append(name)
  check('Recording tab is integrated into Audio & AI',"document.querySelector('#pane-audio-recording').classList.contains('active')")
  check('Only one recording tab is active',"document.querySelectorAll('.mod-tab.active').length===1 && document.querySelector('.mod-tab.active').textContent==='Recording'")
  check('Generic introduction sample loaded',"document.querySelector('#rb-introText').value===TEST_DEFAULTS.introText && !document.querySelector('#rb-introText').value.includes('Lighthouse Fremont')")
  check('Generic closing and blank contact fields loaded',"document.querySelector('#rb-outroText').value===TEST_DEFAULTS.outroText && document.querySelector('#rb-phone').value==='' ")
  check('Formal male preset and Onyx default',"document.querySelector('#rb-voice').value==='onyx' && document.querySelector('#rb-instructions').value.includes('formal, warm male')")
  check('No voice generation on opening settings','calls.generate===0')
  check('Preview disabled until prepared',"document.querySelector('#rb-intro-preview').disabled")
  page.screenshot(path=str(OUT/'recording-settings-desktop.png'))
  page.locator('#rb-intro-generate').click();page.wait_for_timeout(100)
  check('Generate requires explicit consent',"calls.generate===0 && document.querySelector('#rbStatus').textContent.includes('consent')")
  page.locator('#rbConsent').check();page.locator('#rb-intro-generate').click();page.wait_for_timeout(150)
  check('Generate invokes provider only once after explicit click',"calls.generate===1 && !document.querySelector('#rb-intro-preview').disabled")
  page.locator('#rb-outroText').fill('Contact [phone number], [email address], [platform] @[handle].')
  page.locator('#rb-outro-generate').click();page.wait_for_timeout(100)
  check('Missing contact placeholders reported',"document.querySelector('#rbStatus').textContent.includes('placeholders')")
  for key,value in [('phone','510 555 0100'),('email','info@example.test'),('platform','YouTube'),('handle','lighthouse-test')]:page.locator('#rb-'+key).fill(value)
  check('Editing text/contact disables old preview before save',"document.querySelector('#rb-intro-preview').disabled")
  page.locator('#rbSave').click();page.wait_for_timeout(150)
  check('Recording save persists selected voice and contact values',"testState.config.email==='info@example.test' && testState.config.voice==='onyx' && calls.save===2")
  page.locator('#rb-outro-generate').click();page.wait_for_timeout(150)
  check('Closing prepared from configured settings',"testState.clips.outro.ready && !document.querySelector('#rb-outro-preview').disabled")
  generated=page.evaluate('calls.generate')
  page.locator('#rb-musicVolume').fill('22');page.locator('#rbSave').click();page.wait_for_timeout(120)
  page.locator('#rb-intro-mix').click();page.wait_for_timeout(150)
  check('Rebuild mix does not regenerate paid voice',f'calls.generate==={generated} && calls.prepare===1')
  page.evaluate('window.nextGenerateFailure=true');page.locator('#rb-intro-generate').click();page.wait_for_timeout(150)
  check('Provider error leaves previous clip and controls available',"testState.clips.intro.ready && !document.querySelector('#rb-intro-generate').disabled && document.querySelector('#rbStatus').textContent.includes('unavailable')")
  page.locator('#rb-intro-import').click();page.wait_for_timeout(80)
  check('Imported assets require explicit permission acknowledgement',"document.querySelector('#rbStatus').textContent.includes('permission')")
  page.locator('#rbImportPermission').check();page.locator('#rb-intro-import').click();page.wait_for_timeout(120)
  check('Cancelled import retains previous clip',"testState.clips.intro.ready && document.querySelector('#rbStatus').textContent.includes('cancelled')")
  page.evaluate("listeners.open.forEach(f=>f())")
  check('Open Recording settings IPC selects correct tab',"document.querySelector('#pane-audio-recording').classList.contains('active')")
  check('Consent wording no longer promises a spoken preface', "document.querySelector('#rbConsent').parentElement.textContent.includes('Only the text in the selected script is spoken') && !document.querySelector('#rbConsent').parentElement.textContent.includes('Each generated clip includes')")
  check('Settings show a non-spoken listener-disclosure reminder', "document.querySelector('#rbPublishingNote').textContent.includes('Listener notice — not spoken') && document.querySelector('#rbPublishingNote').textContent.includes('episode description')")
  before_samples=page.evaluate('calls.generate')
  for slot in ['intro','outro']:
   custom='A custom '+slot+' that must be kept unless confirmed.'
   page.locator('#rb-'+slot+'Text').fill(custom)
   page.once('dialog',lambda d:d.dismiss());page.locator('#rb-'+slot+'-sample').click()
   check(slot+' sample replacement can be cancelled', 'document.querySelector('+json.dumps('#rb-'+slot+'Text')+').value==='+json.dumps(custom))
   page.once('dialog',lambda d:d.accept());page.locator('#rb-'+slot+'-sample').click()
   check(slot+' sample replacement is explicit and restores the generic script', 'document.querySelector('+json.dumps('#rb-'+slot+'Text')+').value===TEST_DEFAULTS.'+slot+'Text')
  check('Loading sample text does not call the speech provider',f'calls.generate==={before_samples}')
  page.locator('#rbSave').click();page.wait_for_timeout(100)
  page.evaluate("for(const slot of ['intro','outro']){testState.clips[slot]={ready:false,voiceCurrent:false,exists:true,needsRegeneration:true,source:'openai',state:'Generate voice again — remove old spoken preface'};}listeners.changed.forEach(f=>f())")
  page.wait_for_timeout(120)
  for slot in ['intro','outro']:
   check(slot+' legacy narration must regenerate rather than rebuild a prefaced mix',"document.querySelector('#rb-"+slot+"-state').textContent.includes('Generate voice again') && document.querySelector('#rb-"+slot+"-preview').disabled && document.querySelector('#rb-"+slot+"-mix').disabled && !document.querySelector('#rb-"+slot+"-generate').disabled")
  page.locator('#rb-introText').scroll_into_view_if_needed();page.screenshot(path=str(OUT/'script-only-settings.png'))
  page.set_viewport_size({'width':680,'height':600});page.locator('#rb-introText').scroll_into_view_if_needed();page.screenshot(path=str(OUT/'recording-settings-680.png'))
  check('Settings controls fit standard small options window',"document.querySelector('#rb-introText').getBoundingClientRect().right < innerWidth && document.querySelector('#rb-introText').getBoundingClientRect().left>0")
  check('Version in actual Options chrome is 8.0.0',"document.querySelector('#versionInfo').textContent.includes('8.0.0')")
  # Integration: production recorder UI + production finish dialog; deterministic save/mic double.
  pane=browser.new_page(viewport={'width':1060,'height':850});pane.on('pageerror',lambda e:errors.append(str(e)));pane.set_content('<!doctype html><html lang="en"><body><h1>AnchorCast · Audio finishing</h1><p>Component test — simulated microphone and generated speech.</p><button id="sermonAudioBtn" class="sermon-audio-launch">Record Audio</button></body></html>')
  pane.add_style_tag(content='body{background:#09101d;color:#e5eef8;font:14px Arial;padding:24px}#sermonAudioBtn{width:220px}')
  for f in ['sermon-audio.css','recording-branding.css']:pane.add_style_tag(content=(ROOT/'src/renderer/css'/f).read_text())
  pane.add_script_tag(content=MOCK)
  pane.add_script_tag(content=r'''
  const State={settings:{microphoneId:'default'},isRecording:true};
  window.rawSaved=false;
  for(const s of ['intro','outro'])testState.clips[s]={ready:true,voiceCurrent:true,exists:true,state:'Ready to reuse',source:'openai',seconds:32};
  electronAPI.sermonAudio={info:async()=>({success:true,available:true,recordings:rawSaved?[{name:'Sermon-fixture.mp3',bytes:100000}]:[]}),onStopRequest:f=>window.stopRequest=f,onFault:f=>window.fault=f,openFolder:async()=>({success:true}),saveCopy:async()=>({success:true,cancelled:true})};
  window.SermonAudioRecorder=class{
   constructor(o){this.onChange=o.onChange;this.state='idle';this.seconds=0;this.message='';this.saved=null;window.recorderFixture=this;}
   emit(){this.onChange({state:this.state,seconds:this.seconds,peak:.15,message:this.message,saved:this.saved})}
   async start(){this.state='recording';this.saved=null;this.seconds=41;this.emit()}
   pause(){this.state=this.state==='recording'?'paused':'recording';this.emit()}
   async stop(){calls.stop++;this.state='stopping';this.emit();await new Promise(r=>setTimeout(r,50));window.rawSaved=true;this.saved={name:'Sermon-fixture.mp3',saved:true,interrupted:false};this.state='saved';this.message='Saved original recording';this.emit()}
  };
  ''')
  for f in ['recording-branding-ui.js','sermon-audio-ui.js']:pane.add_script_tag(content=(ROOT/'src/renderer/js'/f).read_text())
  pane.evaluate('document.dispatchEvent(new Event("DOMContentLoaded"))')
  def checkp(name,expr):
   assert pane.evaluate(expr),name
   checks.append(name)
  pane.locator('#sermonAudioBtn').click();pane.locator('#sermonAudioStart').click();pane.locator('#sermonAudioMinimize').click()
  checkp('Minimize still records without opening a finish dialog',"recorderFixture.state==='recording' && !document.querySelector('#sermonAudioDialog').open && !document.querySelector('#recordingFinishDialog')")
  pane.locator('#sermonAudioBtn').click();pane.locator('#sermonAudioStop').click();pane.wait_for_selector('#recordingFinishDialog[open]')
  checkp('Raw recording finishes before optional prompt opens',"rawSaved && recorderFixture.state==='saved'")
  checkp('Intro and closing are explicitly opt-in',"!document.querySelector('#rbFinishIntro').checked && !document.querySelector('#rbFinishOutro').checked && document.querySelector('#rbFinishCreate').disabled")
  pane.screenshot(path=str(OUT/'finish-optional-prompt.png'))
  pane.locator('#rbFinishKeep').click()
  checkp('Keep original creates no duplicate and returns to recorder',"calls.compose===0 && !document.querySelector('#recordingFinishDialog').open && document.querySelector('#sermonAudioDialog').open")
  pane.wait_for_timeout(100);pane.locator('#sermonAudioBrand').click();pane.wait_for_selector('#recordingFinishDialog[open]');pane.locator('#rbFinishIntro').check()
  checkp('Intro-only choice enabled',"!document.querySelector('#rbFinishCreate').disabled && document.querySelector('#rbFinishFlow').textContent.startsWith('Introduction')")
  pane.locator('#rbFinishCreate').click();pane.wait_for_timeout(100)
  checkp('One explicit export request and no duplicate click while processing',"calls.compose===1 && composeArgs.intro===true && composeArgs.outro===false && document.querySelector('#rbFinishCreate').disabled")
  pane.locator('#rbFinishCancel').click();pane.wait_for_timeout(100)
  checkp('Explicit Cancel closes the optional export and retains raw audio',"rawSaved && !document.querySelector('#recordingFinishDialog').open")
  pane.locator('#sermonAudioBrand').click();pane.wait_for_selector('#recordingFinishDialog[open]');pane.wait_for_timeout(100);pane.locator('#rbFinishIntro').check();
  pane.locator('#rbFinishOutro').check();pane.locator('#rbFinishCreate').click();pane.wait_for_timeout(50);pane.evaluate('finishCompose(true)');pane.wait_for_timeout(100)
  checkp('Both clips can be added to a separate finished MP3',"composeArgs.intro && composeArgs.outro && document.querySelector('#rbFinishStatus').textContent.includes('original recording is unchanged')")
  checkp('Save finished MP3 As available after successful export',"!document.querySelector('#rbFinishCopy').hidden")
  pane.screenshot(path=str(OUT/'finished-message.png'))
  pane.locator('#rbFinishCopy').click();pane.wait_for_timeout(50)
  checkp('Cancelled Save As keeps the finished file and original',"rawSaved && document.querySelector('#recordingFinishDialog').open")
  pane.locator('#rbFinishKeep').click();pane.wait_for_timeout(100)
  pane.locator('#sermonAudioStart').click();pane.locator('#sermonAudioClose').click()
  checkp('X still asks before stopping an active recorder',"document.querySelector('#sermonAudioCloseDialog').open && recorderFixture.state==='recording'")
  pane.locator('#sermonAudioCloseSave').click();pane.wait_for_selector('#recordingFinishDialog[open]');pane.locator('#rbFinishKeep').click();pane.wait_for_timeout(100)
  checkp('Close save flow offers optional packaging then closes controls',"!document.querySelector('#sermonAudioDialog').open")
  pane.evaluate("testState.clips.intro.ready=false;testState.clips.outro.ready=false;testState.clips.intro.state='Text changed — prepare again';testState.clips.outro.state='Not prepared';void (window.testOffer=RecordingBrandingUI.offer('Sermon-fixture.mp3'))")
  pane.wait_for_timeout(100)
  checkp('Missing/stale templates cannot be selected',"document.querySelector('#rbFinishIntro').disabled && document.querySelector('#rbFinishOutro').disabled && document.querySelector('#rbFinishCreate').disabled")
  pane.locator('#rbFinishSettings').click();pane.wait_for_timeout(50)
  checkp('Missing template has direct Recording settings action','calls.settings===1')
  pane.set_viewport_size({'width':360,'height':640});pane.screenshot(path=str(OUT/'finish-360.png'))
  checkp('Finish dialog fits a narrow viewport',"document.querySelector('#recordingFinishDialog').getBoundingClientRect().width <= innerWidth")
  pane.keyboard.press('Escape');pane.wait_for_timeout(50)
  checkp('Escape dismisses optional choices without deleting raw MP3',"rawSaved && !document.querySelector('#recordingFinishDialog').open")
  checkp('Recording feature remains independent of transcription','State.isRecording===true')
  pane.set_viewport_size({'width':1060,'height':850})
  pane.evaluate("testState.clips.intro={ready:true,source:'openai',seconds:29};testState.clips.outro={ready:true,source:'imported',seconds:20};void RecordingBrandingUI.offer('Sermon-fixture.mp3')")
  pane.wait_for_timeout(120)
  checkp('Written publishing note starts hidden with no generated clip selected',"document.querySelector('#rbFinishPublishingNote').hidden")
  pane.locator('#rbFinishOutro').check()
  checkp('Imported-only audio is not falsely labelled AI-generated',"document.querySelector('#rbFinishPublishingNote').hidden")
  pane.locator('#rbFinishIntro').check()
  checkp('Selecting generated intro shows a precise written disclosure',"!document.querySelector('#rbFinishPublishingNote').hidden && document.querySelector('#rbFinishDisclosure').textContent==='The introduction voiceover is AI-generated. The sermon is the original recording.'")
  pane.evaluate("testState.clips.outro.source='openai';listeners.changed.forEach(f=>f())");pane.wait_for_timeout(100)
  checkp('Selecting both generated clips names both and excludes the sermon',"document.querySelector('#rbFinishDisclosure').textContent==='The introduction and closing voiceovers are AI-generated. The sermon is the original recording.'")
  pane.screenshot(path=str(OUT/'finish-written-notice.png'))
  pane.locator('#rbFinishIntro').uncheck()
  checkp('Closing-only selection uses closing-only disclosure wording',"document.querySelector('#rbFinishDisclosure').textContent==='The closing voiceover is AI-generated. The sermon is the original recording.'")
  checkp('Publishing note explicitly states it is not added to the audio',"document.querySelector('#rbFinishPublishingNote').textContent.includes('not added to the audio')")
  pane.locator('#rbFinishKeep').click();pane.wait_for_timeout(100)
  pane.evaluate("void RecordingBrandingUI.offer('Sermon-fixture.mp3')");pane.wait_for_timeout(100)
  checkp('Next finishing dialog does not retain an earlier disclosure selection',"document.querySelector('#rbFinishPublishingNote').hidden && !document.querySelector('#rbFinishIntro').checked && !document.querySelector('#rbFinishOutro').checked")
  pane.locator('#rbFinishKeep').click()
  assert not errors,errors;checks.append('No unhandled Chromium JavaScript errors')
  browser.close()
finally:server.shutdown()
(OUT/'results.json').write_text(json.dumps({'passed':len(checks),'checks':checks,'limitations':'Full Settings DOM and production recorder/finish UI in Chromium. Microphone, native IPC, TTS, encoder and file dialogs are simulated here; encoder covered separately with real Linux FFmpeg.'},indent=2))
print(f'{len(checks)} recording/branding UI checks passed')
