"""Chromium checks using actual feature-control markup and production functions.
Electron IPC, registration and NDI are simulated; no installer or SDK is used.
Requires development-only Python packages playwright and beautifulsoup4.
"""
import json, os, shutil
from pathlib import Path
from bs4 import BeautifulSoup
from playwright.sync_api import sync_playwright
ROOT=Path(__file__).resolve().parents[1]
OUT=ROOT/'test-results/network-registration';OUT.mkdir(parents=True,exist_ok=True)
APP=(ROOT/'src/renderer/js/app.js').read_text()
SETTINGS=(ROOT/'src/renderer/settings.html').read_text()
SHARED=(ROOT/'src/renderer/js/feature-registration.js').read_text()
def part(text,start,end):
 a=text.index(start);return text[a:text.index(end,a+len(start))]
app_source=part(APP,'// ─── REMOTE CONTROL POPOVER','let recognition = null;')+part(APP,'async function openNdiPanel()', 'function showAboutModal()')+part(APP,'function handleKeyboard(e)', '// ── Song slide navigation')
settings_source=part(SETTINGS,'async function loadRemoteStatus()', '// ── Adaptive Learning Pane')
index=BeautifulSoup((ROOT/'src/renderer/index.html').read_text(),'html.parser')
settings=BeautifulSoup(SETTINGS,'html.parser')
rows=[]
for ident in ['ndiSettToggle','settRemoteToggle']:
 row=settings.find(id=ident).find_parent(class_='toggle-row')
 rows.append(str(row)+str(row.find_next_sibling(class_='registration-feature-note')))
css=(ROOT/'src/renderer/css/app.css').read_text()+'\n'+settings.find('style').get_text()
fixture='''<!doctype html><html lang="en"><head><meta charset="utf-8"><title>AnchorCast network registration checks</title><style>'''+css+'''
body{padding:32px;overflow:auto;display:block;height:auto;background:#0b0e16;color:#e9ecf6}
.test-panel{max-width:700px;margin:auto;padding:24px;background:var(--panel,#181c28);border:1px solid #51576b;border-radius:14px}
.test-panel h1{font:700 21px system-ui;margin:0 0 12px}.test-panel>p{font:13px system-ui;color:#b0b9cc;margin-bottom:22px}
</style></head><body><section class="test-panel"><h1>AnchorCast — Feature Access</h1><p>Component test • Desktop bridge simulated</p>'''+str(index.find(id='remoteBtn'))+''.join(rows)+'''<div id="remoteCodeArea"></div><button id="basicFeature">Basic feature</button></section>'''+str(index.find(id='ndiOverlay'))+'''</body></html>'''
mocks='''({registered,mode})=>{
 window.testRegistered=registered;window.testMode=mode;window.remoteRunning=false;window.ndiRunning=false;
 window.forceBlock='';window.pendingToggle=false;window.calls={checks:0,toggles:[],ndiStarts:0,ndiStops:0,opens:0,notes:[],basic:0};window.events={};
 window.State={remoteInfo:null};window.toast=t=>calls.notes.push(t);window.alert=t=>calls.notes.push(t);
 window._copyToClipboardAnyContext=()=>{};window.openSettings=()=>{};
 window.showModal=id=>document.getElementById(id)?.classList.add('show');window.closeModal=id=>document.getElementById(id)?.classList.remove('show');
 window.remoteInfo=()=>({registered:testRegistered,registrationRequired:!testRegistered,blocked:!testRegistered,enabled:testRegistered&&remoteRunning,running:testRegistered&&remoteRunning,ip:testRegistered&&remoteRunning?'127.0.0.1':null,port:8080,roleLinks:{},adapters:[]});
 window.ndiInfo=()=>({registered:testRegistered,registrationRequired:!testRegistered,blocked:!testRegistered,status:testRegistered&&ndiRunning?'running':'disabled',ndiSdkActive:false,obsUrl:'http://localhost:1/stream'});
 window.electronAPI={
 getRegistrationStatus:async()=>{calls.checks++;if(testMode==='status-error')throw Error('IPC failed');if(testMode==='unknown')return {};return {registered:testRegistered};},
 getRemoteInfo:async()=>remoteInfo(),getRemoteStatus:async()=>remoteInfo(),
 toggleRemote:async en=>{calls.toggles.push(en);if(pendingToggle)await new Promise(r=>window.finishToggle=r);if(testMode==='toggle-error')throw Error('Port unavailable');if(forceBlock==='remote')return {blocked:true,code:'REGISTRATION_REQUIRED'};remoteRunning=en;return {success:true,...remoteInfo()};},
 ndiStatus:async()=>ndiInfo(),ndiStart:async()=>{calls.ndiStarts++;if(forceBlock==='ndi')return {blocked:true,code:'REGISTRATION_REQUIRED'};if(testMode==='ndi-error')return {success:false,error:'Output unavailable'};ndiRunning=true;return {success:true,...ndiInfo()};},
 ndiStop:async()=>{calls.ndiStops++;ndiRunning=false;return {success:true,...ndiInfo()};},
 openRegistrationWindow:async()=>{calls.opens++;return testMode==='open-error'?{success:false,error:'Use Help → Registration.'}:{success:true};},
 on:(name,callback)=>{(events[name] ||= []).push(callback);}
 };
 window.emit=async(name)=>{for(const cb of events[name]||[])await cb({success:true});};
 document.getElementById('basicFeature').onclick=()=>calls.basic++;
}'''
results=[]
def check(name,condition):
 assert condition,name
 results.append({'name':name,'passed':True});print('PASS',name,flush=True)
with sync_playwright() as pw:
 browser=pw.chromium.launch(executable_path=os.environ.get('CHROMIUM_EXECUTABLE') or shutil.which('chromium'),headless=True,args=['--no-sandbox'])
 page=browser.new_page(viewport={'width':1000,'height':780})
 page.set_default_timeout(5000)
 page.route('https://**/*',lambda route:route.abort())
 errors=[];page.on('pageerror',lambda e:errors.append(str(e)))
 def load(registered=False,mode='normal'):
  page.goto('about:blank');page.set_content(fixture)
  page.evaluate(mocks,{'registered':registered,'mode':mode})
  page.add_script_tag(content=SHARED)
  page.add_script_tag(content=app_source+'\n'+settings_source+'\n'+part(APP,'  // NDI panel\n','  // Projection overlay\n'))
  page.evaluate('''async()=>{document.getElementById('remoteBtn').onclick=openRemotePopover;document.addEventListener('keydown',handleKeyboard);await RegistrationAccess.refresh();await loadRemoteStatus();updateNdiSettUI(false);}''')
 def calls():return page.evaluate('calls')
 for ident,feature in [('settRemoteToggle','Remote Control'),('ndiSettToggle','External Output (NDI)'),('remoteBtn','Remote Control')]:
  load()
  page.wait_for_function('(id)=>parseFloat(getComputedStyle(document.getElementById(id)).opacity)<0.6',arg=ident)
  check(ident+' is grey and locked',page.locator('#'+ident).get_attribute('aria-disabled')=='true' and page.locator('#'+ident).evaluate('e=>getComputedStyle(e).opacity')<'0.6')
  page.locator('#'+ident).click(force=True);page.locator('#featureRegistrationDialog[open]').wait_for()
  check(ident+' explains registration',feature in page.locator('#featureRegistrationMessage').inner_text())
  check(ident+' does not call either start API',not calls()['toggles'] and calls()['ndiStarts']==0)
  page.locator('#featureRegistrationDismiss').click(force=True)
  check(ident+' remains OFF after dismiss',page.evaluate('!remoteRunning && !ndiRunning'))
  if ident=='ndiSettToggle':
   page.locator('#ndiSettToggle').click(force=True);page.locator('#featureRegistrationDialog[open]').wait_for();page.screenshot(path=str(OUT/'registration-required.png'));page.locator('#featureRegistrationDismiss').click(force=True)
 load();page.evaluate("showModal('ndiOverlay')");page.locator('#ndiStartBtn').click(force=True);page.locator('#featureRegistrationDialog[open]').wait_for()
 check('NDI panel Start is gated too',calls()['ndiStarts']==0)
 page.locator('#featureRegistrationDismiss').click(force=True);page.evaluate("closeModal('ndiOverlay')")
 page.locator('#basicFeature').click(force=True);check('basic feature still works after Not now',calls()['basic']==1)
 load();page.locator('#settRemoteToggle').focus();page.keyboard.press('Enter');page.locator('#featureRegistrationDialog[open]').wait_for()
 check('keyboard Enter opens registration prompt',calls()['toggles']==[])
 page.keyboard.press('Tab');check('Tab stays in dialog, not app Go Live',page.evaluate("document.activeElement.id==='featureRegistrationDismiss'"))
 page.keyboard.press('Escape');check('Escape dismisses dialog',not page.locator('#featureRegistrationDialog').evaluate('e=>e.open'))
 page.locator('#ndiSettToggle').focus();page.keyboard.press('Space');page.locator('#featureRegistrationDialog[open]').wait_for()
 check('Space opens prompt without switching NDI',calls()['ndiStarts']==0)
 page.locator('#featureRegistrationOpen').click(force=True);page.wait_for_function('calls.opens===1');check('Register now opens form without enabling services',calls()['toggles']==[] and calls()['ndiStarts']==0)
 load(mode='open-error');page.locator('#settRemoteToggle').click(force=True);page.locator('#featureRegistrationOpen').click(force=True)
 page.wait_for_function("document.getElementById('featureRegistrationStatus').textContent.includes('Help')")
 check('failed registration-window open is explained',page.locator('#featureRegistrationDialog').evaluate('e=>e.open'))
 for mode in ['status-error','unknown']:
  load(mode=mode);page.locator('#settRemoteToggle').click(force=True);page.locator('#featureRegistrationDialog[open]').wait_for()
  check(mode+' fails closed with explanation','Unable to check' in page.locator('#featureRegistrationTitle').inner_text() and calls()['toggles']==[])
 load();page.evaluate('testRegistered=true');page.evaluate("emit('registration-complete')")
 check('activation unlocks controls without restart',page.locator('#settRemoteToggle').get_attribute('aria-disabled')=='false' and page.locator('#ndiSettToggle').get_attribute('aria-disabled')=='false')
 check('activation does not auto-start services',calls()['toggles']==[] and calls()['ndiStarts']==0)
 page.locator('#settRemoteToggle').click(force=True);page.wait_for_function('remoteRunning');check('registered Settings Remote enables',calls()['toggles']==[True])
 page.locator('#settRemoteToggle').click(force=True);page.wait_for_function('!remoteRunning');check('registered Settings Remote disables',calls()['toggles']==[True,False])
 page.locator('#ndiSettToggle').click(force=True);page.wait_for_function('ndiRunning');check('registered Settings NDI enables',calls()['ndiStarts']==1)
 page.locator('#ndiSettToggle').click(force=True);page.wait_for_function('!ndiRunning');check('registered Settings NDI disables',calls()['ndiStops']==1)
 load(registered=True);page.locator('#remoteBtn').click(force=True);page.locator('#remoteToggle').wait_for()
 page.evaluate('pendingToggle=true');page.locator('#remoteToggle').click(force=True);page.wait_for_function('calls.toggles.length===1')
 check('popover stays OFF while enable result is pending',not page.locator('#remoteToggle').evaluate("e=>e.classList.contains('on')"))
 page.locator('#remoteToggle').click(force=True);check('rapid repeated clicks do not duplicate start',len(calls()['toggles'])==1)
 page.evaluate('finishToggle()');page.wait_for_function("document.getElementById('remoteToggle').classList.contains('on')")
 check('popover turns ON only after success',page.locator('#remoteToggle').get_attribute('aria-checked')=='true')
 load(registered=True,mode='toggle-error');page.locator('#remoteBtn').click(force=True);page.locator('#remoteToggle').click(force=True);page.wait_for_function('calls.notes.length>0')
 check('toggle failure never shows ON',not page.locator('#remoteToggle').evaluate("e=>e.classList.contains('on')"))
 for feature,fn in [('remote','toggleRemoteServer'),('ndi','toggleNdiSetting'),('ndi','startNdiFromPanel')]:
  load(registered=True);page.evaluate('(v)=>forceBlock=v',feature);page.evaluate(fn+'()');page.locator('#featureRegistrationDialog[open]').wait_for()
  check(fn+' handles backend registration denial',page.evaluate('!remoteRunning && !ndiRunning'))
 load(registered=True);page.evaluate('openNdiPanel()');page.locator('#ndiStartBtn').click(force=True);page.wait_for_function('ndiRunning');check('registered NDI panel starts',calls()['ndiStarts']==1)
 load(registered=True,mode='ndi-error');page.locator('#ndiSettToggle').click(force=True);page.wait_for_function('calls.notes.length>0');check('NDI service error keeps toggle OFF',page.locator('#ndiSettToggle').get_attribute('aria-checked')=='false')
 load();page.evaluate('delete electronAPI.getRegistrationStatus');page.evaluate('toggleRemoteServer()');page.locator('#featureRegistrationDialog[open]').wait_for()
 check('missing registration bridge cannot start Remote',calls()['toggles']==[])
 load();page.set_viewport_size({'width':440,'height':580});page.locator('#ndiSettToggle').click(force=True);page.locator('#featureRegistrationDialog[open]').wait_for()
 check('registration prompt fits a small window',page.locator('#featureRegistrationDialog').evaluate('e=>{const r=e.getBoundingClientRect();return r.left>=0&&r.right<=innerWidth&&r.top>=0&&r.bottom<=innerHeight}'))
 page.screenshot(path=str(OUT/'registration-small-window.png'))
 check('no unexpected JavaScript errors',not errors)
 browser.close()
(OUT/'results.json').write_text(json.dumps({'checks':len(results),'passed':len(results),'results':results},indent=2))
print('PASS',len(results),'Chromium checks')
