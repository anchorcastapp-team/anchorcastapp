"""Production timer controls, projection HTML and operator functions in Chromium.
Electron IPC, native windows and wall clocks are simulated. Network is blocked.
Optional test dependency: Python Playwright plus Chromium (CHROMIUM_PATH override).
"""
import json, os, re
from pathlib import Path
from playwright.sync_api import sync_playwright
ROOT = Path(__file__).resolve().parents[1]
OUT = ROOT / 'test-results' / 'timer-visibility'
OUT.mkdir(parents=True, exist_ok=True)
CHECKS = []
ERRORS = []

def extract(text, start, end):
    a = text.index(start)
    return text[a:text.index(end, a + len(start))]

INIT = r'''window.__now=100000;Date.now=()=>window.__now;
window.__handlers={};window.__active=null;window.__visibilityCalls=0;window.__startCalls=0;window.__stopCalls=0;
window.__emit=(name,data)=>(window.__handlers[name]||[]).forEach(fn=>fn(data));
window.__state=()=>AnchorCastTimer.snapshot(window.__active);
window.electronAPI={
 on:(c,fn)=>{(window.__handlers[c] ||= []).push(fn);return ()=>{}},
 getTimerState:async()=>window.__holdRestore ? await new Promise(resolve=>window.__resolveRestore=resolve) : __state(),
 getClockState:async()=>null,isTimerStandalone:async()=>false,
 getCurrentRenderState:async()=>({module:'clear',payload:null}),getSettings:async()=>({}),
 showTimer:async(data)=>{__startCalls++;window.__active=AnchorCastTimer.createState(data);const state=__state();
  __emit('timer-state-sync',state);return {success:true,projected:true,state}},
 stopTimer:async()=>{__stopCalls++;window.__active=null;__emit('timer-stopped');return {success:true}},
 setTimerProjectionVisible:async(data)=>{__visibilityCalls++;
  if(window.__failVisibility)throw new Error('Simulated IPC failure');
  if(window.__delayVisibility)return await new Promise(resolve=>window.__resolveVisibility=resolve);
  if(!window.__active)return {success:false,error:'Start a timer first',state:{running:false}};
  window.__active=AnchorCastTimer.setProjectionVisibility(window.__active,data.visible);const state=__state();
  __emit('timer-visibility',state);return {success:true,state}},
 timerScale:async data=>{__emit('timer-scale-sync',data);return {success:true}},
 timerFlashSpeed:async data=>{__emit('timer-flash-speed',data);return {success:true}}
};'''

with sync_playwright() as p:
    browser=p.chromium.launch(executable_path=os.environ.get('CHROMIUM_PATH','/usr/bin/chromium'),headless=True,args=['--no-sandbox'])
    context=browser.new_context(viewport={'width':1060,'height':820})
    context.set_default_timeout(5000)
    context.route('**/*',lambda route:route.abort())
    def newpage():
        pg=context.new_page();pg.on('pageerror',lambda e:ERRORS.append(str(e)));return pg
    def load(pg,name,extra=''):
        html=(ROOT/'src/renderer'/name).read_text()
        def inline(m):
            f=ROOT/'src/renderer'/m.group(1)
            return '<script>'+f.read_text()+'</script>' if f.is_file() else m.group(0)
        html=re.sub(r'<script src="([^"]+)"[^>]*></script>',inline,html)
        html=html.replace('<head>','<head><script>'+INIT+extra+'</script>',1)
        pg.set_content(html,wait_until='domcontentloaded');pg.wait_for_timeout(100)
    def check(pg,name,expr):
        assert pg.evaluate(expr),name
        CHECKS.append(name)
        print("PASS",name,flush=True)
    def tick(pg,now):
        pg.evaluate('(t)=>window.__now=t',now);pg.wait_for_timeout(150)
    def emit(pg,channel,state):
        pg.evaluate('([c,s])=>{window.__active=s.running?s:null;__emit(c,s);}',[channel,state])
    def snapshot(visible=True,now=100000,seconds=2,mode='countdown'):
        return {'running':True,'startedAt':100000,'serverNow':now,'seconds':seconds,'mode':mode,'label':'Sermon',
            'projectionVisible':visible,'position':'center','scale':1,'remaining':seconds-(now-100000)/1000,
            'data':{'seconds':seconds,'mode':mode,'label':'Sermon','projectionVisible':visible,'flashSpeed':1}}
    def screenshot(pg,name):
        pg.evaluate('document.getAnimations().forEach(a=>{a.pause();a.currentTime=0;})')
        pg.screenshot(path=str(OUT/name),full_page=True)

    control=newpage();projection=newpage();operator=newpage()
    load(control,'countdown-window.html');load(projection,'projection.html')
    # Isolate the production operator timer UI (including its actual new buttons).
    index=(ROOT/'src/renderer/index.html').read_text()
    popup=extract(index,'        <div id="timerPopup"','        <!-- Alerts popup')
    modal=extract(index,'<div class="modal-overlay" id="timerOverlay">','<!-- ── SERMON NOTES MODAL')
    operator.set_content('<html><body><h2>Operator timer</h2><div id="liveCanvas" style="width:900px;height:506px;position:relative;background:#0c1428"><div id="sampleSlide" style="position:absolute;top:160px;left:150px;color:white;font-size:28px">Scripture content stays visible</div><div id="liveTimerLayer"></div></div>'+popup+modal+'<div id="toast"></div></body></html>')
    operator.add_style_tag(content=re.sub(r'^@import[^\n]*','',(ROOT/'src/renderer/css/app.css').read_text(),flags=re.M))
    operator.add_style_tag(content='body{display:block;height:auto;padding:24px;overflow:auto}h2{margin-bottom:18px}#timerPopup{display:flex!important;width:900px}')
    operator.add_script_tag(content=INIT)
    operator.add_script_tag(content=(ROOT/'src/renderer/js/timer-utils.js').read_text())
    app=(ROOT/'src/renderer/js/app.js').read_text()
    operator.add_script_tag(content="let _timerScale=1,_timerPosition='center';const State={};function toast(t){document.getElementById('toast').textContent=t;}\n"+extract(app,'// ── Live timer tracking','// ─── ALERTS'))
    operator.add_script_tag(content=extract(app,'function setupElectronEvents() {',"  window.electronAPI.on('display-warning'")+'}\nsetupElectronEvents();')
    check(control,'Hide disabled when no timer is running','document.getElementById("timerVisibilityBtn").disabled')
    check(operator,'Inline and modal hide disabled initially','document.getElementById("timerInlineVisibilityBtn").disabled && document.getElementById("timerModalVisibilityBtn").disabled')

    state=snapshot()
    emit(control,'timer-state-sync',state);emit(operator,'timer-state-sync',state);emit(projection,'show-timer',state)
    projection.evaluate('__emit("show-verse",{ref:"Test slide",verse:1,chapter:1,translation:"Test",text:"The Scripture slide stays visible while the timer is hidden."});__emit("show-clock",{format:"24h",showDate:false,position:"top-left"});')
    baseline=[pg.evaluate(x) for pg,x in [(control,'previewEndTime'),(projection,'timerEndTime'),(operator,'_liveTimerEnd')]]
    intervals=[pg.evaluate(x) for pg,x in [(control,'previewInterval'),(projection,'timerInterval'),(operator,'_liveTimerInterval')]]
    check(control,'Running timer enables Hide','!document.getElementById("timerVisibilityBtn").disabled && timerLive')
    control.click('#timerVisibilityBtn')
    hidden=control.evaluate('__state()');assert hidden['projectionVisible'] is False
    emit(projection,'timer-visibility',hidden);emit(operator,'timer-visibility',hidden)
    check(control,'Hide button becomes Show','document.getElementById("timerVisibilityBtn").textContent==="Show on Projection"')
    check(control,'Control clearly labels hidden but running timer','timerLive && document.getElementById("timerProjectionStatus").textContent.includes("still running") && document.getElementById("liveBadgeText").textContent.includes("hidden")')
    check(projection,'Entire projected timer overlay is hidden','getComputedStyle(timerLayer).display==="none" && timerLayer.getAttribute("aria-hidden")==="true"')
    check(projection,'Scripture content not cleared by hiding','verseEl.textContent.includes("Scripture slide stays visible")')
    check(projection,'Clock is not hidden with timer','_clockVisible')
    check(operator,'Live Display mirror hides only its timer','getComputedStyle(document.getElementById("liveTimerLayer")).display==="none" && document.getElementById("sampleSlide").textContent.includes("stays visible")')
    check(operator,'Inline and modal buttons sync to Show','["timerInlineVisibilityBtn","timerModalVisibilityBtn"].every(id=>document.getElementById(id).textContent==="Show on Projection")')
    for i,(pg,end,interval) in enumerate([(control,'previewEndTime','previewInterval'),(projection,'timerEndTime','timerInterval'),(operator,'_liveTimerEnd','_liveTimerInterval')]):
        check(pg,end+': Hide preserves original baseline and interval',f'{end}==={baseline[i]} && {interval}==={intervals[i]}')
        tick(pg,103000)
    check(control,'Hidden timer monitor reaches -00:01','document.getElementById("previewTime").textContent==="-00:01" && document.getElementById("previewTime").classList.contains("overtime")')
    check(projection,'Expiry does not reveal hidden timer or conclusion','timerDisp.textContent==="-00:01" && getComputedStyle(timerLayer).display==="none" && timerLabel.textContent.includes("conclude")')
    check(operator,'Private quick-controls readout counts while mirror hidden','document.getElementById("timerInlineReadout").textContent==="-00:01" && document.getElementById("timerModalReadout").textContent==="-00:01" && _liveTimerRunning')
    for pg in [control,projection,operator]:tick(pg,167000)
    screenshot(control,'timer-hidden-controls.png');screenshot(projection,'timer-hidden-projection.png');screenshot(operator,'timer-hidden-operator.png')
    control.dispatch_event('#flashBtn','mousedown')
    projection.evaluate('__emit("timer-flash-speed",{speed:0.2})')
    check(projection,'Flash Faster stays hidden and does not restart the timer','getComputedStyle(timerLayer).display==="none" && timerDisp.textContent==="-01:05" && getComputedStyle(timerDisp).animationDuration==="0.2s"')
    projection.evaluate('__emit("show-verse",{ref:"Test slide",verse:2,chapter:1,translation:"Test",text:"Updated Scripture content remains visible."})')
    check(projection,'Changing Scripture while hidden does not reveal timer','getComputedStyle(timerLayer).display==="none" && verseEl.textContent.includes("Updated Scripture") && timerDisp.textContent==="-01:05"')
    control.click('#timerVisibilityBtn')
    shown=control.evaluate('__state()');emit(projection,'timer-visibility',shown);emit(operator,'timer-visibility',shown)
    for i,(pg,end,interval) in enumerate([(control,'previewEndTime','previewInterval'),(projection,'timerEndTime','timerInterval'),(operator,'_liveTimerEnd','_liveTimerInterval')]):
        check(pg,end+': Show preserves original baseline and interval',f'{end}==={baseline[i]} && {interval}==={intervals[i]}')
    check(projection,'Show reveals current -01:05 overtime, not a new countdown','timerDisp.textContent==="-01:05" && getComputedStyle(timerLayer).display==="flex" && timerDisp.classList.contains("overtime") && getComputedStyle(timerDisp).animationName!=="none"')
    check(projection,'Showing overtime retains Flash Faster speed','getComputedStyle(timerDisp).animationDuration==="0.2s"')
    check(projection,'Conclusion returns with the overtime timer','timerLabel.textContent.includes("conclude") && timerLayer.getAttribute("aria-hidden")==="false"')
    check(control,'Hide/Show never calls Start or Stop','__visibilityCalls===2 && __startCalls===0 && __stopCalls===0')
    screenshot(projection,'timer-shown-overtime.png')

    # Rehydrate a newly opened control/projection from a hidden active snapshot.
    saved=snapshot(False,now=167000)
    for filename,expression in [('countdown-window.html','timerLive && !timerProjectionVisible && document.getElementById("previewTime").textContent==="-01:05" && document.getElementById("timerVisibilityBtn").textContent==="Show on Projection"'),('projection.html','getComputedStyle(timerLayer).display==="none" && timerDisp.textContent==="-01:05"')]:
        pg=newpage();load(pg,filename,'window.__now=167000;window.__active='+json.dumps(saved)+';');pg.wait_for_timeout(150)
        check(pg,filename+': reopens hidden at correct overtime',expression);pg.close()

    # A visibility event can arrive before the async initial-state query resolves.
    for filename,channel,expression in [('countdown-window.html','timer-visibility','timerLive && !timerProjectionVisible'),('projection.html','timer-visibility','getComputedStyle(timerLayer).display==="none" && timerInterval!==null')]:
        pg=newpage();load(pg,filename,'window.__holdRestore=true;')
        emit(pg,channel,snapshot(False));pg.evaluate('(s)=>__resolveRestore(s)',snapshot(True));pg.wait_for_timeout(100)
        check(pg,filename+': stale hydration cannot override Hide',expression);pg.close()

    # Edit controls while hidden; visibility is not a full settings refresh.
    control.fill('#titleInput','Next speaker draft');control.fill('#minutesInput','9')
    control.click('#timerVisibilityBtn');control.click('#timerVisibilityBtn')
    check(control,'Visibility does not replace unsaved duration or title','document.getElementById("titleInput").value==="Next speaker draft" && document.getElementById("minutesInput").value==="9"')
    control.evaluate('window.__failVisibility=true');control.click('#timerVisibilityBtn')
    check(control,'IPC failure retains visible/running state and shows error','timerProjectionVisible && timerLive && document.getElementById("_cdToast").textContent.includes("Could not change") && !document.getElementById("timerVisibilityBtn").disabled')
    control.evaluate('window.__failVisibility=false;window.__setter=electronAPI.setTimerProjectionVisible;delete electronAPI.setTimerProjectionVisible;');control.click('#timerVisibilityBtn')
    check(control,'Older preload is explained without stopping timer','timerLive && document.getElementById("_cdToast").textContent.includes("preloads")')
    control.evaluate('() => { electronAPI.setTimerProjectionVisible=window.__setter; }')

    # Rapid clicks only issue one in-flight request; late response cannot undo Stop.
    control.evaluate('window.__delayVisibility=true;window.__callsBefore=__visibilityCalls');control.click('#timerVisibilityBtn')
    control.evaluate('toggleTimerProjectionVisibility()')
    check(control,'Visibility button prevents duplicate pending requests','__visibilityCalls===__callsBefore+1 && document.getElementById("timerVisibilityBtn").disabled')
    control.click('#stopBtn');control.evaluate('(s)=>__resolveVisibility({success:true,state:s})',saved);control.wait_for_timeout(100)
    check(control,'Late visibility response cannot revive stopped timer','!timerLive && previewInterval===null && document.getElementById("timerVisibilityBtn").disabled')

    # Operator can control both surfaces; same failure/race protections.
    emit(operator,'timer-state-sync',snapshot(True,now=167000));operator.click('#timerInlineVisibilityBtn')
    check(operator,'Inline button hides without stopping monitor','!_liveTimerProjectionVisible && _liveTimerRunning && document.getElementById("timerInlineVisibilityBtn").textContent==="Show on Projection"')
    operator.evaluate('document.getElementById("timerOverlay").classList.add("show")');operator.click('#timerModalVisibilityBtn')
    check(operator,'Modal button restores current time and syncs inline action','_liveTimerProjectionVisible && document.getElementById("timerInlineVisibilityBtn").textContent==="Hide on Projection" && document.getElementById("timerModalReadout").textContent==="-01:05"')
    operator.evaluate('window.__failVisibility=true');operator.click('#timerModalVisibilityBtn')
    check(operator,'Operator IPC failure keeps the current state','_liveTimerProjectionVisible && _liveTimerRunning && document.getElementById("toast").textContent.includes("Could not change")')
    operator.evaluate('window.__failVisibility=false;window.__delayVisibility=true');operator.click('#timerModalVisibilityBtn')
    emit(operator,'timer-stopped',{'running':False});operator.evaluate('(s)=>__resolveVisibility({success:true,state:s})',saved);operator.wait_for_timeout(100)
    check(operator,'Operator late response cannot revive stopped timer','!_liveTimerRunning && document.getElementById("timerModalVisibilityBtn").disabled')

    # Count-up continues hidden and returns the elapsed value.
    for pg,channel in [(control,'timer-state-sync'),(projection,'show-timer'),(operator,'timer-state-sync')]:
        tick(pg,175000);emit(pg,channel,snapshot(False,now=175000,seconds=0,mode='countup'));tick(pg,181000)
    check(control,'Hidden Count Up continues in timer monitor','document.getElementById("previewTime").textContent==="01:21" && !timerProjectionVisible')
    check(operator,'Hidden Count Up continues in quick readout','document.getElementById("timerInlineReadout").textContent==="01:21"')
    emit(projection,'timer-visibility',snapshot(True,now=181000,seconds=0,mode='countup'))
    check(projection,'Showing Count Up preserves elapsed time','timerDisp.textContent==="01:21" && getComputedStyle(timerLayer).display==="flex" && !timerDisp.classList.contains("overtime")')

    # Stop disables visibility; a fresh Start is visible. Test zero-duration Start.
    control.evaluate('window.__delayVisibility=false');control.click('#stopBtn');control.fill('#minutesInput','0');control.fill('#secondsInput','0')
    control.click('#modeCountdownBtn');control.click('#startBtn')
    check(control,'New zero-duration Start defaults to visible','timerLive && timerProjectionVisible && document.getElementById("timerVisibilityBtn").textContent==="Hide on Projection" && document.getElementById("previewTime").classList.contains("overtime")')
    control.wait_for_timeout(350);control.click('#timerVisibilityBtn')
    # Keyboard toggling uses native button semantics.
    control.focus('#timerVisibilityBtn');control.keyboard.press('Enter')
    check(control,'Keyboard Enter restores a hidden timer','timerProjectionVisible && timerLive')
    control.focus('#timerVisibilityBtn');control.keyboard.press('Space')
    check(control,'Keyboard Space hides without stopping','!timerProjectionVisible && timerLive')

    # Minimum supported native control-window size.
    control.set_viewport_size({'width':860,'height':680});control.locator('#timerVisibilityBtn').scroll_into_view_if_needed()
    check(control,'Hide/Show remains inside supported minimum-size window','(()=>{const r=document.getElementById("timerVisibilityBtn").getBoundingClientRect();return r.left>=0&&r.right<=innerWidth&&r.top>=0&&r.bottom<=innerHeight})()')
    screenshot(control,'timer-hidden-minimum-window.png')
    assert not ERRORS,ERRORS
    CHECKS.append('No browser JavaScript errors')
    (OUT/'results.json').write_text(json.dumps({'passed':len(CHECKS),'checks':CHECKS,'limitations':'Production HTML/JS in Chromium with simulated IPC/native windows and synthetic clocks; no physical projection/HDMI/NDI or native installers tested.'},indent=2)+'\n')
    browser.close()
print(f'{len(CHECKS)} Chromium timer visibility checks passed')
