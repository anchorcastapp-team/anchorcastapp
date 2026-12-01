"""Isolated Chromium timer tests using production HTML/JS and simulated Electron IPC.
Optional development dependency: Python playwright and a local Chromium binary.
No real projector, NDI SDK, SMTP, microphones or native Electron are used.
"""
import json, os, re
from pathlib import Path
from urllib.parse import urlparse, unquote
from playwright.sync_api import sync_playwright
ROOT = Path(__file__).resolve().parents[1]
OUT = ROOT / 'test-results' / 'timer-overtime'
OUT.mkdir(parents=True, exist_ok=True)
CHECKS = []

def extract(text, start, end):
    a = text.index(start)
    return text[a:text.index(end, a + len(start))]

INIT = '''window.__now=100000;Date.now=()=>window.__now;
window.__handlers={};window.__snapshot=null;
window.__emit=(name,data)=>(window.__handlers[name]||[]).forEach(fn=>fn(data));
window.electronAPI={
 on:(c,fn)=>{(window.__handlers[c] ||= []).push(fn);return ()=>{}},
 getTimerState:async()=>window.__snapshot || {running:false},
 getClockState:async()=>null,isTimerStandalone:async()=>false,
 getCurrentRenderState:async()=>({module:'clear',payload:null}),getSettings:async()=>({}),
 showTimer:async(data)=>{if(window.__blockStart)return {success:false,error:'Projection screen is not open.'};
  const a=AnchorCastTimer.createState(data);window.__snapshot=AnchorCastTimer.snapshot(a);
  __emit('timer-state-sync',__snapshot);return {success:true,projected:true,state:__snapshot}},
 stopTimer:async()=>{window.__snapshot=null;__emit('timer-stopped');return {success:true}},
 timerScale:async data=>{__emit('timer-scale-sync',data);return {success:true}},
 timerFlashSpeed:async data=>{__emit('timer-flash-speed',data);return {success:true}}
};'''

with sync_playwright() as p:
    browser = p.chromium.launch(executable_path=os.environ.get('CHROMIUM_PATH','/usr/bin/chromium'), headless=True, args=['--no-sandbox'])
    context=browser.new_context(viewport={'width':1280,'height':900})
    # The environment blocks browser navigation. Load local production HTML in
    # memory, resolving its local scripts inline; do not alter browser policy.
    context.route('**/*', lambda route: route.abort())
    def load_html(pg, name, extra=''):
        html=(ROOT/'src/renderer'/name).read_text()
        def inline_script(match):
            rel=match.group(1)
            f=ROOT/'src/renderer'/rel
            return '<script>'+f.read_text()+'</script>' if f.is_file() else match.group(0)
        html=re.sub(r'<script src="([^"]+)"[^>]*></script>',inline_script,html)
        html=html.replace('<head>', '<head><script>'+INIT+extra+'</script>', 1)
        pg.set_content(html,wait_until='domcontentloaded')
    errors=[]
    control=context.new_page();projection=context.new_page();operator=context.new_page()
    for pg in [control,projection,operator]:
        pg.on('pageerror',lambda e:errors.append(str(e)))
    def check(page, name, expression):
        assert page.evaluate(expression),name
        CHECKS.append(name)
    def tick(page, now):
        page.evaluate('(t)=>window.__now=t',now)
        page.wait_for_timeout(140)
    load_html(control,'countdown-window.html')
    load_html(projection,'projection.html')
    # Use production operator timer functions without unrelated main-app services.
    operator.add_script_tag(content=INIT)
    operator.set_content('''<html><body><h2>Operator live preview</h2><div id="liveCanvas" style="width:900px;height:506px;position:relative;background:#0c1428"><div style="position:absolute;top:180px;left:150px;color:white;font-size:28px">Scripture content stays visible</div><div id="liveTimerLayer"></div></div><button id="timerInlineStartBtn">Start</button><div id="timerPopup" style="display:flex"></div><input id="timerInlineMinutes" value="1"><select id="timerInlineMode"><option value="countdown">Countdown</option></select><input id="timerInlineLabel" value="SERMON"><div id="toast"></div></body></html>''')
    operator.add_style_tag(content=re.sub(r'^@import[^\n]*','',(ROOT/'src/renderer/css/app.css').read_text(),flags=re.M))
    operator.add_style_tag(content='body{display:block;height:auto;padding:30px;overflow:auto}h2{margin-bottom:25px}')
    operator.add_script_tag(content=(ROOT/'src/renderer/js/timer-utils.js').read_text())
    app=(ROOT/'src/renderer/js/app.js').read_text()
    operator.add_script_tag(content="let _timerScale=1,_timerPosition='center';const State={};function toast(t){document.getElementById('toast').textContent=t;}\n"+extract(app,'// ── Live timer tracking','// ─── ALERTS'))
    sync=extract(app,'function setupElectronEvents() {',"  window.electronAPI.on('display-warning'")+'}\nsetupElectronEvents();'
    operator.add_script_tag(content=sync)
    state={'mode':'countdown','seconds':2,'startedAt':100000,'serverNow':100000,'label':'SERMON','running':True,'remaining':2,'scale':1,'position':'center','data':{'timerColor':'#00ff00'}}
    for pg in [control,operator]:pg.evaluate('(s)=>__emit("timer-state-sync",s)',state)
    projection.evaluate('(s)=>__emit("show-timer",{...s.data,...s})',state)
    selectors=[(control,'previewTime'),(projection,'timerDisplay'),(operator,'_ltimerDisp')]
    for pg,el in selectors:
        check(pg,el+': initial countdown',f'document.getElementById("{el}").textContent==="00:02"')
        tick(pg,101999)
        check(pg,el+': not prematurely expired',f'document.getElementById("{el}").textContent==="00:01"')
        tick(pg,102000)
        check(pg,el+': zero is displayed and blinking',f'document.getElementById("{el}").textContent==="00:00" && document.getElementById("{el}").classList.contains("overtime") && getComputedStyle(document.getElementById("{el}")).animationName!=="none"')
        tick(pg,103000)
        check(pg,el+': first overtime second',f'document.getElementById("{el}").textContent==="-00:01"')
        tick(pg,167000)
        check(pg,el+': overtime rolls past one minute',f'document.getElementById("{el}").textContent==="-01:05"')
    check(operator,'Operator overlay is not hidden at expiry', 'getComputedStyle(document.getElementById("liveTimerLayer")).display==="flex" && _liveTimerRunning')
    check(control,'Timer title field is not overwritten by expiration', 'document.getElementById("titleInput").value==="SERMON"')
    check(control,'Conclusion text remains in preview','document.getElementById("previewTitle").textContent.includes("conclude")')
    check(projection,'Conclusion text remains in projection','document.getElementById("timerLabel").textContent.includes("conclude")')
    control.click('#fontUpBtn')
    check(control,'Scale change does not reset overtime','document.getElementById("previewTime").textContent==="-01:05"')
    check(control,'Flash Faster remains available in overtime','document.getElementById("flashBtn").classList.contains("visible")')
    control.dispatch_event('#flashBtn','mousedown')
    check(control,'Hold Flash Faster accelerates preview','getComputedStyle(document.getElementById("previewTime")).animationDuration==="0.2s"')
    for pg,el in selectors[1:]:
        pg.evaluate('__emit("timer-flash-speed",{speed:0.2})')
        check(pg,el+': fast flashing does not reset elapsed time',f'getComputedStyle(document.getElementById("{el}")).animationDuration==="0.2s" && document.getElementById("{el}").textContent==="-01:05"')
    control.dispatch_event('#flashBtn','mouseup')
    check(control,'Releasing Flash Faster restores normal speed','getComputedStyle(document.getElementById("previewTime")).animationDuration==="1s"')
    # Save visual checks while the three timers are running in overtime.
    for pg,name in [(control,'timer-controls-overtime.png'),(projection,'projection-overtime.png'),(operator,'operator-overtime.png')]:
        pg.evaluate("document.getAnimations().forEach(a=>{a.pause();a.currentTime=0;})")
        pg.screenshot(path=str(OUT/name))
    # New windows recover from a backend snapshot, not from a fresh duration.
    resumed={**state,'remaining':-65,'serverNow':167000}
    for name,el in [('countdown-window.html','previewTime'),('projection.html','timerDisplay')]:
        pg=context.new_page();pg.on('pageerror',lambda e:errors.append(str(e)))
        load_html(pg,name,'window.__now=167000;window.__snapshot='+json.dumps(resumed)+';');pg.wait_for_timeout(180)
        check(pg,name+': reopen preserves -01:05 overtime',f'document.getElementById("{el}").textContent==="-01:05"')
        pg.close()
    # Restart and count-up behavior; keep Stop explicit and preserve basic content.
    for pg,el in selectors:
        fresh={**state,'seconds':10,'startedAt':167000,'serverNow':167000,'remaining':10}
        pg.evaluate('(s)=>__emit("'+('show-timer' if pg==projection else 'timer-state-sync')+'",s)',fresh)
        check(pg,el+': restart removes negative value',f'document.getElementById("{el}").textContent==="00:10" && !document.getElementById("{el}").classList.contains("overtime")')
        countup={**state,'mode':'countup','seconds':0,'startedAt':100000,'serverNow':167000,'remaining':67}
        pg.evaluate('(s)=>__emit("'+('show-timer' if pg==projection else 'timer-state-sync')+'",s)',countup)
        check(pg,el+': resumed count-up stays positive',f'document.getElementById("{el}").textContent==="01:07" && !document.getElementById("{el}").classList.contains("overtime")')
        pg.evaluate('__emit("'+('stop-timer' if pg==projection else 'timer-stopped')+'")')
    check(projection,'Explicit Stop hides projected timer','!document.getElementById("timerLayer").classList.contains("active")')
    check(operator,'Explicit Stop hides operator overlay','getComputedStyle(document.getElementById("liveTimerLayer")).display==="none"')
    check(control,'Explicit Stop removes live and overtime states','!timerLive && !document.getElementById("previewTime").classList.contains("overtime")')
    operator.evaluate('window.__blockStart=true;startProjectionTimer()')
    check(operator,'Rejected start does not fabricate a running preview','!_liveTimerRunning && document.getElementById("toast").textContent.includes("not open")')
    assert not errors, errors
    CHECKS.append('No browser JavaScript errors')
    (OUT/'results.json').write_text(json.dumps({'passed':len(CHECKS),'checks':CHECKS,'limitations':'Production timer HTML/JS in Chromium; IPC, clocks and native windows simulated. No physical projector/NDI/remote device tested.'},indent=2))
    browser.close()
print(f'{len(CHECKS)} Chromium timer checks passed')
