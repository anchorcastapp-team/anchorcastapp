"""Real Chromium, production parser/policy/queue and renderer sections.
Native IPC, output window and persistence are simulated, not a native installer test.
Optional dev-only dependency: Python playwright and a local Chromium executable.
"""
import json, os, re
from pathlib import Path
from playwright.sync_api import sync_playwright
ROOT=Path(__file__).resolve().parents[1]
OUT=ROOT/'test-results'/'v1.7.2-detection'; OUT.mkdir(parents=True,exist_ok=True)
app=(ROOT/'src/renderer/js/app.js').read_text()
def section(a,b):
    start=app.index(a);return app[start:app.index(b,start+len(a))]
checks=[]
with sync_playwright() as p:
    browser=p.chromium.launch(executable_path=os.environ.get('CHROMIUM_PATH','/usr/bin/chromium'),headless=True,args=['--no-sandbox'])
    page=browser.new_page(viewport={'width':1080,'height':800});errors=[]
    page.on('pageerror',lambda e:errors.append(str(e)))
    page.route('**/*',lambda r:r.abort())
    page.set_content('''<!doctype html><html><body><h2>AnchorCast 1.7.2 · Scripture Detection</h2>
    <div class="toolbar"><button id="displayModeBadge">Manual</button><span>Confidence threshold: 75%</span></div>
    <div id="fixture-output">Live output stays unchanged until presentation is approved.</div>
    <div class="panel"><div class="panel-header">AI DETECTIONS</div><div id="detectionsBody">
    <div id="detectionPendingStatus" role="status" aria-live="polite" hidden></div>
    <div id="detectionsEmpty">Waiting for a confirmed reference or quotation.</div></div></div>
    <div id="toast" role="status"></div></body></html>''')
    page.add_style_tag(content=re.sub(r'^@import[^\n]*','',(ROOT/'src/renderer/css/app.css').read_text(),flags=re.M))
    page.add_style_tag(content='body{display:block;height:auto;padding:28px;overflow:auto}h2{margin-bottom:14px}.toolbar{display:flex;gap:20px;margin-bottom:15px}.panel{height:510px;width:820px}#fixture-output{border:1px solid #424461;padding:20px;margin:14px 0;width:820px}#toast{position:static;opacity:1;margin-top:15px;}')
    page.add_script_tag(content='''const State={settings:{confidenceThreshold:.75,displayMode:'manual'},isAutoMode:false,isLive:true,currentTranslation:'TEST',detections:[],detectionHistory:[],transcriptLines:[],_appInitComplete:true};
    let stored={confidenceThreshold:.75,displayMode:'manual',unrelated:'preserved'},sends=[];
    window.electronAPI={getSettings:async()=>({...stored}),saveSettings:async s=>{stored={...s};return {success:true}},loadDetectionReviewData:async()=>({phrases:[]})};
    function toast(t){document.getElementById('toast').textContent=t;}function _pushReplayEvent(){}function addToQueue(){}function openDetectionReviewPanel(){}function selectDetectionReview(){}function navigateBibleSearch(){}
    function updateOverlayTextOnMediaUI(){}function updateOnlineUI(){}
    function escapeHtml(s){return String(s).replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));}
    function presentVerse(b,c,v,ref,options={}){if(options.origin!=='auto')cancelAutomaticScripture('operator-present');State.liveVerse={book:b,chapter:c,verse:v};sends.push({b,c,v});document.getElementById('fixture-output').textContent=ref;}
    ''')
    for f in ['bible.js','scripture-references.js','detection-policy.js','detection-groups.js','auto-scripture.js','ai-detection.js']:
        page.add_script_tag(content=(ROOT/'src/renderer/js'/f).read_text())
    for a,b in [('function showDetectionStatus(','function clearDetections()'),('let _modeSaveChain','// ─── PROJECTION'),('function applySettings(','function overlayTextOnMediaEnabled(')]:
        page.add_script_tag(content=section(a,b))
    page.evaluate("""async()=>{
      BibleDB.loadFromJSON([{b:19,c:119,v:105,t:'Thy word is a lamp unto my feet, and a light unto my path.'},{b:19,c:119,v:89,t:'For ever, O Lord, thy word is settled in heaven.'},{b:58,c:4,v:16,t:'Let us therefore come boldly unto the throne of grace, that we may obtain mercy, and find grace to help in time of need.'}],'TEST');
      await AIDetection.init('',handleDetection,{getTranslation:()=>State.currentTranslation,getSettings:()=>State.settings,onStatus:showDetectionStatus});
      document.getElementById('displayModeBadge').onclick=()=>setDisplayMode(!State.isAutoMode);
      window.feed=t=>{const line={id:'ui'+State.transcriptLines.length,text:t,time:Date.now()};State.transcriptLines.push(line);AIDetection.processText(t,false,line);};
    }""")
    def check(name,expr):
        assert page.evaluate(expr),name
        checks.append(name)
    page.evaluate("feed('Psalm 1 one nine verse')");page.wait_for_timeout(750)
    check('Unfinished citation creates no premature versecard',"document.querySelectorAll('.detection-item').length===0")
    check('Waiting status visible and accessible',"!document.getElementById('detectionPendingStatus').hidden && document.getElementById('detectionPendingStatus').getAttribute('role')==='status'")
    check('Manual output stays unchanged while waiting','sends.length===0')
    page.evaluate("feed('One zero five.')");page.wait_for_timeout(720)
    check('Complete dictated number resolves toPsalm119:105',"State.detections[0].ref==='Psalms 119:105'")
    check('Manual ready state is explicit',"document.querySelector('.det-readiness').textContent==='Ready — Manual mode'")
    check('Manual never auto-sends confirmedcitation','sends.length===0')
    page.wait_for_timeout(400)
    page.screenshot(path=str(OUT/'manual-confirmed.png'))
    page.click('#displayModeBadge');page.wait_for_timeout(730)
    check('ToolbarAuto persists mode',"stored.displayMode==='auto' && State.settings.displayMode==='auto'")
    check('Mode persistence preserves unrelatedsettings',"stored.unrelated==='preserved'")
    check('Confirmednewestcard goeslive once','sends.length===1')
    check('Auto card shows dispatchstatus',"document.querySelector('.det-readiness').textContent.includes('Sent to live')")
    page.evaluate("applySettings({displayMode:'manual',confidenceThreshold:.75})")
    check('OptionsManual turns runtimeoff',"!State.isAutoMode && document.getElementById('displayModeBadge').textContent==='Manual'")
    page.evaluate("handleDetection({eventKey:'fixture85',ref:'Hebrews 4:16',book:'Hebrews',chapter:4,verse:16,type:'ai',confidence:.85,confirmation:'quotation',autoEligible:true,text: BibleDB.getVerse('Hebrews',4,16,'TEST'),sourceTime:Date.now(),sourceStart:1000,sourceEnd:1100})")
    check('85% confirmed candidate green at selected75%',"document.querySelector('.det-dot').classList.contains('high')")
    page.evaluate("handleDetection({eventKey:'generic99',ref:'Hebrews 4:16',book:'Hebrews',chapter:4,verse:16,type:'ai',confidence:.99,confirmation:'suggestion',autoEligible:false,holdReason:'quotation-not-distinctive',sourceTime:Date.now(),sourceStart:1200,sourceEnd:1220,text:'Related fixture suggestion'})")
    check('99% generic supporting suggestion stays review-only without downgrading confirmed group',"State.detections.find(d=>d.eventKey==='generic99').autoEligible===false && document.querySelector('.det-dot').classList.contains('high') && getDetectionGroups().confirmed[0].count===2")
    page.wait_for_timeout(400)
    page.screenshot(path=str(OUT/'readiness-states.png'))
    before=page.evaluate('sends.length')
    page.evaluate("setDisplayMode(true);setDisplayMode(false)");page.wait_for_timeout(2100)
    check('ChangingManual cancels pendingAuto work',f'sends.length==={before}')
    page.evaluate("handleDetection({eventKey:'fixture85',isUpdate:true,ref:'Hebrews 4:16',book:'Hebrews',chapter:4,verse:16,type:'ai',confidence:.95,confirmation:'quotation',autoEligible:true,sourceTime:Date.now(),sourceStart:1000,sourceEnd:1150,text:'Stronger fixture evidence'})")
    check('Stronger evidence updates samecardidentity',"State.detections.filter(d=>d.eventKey==='fixture85').length===1 && State.detections.find(d=>d.eventKey==='fixture85').confidence===.95")
    check('Update remains Manual-safe',f'sends.length==={before}')
    page.locator('.detection-item').filter(has_text='95%').locator('.det-btn-present').click()
    check('OperatorPresent still works inManual',f'sends.length==={before+1}')
    page.evaluate("feed('Psalm 89, I mean verse 89 of that scripture.')");page.wait_for_timeout(720)
    check('Chapter-to-verse correction preserves119',"State.detections[0].ref==='Psalms 119:89'")
    page.evaluate("feed('Psalm 119:105.')");page.wait_for_timeout(720)
    check('Later genuine repeatedcitation has newoccurrence',"State.detectionHistory.filter(d=>d.ref==='Psalms 119:105').length===2")
    check('Debugexport includes effective75% andmanual',"AIDetection.getDiagnostics().confidenceThreshold===.75 && AIDetection.getDiagnostics().displayMode==='manual'")
    check('No guessedPsalm1:1 persisted',"!State.detectionHistory.some(d=>d.ref==='Psalms 1:1')")
    assert not errors,errors;checks.append('No browser JavaScript errors')
    (OUT/'results.json').write_text(json.dumps({'passed':len(checks),'checks':checks,'limitations':'Isolated production components in Chromium; persistence/IPC/output/microphone/providers simulated.'},indent=2))
    browser.close()
print(f'{len(checks)} v1.7.2 Chromium component checks passed')
