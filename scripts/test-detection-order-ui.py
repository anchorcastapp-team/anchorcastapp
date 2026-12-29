"""Real Chromium checks using production detection/model/renderer functions.
Electron, output, speech services and time are simulated. No API requests.
"""
import json,os,re
from pathlib import Path
from playwright.sync_api import sync_playwright
ROOT=Path(__file__).resolve().parents[1]; OUT=ROOT/'test-results'/'detection-order';OUT.mkdir(parents=True,exist_ok=True)
app=(ROOT/'src/renderer/js/app.js').read_text()
def section(a,b):
    start=app.index(a);return app[start:app.index(b,start+len(a))]
checks=[]
with sync_playwright() as p:
    browser=p.chromium.launch(executable_path=os.environ.get('CHROMIUM_PATH','/usr/bin/chromium'),headless=True,args=['--no-sandbox'])
    page=browser.new_page(viewport={'width':1060,'height':940});errors=[]
    page.on('pageerror',lambda e:errors.append(str(e)));page.route('**/*',lambda r:r.abort())
    page.set_content('''<!doctype html><html><body><h1>AnchorCast · Newest-first detections</h1>
    <p class="test-notice">Browser component check · simulated detections and output</p>
    <section class="panel"><div class="panel-header">AI DETECTIONS</div><div class="panel-body" id="detectionsBody"><div id="detectionPendingStatus" hidden></div><div id="detectionsEmpty">Waiting for Scriptures</div></div></section></body></html>''')
    page.add_style_tag(content=re.sub(r'^@import[^\n]*','',(ROOT/'src/renderer/css/app.css').read_text(),flags=re.M))
    page.add_style_tag(content='body{display:block;padding:22px;overflow:auto;height:auto}h1{font-size:20px;color:var(--gold);margin-bottom:8px}.test-notice{font-size:12px;color:var(--text-dim);margin-bottom:16px}.panel{height:800px}.panel-header{padding:12px}.panel-body{overflow:auto}')
    page.add_script_tag(content='''let clock=1900000000000;Date.now=()=>clock;
    const State={settings:{confidenceThreshold:.75},isAutoMode:false,isLive:true,detections:[],detectionHistory:[],transcriptLines:[]};
    let sends=[],reviewed=[],exports=[];window.AIDetection={recordDecision(){},clearPending(){},getDiagnostics:()=>({})};
    window.electronAPI={exportFile:async o=>{exports.push(JSON.parse(o.content));return{success:true}}};
    function toast(){}function _pushReplayEvent(){}function addToQueue(){}function navigateBibleSearch(){}function openDetectionReviewPanel(){}function selectDetectionReview(id){reviewed.push(id);}
    function presentVerse(b,c,v){sends.push({b,c,v});}function presentVerseRange(){}
    function escapeHtml(s){return String(s).replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));}
    ''')
    for f in ['detection-policy.js','detection-groups.js','auto-scripture.js']:page.add_script_tag(content=(ROOT/'src/renderer/js'/f).read_text())
    page.add_script_tag(content=section('function showDetectionStatus(','// ─── VERSE DETECTION REVIEW PANEL'))
    page.add_script_tag(content='''
    function emit(id,verse,kind='suggestion',extra={}){clock+=1000;const d={eventKey:id,book:'Psalms',chapter:8,verse,ref:'Psalms 8:'+verse,type:kind==='reference'?'direct':'ai',confirmation:kind,autoEligible:kind!=='suggestion',confidence:.95,sourceTime:clock,sourceStart:State.detectionHistory.length*100,sourceEnd:State.detectionHistory.length*100+30,sourceText:'Test source for '+id,text:'Synthetic Scripture preview for the interface test.',...extra};handleDetection(d);}
    function update(id,extra={}){clock+=1000;const d=State.detectionHistory.find(d=>d.eventKey===id);handleDetection({...d,isUpdate:true,...extra});}
    function labels(section){return [...document.querySelectorAll('.det-timeline > .detection-item')].filter(el=>!section||el.dataset.detectionSection===section).map(el=>el.querySelector('.det-ref').textContent);}
    function reset(){State.detections=[];State.detectionHistory=[];sends=[];getAutoScriptureController().reset();renderDetections();}
    ''')
    def check(name,expr):
        assert page.evaluate(expr),name;checks.append(name)
    page.evaluate("emit('p4',4,'quotation');emit('p5',5,'quotation');emit('s1',1);emit('s2',2);emit('s3',3)")
    check('Confirmed cards are newest-first',"labels('confirmed').join(',')==='Psalms 8:5,Psalms 8:4'")
    check('Suggestions are newest-first',"labels('suggestions').join(',')==='Psalms 8:3,Psalms 8:2,Psalms 8:1'")
    check('One timeline orders both classifications by accepted activity',"labels().join(',')==='Psalms 8:3,Psalms 8:2,Psalms 8:1,Psalms 8:5,Psalms 8:4' && document.querySelectorAll('.det-timeline').length===1 && !document.querySelector('.det-confirmed, .det-suggestions')")
    check('Timeline and all cards expose accessible list roles',"document.querySelector('.det-timeline').getAttribute('role')==='list' && [...document.querySelectorAll('.det-timeline > .detection-item')].every(el=>el.getAttribute('role')==='listitem')")
    page.evaluate("update('s1',{sourceText:'Newer accepted supporting evidence'})")
    check('Updated older suggestion moves to first',"labels('suggestions').join(',')==='Psalms 8:1,Psalms 8:3,Psalms 8:2'")
    check('Updated suggestion precedes older confirmed cards',"labels().join(',')==='Psalms 8:1,Psalms 8:3,Psalms 8:2,Psalms 8:5,Psalms 8:4'")
    check('Update does not add a History duplicate',"State.detectionHistory.length===5")
    page.evaluate("update('p4',{sourceText:'Newer confirmed evidence'})")
    check('Confirmed updates also move to first across classifications',"labels('confirmed').join(',')==='Psalms 8:4,Psalms 8:5' && labels()[0]==='Psalms 8:4'")
    page.evaluate("update('s2')")
    check('Identical repeated suggestion does not move',"labels('suggestions').join(',')==='Psalms 8:1,Psalms 8:3,Psalms 8:2' && labels()[0]==='Psalms 8:4'")
    page.evaluate("window.savedActivity=JSON.stringify(State.detectionHistory.map(d=>[d.updatedAt,d.activitySequence]));for(let i=0;i<10;i++)renderDetections()")
    check('Redraws do not refresh activity',"savedActivity===JSON.stringify(State.detectionHistory.map(d=>[d.updatedAt,d.activitySequence]))")
    page.locator('.det-timeline > [data-detection-section=suggestions]').last.locator('.det-btn-review').focus()
    page.evaluate("update('s2',{confidence:.98})")
    check('Focused updated card can move to first without losing focus',"document.activeElement===document.querySelector('.det-timeline > .detection-item .det-btn-review') && labels()[0]==='Psalms 8:2'")
    page.evaluate("window.focusedBefore=document.activeElement;emit('s4',6)")
    check('Inserting a newer card preserves focus on the prior card',"document.activeElement===focusedBefore")
    page.evaluate("update('s3',{confirmation:'quotation',autoEligible:true,sourceText:'Distinctive confirmed quotation'})")
    check('Promoted suggestion receives confirmed classification',"!labels('suggestions').includes('Psalms 8:3') && labels('confirmed')[0]==='Psalms 8:3'")
    check('Promoted match appears first in the shared timeline',"labels()[0]==='Psalms 8:3'")
    check('Promotion preserves a single event and card',"State.detectionHistory.length===6 && [...document.querySelectorAll('.det-ref')].filter(x=>x.textContent==='Psalms 8:3').length===1")
    check('Confirmed promotion is green, suggestions remain yellow',"document.querySelector('[data-detection-section=confirmed] .det-dot').classList.contains('high') && !document.querySelector('[data-detection-section=suggestions] .det-dot').classList.contains('high')")
    page.evaluate("emit('late',7,'suggestion',{sourceStart:1,sourceTime:clock-10000})")
    check('Newly accepted late response is visually newest',"labels()[0]==='Psalms 8:7'")
    check('Manual reordering never changes live output',"sends.length===0")
    check('Recorded match details remain absent',"!document.querySelector('.det-evidence') && !document.querySelector('#detectionsBody').textContent.includes('recorded matches')")
    page.evaluate('exportDetectionDiagnostics()')
    check('Diagnostics identify unified timeline ordering',"exports[0].interfaceRevision==='detection-global-order-v1.8.1-r2' && exports[0].panelOrdering==='global-latest-accepted-activity-first' && exports[0].panelLayout==='unified-timeline'")
    check('Diagnostics preserve actual rendered card order and classifications',"JSON.stringify(exports[0].renderedCardOrder)===JSON.stringify([...document.querySelectorAll('.det-timeline > .detection-item')].map(el=>({id:el.dataset.detectionKey,section:el.dataset.detectionSection})))")
    check('Debug export retains event activity stamps',"exports[0].detectionEvents.every(d=>Number.isFinite(d.updatedAt) && Number.isInteger(d.activitySequence))")
    check('Debug groups retain latest activity timestamps',"exports[0].detectionGroups.every(g=>Number.isFinite(g.latestUpdatedAt))")
    page.screenshot(path=str(OUT/'newest-first-timeline.png'),full_page=True)
    page.evaluate("for(let i=8;i<=30;i++)emit('long'+i,i);document.getElementById('detectionsBody').scrollTop=380;window.scrollBefore=document.getElementById('detectionsBody').scrollTop")
    page.evaluate("update('s1',{sourceText:'A later explanation'})")
    check('Supporting update preserves manual scroll position',"Math.abs(document.getElementById('detectionsBody').scrollTop-scrollBefore)<2")
    page.evaluate("update('s2',{sourceText:'Further accepted supporting evidence'})")
    check('Later suggestion update moves to the shared timeline head',"labels()[0]==='Psalms 8:2'")
    check('Repeated reordering preserves the operator scroll position',"Math.abs(document.getElementById('detectionsBody').scrollTop-scrollBefore)<2")
    page.evaluate('reset()')
    page.evaluate("for(let v=16;v<=27;v++)emit('range'+v,v,'reference',{book:'Daniel',chapter:3,ref:'Daniel 3:'+v,sourceStart:100,sourceEnd:150,passageId:'test-passage',passageVerses:Array.from({length:12},(_,i)=>16+i),announcedPassage:true,rangeStart:16,rangeEnd:27});")
    page.locator('.det-passage summary').click()
    page.evaluate("emit('other',4,'reference',{sourceStart:200});update('range16',{sourceText:'Further passage evidence'})")
    check('Expanded passage remains open after moving',"document.querySelector('.det-timeline > .det-group .det-passage').open")
    check('Passage members stay ascending, not reversed by recency',"[...document.querySelectorAll('.det-passage-verse')].map(el=>Number(el.textContent.split('.')[0])).join(',')==='16,17,18,19,20,21,22,23,24,25,26,27'")
    check('Primary passage action still starts at first verse',"document.querySelector('.det-timeline > .det-group .det-btn-present').textContent.includes('16')")
    for threshold in [.6,.75,.85]:
        page.evaluate('t=>{reset();State.settings.confidenceThreshold=t;emit("below",4,"quotation",{confidence:t-.0001});emit("equal",5,"quotation",{confidence:t});}',threshold)
        check(f'{threshold:.2f} benchmark remains inclusive',"document.querySelectorAll('.det-timeline > [data-detection-section=confirmed]').length===1 && State.detectionHistory.length===1")
    page.evaluate('reset();State.settings.confidenceThreshold=.75')
    page.evaluate("emit('xss',5,'suggestion',{text:'<img src=x onerror=window.injected=true>'})")
    check('Untrusted preview stays text',"!window.injected && !document.querySelector('.det-timeline img')")
    page.evaluate('clearDetections()')
    check('Clear panel keeps History',"getDetectionGroups().groups.length===0 && State.detectionHistory.length===1")
    assert not errors,errors;checks.append('No browser JavaScript exceptions')
    report={'passed':len(checks),'checks':checks,'limitations':'Production helper/handler/renderer in Chromium; Electron, microphone, cloud responses and output devices simulated.'}
    (OUT/'results.json').write_text(json.dumps(report,indent=2)+'\n');browser.close()
print(str(len(checks))+' detection-order Chromium checks passed')
