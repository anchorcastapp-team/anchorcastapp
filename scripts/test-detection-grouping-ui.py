"""Production grouping/presentation/parser and renderer in real Chromium.
Native IPC, output, and speech providers are simulated; no external requests.
Run with Python playwright installed and CHROMIUM_PATH set to your browser.
"""
import json, os, re
from pathlib import Path
from playwright.sync_api import sync_playwright
ROOT=Path(__file__).resolve().parents[1]
OUT=ROOT/'test-results'/'detection-grouping';OUT.mkdir(parents=True,exist_ok=True)
app=(ROOT/'src/renderer/js/app.js').read_text()
fixtures=json.loads((ROOT/'scripts/fixtures/detection-grouping.json').read_text())['sessions']
def section(a,b):
    start=app.index(a);return app[start:app.index(b,start+len(a))]
checks=[]
with sync_playwright() as p:
    browser=p.chromium.launch(executable_path=os.environ.get('CHROMIUM_PATH','/usr/bin/chromium'),headless=True,args=['--no-sandbox'])
    page=browser.new_page(viewport={'width':1100,'height':870});errors=[]
    page.on('pageerror',lambda e:errors.append(str(e)));page.route('**/*',lambda r:r.abort())
    page.set_content('''<!doctype html><html lang="en"><body><h1>AnchorCast · Detection grouping</h1>
    <p class="fixture-notice">Component test — simulated output, not a native installer</p>
    <button id="displayModeBadge">Manual</button><div id="fixture-output">No Scripture on air</div>
    <section class="panel"><div class="panel-header">AI DETECTIONS</div><div class="panel-body" id="detectionsBody">
    <div id="detectionPendingStatus" role="status" aria-live="polite" hidden></div><div id="detectionsEmpty">Waiting for Scripture.</div></div></section>
    <div id="toast" role="status"></div></body></html>''')
    page.add_style_tag(content=re.sub(r'^@import[^\n]*','',(ROOT/'src/renderer/css/app.css').read_text(),flags=re.M))
    page.add_style_tag(content='body{display:block;height:auto;padding:26px;overflow:auto}h1{font-size:23px;color:var(--gold);margin:0 0 5px}.fixture-notice{color:var(--text-dim);margin-bottom:18px;font-size:11px}.panel{height:610px;margin-top:18px;}#fixture-output{padding:18px;border:1px solid var(--border-lit);border-radius:8px;margin-top:14px;min-height:60px}#toast{position:static;opacity:1;margin-top:12px}')
    page.add_script_tag(content='''const State={settings:{confidenceThreshold:.75,displayMode:'manual'},isAutoMode:false,isLive:true,currentTranslation:'TEST',detections:[],detectionHistory:[],transcriptLines:[],_appInitComplete:true};
    let stored={...State.settings,unrelated:'preserved'},sends=[],scheduled=[],reviewed=[],exports=[];
    window.electronAPI={getSettings:async()=>({...stored}),saveSettings:async s=>{stored={...s};return {success:true}},loadDetectionReviewData:async()=>({phrases:[]}),exportFile:async o=>{exports.push(JSON.parse(o.content));return {success:true}}};
    function toast(t){document.getElementById('toast').textContent=t;}function _pushReplayEvent(){}function addToQueue(b,c,v){scheduled.push({b,c,v});}function openDetectionReviewPanel(){}function selectDetectionReview(id){reviewed.push(id);}function navigateBibleSearch(){}function updateOverlayTextOnMediaUI(){}function updateOnlineUI(){}
    function escapeHtml(s){return String(s).replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));}
    function presentVerse(b,c,v,ref,options={}){if(options.origin!=='auto')cancelAutomaticScripture('operator-present');State.liveVerse={book:b,chapter:c,verse:v};sends.push({b,c,v});document.getElementById('fixture-output').textContent=ref;}
    function presentVerseRange(b,c,v,end,ref,options={}){presentVerse(b,c,v,ref,options);}
    ''')
    for f in ['bible.js','scripture-references.js','detection-policy.js','detection-groups.js','auto-scripture.js','ai-detection.js']:
        page.add_script_tag(content=(ROOT/'src/renderer/js'/f).read_text())
    for a,b in [('function showDetectionStatus(','// ─── VERSE DETECTION REVIEW PANEL'),('let _modeSaveChain','// ─── PROJECTION'),('function applySettings(','function overlayTextOnMediaEnabled(')]:page.add_script_tag(content=section(a,b))
    page.evaluate('f=>window.fixtures=f',fixtures)
    page.evaluate('''async()=>{
      const data=Array.from({length:29},(_,i)=>({b:27,c:3,v:i+1,t:`Test fixture text for Daniel 3:${i+1}.`}));
      data[24].t='Lo, I see four men loose, walking in the midst of the fire, and they have no hurt.';
      BibleDB.loadFromJSON(data,'TEST');
      await AIDetection.init('',handleDetection,{getTranslation:()=>State.currentTranslation,getSettings:()=>State.settings,onStatus:showDetectionStatus});
      document.getElementById('displayModeBadge').onclick=()=>setDisplayMode(!State.isAutoMode);
      window.feed=text=>{const line={id:'line'+State.transcriptLines.length,text,time:Date.now()};State.transcriptLines.push(line);AIDetection.processText(text,false,line);};
      window.reset=async()=>{await setDisplayMode(false,{notify:false});getAutoScriptureController().reset();AIDetection.clearCache();State.detections=[];State.detectionHistory=[];State.transcriptLines=[];State.settings.confidenceThreshold=.75;sends=[];scheduled=[];reviewed=[];renderDetections();};
      window.replay=name=>{const source=fixtures[name],first=Math.min(...source.matches.map(d=>d.sourceTime)),shift=Date.now()-first;for(const raw of [...source.matches].sort((a,b)=>a.createdAt-b.createdAt)){const d={...raw,sourceTime:raw.sourceTime+shift,createdAt:raw.createdAt+shift,text:`Verse preview: ${raw.ref} (test fixture).`};handleDetection(d);}};
    }''')
    def check(name,expr):
        assert page.evaluate(expr),name
        checks.append(name)
    page.evaluate("replay('philippians')")
    check('Five Philippians records appear in one confirmed card',"document.querySelectorAll('.det-timeline > .detection-item[data-detection-section=confirmed]').length===1 && document.querySelector('.det-timeline > [data-detection-section=confirmed] .det-ref').textContent==='Philippians 1:6'")
    check('All five Philippians occurrences remain in History',"State.detectionHistory.filter(d=>d.ref==='Philippians 1:6').length===5")
    check('Grouped score retains explicit 97% rather than averaging',"document.querySelector('.det-timeline > [data-detection-section=confirmed] .det-score').textContent==='97%'")
    check('Related suggestions share the visible timeline with the confirmed group',"document.querySelectorAll('.det-timeline > [data-detection-section=suggestions]').length===6 && document.querySelectorAll('.det-timeline > .detection-item').length===7 && !document.querySelector('.det-confirmed, .det-suggestions')")
    check('Suggestion labels remain explicit and indicators remain unconfirmed',"[...document.querySelectorAll('.det-timeline > [data-detection-section=suggestions]')].every(el=>el.querySelector('.det-readiness').textContent==='Suggestion / Review — not a confirmed citation' && !el.querySelector('.det-dot').classList.contains('high'))")
    check('Manual replay never changes simulated live output','sends.length===0')
    check('Recorded matches are absent from live detection canvas',"!document.querySelector('.det-evidence') && !document.querySelector('.det-timeline > [data-detection-section=confirmed]').textContent.includes('recorded matches')")
    page.locator('.det-timeline > .detection-item[data-detection-section=confirmed] > .det-actions > .det-btn-review').click()
    check('Individual matches remain separately reviewable','reviewed.length===1')
    page.locator('.det-timeline > .detection-item[data-detection-section=confirmed] > .det-actions > .det-btn-present').click()
    check('Grouped Present targets Philippians1:6','sends.length===1 && sends[0].b===\'Philippians\' && sends[0].c===1 && sends[0].v===6')
    page.locator('.det-timeline > .detection-item[data-detection-section=confirmed] > .det-actions > .det-btn-review').focus()
    page.evaluate("(()=>{const d=State.detections.find(d=>d.ref==='Philippians 1:6' && d.confirmation==='suggestion');handleDetection({...d,isUpdate:true,sourceText:d.sourceText+' More explanation.',confidence:.99});})()")
    check('Supporting update keeps recorded matches out of canvas',"!document.querySelector('.det-evidence')")
    check('Keyboard focus survives an evidence update',"document.activeElement.matches('.det-timeline > [data-detection-section=confirmed] .det-btn-review')")
    check('A 99% suggestion cannot turn group score into99%',"document.querySelector('.det-timeline > [data-detection-section=confirmed] .det-score').textContent==='97%'")
    check('Evidence update does not create sixth history record',"State.detectionHistory.filter(d=>d.ref==='Philippians 1:6').length===5")
    page.screenshot(path=str(OUT/'philippians-grouped.png'))
    page.locator('.det-timeline > [data-detection-section=suggestions] .det-btn-review').first.click()
    check('Suggestions remain independently reviewable','reviewed.length===2')
    page.locator('.det-timeline > [data-detection-section=suggestions] .det-btn-review').first.focus()
    page.evaluate('window.focusedSuggestion=document.activeElement')
    page.evaluate('renderDetections()')
    check('Background redraw preserves suggestion focus and all cards',"document.activeElement===focusedSuggestion && document.querySelectorAll('.det-timeline > .detection-item').length===7")
    page.evaluate('exportDetectionDiagnostics()')
    check('Debug export distinguishes groups from occurrence count',"exports[0].confirmedCardCount===1 && exports[0].suggestionCardCount===6 && exports[0].panelOccurrenceCount===11 && exports[0].detectionEvents.length===11")
    check('Debug export identifies current detector and unified timeline',"exports[0].revision==='pending-reference-lifecycle-v1.8.2' && exports[0].interfaceRevision==='detection-global-order-v1.8.1-r2' && exports[0].panelLayout==='unified-timeline'")
    check('Debug export preserves the order of rendered groups',"exports[0].renderedCardOrder.map(d=>d.id).join('|')===[...document.querySelectorAll('.det-timeline > .detection-item')].map(el=>el.dataset.detectionKey).join('|')")
    check('History export contains shared discussion identity',"new Set(exports[0].detectionEvents.filter(d=>d.ref==='Philippians 1:6').map(d=>d.discussionId)).size===1")
    page.evaluate("async()=>{await reset();replay('john');}")
    check('1 John also has only one confirmed group',"document.querySelectorAll('.det-timeline > .detection-item[data-detection-section=confirmed]').length===1 && document.querySelector('.det-timeline > [data-detection-section=confirmed] .det-ref').textContent==='1 John 1:9'")
    check('1 John keeps all four related match records',"!document.querySelector('.det-timeline > [data-detection-section=confirmed] .det-evidence') && State.detectionHistory.filter(d=>d.ref==='1 John 1:9').length===4")
    page.evaluate("()=>{for(const d of State.detectionHistory){d.sourceTime=Date.now()-60000;} renderDetections();}")
    check('Confirmed score remains green after 20-second Auto freshness period',"document.querySelector('.det-timeline > [data-detection-section=confirmed] .det-dot').classList.contains('high') && document.querySelector('.det-timeline > [data-detection-section=confirmed] .det-readiness').textContent.includes('Earlier occurrence')")
    page.screenshot(path=str(OUT/'clean-confirmed-stale.png'))
    page.evaluate('reset()')
    page.evaluate("feed('Daniel chapter three verses 16 to 27.')")
    page.wait_for_timeout(750)
    check('Streaming Daniel range creates one grouped card',"document.querySelectorAll('.det-timeline > .detection-item[data-detection-section=confirmed]').length===1 && document.querySelector('.det-ref').textContent==='Daniel 3:16–27'")
    check('Twelve range member records are preserved','State.detectionHistory.length===12')
    check('Range primary action starts at16',"document.querySelector('.det-timeline > .det-group[data-detection-section=confirmed] > .det-actions > .det-btn-present').textContent.includes('16')")
    check('Range stays off live output inManual','sends.length===0')
    page.locator('.det-passage > summary').click()
    check('Expanded passage has twelve ascending rows',"[...document.querySelectorAll('.det-passage-verse')].map(el=>Number(el.textContent.split('.')[0])).join(',')==='16,17,18,19,20,21,22,23,24,25,26,27'")
    page.locator('.det-passage-verse .det-btn-present').filter(has_text='Present 26').click()
    check('Any expanded member can be presented manually','sends.at(-1).v===26')
    page.locator('.det-timeline > .det-group[data-detection-section=confirmed] > .det-actions > .det-btn-queue').click()
    check('Schedule passage includes all members in ascendingorder',"scheduled.map(d=>d.v).join(',')==='16,17,18,19,20,21,22,23,24,25,26,27'")
    page.screenshot(path=str(OUT/'daniel-passage-expanded.png'))
    page.evaluate('clearDetections()')
    check('Clear panel removes groups but keeps all occurrences','getDetectionGroups().groups.length===0 && State.detectionHistory.length===12')
    page.evaluate('async()=>{await reset();await setDisplayMode(true);}')
    page.evaluate("feed('Daniel 3:16-27.')")
    page.wait_for_timeout(1600)
    check('Auto first output is16, not20 or27','sends.length===1 && sends[0].v===16')
    check('Unread range tail does not enter Auto queue','getAutoScriptureController().pendingCount()===0')
    page.wait_for_timeout(2100)
    check('Auto does not race through unspoken verses','sends.length===1')
    page.evaluate("feed('Next verse.')")
    page.wait_for_timeout(1500)
    check('Next verse moves reading from16 to17, not28',"sends.map(d=>d.v).join(',')==='16,17'")
    check('Announced passage remains one card after reading progress',"document.querySelectorAll('.det-timeline > .detection-item[data-detection-section=confirmed]').length===1")
    page.evaluate("feed('Lo, I see four men loose, walking in the midst of the fire, and they have no hurt.')")
    page.wait_for_timeout(2200)
    check('Distinct installed-text quotation can advance to25','sends.at(-1).v===25')
    page.evaluate("feed('Next verse.')")
    page.wait_for_timeout(2100)
    check('Reading cursor follows confirmed quotation: next is26','sends.at(-1).v===26')
    page.evaluate('async()=>{await reset();await setDisplayMode(true);}')
    page.evaluate("feed('Daniel 3:16-27.')")
    page.wait_for_timeout(750)
    page.evaluate('setDisplayMode(false)')
    page.wait_for_timeout(1500)
    check('Switching to Manual during queue wait prevents live dispatch','sends.length===0')
    for threshold in [.6,.75,.85]:
        page.evaluate('reset()');page.evaluate('(t)=>State.settings.confidenceThreshold=t',threshold)
        page.evaluate('''t=>{
          const base={book:'Philippians',chapter:1,verse:6,ref:'Philippians 1:6',type:'direct',confirmation:'reference',autoEligible:true,sourceTime:Date.now(),sourceStart:100,sourceEnd:120,text:'Threshold test fixture.'};
          handleDetection({...base,eventKey:'below',confidence:t-.0001});
          handleDetection({...base,eventKey:'at',confidence:t});
        }''',threshold)
        check(f'{threshold*100:.0f}% rejects only below benchmark, not equality',"State.detectionHistory.length===1 && State.detectionHistory[0].eventKey==='at'")
        check(f'{threshold*100:.0f}% qualifying Manual card readiness isgreen',"document.querySelector('.det-timeline > [data-detection-section=confirmed] .det-dot').classList.contains('high') && document.querySelector('.det-readiness').textContent==='Ready — Manual mode'")
    page.evaluate('reset()')
    page.evaluate('''()=>{handleDetection({book:'Philippians',chapter:1,verse:6,ref:'Philippians 1:6',type:'ai',confidence:.99,confirmation:'suggestion',autoEligible:false,sourceTime:Date.now(),eventKey:'untrusted',sourceStart:100,sourceText:'<img src=x onerror="window.injection=true">',text:'<script>window.injection=true</script>'});}''')
    check('Untrusted evidence renders as text, never as HTML',"!window.injection && !document.querySelector('.det-timeline > [data-detection-section=suggestions] img') && !document.querySelector('.det-timeline > [data-detection-section=suggestions] script')")
    check('99% suggestion alone cannot become confirmed',"document.querySelectorAll('.det-timeline > .det-group[data-detection-section=confirmed]').length===0")
    assert not errors,errors;checks.append('No browser JavaScript exceptions')
    report={'passed':len(checks),'checks':checks,'limitations':'Real Chromium with production JS/CSS; native Electron, output window, IPC and speech providers simulated.'}
    (OUT/'results.json').write_text(json.dumps(report,indent=2)+'\n')
    browser.close()
print(f'{len(checks)} grouping Chromium checks passed')
