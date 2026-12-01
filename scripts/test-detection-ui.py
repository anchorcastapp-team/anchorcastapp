"""Chromium component checks using production detector and UI/history functions.
Requires the optional Python playwright package and a locally installed Chromium.
No real microphone, Electron, speech-provider API, or registration service is used.
"""
import json
import os
import re
from pathlib import Path
from playwright.sync_api import sync_playwright
ROOT = Path(__file__).resolve().parents[1]
OUT = ROOT / 'test-results' / 'detection-history'
OUT.mkdir(parents=True, exist_ok=True)
app = (ROOT/'src/renderer/js/app.js').read_text()
def section(start, end):
    a = app.index(start)
    return app[a:app.index(end, a + len(start))]
with sync_playwright() as p:
    browser = p.chromium.launch(executable_path=os.environ.get('CHROMIUM_PATH','/usr/bin/chromium'), headless=True, args=['--no-sandbox'])
    page = browser.new_page(viewport={'width':900,'height':700})
    errors = []
    page.on('pageerror', lambda e: errors.append(str(e)))
    page.route('**/*', lambda route: route.abort())
    page.set_content('''<!doctype html><html><body><div id="transcriptBody"></div>
    <div class="panel"><div class="panel-header"><strong>AI Detections</strong><span style="flex:1"></span>
    <button id="detectionDiagnosticsBtn">Debug log</button><button id="clearDetectionsBtn">Clear panel</button></div>
    <div id="detectionsBody"><div id="detectionsEmpty">Detected verses appear here.</div></div></div>
    <div id="toast" role="status"></div></body></html>''')
    page.add_style_tag(content=re.sub(r'^@import[^\n]*', '', (ROOT/'src/renderer/css/app.css').read_text(), flags=re.MULTILINE))
    page.add_style_tag(content='body{display:block;padding:24px;overflow:auto;height:auto}.panel{height:530px;width:620px}.panel-header{display:flex;gap:12px}#toast{position:static;margin-top:18px;color:var(--gold);opacity:1}')
    page.add_script_tag(content='''const State={transcriptLines:[],detections:[],detectionHistory:[],transcriptGeneration:0,settings:{},isRecording:false,currentTranslation:'KJV'};
    window.saved=[];window.exports=[];window.replays=[];
    window.electronAPI={loadDetectionReviewData:async()=>({phrases:[]}), saveTranscript:async d=>{saved.push(d);return {success:true}},
      clearTranscriptAutosave:async()=>({success:true}),exportFile:async d=>{exports.push(d);return {success:true}}};
    function toast(t){document.getElementById('toast').textContent=t;}
    function _pushReplayEvent(...a){replays.push(a)}
    function presentVerse(){}function addToQueue(){}function navigateBibleSearch(){}function sendPreviewToLive(){}
    function selectDetectionReview(){}function openDetectionReviewPanel(){}
    function escapeHtml(t){return String(t).replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));}
    ''')
    for f in ['bible.js','scripture-references.js','detection-policy.js','detection-groups.js','auto-scripture.js','ai-detection.js']:
        page.add_script_tag(content=(ROOT/'src/renderer/js'/f).read_text())
    for a,b in [('function showDetectionStatus(', 'function handleDetection('),('function handleDetection(', 'function renderDetections('),('function renderDetections(', 'function clearDetections()'),
                ('function clearDetections()', '// ─── VERSE DETECTION REVIEW PANEL'),
                ('async function saveTranscriptHistory()', '// ─── MIC ANIMATION')]:
        page.add_script_tag(content=section(a,b))
    page.add_script_tag(content='''document.getElementById('clearDetectionsBtn').onclick=clearDetections;
    document.getElementById('detectionDiagnosticsBtn').onclick=exportDetectionDiagnostics;
    function feed(text){const l={id:'ui-'+(State.transcriptLines.length+1),text,time:Date.now()};State.transcriptLines.push(l);AIDetection.processText(text,false,l);}
    ''')
    page.evaluate("async()=>{await AIDetection.init('',handleDetection,{getTranslation:()=>State.currentTranslation});BibleDB.loadFromJSON([{b:49,c:3,v:20,t:'Test fixture: Ephesians chapter 3, verse 20.'},{b:49,c:3,v:21,t:'Test fixture: Ephesians chapter 3, verse 21.'}], 'KJV');}")
    checks=[]
    def check(name, expr):
        assert page.evaluate(expr), name
        checks.append(name)
    page.evaluate("feed('Ephesians 3:20');feed('And 21. Amen.')")
    page.wait_for_timeout(720)
    check('Verse continuation grouped into one passage with both verses retained',"document.querySelectorAll('.detection-item').length===1 && document.querySelector('.det-ref').textContent==='Ephesians 3:20–21' && State.detectionHistory.length===2")
    page.click('#clearDetectionsBtn')
    check('Panel is cleared',"document.querySelectorAll('.detection-item').length===0")
    check('Historical events and transcript retained',"State.detectionHistory.length===2 && State.transcriptLines.length===2")
    check('Clear confirmation explains preservation',"document.getElementById('toast').textContent.includes('history preserved')")
    page.evaluate("feed('Ephesians 3:20')")
    page.wait_for_timeout(720)
    check('Identical later quotation reappears',"document.querySelectorAll('.detection-item').length===1 && State.detectionHistory.length===3")
    page.evaluate('saveTranscriptHistory()')
    check('History save includes both appearances and continuation',"saved[0].detectedVerses.join('|')==='Ephesians 3:20|Ephesians 3:21|Ephesians 3:20'")
    check('Saved source ids refer to correct occurrences',"saved[0].detectionEvents[0].sourceLineId==='ui-3' && saved[0].detectionEvents[2].sourceStartLineId==='ui-1'")
    page.click('#detectionDiagnosticsBtn')
    check('Debug button exports current detector JSON',"exports.length===1 && JSON.parse(exports[0].content).revision==='pending-reference-lifecycle-v1.8.2'")
    check('Debug export describes the visible unified timeline',"JSON.parse(exports[0].content).panelLayout==='unified-timeline' && JSON.parse(exports[0].content).renderedCardOrder.length===1 && JSON.parse(exports[0].content).renderedCardOrder[0].id===document.querySelector('.det-timeline > .detection-item').dataset.detectionKey")
    check('Debug export distinguishes panel and history totals',"JSON.parse(exports[0].content).visiblePanelCount===1 && JSON.parse(exports[0].content).transcriptDetectionCount===3")
    check('Debug output contains no settings/credentials object',"!('settings' in JSON.parse(exports[0].content))")
    page.screenshot(path=str(OUT/'panel-and-history.png'))
    assert not errors, errors
    checks.append('No browser JavaScript errors')
    (OUT/'results.json').write_text(json.dumps({'passed':len(checks),'checks':checks,'limitations':'Isolated Chromium components; native Electron/real providers not exercised.'},indent=2))
    browser.close()
print(f'{len(checks)} Chromium component checks passed')
