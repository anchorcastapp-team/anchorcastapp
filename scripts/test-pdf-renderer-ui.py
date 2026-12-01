"""Tests production HTML/render orchestration with a synthetic PDF.js API in Chromium.
Not a native Electron/PDF.js conversion test. Run smoke-pdf-renderer-electron.cjs for that.
"""
import json, subprocess, urllib.request, urllib.error
from pathlib import Path
from playwright.sync_api import sync_playwright
ROOT = Path(__file__).resolve().parents[1]
OUT = ROOT / 'test-results' / 'pdf-renderer'; OUT.mkdir(parents=True, exist_ok=True)
checks = []
def check(name, condition):
    if not condition: raise AssertionError(name)
    checks.append(name)
with sync_playwright() as p:
    browser = p.chromium.launch(executable_path='/usr/bin/chromium', headless=True, args=['--no-sandbox'])
    for mode in ('success', 'cancel', 'password'):
        process = subprocess.Popen(['node', str(ROOT/'scripts/pdf-renderer-ui-test-server.cjs'), mode], stdout=subprocess.PIPE, stderr=subprocess.PIPE, text=True)
        meta = json.loads(process.stdout.readline())
        page = browser.new_page(viewport={'width':520, 'height':270})
        external=[]
        page.on('request', lambda r: external.append(r.url) if not r.url.startswith(meta['url'].rsplit('/',1)[0]) else None)
        # Chromium in this container blocks navigation to loopback via managed policy.
        # Use explicit test transport injection; no browser or system policy is modified.
        origin=meta['url'].split('/',3)[:3]; origin='/'.join(origin)
        def transport(payload):
            headers=payload.get('headers',{}); headers['Origin']=origin
            body=bytes(payload['body']) if payload.get('body') is not None else None
            req=urllib.request.Request(payload['url'],data=body,method=payload.get('method','GET'),headers=headers)
            try:
                with urllib.request.urlopen(req,timeout=10) as response: return {'status':response.status,'text':response.read().decode()}
            except urllib.error.HTTPError as err: return {'status':err.code,'text':err.read().decode()}
        page.expose_function('__transport',transport)
        html=(ROOT/'src/pdf-renderer/index.html').read_text()
        html=html.replace('<link rel="stylesheet" href="style.css">','<style>'+(ROOT/'src/pdf-renderer/style.css').read_text()+'</style>').replace('<script type="module" src="render.mjs"></script>','')
        page.set_content(html)
        stub=(Path(meta['root'])/'pdfjs/legacy/build/pdf.mjs').read_text().replace('export ','')
        page.evaluate("window.__pdfjs=(()=>{"+stub+";return {version,GlobalWorkerOptions,VerbosityLevel,AnnotationMode,getDocument};})();")
        page.evaluate("""window.fetch=async (url,options={})=>{
          let body=options.body==null?null:typeof options.body==='string'?Array.from(new TextEncoder().encode(options.body)):Array.from(new Uint8Array(await options.body.arrayBuffer()));
          const result=await window.__transport({url:String(url),method:options.method||'GET',headers:options.headers||{},body});
          return {ok:result.status>=200&&result.status<300,status:result.status,json:async()=>JSON.parse(result.text)};
        };void 0;""")
        source=(ROOT/'src/pdf-renderer/render.mjs').read_text().replace('import.meta.url',json.dumps(meta['url'].replace('index.html','render.mjs'))).replace("await import('./pdfjs/legacy/build/pdf.mjs')",'window.__pdfjs')
        page.evaluate("window.__renderPromise=(async()=>{"+source+"})().finally(()=>window.__done=true);void 0;")
        page.wait_for_function('Boolean(window.__pdfOptions)')
        check(mode+' heading', page.locator('h1').inner_text()=='Importing your PDF')
        check(mode+' Cancel visible', page.locator('#cancel').is_visible())
        check(mode+' no Node bridge', page.evaluate('typeof window.require')=='undefined')
        check(mode+' scripting disabled', page.evaluate('window.__pdfOptions.enableScripting') is False)
        check(mode+' eval disabled', page.evaluate('window.__pdfOptions.isEvalSupported') is False)
        if mode=='cancel':
            page.get_by_role('button', name='Cancel import').click()
        elif mode=='success':
            page.wait_for_function("document.querySelector('#status').textContent.includes('page 1')")
            page.screenshot(path=str(OUT/'pdf-import-progress.png'))
        page.wait_for_function('window.__done === true',timeout=12000)
        line=process.stdout.readline(); data=json.loads(line)
        process.wait(timeout=15)
        if mode=='success':
            check('Two actual canvas PNG uploads', data['result']['pageCount']==2)
            check('Ascending saved page filenames', data['files']==['slide-0001.png','slide-0002.png'])
        else:
            check(mode+' clear error code', data['error']==('PDF_CANCELLED' if mode=='cancel' else 'PDF_PASSWORD'))
        check(mode+' proxy has no destroy method', page.evaluate('typeof window.__pdfProxy.destroy')=='undefined')
        check(mode+' loading task destroyed once', page.evaluate('window.__taskDestroyed')==1)
        check(mode+' local URLs only', external==[])
        check(mode+' server cleaned up', process.returncode==0)
        page.close()
    browser.close()
report={'kind':'Chromium UI orchestration with synthetic PDF.js API and explicit loopback transport injection','checks':len(checks),'passed':checks,
        'realPdfJsTested':False,'nativeElectronTested':False}
(OUT/'ui-results.json').write_text(json.dumps(report,indent=2))
print(json.dumps({'passed':len(checks)}))
