import json
import os
import shutil
from pathlib import Path
from playwright.sync_api import sync_playwright
ROOT=Path(__file__).resolve().parents[1]
OUT=ROOT/'test-results'/'registration'
OUT.mkdir(parents=True,exist_ok=True)
html=(ROOT/'src/renderer/registration.html').read_text()
status_html=(ROOT/'src/renderer/registration-status.html').read_text()
results=[]
def check(label,fn):
    fn();results.append({'name':label,'passed':True});print('PASS',label)
def eq(a,b):
    assert a==b,(a,b)
with sync_playwright() as p:
    browser=p.chromium.launch(executable_path=os.environ.get('CHROMIUM_EXECUTABLE') or shutil.which('chromium') or None,headless=True,args=['--no-sandbox'])
    page=browser.new_page(viewport={'width':520,'height':780})
    errors=[];page.on('pageerror',lambda e:errors.append(str(e)))
    def load(mode='pending',pending_state=False):
        page.goto('about:blank')
        page.evaluate('''([mode,pending])=>{
          window.calls={sends:0,skips:0,opens:0};
          window.electronAPI={
            getHardwareId:async()=> 'TEST-HARDWARE',
            getEmailSentState:async()=>pending?{sent:true,email:'test@example.test',fullName:'Test User',church:'Test Church'}:{sent:false},
            sendRegistrationEmail:async()=>{window.calls.sends++;if(mode==='pending')return new Promise(r=>window.finishEmail=r);if(mode==='success')return {success:true};if(mode==='reject')throw Error('Connection failed. You can continue without registering.');return {success:false,error:'The registration email service did not respond in time. You can retry or choose Continue without registering.'};},
            skipRegistration:async()=>{window.calls.skips++;return {success:true,registered:false};},
            openExternal:async()=>{}
          };
        }''',[mode,pending_state])
        page.set_content(html,wait_until='load')
        page.wait_for_function("document.getElementById('hwIdDisplay').textContent.includes('TEST-HARDWARE')")
    def fill():
        page.locator('#nameInput').fill('Test User');page.locator('#emailInput').fill('test@example.test')
    load()
    check('Continue button visible without submitting any registration details',lambda: eq(page.locator('#skipBtn').is_visible(),True))
    page.locator('#skipBtn').click()
    check('Continue invokes main-process bridge even with empty form',lambda:eq(page.evaluate('window.calls.skips'),1))
    load();fill();page.locator('#sendBtn').click()
    check('Sending disables only Send and leaves Continue enabled',lambda:eq((page.locator('#sendBtn').is_disabled(),page.locator('#skipBtn').is_enabled()),(True,True)))
    page.locator('#skipBtn').click()
    check('Continue stays callable during an unresolved send',lambda:eq(page.evaluate('window.calls.skips'),1))
    load('timeout');fill();page.locator('#sendBtn').click()
    page.wait_for_function("!document.getElementById('sendBtn').disabled")
    check('Timeout shows error and restores Send for retry',lambda: eq('did not respond in time' in page.locator('#status').inner_text() and page.locator('#sendBtn').is_enabled(),True))
    page.screenshot(path=str(OUT/'registration-timeout.png'))
    page.locator('#sendBtn').click();page.wait_for_function('window.calls.sends===2')
    check('Retry invokes sender again after a settled failure',lambda:eq(page.evaluate('window.calls.sends'),2))
    load('success');fill();page.locator('#sendBtn').click();page.locator('#successView.show').wait_for()
    check('Email accepted screen retains Continue and resend options',lambda:eq((page.locator('#skipBtn').is_visible(),page.locator('.btn-back').is_visible()),(True,True)))
    page.screenshot(path=str(OUT/'registration-success.png'))
    page.locator('.btn-back').click()
    check('Resend returns to form with entered details preserved',lambda:eq((page.locator('#emailInput').input_value(),page.locator('#sendBtn').is_enabled()),('test@example.test',True)))
    load(pending_state=True);page.locator('#successView.show').wait_for()
    check('Previously sent email state reopens with a Continue option',lambda:eq(page.locator('#skipBtn').is_visible(),True))
    load('reject');fill();page.locator('#sendBtn').click();page.wait_for_function("!document.getElementById('sendBtn').disabled")
    check('Rejected IPC call does not leave Send stuck',lambda:eq(page.locator('#sendBtn').is_enabled(),True))
    for height in [620,720,780]:
        page.set_viewport_size({'width':520,'height':height});load()
        box=page.locator('#skipBtn').bounding_box()
        check(f'Continue fits onscreen at 520x{height}',lambda box=box,height=height: eq(box['y']>=0 and box['y']+box['height']<=height,True))
    page.set_viewport_size({'width':520,'height':780});load()
    page.evaluate('delete window.electronAPI.skipRegistration');page.locator('#skipBtn').click()
    check('Missing preload method shows actionable mismatch error',lambda:eq('incomplete' in page.locator('#skipStatus').inner_text() and page.locator('#skipBtn').is_enabled(),True))
    page.goto('about:blank')
    page.evaluate('''()=>{
      window.calls={opens:0,closes:0};window.close=()=>window.calls.closes++;
      window.electronAPI={getRegistrationStatus:async()=>({registered:false,hwId:'TEST-HARDWARE'}),getHardwareId:async()=> 'TEST-HARDWARE',on:()=>{},openRegistrationWindow:async()=>{window.calls.opens++;return {success:true};}};
    }''')
    page.set_content(status_html);page.locator('#registerNowBtn').wait_for();page.locator('#registerNowBtn').click()
    check('Help status screen opens form before closing itself',lambda:eq(page.evaluate('window.calls'),{'opens':1,'closes':1}))
    check('No renderer JavaScript exceptions',lambda:eq(errors,[]))
    browser.close()
(OUT/'browser-results.json').write_text(json.dumps({'checks':results,'total':len(results),'passed':len(results),'errors':errors},indent=2))
