"""Browser tests of real registration pages with a stubbed native bridge.

No email, provider key, external page, or real activation is used.
"""
import json
import os
import shutil
from pathlib import Path
from playwright.sync_api import sync_playwright

ROOT = Path(__file__).resolve().parents[1]
OUT = ROOT / 'test-results' / 'registration-service-ui'
OUT.mkdir(parents=True, exist_ok=True)
helper = (ROOT / 'src/renderer/js/registration-link.js').read_text()
form = (ROOT / 'src/renderer/registration.html').read_text().replace('<script src="js/registration-link.js"></script>', '<script>' + helper + '</script>')
status = (ROOT / 'src/renderer/registration-status.html').read_text().replace('<script src="js/registration-link.js"></script>', '<script>' + helper + '</script>')
results = []

def check(name, value):
    assert value, name
    results.append({'name': name, 'passed': True})
    print('PASS', name)

with sync_playwright() as p:
    browser = p.chromium.launch(executable_path=os.environ.get('CHROMIUM_EXECUTABLE') or shutil.which('chromium') or None, headless=True, args=['--no-sandbox'])
    page = browser.new_page(viewport={'width': 520, 'height': 780})
    errors = []
    page.on('pageerror', lambda error: errors.append(str(error)))

    def load(html, mode='ok'):
        page.goto('about:blank')
        page.evaluate('''mode => {
          window.calls={activate:[],close:0};window.close=()=>window.calls.close++;
          let registered=false;
          window.electronAPI={
            getHardwareId:async()=> 'GP-1234-ABCD-5678-90EF',getEmailSentState:async()=>({sent:false}),
            getRegistrationStatus:async()=>({registered,hwId:'GP-1234-ABCD-5678-90EF',fullName:'<img src=x onerror=alert(1)>',email:'test@example.test'}),
            activateRegistration:async(...args)=>{
              window.calls.activate.push(args);
              if(mode==='fail')return {success:false,error:'AnchorCast could not save registration.'};
              if(mode==='pending')return new Promise(resolve=>window.finishActivation=resolve);
              registered=true;return {success:true};
            },
            sendRegistrationEmail:async()=>({success:true,warning:'Email sent; pending state could not be saved.'}),
            on:()=>{},openRegistrationWindow:async()=>({success:true}),skipRegistration:async()=>({success:true}),openExternal:()=>{}
          };
        }''', mode)
        page.set_content(html)

    link = 'anchorcast://register?token=' + ('a' * 64) + '&email=test%40example.test&hwId=GP-1234-ABCD-5678-90EF&name=100%25%20Faith'
    load(form)
    page.locator('summary').click()
    page.locator('#activationLinkInput').fill(link)
    page.locator('#activateLinkBtn').click()
    page.wait_for_function('window.calls.close === 1')
    check('Paste fallback invokes native verification with percent name decoded once', page.evaluate('window.calls.activate[0][0]') == '100% Faith')
    check('Form closes only after native activation reports success', page.evaluate('window.calls.close') == 1)

    load(form, 'fail')
    page.locator('summary').click()
    page.locator('#activationLinkInput').fill(link)
    page.locator('#activateLinkBtn').click()
    page.wait_for_function("document.getElementById('activationLinkStatus').textContent.includes('could not save')")
    check('Native persistence failure keeps form open and retry enabled', page.evaluate('window.calls.close') == 0 and page.locator('#activateLinkBtn').is_enabled())
    page.locator('#activateLinkBtn').click()
    page.wait_for_function('window.calls.activate.length === 2')
    check('Activation can be retried after save failure', page.evaluate('window.calls.activate.length') == 2)

    load(form, 'pending')
    page.locator('summary').click()
    page.locator('#activationLinkInput').fill(link)
    page.locator('#activateLinkBtn').click()
    check('Pending activation disables duplicate submit while Continue stays available', page.locator('#activateLinkBtn').is_disabled() and page.locator('#skipBtn').is_enabled())
    page.evaluate("window.finishActivation({success:false,error:'Temporary failure'})")
    page.wait_for_function("!document.getElementById('activateLinkBtn').disabled")

    load(form)
    page.locator('summary').click()
    page.locator('#activationLinkInput').fill(link.replace('GP-1234-ABCD-5678-90EF', 'GP-0000-0000-0000-0000'))
    page.locator('#activateLinkBtn').click()
    page.wait_for_function("document.getElementById('activationLinkStatus').textContent.includes('different computer')")
    check('Different-device link is explained before IPC and cannot activate', page.evaluate('window.calls.activate.length') == 0)

    load(form)
    page.locator('#nameInput').fill('Name')
    page.locator('#emailInput').fill('test@example.test')
    page.locator('#sendBtn').click()
    page.locator('#successView.show').wait_for()
    check('Accepted email with local pending-save warning remains sent and shows warning', 'pending state could not be saved' in page.locator('#status').inner_text())

    for height in (620, 780, 820):
        page.set_viewport_size({'width': 560, 'height': height})
        load(status)
        page.locator('summary').click()
        page.locator('#activateLinkBtn').scroll_into_view_if_needed()
        box = page.locator('#activateLinkBtn').bounding_box()
        check(f'Help paste-activation button reachable by scrolling at height {height}', box['y'] >= 0 and box['y'] + box['height'] <= height)
        page.locator('#registerNowBtn').scroll_into_view_if_needed()
        box = page.locator('#registerNowBtn').bounding_box()
        check(f'Help registration form button remains reachable at height {height}', box['y'] >= 0 and box['y'] + box['height'] <= height)

    load(status)
    page.locator('summary').click()
    page.locator('#activationLinkInput').fill(link)
    page.locator('#activateLinkBtn').click()
    page.locator('.reg-name').wait_for()
    check('Help status refreshes to registered only after native success', 'Active' in page.locator('.info-card').inner_text())
    check('Registered display escapes name text instead of creating markup', page.locator('.reg-name img').count() == 0 and '<img' in page.locator('.reg-name').inner_text())
    check('No renderer exceptions during registration interactions', errors == [])
    browser.close()

(OUT / 'results.json').write_text(json.dumps({'total': len(results), 'passed': len(results), 'checks': results, 'errors': errors}, indent=2))
