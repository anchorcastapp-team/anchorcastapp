"""Actual Chromium finisher + real Node core/loopback preview/FFmpeg, synthetic audio.
Electron IPC is bridged by the test runner. No live mic, native dialog or cloud call.
"""
import asyncio, json, os, tempfile, re
from pathlib import Path
from playwright.async_api import async_playwright
ROOT = Path(__file__).resolve().parents[1]
OUT = ROOT/'test-results'/'recording-trim'; OUT.mkdir(parents=True, exist_ok=True)
checks=[]; errors=[]
async def main():
 with tempfile.TemporaryDirectory(prefix='ac-trim-ui-') as temp:
  proc=await asyncio.create_subprocess_exec('node',str(ROOT/'scripts/recording-trim-test-rpc.cjs'),temp,stdin=asyncio.subprocess.PIPE,stdout=asyncio.subprocess.PIPE,stderr=asyncio.subprocess.PIPE,cwd=ROOT,limit=5*1024*1024)
  pending={}; counter=0
  async def read():
   while line:=await proc.stdout.readline():
    item=json.loads(line)
    f=pending.pop(item['id'],None)
    if f and not f.done(): f.set_result(item['result'])
  reader=asyncio.create_task(read())
  async def rpc(method, data=None):
   nonlocal counter
   counter+=1; n=counter; future=asyncio.get_running_loop().create_future(); pending[n]=future
   proc.stdin.write((json.dumps({'id':n,'method':method,'data':data or {}})+'\n').encode()); await proc.stdin.drain()
   return await asyncio.wait_for(future,40)
  try:
   fixture=await rpc('fixture'); assert fixture['success'],fixture
   async with async_playwright() as p:
    browser=await p.chromium.launch(executable_path=os.getenv('CHROMIUM_PATH','/usr/bin/chromium'),headless=True,args=['--no-sandbox'])
    page=await browser.new_page(viewport={'width':1100,'height':1050})
    page.on('pageerror',lambda e:errors.append(str(e)))

    await page.set_content('<!doctype html><html lang="en"><head><meta charset="UTF-8"></head><body style="background:#08101d;font:13px Arial"><h1 style="color:#d7b659;padding:20px">AnchorCast · Sermon Audio</h1></body></html>')
    for f in ['app.css','anchorcast-theme.css','sermon-audio.css','recording-branding.css']:
     await page.add_style_tag(content=re.sub(r'@import[^;]+;', '', (ROOT/'src/renderer/css'/f).read_text()))
    await page.expose_function('coreRPC',rpc)
    raw=await rpc('testRawBytes')
    # Container Chromium blocks all network URLs by managed policy. Feed the same
    # synthetic MP3 as a blob for browser playback; native HTTP ranges are tested
    # separately in the Node suite. Do not alter the browser's managed policies.
    await page.evaluate('''bytes=>{
      const blobURL=URL.createObjectURL(new Blob([new Uint8Array(bytes)],{type:'audio/mpeg'}));
      const src=Object.getOwnPropertyDescriptor(HTMLMediaElement.prototype,'src');
      Object.defineProperty(HTMLMediaElement.prototype,'src',{...src,set(value){src.set.call(this,typeof value==='string'&&value.includes('/recording/')?blobURL:value)}});
    }''',raw['bytes'])
    await page.evaluate('''() => {
      window.calls=[];window.infoFail=false;window.infoDelay=false;
      window.electronAPI={recordingBranding:{}};
      for(const method of ['get','recordingInfo','releaseRecordingPreview','preview','compose','cancel','openSettings','openExports','saveExportAs']){
        electronAPI.recordingBranding[method]=async data=>{
          calls.push({method,data});
          if(method==='recordingInfo'&&infoFail)return {success:false,error:'Test duration failure'};
          if(method==='recordingInfo'&&infoDelay)await new Promise(r=>setTimeout(r,180));
          const result=await coreRPC(method,data||{});
          if(method==='preview'&&result.bytes)result.bytes=new Uint8Array(result.bytes);
          return result;
        };
      }
      for(const m of ['onProgress','onChanged'])electronAPI.recordingBranding[m]=()=>()=>{};
    }''')
    await page.add_script_tag(content=(ROOT/'src/renderer/js/recording-branding-ui.js').read_text())
    async def check(name, expr):
     assert await page.evaluate(expr),name
     checks.append(name); print('PASS '+name,flush=True)
    async def open_dialog():
     await page.evaluate('(name)=>{window.offerResult="pending";void RecordingBrandingUI.offer(name).then(r=>offerResult=r)}',fixture['name'])
     await page.wait_for_function('document.querySelector("#recordingFinishDialog").open && !document.querySelector("#rbTrimFields").disabled')
    async def close_cancel():
     await page.locator('#rbFinishCancel').click(); await page.wait_for_function('!document.querySelector("#recordingFinishDialog").open')
    await open_dialog()
    await check('Default is the full recording and no voiceover is silently selected','rbTrimStart.value==="00:00:00.000" && rbTrimEnd.value==="00:00:06.000" && !rbFinishIntro.checked && !rbFinishOutro.checked && rbFinishCreate.disabled')
    await check('Explicit Cancel is present in the sticky footer','rbFinishCancel.textContent==="Cancel" && getComputedStyle(document.querySelector(".rb-finish-footer")).position==="sticky"')
    await page.wait_for_function('rbTrimPlayer.readyState>=1')
    await check('Browser decodes actual MP3 preview metadata (blob-fed test)','rbTrimPlayer.duration>5.9 && rbTrimPlayer.duration<6.1')
    await page.locator('#rbTrimStart').fill('1.125'); await page.locator('#rbTrimEnd').fill('4.875'); await page.locator('#rbTrimEnd').blur()
    await check('Fractional selection works without an intro or closing','!rbFinishCreate.disabled && rbTrimSummary.textContent.includes("00:00:03.750") && rbFinishFlow.textContent==="Trimmed sermon audio"')
    await page.locator('#rbTrimPlay').click(); await page.wait_for_timeout(250)
    await check('Selection preview starts at the kept section','rbTrimPlayer.currentTime>=1.125 && rbTrimPlayer.currentTime<2.2 && !rbTrimPlayer.paused')
    await page.locator('#rbTrimPlay').click()
    await check('Pause preview is independent of any microphone/recording','rbTrimPlayer.paused && rbTrimPlay.textContent.includes("Play kept section")')
    await page.evaluate('rbTrimPlayer.currentTime=2.25'); await page.locator('#rbTrimSetStart').click()
    await check('Set start from playhead uses the current original-audio position','rbTrimStart.value==="00:00:02.250"')
    await page.evaluate('rbTrimPlayer.currentTime=3.5'); await page.locator('#rbTrimSetEnd').click()
    await check('Set end from playhead uses the current position','rbTrimEnd.value==="00:00:03.500"')
    await page.locator('#rbTrimPlay').click(); await page.wait_for_timeout(1600)
    await check('Kept-section playback stops at selected end','rbTrimPlayer.paused && Math.abs(rbTrimPlayer.currentTime-3.5)<.12')
    for a,b,label in [('4','2','reversed'),('0','7','beyond duration'),('abc','5','malformed'),('2','2','empty')]:
     await page.locator('#rbTrimStart').fill(a); await page.locator('#rbTrimEnd').fill(b)
     await check('Invalid '+label+' selection blocks export with an accessible error','rbFinishCreate.disabled && rbTrimError.textContent.length>0 && rbTrimStart.getAttribute("aria-invalid")==="true"')
    await page.locator('#rbTrimReset').click()
    await check('Reset restores full duration and does not create a duplicate original','rbTrimStart.value==="00:00:00.000" && rbTrimEnd.value==="00:00:06.000" && rbFinishCreate.disabled')
    await page.locator('#rbTrimStartSlider').fill('1.5'); await page.locator('#rbTrimEndSlider').fill('4.5')
    await check('Both sliders update time fields and retained duration','rbTrimStart.value==="00:00:01.500" && rbTrimEnd.value==="00:00:04.500" && rbTrimSummary.textContent.includes("00:00:03.000")')
    await page.locator('#rbFinishCreate').click(); await page.wait_for_function('!rbFinishCopy.hidden')
    await check('Trim-only export is a genuine saved derivative','rbFinishStatus.textContent.includes("Finished MP3 saved") && calls.filter(x=>x.method==="compose").at(-1).data.trim.startSeconds===1.5 && !calls.filter(x=>x.method==="compose").at(-1).data.intro')
    state=await rpc('testState'); assert state['originalIntact'] and len(state['exports'])==1; checks.append('Real trim-only export keeps original hash unchanged')
    await page.locator('#rbFinishCancel').click(); await page.wait_for_function('!document.querySelector("#recordingFinishDialog").open')
    state=await rpc('testState'); assert state['originalIntact'] and len(state['exports'])==1 and state['previewLeases']==0; checks.append('Cancel after save keeps the completed MP3 and releases its preview token')
    await open_dialog(); await page.locator('#rbTrimStart').fill('1'); await page.locator('#rbTrimEnd').fill('5'); await page.locator('#rbTrimEnd').blur()
    await page.locator('#rbFinishIntro').check(); await page.locator('#rbFinishOutro').check()
    await check('Flow is intro, trimmed sermon, closing','rbFinishFlow.textContent==="Introduction + selected music → Trimmed sermon audio → Closing + selected music"')
    # Snapshot top and bottom of the real production-theme dialog.
    await page.evaluate('document.querySelector("#recordingFinishDialog").scrollTop=0')
    await page.screenshot(path=str(OUT/'trim-selection.png'))
    await page.locator('#rbFinishCreate').click(); await page.wait_for_function('!rbFinishCopy.hidden')
    await check('Create sends validated selection, identity and explicit choices','calls.filter(x=>x.method==="compose").at(-1).data.trim.endSeconds===5 && calls.filter(x=>x.method==="compose").at(-1).data.intro && calls.filter(x=>x.method==="compose").at(-1).data.outro && calls.filter(x=>x.method==="compose").at(-1).data.sourceIdentity.length===64')
    await page.evaluate('document.querySelector("#recordingFinishDialog").scrollTop=99999')
    await page.screenshot(path=str(OUT/'trim-finished.png'))
    await check('Unused voiceover player is hidden instead of showing 0:00 / 0:00','rbFinishPlayer.hidden')
    await page.locator('#rbFinishCopy').click()
    state=await rpc('testState'); assert state['originalIntact'] and len(state['exports'])==2; checks.append('Native Save As cancellation simulation does not delete either saved file')
    await close_cancel(); await open_dialog(); await page.locator('#rbTrimStart').fill('1'); await page.locator('#rbTrimEnd').fill('5')
    await rpc('testControl',{'slow':True})
    await page.locator('#rbFinishCreate').click(); await page.wait_for_function('rbTrimFields.disabled && rbFinishStatus.textContent.includes("Creating")')
    await check('During export, only Cancel can interrupt; edit controls stay locked','rbTrimFields.disabled && rbFinishKeep.disabled && !rbFinishCancel.disabled && rbFinishCreate.disabled')
    await page.wait_for_timeout(180); await close_cancel()
    state=await rpc('testState'); assert state['originalIntact'] and len(state['exports'])==2 and state['job'] is None; checks.append('Explicit Cancel aborts real FFmpeg export, removes partial output and closes dialog')
    await check('Cancellation carries the matching request id','calls.filter(x=>x.method==="cancel").at(-1).data.requestId===calls.filter(x=>x.method==="compose").at(-1).data.requestId')
    await rpc('testControl',{'slow':False,'fail':True}); await open_dialog(); await page.locator('#rbTrimStart').fill('1'); await page.locator('#rbTrimEnd').fill('5'); await page.locator('#rbFinishCreate').click()
    await page.wait_for_function('rbFinishStatus.textContent.includes("Simulated export failure")')
    await check('Failed export keeps selection and retry controls','!rbFinishCreate.disabled && rbTrimStart.value.startsWith("00:00:01") && !rbTrimFields.disabled')
    state=await rpc('testState'); assert state['originalIntact'] and len(state['exports'])==2; checks.append('Failed real-core export leaves previous files untouched')
    await page.locator('#rbFinishCreate').click(); await page.wait_for_function('!rbFinishCopy.hidden'); await close_cancel()
    await open_dialog(); await page.locator('#rbTrimStart').fill('1'); await page.locator('#rbTrimEnd').fill('2'); await rpc('testControl',{'slow':True}); await page.locator('#rbFinishCreate').click(); await page.wait_for_timeout(120)
    await page.keyboard.press('Escape'); await page.wait_for_function('!document.querySelector("#recordingFinishDialog").open')
    state=await rpc('testState'); assert state['originalIntact'] and len(state['exports'])==3 and state['job'] is None; checks.append('Escape routes to Cancel during export, not an unprotected dialog close')
    await rpc('testControl',{}); await open_dialog()
    await page.locator('#rbTrimStart').fill('2'); await page.locator('#rbTrimEnd').fill('5'); await page.locator('#rbFinishSettings').click()
    await check('Visiting Recording settings preserves trim selection','rbTrimStart.value.startsWith("00:00:02") && rbTrimEnd.value.startsWith("00:00:05")')
    await close_cancel(); await open_dialog()
    await check('Reopening resets trim and checkbox choices; no automatic second export','rbTrimStart.value==="00:00:00.000" && rbTrimEnd.value==="00:00:06.000" && !rbFinishIntro.checked && !rbFinishOutro.checked && rbFinishCreate.disabled')
    await page.set_viewport_size({'width':360,'height':640}); await page.evaluate('document.querySelector("#recordingFinishDialog").scrollTop=0')
    await page.screenshot(path=str(OUT/'trim-360x640.png'))
    await check('Small window has no horizontal dialog overflow','document.querySelector("#recordingFinishDialog").scrollWidth<=document.querySelector("#recordingFinishDialog").clientWidth+1')
    await check('Cancel remains visible in a narrow, vertically scrolling dialog','rbFinishCancel.getBoundingClientRect().bottom<=innerHeight && rbFinishCancel.getBoundingClientRect().top>=0')
    await page.locator('#rbFinishCancel').focus(); await page.keyboard.press('Enter'); await page.wait_for_function('!document.querySelector("#recordingFinishDialog").open'); checks.append('Keyboard activation of Cancel dismisses safely')
    # Late inspection response must not revive a cancelled dialog or leak tokens.
    await page.evaluate('infoDelay=true'); await page.evaluate('(n)=>{void RecordingBrandingUI.offer(n)}',fixture['name']); await page.locator('#rbFinishCancel').click(); await page.wait_for_function('!document.querySelector("#recordingFinishDialog").open'); await page.wait_for_timeout(250)
    state=await rpc('testState'); assert state['previewLeases']==0 and state['job'] is None; checks.append('Cancel waits for late inspection result and releases its capability URL')
    await page.evaluate('infoDelay=false;infoFail=true'); await page.evaluate('(n)=>{void RecordingBrandingUI.offer(n)}',fixture['name']); await page.wait_for_function('!rbTrimRetry.hidden')
    await check('Duration failure is actionable and cannot enable trimming','rbTrimFields.disabled && rbTrimInfo.textContent.includes("Test duration failure") && !rbFinishCancel.disabled')
    await page.evaluate('infoFail=false'); await page.locator('#rbTrimRetry').click(); await page.wait_for_function('!rbTrimFields.disabled'); checks.append('Retry duration loading works without restarting the app')
    await close_cancel()
    assert not errors,errors; checks.append('No unhandled Chromium JavaScript errors')
    await browser.close()
  finally:
   
   try: await asyncio.wait_for(rpc('dispose'),5)
   finally:
    proc.terminate()
    try: await asyncio.wait_for(proc.wait(),5)
    except asyncio.TimeoutError: proc.kill()
    reader.cancel()
 OUT.joinpath('ui-results.json').write_text(json.dumps({'passed':len(checks),'checks':checks,'limitations':'Actual production-theme dialog in Chromium connected to actual Node branding service and Linux FFmpeg with synthetic MP3. Browser playback is blob-fed because managed Chromium blocks network URLs; local HTTP range streaming is exercised separately in Node. Electron IPC, microphone, OS dialogs and live TTS not exercised.'},indent=2))
 print(str(len(checks))+' trim/cancel Chromium + real-core checks passed')
asyncio.run(main())
