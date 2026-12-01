'use strict';
// No Electron installation, account, real email or real network is used.
// Functions are extracted from the patched production main.js (not reimplemented).
const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');
const { EventEmitter } = require('node:events');
const root = path.resolve(__dirname, '..');
const source = fs.readFileSync(path.join(root, 'src/main.js'), 'utf8');
function section(start, end) {
  const a = source.indexOf(start);
  const b = source.indexOf(end, a + start.length);
  assert(a >= 0 && b > a, 'Production section exists: ' + start);
  return source.slice(a, b);
}
function clock() {
  let now = 0, next = 0;
  const tasks = new Map();
  return {
    setTimeout(fn, ms) { const t = { id: ++next, at: now + ms, fn, unref() { return this; } }; tasks.set(t.id, t); return t; },
    clearTimeout(t) { if (t) tasks.delete(t.id); },
    advance(ms) { const end = now + ms; for (;;) { const t = [...tasks.values()].filter(t => t.at <= end).sort((a,b) => a.at-b.at)[0]; if (!t) break; now=t.at;tasks.delete(t.id);t.fn(); } now=end; },
    count() { return tasks.size; }
  };
}
function startupHarness(registered = false) {
  const timers = clock(), windows = [], handlers = new Map(), events = new Map();
  const calls = { updater: 0, quits: 0, stop: 0, saves: 0 };
  class Window extends EventEmitter {
    constructor(opts={}) {
      super(); this.opts=opts; this.visible=false;this.destroyed=false;this.opacity=opts.opacity ?? 1;this.minimized=false;this.messages=[];
      this.webContents = new EventEmitter();
      this.webContents.mainFrame = {url:''};
      Object.assign(this.webContents, { isDestroyed: () => this.destroyed, isLoadingMainFrame: () => this.loading,
        send: (name, value) => this.messages.push([name, value]), openDevTools() {}, toggleDevTools() {} });
      windows.push(this);
    }
    isDestroyed() { return this.destroyed; } isVisible() { return this.visible; } isMinimized() { return this.minimized; }
    restore() { this.minimized=false; } show() { this.visible=true; } focus() { this.focused=true; }
    maximize() { this.maximizations=(this.maximizations||0)+1; } setOpacity(n) { this.opacity=n; } setMenu() {}
    loadURL(url) { this.url=url; this.webContents.mainFrame.url=url; this.loading=true; return Promise.resolve(); }
    loadFile(file) { this.url=file; this.webContents.mainFrame.url=require('node:url').pathToFileURL(file).href; this.loading=true; return Promise.resolve(); }
    finish() { this.loading=false;this.webContents.emit('did-finish-load');this.emit('ready-to-show'); }
    close() { if(this.destroyed) return;this.destroyed=true;this.visible=false;this.emit('closed'); }
    static getFocusedWindow() { return windows.find(w=>w.focused&&!w.destroyed); }
  }
  const shortcutSet = new Set();
  const ctx = vm.createContext({
    console: { log() {}, warn() {}, error() {} }, URL, decodeURIComponent, encodeURIComponent, path,
    __dirname: path.join(root,'src'), Buffer,
    setTimeout: timers.setTimeout, clearTimeout: timers.clearTimeout,
    Date: { now: () => 0 }, BrowserWindow: Window, process: { platform:'darwin' },
    screen: { getPrimaryDisplay: () => ({ workAreaSize:{ width:1600,height:1000 } }) }, APP_ICON:'test.ico',
    mainWindow:null, projectionWindow:null, countdownWindow:null, splashWindow:null, registrationWindow:null, registrationStatusWindow:null, settingsWindow:null,
    rendererPort:9999, rendererServer:{ close() { calls.stop++; } }, splashShownAt:0, MIN_SPLASH_MS:2400, isDev:false,
    _mainWindowStartup:new WeakMap(), _registrationDeferredForSession:false, _registrationAppQuitting:false,
    _registrationUpdaterStarted:false,_registrationShortcutsReady:false,_registrationEmailInFlight:false,_whisperSetupService:null,_whisperSetupTask:null,
    _transcriptUnsaved:false, isRegistered:()=>registered,
    getHardwareId:()=> 'TEST-HARDWARE', activateRegistration: () => { registered=true;return {success:true,fullName:'Test',email:'test@example.test'}; },
    initAutoUpdater:()=>{calls.updater++;}, require:(name)=> { if (name === './registration-service') return require('../src/registration-service'); if(name==='node:url') return require('node:url'); assert.equal(name,'electron');return { globalShortcut:{ isRegistered:n=>shortcutSet.has(n),register:n=>shortcutSet.add(n) } }; },
    app:{ quit:()=>calls.quits++, on:(name,cb)=>events.set(name,cb) },
    stopWhisperServer:()=>calls.stop++,stopNdi:()=>calls.stop++,stopHttpServer:()=>calls.stop++,
    dialog:{showMessageBox:()=>Promise.resolve()},
    ipcMain:{handle:(name,fn)=>handlers.set(name,fn),on(){}},
    getEmailSentState:()=>({sent:false}),sendRegistrationEmail:async()=>({success:true}),saveEmailSentState:()=>calls.saves++
  });
  vm.runInContext(section('// REGISTRATION_STARTUP_FIX_BEGIN','// REGISTRATION_STARTUP_FIX_END') +
    section('function createMainWindow(){','let projectionPowerBlockerId') +
    section('function showRegistrationWindow()','function buildRegistrationHtml()') +
    section('function _handleProtocolUrl(', 'function showRegistrationWindow()') +
    section('// REGISTRATION_ACTIONS_FIX_BEGIN',"ipcMain.handle('open-bible-manager'") +
    section("app.on('before-quit',",'// Renderer confirmed:') +
    section('function requiresRegistration(', '// ─── END REGISTRATION SYSTEM'),ctx);
  return {ctx,timers,windows,handlers,calls,events,
    launch() { ctx.createMainWindow();const w=ctx.mainWindow;w.finish();timers.advance(2400);return w; },
    registered:()=>registered,
    sender() { if(!ctx.mainWindow) { ctx.createMainWindow();ctx.mainWindow.finish();timers.advance(2400); } const win=ctx.registrationWindow||ctx.mainWindow;return {sender:win.webContents,senderFrame:win.webContents.mainFrame}; }
  };
}
test('registered launch reveals once, restores opacity and initializes updater',()=>{
 const h=startupHarness(true), w=h.launch();assert(w.visible);assert.equal(w.opacity,1);assert.equal(w.messages.filter(m=>m[0]==='app-ready').length,1);assert.equal(h.calls.updater,1);
 h.ctx.revealMainWindow();assert.equal(h.calls.updater,1);assert.equal(w.maximizations,1);
});
test('unregistered launch opens registration and does not claim main is revealed',()=>{
 const h=startupHarness(),w=h.launch();assert(!w.visible);assert(h.ctx.registrationWindow);assert(!h.ctx._mainWindowStartup.get(w).revealed);h.timers.advance(20000);assert(!w.visible);assert.equal(h.calls.quits,0);
});
test('closing registration reveals an opaque main window, without activation',()=>{
 const h=startupHarness(),w=h.launch();h.ctx.registrationWindow.close();assert(w.visible);assert.equal(w.opacity,1);assert(!h.registered());assert(h.ctx._registrationDeferredForSession);assert.equal(h.calls.quits,0);assert.equal(h.calls.updater,1);assert.equal(w.messages.filter(m=>m[0]==='app-ready').length,1);
});
test('Continue works while email send is still pending',()=>{
 const h=startupHarness(),w=h.launch();h.ctx._registrationEmailInFlight=true;const r=h.handlers.get('skip-registration')({sender:h.ctx.registrationWindow.webContents});assert(r.success);assert(!r.registered);assert(w.visible);assert.equal(w.opacity,1);assert.equal(h.ctx.registrationWindow,null);
});
test('skip IPC rejects callers other than the registration window',()=>{
 const h=startupHarness(),w=h.launch();const r=h.handlers.get('skip-registration')({sender:w.webContents});assert(!r.success);assert(!w.visible);assert(!h.ctx._registrationDeferredForSession);
});
test('closing registration during deliberate quit does not reveal or defer',()=>{
 const h=startupHarness(),w=h.launch();h.events.get('before-quit')({preventDefault(){throw Error('unexpected');}});assert(h.ctx._registrationAppQuitting);h.ctx.registrationWindow.close();assert(!w.visible);assert(!h.ctx._registrationDeferredForSession);assert.equal(h.calls.stop,4);
});
test('cancelled quit leaves servers running and later close can continue',()=>{
 const h=startupHarness(),w=h.launch();h.ctx._transcriptUnsaved=true;let prevented=false;h.events.get('before-quit')({preventDefault(){prevented=true;}});assert(prevented);assert.equal(h.calls.stop,0);assert(!h.ctx._registrationAppQuitting);h.ctx.registrationWindow.close();assert(w.visible);
});
test('activation from email uses same reveal path and clears zero opacity',()=>{
 const h=startupHarness(),w=h.launch();h.ctx._handleProtocolUrl('anchorcast://register?token=test&name=Test&email=test%40example.test&hwId=TEST-HARDWARE');assert(h.registered());assert(w.visible);assert.equal(w.opacity,1);assert.equal(h.calls.updater,1);assert.equal(w.messages.filter(m=>m[0]==='app-ready').length,1);assert.equal(w.messages.filter(m=>m[0]==='registration-complete').length,1);
});
test('12-second fallback does not lose app-ready if renderer loads late',()=>{
 const h=startupHarness();h.ctx.createMainWindow();const w=h.ctx.mainWindow;h.timers.advance(12000);assert(w.visible);assert.equal(w.messages.length,0);w.finish();h.timers.advance(2400);assert.equal(w.messages.filter(m=>m[0]==='app-ready').length,1);assert.equal(h.ctx.registrationWindow,null);
});
test('old window timers and registration close cannot reveal its replacement',()=>{
 const h=startupHarness(),old=h.launch(),reg=h.ctx.registrationWindow;old.close();h.ctx.createMainWindow();const next=h.ctx.mainWindow;reg.close();assert(!next.visible);assert.equal(next.opacity,0);h.ctx.revealMainWindow(old);assert(!next.visible);
});
test('session-only deferral allows next main window without duplicate updater',()=>{
 const h=startupHarness(),w=h.launch();h.ctx.registrationWindow.close();w.close();const next=h.launch();assert(next.visible);assert.equal(h.ctx.registrationWindow,null);assert.equal(h.calls.updater,1);assert(!h.registered());
});
test('Dock focus restores registration, not an invisible main window',()=>{
 const h=startupHarness(),w=h.launch(),reg=h.ctx.registrationWindow;reg.minimized=true;h.ctx.focusMainOrRegistration();assert(reg.visible);assert(!reg.minimized);assert(reg.focused);assert(!w.visible);
});
test('Help registration IPC really opens form and validates sender',()=>{
 const h=startupHarness(),w=h.launch();h.ctx.registrationWindow.close();assert(!h.handlers.get('open-registration-window')({sender:{}}).success);assert(h.handlers.get('open-registration-window')({sender:w.webContents}).success);assert(h.ctx.registrationWindow);
});
test('existing registration-required feature gates stay blocked after skip',()=>{
 const h=startupHarness();h.launch();h.ctx.registrationWindow.close();for(const name of ['Additional Bible Translations','External Output (NDI)','Remote Control','AI Transcription'])assert(h.ctx.requiresRegistration(name).blocked);
});
test('send handler preserves successful pending email state and unlocks retries',async()=>{
 const h=startupHarness();const send=h.handlers.get('send-registration-email');assert((await send(h.sender(),'Test','test@example.test','Church')).success);assert.equal(h.calls.saves,1);assert(!h.ctx._registrationEmailInFlight);
});
test('send rejects invalid/header-injecting email without contacting server',async()=>{
 const h=startupHarness();let calls=0;h.ctx.sendRegistrationEmail=async()=>{calls++;return {success:true};};const r=await h.handlers.get('send-registration-email')(h.sender(),'Test','x@example.test\r\nRCPT TO: bad','');assert(!r.success);assert.equal(calls,0);assert(!h.ctx._registrationEmailInFlight);
});
test('timeout error is actionable, does not save registration, permits retry',async()=>{
 const h=startupHarness();h.ctx.sendRegistrationEmail=async()=>{throw Object.assign(new Error('secret server detail'),{code:'REGISTRATION_TIMEOUT'});};const send=h.handlers.get('send-registration-email');const r=await send(h.sender(),'Test','test@example.test','');assert(!r.success);assert.match(r.error,/basic features without registering/);assert(!r.error.includes('secret'));assert.equal(r.code,'REGISTRATION_TIMEOUT');assert.equal(h.calls.saves,0);assert(!h.ctx._registrationEmailInFlight);h.ctx.sendRegistrationEmail=async()=>({success:true});assert((await send(h.sender(),'Test','test@example.test','')).success);
});
test('parallel send requests do not create parallel registration requests',async()=>{
 const h=startupHarness();let finish;h.ctx.sendRegistrationEmail=()=>new Promise(r=>finish=r);const send=h.handlers.get('send-registration-email'),pending=send(h.sender(),'Test','test@example.test','');const duplicate=await send(h.sender(),'Test','test@example.test','');assert.equal(duplicate.code,'REGISTRATION_BUSY');finish({success:true});assert((await pending).success);
});
test('HTTPS service failures do not grant registration or expose remote secrets',async()=>{
 const h=startupHarness();h.ctx.sendRegistrationEmail=async()=>{throw Object.assign(new Error('provider credential details'),{code:'REGISTRATION_SERVICE_CONFIG'});};
 const r=await h.handlers.get('send-registration-email')(h.sender(),'Test','test@example.test','');
 assert.equal(r.success,false);assert.equal(r.code,'REGISTRATION_SERVICE_CONFIG');assert(!r.error.includes('credential details'));assert.equal(h.calls.saves,0);assert(!h.registered());
});
test('email accepted but pending-file save failed remains sent, with warning and no activation',async()=>{
 const h=startupHarness();h.ctx.saveEmailSentState=()=>{throw Error('disk unavailable');};
 const r=await h.handlers.get('send-registration-email')(h.sender(),'Test','test@example.test','');
 assert.equal(r.success,true);assert.match(r.warning,/could not remember/);assert(!h.registered());assert(!h.ctx._registrationEmailInFlight);
});
test('registration send rejects a subframe, remote page and an unowned window',async()=>{
 const h=startupHarness();const event=h.sender();const send=h.handlers.get('send-registration-email');
 for(const bad of [{sender:event.sender,senderFrame:{url:event.senderFrame.url}},{sender:{},senderFrame:event.senderFrame},{}]) {
   const r=await send(bad,'Test','test@example.test','');assert.equal(r.code,'REGISTRATION_UNTRUSTED_SENDER');
 }
 event.senderFrame.url='https://untrusted.example.test/registration.html';
 assert.equal((await send(event,'Test','test@example.test','')).code,'REGISTRATION_UNTRUSTED_SENDER');assert.equal(h.calls.saves,0);
});
test('manual activation verifies sender, reveals main and closes form after returning success',()=>{
 const h=startupHarness();const event=h.sender();const form=h.ctx.registrationWindow;const activate=h.handlers.get('activate-registration');
 assert.equal(activate({},'Test','test@example.test','token','').code,'REGISTRATION_UNTRUSTED_SENDER');assert(!h.registered());
 const result=activate(event,'Test','test@example.test','token','');assert(result.success);assert(h.ctx.mainWindow.visible);assert(!form.isDestroyed());
 h.timers.advance(100);assert(form.isDestroyed());assert.equal(h.ctx.mainWindow.messages.filter(x=>x[0]==='registration-complete').length,1);
});
test('manual activation persistence failure leaves registration open and gated',()=>{
 const h=startupHarness();const event=h.sender();const form=h.ctx.registrationWindow;
 h.ctx.activateRegistration=()=>({success:false,code:'REGISTRATION_SAVE_FAILED',error:'Could not save registration.'});
 const r=h.handlers.get('activate-registration')(event,'Test','test@example.test','token','');
 assert(!r.success);h.timers.advance(100);assert(!form.isDestroyed());assert(!h.registered());assert(h.ctx.requiresRegistration('AI Transcription').blocked);
});
test('both shipped preload files match and expose both new IPC methods',()=>{
 const a=fs.readFileSync(path.join(root,'preload.js'),'utf8'),b=fs.readFileSync(path.join(root,'src/preload.js'),'utf8');assert.equal(a,b);assert.match(a,/skipRegistration:.*invoke\('skip-registration'\)/);assert.match(a,/openRegistrationWindow:.*invoke\('open-registration-window'\)/);
});
