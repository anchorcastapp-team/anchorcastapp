'use strict';
// Actual production functions executed with isolated Electron/NDI stubs.
// Remote/MJPEG HTTP tests use real local Node sockets, not mocked responses.
const test=require('node:test'), assert=require('node:assert/strict');
const fs=require('node:fs'), path=require('node:path'), vm=require('node:vm'), http=require('node:http');
const root=path.resolve(__dirname,'..');
const source=fs.readFileSync(path.join(root,'src/main.js'),'utf8');
function section(start,end){const a=source.indexOf(start),b=source.indexOf(end,a+start.length);assert(a>=0&&b>a,start);return source.slice(a,b);}
function harness(status=false){
 let registered=status;
 const calls={messages:[],writes:[],senders:0,frames:0,roles:0,dialogs:0,opens:0}, handlers=new Map();
 const ctx=vm.createContext({
  http,path,Buffer,Date,URL,JSON,Promise,
  setTimeout,clearTimeout,setInterval,clearInterval,
  __dirname:path.join(root,'src'),
  console:{log(){},warn(){}},
  isRegistered(){if(registered instanceof Error)throw registered;return registered;},
  currentSettings:{remoteEnabled:true,ndiEnabled:true,httpPort:8080,whisperModel:'small.en'},
  httpServer:null,ndiMjpegServer:null,ndiTimer:null,ndiSdkActive:false,ndiFrameCount:0,ndiStatus:'disabled',mjpegClients:[],latestJpegFrame:null,NDI_MJPEG_PORT:0,
  projectionWindow:null,settingsWindow:null,
  mainWindow:{webContents:{send:(...args)=>calls.messages.push(args)}},
  ipcMain:{handle:(n,f)=>handlers.set(n,f)},
  app:{getVersion:()=> 'test'},
  fs:{mkdirSync(){},writeFileSync:(file,data)=>calls.writes.push(JSON.parse(data))},SETTINGS_FILE:'/test/settings.json',
  localIp:()=> '127.0.0.1', isRemoteAuthRequired:v=>v!==false,
  getAllNetworkAdapters:()=>[],makeRoleRemoteLinks:()=>{calls.roles++;return {admin:{url:'TEST'}};},
  ndiAddonStatus:()=>({state:'ready',label:'TEST SDK'}),
  tryLoadNdiAddon:()=>({createSender:()=>calls.senders++,destroySender(){}}),
  startNdiFrameLoop:()=>calls.frames++,
  defaultSettings:()=>({remoteEnabled:true,ndiEnabled:false,whisperModel:'small.en'}),
  normalizeRemotePinValue:v=>v||'',hashAllPins(){},
  stopWhisperServer(){},startWhisperServer(){},whisperProc:null,
  WHISPER_MODELS:[{id:'small.en'}],whisperModel:'small.en',_whisperSetupTask:null,_whisperSetupService:null,
  _registrationAppQuitting:false,registrationWindow:null,registrationStatusWindow:null,
  revealMainWindow:()=>true,showRegistrationWindow:()=>calls.opens++,
  dialog:{showMessageBox:async()=>{calls.dialogs++;return {response:0};}}
 });
 vm.runInContext(section('function requiresRegistration(', '// ─── END REGISTRATION SYSTEM'),ctx);
 vm.runInContext(section('// NETWORK_REGISTRATION_GATE_BEGIN','// NETWORK_REGISTRATION_GATE_END'),ctx);
 vm.runInContext(section('function startHttpServer(port){','function handleRemoteCmd('),ctx);
 vm.runInContext(section('function startMjpegServer(){','function startNdiFrameLoop('),ctx);
 vm.runInContext(section('function stopNdi(){','// Enhanced project-verse'),ctx);
 vm.runInContext(section('// Remote server info and toggle',"ipcMain.handle('open-adaptive-management'"),ctx);
 vm.runInContext(section('function saveSettings(s){','function defaultSettings(){'),ctx);
 vm.runInContext(section("ipcMain.handle('open-registration-window'",'// REGISTRATION_ACTIONS_FIX_END'),ctx);
 vm.runInContext(section('function showRemoteUrl(){','function showShortcuts(){'),ctx);
 return {ctx,calls,handlers,setStatus:v=>registered=v,cleanup(){ctx.stopHttpServer();ctx.stopMjpegServer();}, eval:s=>vm.runInContext(s,ctx)};
}
for(const feature of ['Remote Control','External Output (NDI)']) {
 test(`${feature}: unregistered denial is explicit`,()=>{const h=harness();const r=h.ctx.networkRegistrationGate(feature);assert(r.blocked);assert.equal(r.code,'REGISTRATION_REQUIRED');assert.equal(r.enabled,false);});
 test(`${feature}: registered permission is granted`,()=>assert.equal(harness(true).ctx.networkRegistrationGate(feature),null));
 test(`${feature}: failed registration check denies access`,()=>{const r=harness(new Error('IPC')).ctx.networkRegistrationGate(feature);assert(r.blocked);assert.equal(r.code,'REGISTRATION_UNAVAILABLE');});
}
for(const name of ['get-remote-status','get-remote-info']) test(`${name}: old ON preference never exposes URL/QR`,()=>{
 const h=harness();h.ctx.httpServer={listening:true};const r=h.handlers.get(name)();
 assert(r.blocked);assert.equal(r.enabled,false);assert.equal(r.running,false);assert.equal(r.ip,null);assert.equal(r.url,null);assert.equal(Object.keys(r.roleLinks).length,0);assert.equal(h.calls.roles,0);
});
test('registered status reports actual binding, not merely a Server object',()=>{const h=harness(true);h.ctx.httpServer={listening:false};const r=h.ctx.getRemoteFeatureStatus();assert.equal(r.running,false);assert.equal(r.ip,null);assert.equal(h.calls.roles,0);});
test('unregistered direct server startup is denied before binding',()=>{const h=harness();assert(h.ctx.startHttpServer(0).blocked);assert.equal(h.ctx.httpServer,null);});
test('unregistered enable IPC leaves setting and server off',async()=>{
 for(const name of ['start-remote','toggle-remote']){const h=harness();h.ctx.currentSettings.remoteEnabled=false;const r=await h.handlers.get(name)({},true);assert(r.blocked);assert.equal(h.ctx.currentSettings.remoteEnabled,false);assert.equal(h.ctx.httpServer,null);assert.equal(h.calls.writes.length,0);}
});
test('remote toggle rejects string truthy values',async()=>{const h=harness(true);const r=await h.handlers.get('toggle-remote')({},'false');assert.equal(r.success,false);assert.equal(h.ctx.httpServer,null);});
test('remote OFF remains executable without registration',async()=>{const h=harness();await h.handlers.get('stop-remote')();assert.equal(h.ctx.currentSettings.remoteEnabled,false);assert.equal(h.ctx.httpServer,null);assert.equal(h.calls.writes.at(-1).remoteEnabled,false);});
test('registered server start binds; health responds; registration loss denies requests',async t=>{
 const h=harness(true);t.after(()=>h.cleanup());const r=await h.ctx.startHttpServer(0);assert(r.success);assert(h.ctx.httpServer.listening);
 const url=`http://127.0.0.1:${h.ctx.httpServer.address().port}/api/health`;
 assert.equal((await fetch(url)).status,200);h.setStatus(false);
 const denied=await fetch(url);assert.equal(denied.status,403);assert((await denied.json()).blocked);
});
test('port binding failure reports OFF instead of success',async t=>{
 const blocker=http.createServer();await new Promise(r=>blocker.listen(0,'0.0.0.0',r));t.after(()=>blocker.close());
 const h=harness(true);t.after(()=>h.cleanup());h.ctx.currentSettings.httpPort=blocker.address().port;
 const r=await h.handlers.get('start-remote')();assert.equal(r.success,false);assert.equal(r.running,false);assert.equal(h.ctx.httpServer,null);assert.equal(h.ctx.currentSettings.remoteEnabled,false);
});
test('registration completes: next deliberate enable can bind without restart',async t=>{
 const h=harness();t.after(()=>h.cleanup());assert(h.ctx.startHttpServer(0).blocked);h.setStatus(true);assert((await h.ctx.startHttpServer(0)).success);
});
test('adapter update cannot start Remote Control while unregistered',async()=>{const h=harness();await h.handlers.get('set-network-adapter')({},'TEST');assert.equal(h.ctx.httpServer,null);});
test('settings sanitization clears only network enable flags for unregistered users',()=>{
 const h=harness();const original={remoteEnabled:true,ndiEnabled:true,songTheme:'keep',microphoneId:'keep',whisperModel:'small.en'};
 const r=h.ctx.restrictNetworkFeatureSettings(original);assert.equal(r.remoteEnabled,false);assert.equal(r.ndiEnabled,false);assert.equal(r.songTheme,'keep');assert.equal(r.microphoneId,'keep');assert.equal(original.remoteEnabled,true);
});
test('saving unrelated settings works unregistered and cannot start either service',()=>{
 const h=harness();h.ctx.saveSettings({remoteEnabled:true,ndiEnabled:true,songTheme:'keep',whisperModel:'small.en'});
 assert.equal(h.ctx.currentSettings.remoteEnabled,false);assert.equal(h.ctx.currentSettings.ndiEnabled,false);assert.equal(h.ctx.currentSettings.songTheme,'keep');assert.equal(h.ctx.httpServer,null);assert.equal(h.calls.senders,0);assert.equal(h.ctx.ndiMjpegServer,null);
});
test('registered settings retain both feature choices',()=>{const h=harness(true);const r=h.ctx.restrictNetworkFeatureSettings({remoteEnabled:true,ndiEnabled:true});assert.equal(r.remoteEnabled,true);assert.equal(r.ndiEnabled,true);});
test('NDI status hides all stream URLs until activated',()=>{const h=harness();h.ctx.ndiStatus='running';h.ctx.ndiSdkActive=true;const r=h.handlers.get('ndi-status')();assert(r.blocked);assert.equal(r.status,'disabled');assert.equal(r.ndiSdkActive,false);assert.equal(r.obsUrl,null);assert.equal(r.vmixUrl,null);});
test('NDI direct startup and delayed startup are both gated',()=>{const h=harness();assert(h.ctx.startNdi().blocked);assert.equal(h.calls.senders,0);assert.equal(h.calls.frames,0);assert.equal(h.ctx.ndiMjpegServer,null);});
test('NDI IPC cannot start sender while unregistered',async()=>{const h=harness();assert((await h.handlers.get('ndi-start')()).blocked);assert.equal(h.calls.senders,0);assert.equal(h.calls.writes.length,0);});
test('NDI stop works while unregistered',()=>{const h=harness();h.handlers.get('ndi-stop')();assert.equal(h.ctx.currentSettings.ndiEnabled,false);assert.equal(h.ctx.ndiStatus,'disabled');});
test('NDI starts SDK for an activated user',async()=>{const h=harness(true);const r=await h.handlers.get('ndi-start')();assert(r.success);assert.equal(r.status,'running');assert.equal(h.calls.senders,1);assert.equal(h.calls.frames,1);h.ctx.stopNdi();});
test('NDI rechecks registration after async startup',async()=>{const h=harness(true);const task=h.handlers.get('ndi-start')();h.setStatus(false);const r=await task;assert(r.blocked);assert.equal(h.ctx.ndiStatus,'disabled');});
test('MJPEG fallback cannot be started directly while unregistered',()=>{const h=harness();assert(h.ctx.startMjpegServer().blocked);assert.equal(h.ctx.ndiMjpegServer,null);});
test('MJPEG HTTP refuses snapshot after registration is lost',async t=>{
 const h=harness(true);t.after(()=>h.cleanup());h.ctx.startMjpegServer();if(!h.ctx.ndiMjpegServer.listening)await new Promise(r=>h.ctx.ndiMjpegServer.once('listening',r));
 h.ctx.latestJpegFrame=Buffer.from('test-frame');const url=`http://127.0.0.1:${h.ctx.ndiMjpegServer.address().port}/snapshot`;
 assert.equal((await fetch(url)).status,200);h.setStatus(false);assert.equal((await fetch(url)).status,403);
});
test('native Remote menu prompts instead of exposing remote URL',async()=>{const h=harness();await h.ctx.showRemoteUrl();assert.equal(h.calls.dialogs,1);assert.equal(h.calls.opens,1);assert.equal(h.ctx.httpServer,null);});
test('Settings registration button is accepted only from the trusted window',()=>{
 const h=harness();const webContents={};h.ctx.settingsWindow={webContents,isDestroyed:()=>false};h.ctx.mainWindow=null;
 const fn=h.handlers.get('open-registration-window');assert.equal(fn({sender:webContents}).success,true);assert.equal(fn({sender:{}}).success,false);assert.equal(h.calls.opens,1);
});
test('successive start/stop requests do not leave an orphaned listener',async t=>{
 const h=harness(true);t.after(()=>h.cleanup());const task=h.ctx.startHttpServer(0);const server=h.ctx.httpServer;h.ctx.stopHttpServer();
 const result=await task;assert.equal(result.success,false);assert.equal(h.ctx.httpServer,null);assert.equal(server.listening,false);
});
test('production HTML includes shared gates for settings, toolbar and NDI Start',()=>{
 const main=fs.readFileSync(path.join(root,'src/renderer/index.html'),'utf8'),settings=fs.readFileSync(path.join(root,'src/renderer/settings.html'),'utf8');
 for(const doc of [main,settings])assert(doc.includes('js/feature-registration.js'));
 assert(main.includes('id="remoteBtn" data-registration-feature="remote"'));assert(main.includes('id="ndiStartBtn" data-registration-feature="ndi"'));
 assert(settings.includes('id="settRemoteToggle" data-registration-feature="remote"'));assert(settings.includes('id="ndiSettToggle" data-registration-feature="ndi"'));
});
