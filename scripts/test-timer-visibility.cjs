'use strict';
// Run with Node only. Production helpers, IPC-handler bodies and both preloads
// are exercised; BrowserWindow/ipcRenderer and clocks are simulated.
const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');
const { EventEmitter } = require('node:events');
const root = path.resolve(__dirname, '..');
const helperSource = fs.readFileSync(path.join(root, 'src/renderer/js/timer-utils.js'), 'utf8');
const T = require('../src/renderer/js/timer-utils');
function section(source, start, end) {
  const a = source.indexOf(start), b = source.indexOf(end, a + start.length);
  assert(a >= 0 && b > a, 'Production section found: ' + start);
  return source.slice(a, b);
}
function harness(standalone = false) {
  let now = 100000;
  const handlers = new Map();
  class Win extends EventEmitter {
    constructor() { super(); this.messages = []; this.destroyed = false; this.webContents = new EventEmitter(); this.webContents.send = (c,p) => this.messages.push([c,p]); }
    isDestroyed() { return this.destroyed; }
    focus() {} show() {} setAlwaysOnTop() {} loadFile() {}
    close() { this.destroyed = true; this.emit('closed'); }
  }
  const proj = new Win(), control = new Win(), main = new Win();
  const ctx = vm.createContext({ Date: {now: () => now}, console,
    ipcMain: {handle: (c,fn) => handlers.set(c,fn)}, projectionWindow:proj, countdownWindow:control, mainWindow:main,
    projWin:proj, timerWin:control, BrowserWindow:Win, IS_WIN:false, path, __dirname:path.join(root,'src'),
    screen:{getAllDisplays:() => [{id:1,bounds:{x:0,y:0,width:1200,height:700}}],getPrimaryDisplay:() => ({id:1,bounds:{x:0,y:0,width:1200,height:700}})},
    currentRenderState: {module:'scripture',payload:{ref:'Test reference',text:'Unchanged slide'}}, currentLogoOverlayState:null });
  vm.runInContext(helperSource + '\nconst TimerUtils=AnchorCastTimer;', ctx);
  const src = fs.readFileSync(path.join(root,'src', standalone ? 'timer-main.js' : 'main.js'),'utf8');
  if (standalone) vm.runInContext('let _activeTimer=null;\n' + section(src,'function createStandaloneProjection()','// ── IPC handlers') + section(src,"ipcMain.handle('show-timer'", '// Stub out handlers'),ctx);
  else vm.runInContext(section(src,'function projectionWindowReadySync(){','function _looksLikeSchedulePath(') + section(src,'let _activeTimer = null;',"ipcMain.handle('show-caption'"),ctx);
  return {ctx,proj,control,main, now:n => now=n, call:(c,d) => handlers.get(c)({},d),
    clear:() => [proj,control,main].forEach(w => w.messages.length=0),
    disconnect:() => {if (standalone) ctx.projWin=null; else ctx.projectionWindow=null;},
    reconnect:() => {if (standalone) {ctx.projWin=null;ctx.createStandaloneProjection();ctx.projWin.webContents.emit('did-finish-load');return ctx.projWin;}ctx.projectionWindow=proj;ctx.projectionWindowReadySync();return proj;} };
}
const readState = h => h.call('get-timer-state');
const visibility = (h, visible, extra = {}) => h.call('set-timer-projection-visible', {visible, ...extra});

test('legacy timer snapshots default to visible; explicit top-level state takes precedence', () => {
  for (const state of [null, undefined, {}, {data:{}}, {running:true}]) assert.equal(T.projectionIsVisible(state), true);
  assert.equal(T.projectionIsVisible({data:{projectionVisible:false}}),false);
  assert.equal(T.projectionIsVisible({projectionVisible:true,data:{projectionVisible:false}}),true);
  assert.equal(T.projectionIsVisible({projectionVisible:false}),false);
});
test('visibility update leaves the start time, duration, mode and style intact', () => {
  const active=T.createState({seconds:60,mode:'countdown',label:'Sermon',timerColor:'#123456'},100000);
  const before=JSON.stringify(active), hidden=T.setProjectionVisibility(active,false);
  assert.equal(JSON.stringify(active),before);assert.equal(hidden.startedAt,active.startedAt);
  for (const k of ['seconds','mode','label','scale','position']) assert.equal(hidden[k],active[k]);
  assert.equal(hidden.data.timerColor,active.data.timerColor);
  assert.equal(T.snapshot(hidden,173000).remaining,-13);assert.equal(T.snapshot(hidden,173000).projectionVisible,false);
  assert.equal(T.payload(hidden,173000).projectionVisible,false);
});
test('Start explicitly resets projection visibility; hiding is never a stop', () => {
  const active=T.createState({seconds:0,projectionVisible:false},1);
  assert.equal(active.projectionVisible,true);
  const hidden=T.setProjectionVisibility(active,false);
  assert.equal(T.snapshot(hidden,6001).running,true);
  assert.equal(T.setProjectionVisibility(null,false),null);
});
test('non-boolean helper visibility inputs are rejected', () => {
  for (const visible of [undefined,null,0,1,'false','true',{},[]]) assert.throws(() => T.setProjectionVisibility(T.createState(),visible),/boolean/);
});
for (const standalone of [false,true]) {
  const name=standalone ? 'standalone' : 'main app';
  test(name+': hide/show before zero changes no timer timing fields', () => {
    const h=harness(standalone);h.call('show-timer',{seconds:120,mode:'countdown',label:'Sermon'});h.now(125000);
    const before=readState(h), result=visibility(h,false,{expectedStartedAt:100000});
    assert(result.success);assert.equal(result.state.remaining,95);assert.equal(result.state.projectionVisible,false);
    h.now(130000);const shown=visibility(h,true).state;assert.equal(shown.remaining,90);
    for (const k of ['startedAt','seconds','mode','label']) assert.equal(shown[k],before[k]);
  });
  test(name+': crosses zero and counts negative overtime while hidden', () => {
    const h=harness(standalone);h.call('show-timer',{seconds:2});visibility(h,false);
    h.now(102000);assert.equal(readState(h).remaining,0);assert(readState(h).running);
    h.now(103000);assert.equal(readState(h).remaining,-1);assert(readState(h).overtime);
    h.now(167000);const state=visibility(h,true).state;
    assert.equal(state.remaining,-65);assert.equal(T.frame(T.baseline(state,167000),'countdown',60,167000).text,'-01:05');
  });
  test(name+': hidden count-up continues without a negative sign', () => {
    const h=harness(standalone);h.call('show-timer',{seconds:0,mode:'countup'});visibility(h,false);h.now(181000);
    const state=visibility(h,true).state;assert.equal(state.remaining,81);assert(!state.overtime);
    assert.equal(T.frame(T.baseline(state,181000),'countup',60,181000).text,'01:21');
  });
  test(name+': visibility events reach open windows; no stop/start/clear side effects', () => {
    const h=harness(standalone);h.call('show-timer',{seconds:20});h.call('show-clock',{format:'12h'});
    const render=JSON.stringify(h.ctx.currentRenderState), clock=JSON.stringify(h.call('get-clock-state'));
    h.clear();visibility(h,false);
    for (const w of standalone?[h.proj,h.control]:[h.proj,h.control,h.main]) {
      assert.equal(w.messages.length,1);assert.equal(w.messages[0][0],'timer-visibility');assert.equal(w.messages[0][1].projectionVisible,false);
    }
    assert.equal(JSON.stringify(h.ctx.currentRenderState),render);assert.equal(JSON.stringify(h.call('get-clock-state')),clock);
  });
  test(name+': hide/show while projection is closed stores state without reopening it', () => {
    const h=harness(standalone);h.call('show-timer',{seconds:1});h.disconnect();h.now(180000);
    assert(visibility(h,false).success);assert.equal(standalone?h.ctx.projWin:h.ctx.projectionWindow,null);
    const win=h.reconnect(), payload=win.messages.filter(x=>x[0]==='show-timer').at(-1)[1];
    assert.equal(payload.projectionVisible,false);assert.equal(payload.remaining,-79);assert.equal(payload.startedAt,100000);
  });
  test(name+': reconnect stays hidden with saved scale, position, flash speed and label', () => {
    const h=harness(standalone);h.call('show-timer',{seconds:10,mode:'countdown',label:'Talk',timerFont:'Arial'});
    h.call('timer-scale',{scale:1.7,position:'top'});h.call('timer-flash-speed',{speed:0.2});visibility(h,false);h.now(175000);
    const p=h.reconnect().messages.filter(x=>x[0]==='show-timer').at(-1)[1];
    assert.equal(p.projectionVisible,false);assert.equal(p.remaining,-65);assert.equal(p.scale,1.7);assert.equal(p.position,'top');assert.equal(p.flashSpeed,0.2);assert.equal(p.timerFont,'Arial');
  });
  test(name+': Stop ends a hidden timer; Show cannot resurrect it', () => {
    const h=harness(standalone);h.call('show-timer',{seconds:1});visibility(h,false);h.now(151000);h.call('stop-timer');
    assert.equal(readState(h).running,false);assert.equal(visibility(h,true).success,false);assert.equal(readState(h).running,false);
  });
  test(name+': new Start returns to visible with a new baseline', () => {
    const h=harness(standalone);h.call('show-timer',{seconds:1});visibility(h,false);h.now(151000);h.call('show-timer',{seconds:30});
    const s=readState(h);assert.equal(s.startedAt,151000);assert.equal(s.projectionVisible,true);assert.equal(s.remaining,30);
  });
  test(name+': delayed request for an old session cannot hide the new timer', () => {
    const h=harness(standalone);h.call('show-timer',{seconds:1});h.now(151000);h.call('show-timer',{seconds:30});
    const r=visibility(h,false,{expectedStartedAt:100000});assert(!r.success);assert.equal(r.state.startedAt,151000);assert.equal(readState(h).projectionVisible,true);
  });
  test(name+': invalid IPC input changes no state', () => {
    const h=harness(standalone);h.call('show-timer',{seconds:30});
    for (const d of [null,undefined,{},true,{visible:'false'},{visible:0}]) assert.equal(h.call('set-timer-projection-visible',d).success,false);
    assert.equal(readState(h).projectionVisible,true);
  });
  test(name+': repeated explicit hide/show calls are idempotent', () => {
    const h=harness(standalone);h.call('show-timer',{seconds:30});
    for (const v of [false,false,true,true,false]) {assert.equal(visibility(h,v).state.projectionVisible,v);assert.equal(readState(h).startedAt,100000);}
  });
  test(name+': destroyed windows do not block saving visibility', () => {
    const h=harness(standalone);h.call('show-timer',{seconds:30});h.proj.destroyed=true;h.control.destroyed=true;h.main.destroyed=true;
    h.clear();assert(visibility(h,false).success);assert.equal(h.proj.messages.length,0);assert.equal(h.control.messages.length,0);
  });
}
for (const file of ['preload.js','src/preload.js']) {
 test(file+': narrow setter and visibility subscription are exposed', async () => {
   let api;const invoked=[];const ipc=new EventEmitter();ipc.invoke=async(c,d)=>{invoked.push([c,d]);return {success:true};};ipc.sendSync=()=> '1.7.1';
   vm.runInNewContext(fs.readFileSync(path.join(root,file),'utf8'),{require: name => {assert.equal(name,'electron');return {ipcRenderer:ipc,contextBridge:{exposeInMainWorld:(name,value)=>{assert.equal(name,'electronAPI');api=value;}}};},process:{platform:'test'}});
   await api.setTimerProjectionVisible({visible:false,expectedStartedAt:100000});assert.equal(invoked[0][0],'set-timer-projection-visible');assert.equal(invoked[0][1].visible,false);
   let state;const unsub=api.on('timer-visibility',s=>{state=s;});const expected={running:true,projectionVisible:false};ipc.emit('timer-visibility',{},expected);assert.equal(state,expected);
   unsub();state=null;ipc.emit('timer-visibility',{},expected);assert.equal(state,null);
   api.on('unsafe-unknown-event',()=>assert.fail('event allowlist bypass'));assert.equal(ipc.listenerCount('unsafe-unknown-event'),0);
 });
}
