'use strict';
// Unit and IPC regression checks. Native Electron windows are simulated.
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
for (const [seconds, expected] of [[0,'00:00'],[1,'00:01'],[59,'00:59'],[60,'01:00'],[-1,'-00:01'],[-59,'-00:59'],[-60,'-01:00'],[-61,'-01:01'],[-3599,'-59:59'],[-3600,'-1:00:00'],[3661,'1:01:01'],[-3661,'-1:01:01'],[-0,'00:00']]) {
  test('signed clock formatting: ' + seconds + ' -> ' + expected, () => assert.equal(T.formatTime(seconds),expected));
}
for (const [delta,text,over] of [[-1001,'00:02',false],[-1000,'00:01',false],[-1,'00:01',false],[0,'00:00',true],[1,'00:00',true],[999,'00:00',true],[1000,'-00:01',true],[61000,'-01:01',true]]) {
  test('countdown boundary ' + delta + 'ms', () => {
    const f=T.frame(10000,'countdown',60,10000+delta);
    assert.equal(f.text,text);assert.equal(f.overtime,over);assert.equal(f.warning,!over);
  });
}
test('ordinary count-up remains positive and never blinks as overtime',()=>{
 const f=T.frame(10000,'countup',60,85000);assert.equal(f.text,'01:15');assert(!f.overtime && !f.warning);
});
test('countdown uses elapsed clock time, not tick counts',()=>{
 const active=T.createState({seconds:60},10000);
 const s=T.snapshot(active,131250);assert(s.running);assert.equal(s.remaining,-61.25);
 assert.equal(T.frame(T.baseline(s,131250),s.mode,60,131250).text,'-01:01');
});
test('original duration determines warning threshold after reopening',()=>{
 const a=T.createState({seconds:1800},10000);const s=T.snapshot(a,1640000);
 assert.equal(T.warningSeconds(s.seconds),180);assert.equal(T.frame(T.baseline(s,1640000),s.mode,180,1640000).warning,true);
});
test('baseline reconstruction handles client/server clock offset',()=>{
 const a=T.createState({seconds:60},10000), s=T.snapshot(a,81000), client=581000;
 assert.equal(T.frame(T.baseline(s,client),s.mode,60,client).text,'-00:11');
});
test('legacy remaining zero is not replaced by original duration',()=>{
 assert.equal(T.frame(T.baseline({seconds:600,remaining:0,mode:'countdown'},10000),'countdown',60,10000).text,'00:00');
});
test('legacy negative remaining and count-up elapsed can both resume',()=>{
 assert.equal(T.frame(T.baseline({seconds:600,remaining:-21,mode:'countdown'},10000),'countdown',60,10000).text,'-00:21');
 assert.equal(T.frame(T.baseline({seconds:0,remaining:75,mode:'countup'},10000),'countup',60,10000).text,'01:15');
});
test('empty/invalid inputs have finite defaults and no negative zero',()=>{
 for(const v of [undefined,null,'',NaN,Infinity,-Infinity])assert.equal(T.formatTime(v),'00:00');
 const a=T.createState({seconds:NaN,mode:'other'});assert.equal(a.seconds,0);assert.equal(a.mode,'countdown');
 assert.equal(T.flashSpeed(0),0.2);assert.equal(T.flashSpeed(Infinity),1);
});
function harness(standalone=false) {
  let now=100000;
  const handlers=new Map();
  class Win extends EventEmitter {
    constructor(){super();this.messages=[];this.destroyed=false;this.webContents=new EventEmitter();this.webContents.send=(c,p)=>this.messages.push([c,p]);}
    isDestroyed(){return this.destroyed;} focus(){} show(){} setAlwaysOnTop(){} loadFile(){}
    close(){this.destroyed=true;this.emit('closed');}
  }
  const proj=new Win(), control=new Win(), main=new Win();
  const ctx=vm.createContext({Date:{now:()=>now},console,ipcMain:{handle:(c,fn)=>handlers.set(c,fn)},
    projectionWindow:proj,countdownWindow:control,mainWindow:main,projWin:proj,timerWin:control,
    BrowserWindow:Win,screen:{getAllDisplays:()=>[{id:1,bounds:{x:0,y:0,width:1200,height:700}}],getPrimaryDisplay:()=>({id:1,bounds:{x:0,y:0,width:1200,height:700}})},
    IS_WIN:false,path,__dirname:path.join(root,'src'),currentRenderState:{module:'clear'},currentLogoOverlayState:null});
  vm.runInContext(helperSource+'\nconst TimerUtils=AnchorCastTimer;',ctx);
  const file=fs.readFileSync(path.join(root,'src',standalone?'timer-main.js':'main.js'),'utf8');
  if (standalone) {
    vm.runInContext("let _activeTimer=null;\n"+section(file,'function createStandaloneProjection()', '// ── IPC handlers')+
      section(file,"ipcMain.handle('show-timer'", '// Stub out handlers'),ctx);
  } else {
    vm.runInContext(section(file,'function projectionWindowReadySync(){','function _looksLikeSchedulePath(')+
      section(file,'let _activeTimer = null;', "ipcMain.handle('show-caption'"),ctx);
  }
  return {ctx,handlers,proj,control,main,now:n=>now=n,
    call:(c,d)=>handlers.get(c)({},d),
    reconnect:()=>{if(standalone){ctx.projWin=null;ctx.createStandaloneProjection();ctx.projWin.webContents.emit('did-finish-load');return ctx.projWin;}ctx.projectionWindowReadySync();return proj;}};
}
for(const standalone of [false,true]) {
 const label=standalone?'standalone':'main app';
 test(label+': overtime is kept in authoritative state until explicit stop',()=>{
  const h=harness(standalone);const started=h.call('show-timer',{seconds:2,mode:'countdown',label:'SERMON'});
  assert.equal(started.state.startedAt,100000);assert.equal(started.state.remaining,2);
  h.now(102000);assert.equal(h.call('get-timer-state').remaining,0);assert(h.call('get-timer-state').running);
  h.now(163000);const s=h.call('get-timer-state');assert.equal(s.remaining,-61);assert.equal(s.overtime,true);
  assert.equal(s.startedAt,100000);h.call('stop-timer');assert.equal(h.call('get-timer-state').running,false);
 });
 test(label+': projection reconnect preserves negative overtime and label',()=>{
  const h=harness(standalone);h.call('show-timer',{seconds:2,mode:'countdown',label:'SERMON'});h.now(108000);
  const win=h.reconnect(), p=win.messages.filter(x=>x[0]==='show-timer').at(-1)[1];
  assert.equal(p.startedAt,100000);assert.equal(p.seconds,2);assert.equal(p.remaining,-6);assert.equal(p.label,'SERMON');
 });
 test(label+': count-up reopening does not restart at zero',()=>{
  const h=harness(standalone);h.call('show-timer',{seconds:0,mode:'countup'});h.now(172000);
  const s=h.call('get-timer-state');assert.equal(s.remaining,72);const win=h.reconnect();
  const p=win.messages.filter(x=>x[0]==='show-timer').at(-1)[1];assert.equal(p.startedAt,100000);assert.equal(p.mode,'countup');
 });
 test(label+': restarting clears prior overtime and fast-flash state',()=>{
  const h=harness(standalone);h.call('show-timer',{seconds:1});h.now(180000);h.call('timer-flash-speed',{speed:0.2});
  assert.equal(h.call('get-timer-state').data.flashSpeed,0.2);
  h.call('show-timer',{seconds:30});const s=h.call('get-timer-state');assert.equal(s.remaining,30);assert.equal(s.data.flashSpeed,1);assert(!s.overtime);
 });
 test(label+': Flash Faster reaches control and projection without changing baseline',()=>{
  const h=harness(standalone);h.call('show-timer',{seconds:1});h.now(120000);h.call('timer-flash-speed',{speed:0.2});
  assert.equal(h.call('get-timer-state').startedAt,100000);
  for(const w of [h.proj,h.control])assert.equal(w.messages.at(-1)[0],'timer-flash-speed');
  if(!standalone)assert.equal(h.main.messages.at(-1)[0],'timer-flash-speed');
 });
}
test('main app rejects start while projection is closed',()=>{const h=harness();h.ctx.projectionWindow=null;assert.equal(h.call('show-timer',{seconds:10}).success,false);assert(!h.call('get-timer-state').running);});
test('standalone first start waits for projection load with original start timestamp',()=>{
 const h=harness(true);h.ctx.projWin=null;h.call('show-timer',{seconds:1});h.now(103000);h.ctx.projWin.webContents.emit('did-finish-load');
 const p=h.ctx.projWin.messages.find(x=>x[0]==='show-timer')[1];assert.equal(p.startedAt,100000);assert.equal(p.remaining,-2);
});
test('standalone package includes shared timer helper and runtime versions agree',()=>{
 const config=JSON.parse(fs.readFileSync(path.join(root,'electron-builder-timer.json'),'utf8'));
 assert(config.files.includes('src/renderer/js/timer-utils.js'));
 const pkg=JSON.parse(fs.readFileSync(path.join(root,'package.json'),'utf8'));
 const lock=JSON.parse(fs.readFileSync(path.join(root,'package-lock.json'),'utf8'));
 assert.equal(pkg.version,'1.9.0');assert.equal(lock.version,pkg.version);assert.equal(lock.packages[''].version,pkg.version);
 for(const name of ['index','projection','countdown-window'])assert(fs.readFileSync(path.join(root,'src/renderer',name+'.html'),'utf8').includes('js/timer-utils.js'));
});
