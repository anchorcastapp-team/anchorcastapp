'use strict';
/** Runs the production renderer with an explicit PDF.js API contract fixture.
 * The PDFDocumentProxy deliberately has NO destroy(): only the loading task owns it.
 * This tests lifecycle/control flow, not actual PDF decoding. Run the Electron smoke test too.
 */
const test=require('node:test'),assert=require('node:assert/strict'),fs=require('node:fs'),path=require('node:path'),vm=require('node:vm');
const source=fs.readFileSync(process.env.ANCHORCAST_RENDERER_TEST_SOURCE||path.join(__dirname,'../src/pdf-renderer/render.mjs'),'utf8');
const version=require('../src/presentation-pdf').PDFJS_VERSION;
function deferred(){let resolve,reject;const promise=new Promise((a,b)=>{resolve=a;reject=b;});return {promise,resolve,reject};}
const delay=()=>new Promise(resolve=>setImmediate(resolve));
async function until(fn){for(let i=0;i<100;i++){if(fn())return;await delay();}throw Error('Test fixture did not reach expected state');}
function harness(options={}){
 const posts=[],order=[],elements={status:{textContent:''},progress:{},cancel:{disabled:false,addEventListener(_,f){this.handler=f;}}};
 const counters={getDocument:0,destroy:0,proxyDestroy:0,renderCancel:0,pageCleanup:0};
 const loadGate=deferred(),renderGate=deferred(),destroyGate=deferred(),configGate=deferred();
 let task;
 const doc={numPages:options.pages??2,isPureXfa:options.xfa||false,async getPage(i){
  if(options.pageError)throw Error('page failed');
  return {getViewport({scale}){return {width:960*scale,height:540*scale};},
   render(){order.push('render:'+i);return {promise:options.renderError?Promise.reject(Error('render failed')):options.waitRender?renderGate.promise:Promise.resolve(),cancel(){counters.renderCancel++;renderGate.reject(Error('render cancelled'));}};},
   cleanup(){counters.pageCleanup++;}};
 }};
 if(options.proxyDestroy)doc.destroy=()=>{counters.proxyDestroy++;throw Error('Wrong lifecycle owner');};
 const pdfjs={version:options.wrongVersion?'wrong':version,GlobalWorkerOptions:{},VerbosityLevel:{ERRORS:0},AnnotationMode:{ENABLE:1},getDocument(){
  counters.getDocument++;
  if(options.syncLoadError)throw Error('getDocument failed');
  task={promise:options.waitLoad||options.passwordCallback?loadGate.promise:options.loadError?Promise.reject(Object.assign(Error('invalid PDF'),{name:'InvalidPDFException'})):Promise.resolve(doc),
   async destroy(){counters.destroy++;order.push('destroy');
    if(options.waitLoad||options.passwordCallback)loadGate.reject(Error('loading cancelled'));
    if(options.destroyError)throw Error('worker cleanup failed');
    if(options.waitDestroy)await destroyGate.promise;
   }};
  if(options.passwordCallback)setImmediate(()=>task.onPassword(()=>{},1));
  return task;
 }};
 const sandbox={URL,console,setTimeout,clearTimeout,__pdfjs:pdfjs,document:{getElementById:id=>elements[id],createElement:()=>({width:0,height:0,getContext:()=>({}),toBlob:fn=>fn(options.blobError?null:{kind:'png'})})},
  fetch:async(url,opts={})=>{
   const route=new URL(url).pathname.replace('/job/','');
   if(route==='job.json'){
    if(options.waitConfig)await configGate.promise;
    return {ok:true,json:async()=>({version,maxPages:500,maxEdge:1920,maxPixels:1920*1920})};
   }
   const body=typeof opts.body==='string'?JSON.parse(opts.body):opts.body;
   posts.push({route,body});order.push(route);
   if(options.uploadError&&route.startsWith('page/'))return {ok:false,json:async()=>({error:'upload failed'})};
   return {ok:true,json:async()=>({success:true})};
  }};
 const transformed=source.replace('import.meta.url',JSON.stringify('http://127.0.0.1:1234/job/render.mjs')).replace("await import('./pdfjs/legacy/build/pdf.mjs')",'globalThis.__pdfjs');
 const completion=vm.runInNewContext('(async()=>{'+transformed+'})()',sandbox,{timeout:1000});
 return {posts,order,elements,counters,completion,doc,loadGate,renderGate,destroyGate,configGate,cancel:()=>elements.cancel.handler()};
}
const doneCount=h=>h.posts.filter(p=>p.route==='done').length;
const errorPosts=h=>h.posts.filter(p=>p.route==='error');
test('PDF.js 6 proxy without destroy renders both pages and destroys loading task once',async()=>{
 const h=harness();await h.completion;
 assert.equal(typeof h.doc.destroy,'undefined');assert.deepEqual(h.posts.map(p=>p.route),['meta','page/1','page/2','done']);
 assert.equal(h.counters.destroy,1);assert.equal(h.counters.pageCleanup,2);
 assert(h.order.indexOf('destroy')>h.order.indexOf('page/2'));assert(h.order.indexOf('destroy')<h.order.indexOf('done'));
});
test('Never uses a legacy document destroy even if a proxy happens to expose one',async()=>{const h=harness({proxyDestroy:true});await h.completion;assert.equal(doneCount(h),1);assert.equal(h.counters.proxyDestroy,0);assert.equal(h.counters.destroy,1);});
for(const [flag,message] of [['pageError','page failed'],['renderError','render failed'],['blobError','Could not encode'],['uploadError','upload failed']])test(flag+' reports original error and destroys loading task once',async()=>{
 const h=harness({[flag]:true});await h.completion;assert.equal(doneCount(h),0);assert.equal(errorPosts(h).length,1);assert.match(errorPosts(h)[0].body.message,new RegExp(message));assert.equal(h.counters.destroy,1);
});
test('Loading rejection releases the task without a resolved document',async()=>{const h=harness({loadError:true});await h.completion;assert.equal(errorPosts(h)[0].body.name,'InvalidPDFException');assert.equal(h.counters.destroy,1);assert.equal(doneCount(h),0);});
test('Password callback reports once and task destruction unblocks loading',async()=>{const h=harness({passwordCallback:true});await h.completion;assert.equal(errorPosts(h).length,1);assert.equal(errorPosts(h)[0].body.name,'PasswordException');assert.equal(h.counters.destroy,1);assert.equal(doneCount(h),0);});
for(const [options,name] of [[{xfa:true},'PDF_UNSUPPORTED'],[{pages:501},'PDF_LIMIT']])test(name+' aborts before page uploads and frees worker',async()=>{const h=harness(options);await h.completion;assert.equal(errorPosts(h)[0].body.name,name);assert.equal(h.posts.some(p=>p.route==='meta'),false);assert.equal(h.counters.destroy,1);});
test('Cancel before config resolves never starts loading a document',async()=>{const h=harness({waitConfig:true});await h.cancel();h.configGate.resolve();await h.completion;assert.equal(h.counters.getDocument,0);assert.deepEqual(h.posts.map(p=>p.route),['cancel']);});
test('Cancel while loading releases task and reports only cancellation',async()=>{const h=harness({waitLoad:true});await until(()=>h.counters.getDocument===1);await h.cancel();await h.completion;assert.equal(h.counters.destroy,1);assert.deepEqual(h.posts.map(p=>p.route),['cancel']);});
test('Cancel during rendering cancels render, frees worker and never commits',async()=>{const h=harness({waitRender:true});await until(()=>h.order.includes('render:1'));await h.cancel();await h.completion;assert.equal(h.counters.renderCancel,1);assert.equal(h.counters.destroy,1);assert.equal(errorPosts(h).length,0);assert.equal(doneCount(h),0);assert.equal(h.posts.some(p=>p.route.startsWith('page/')),false);});
test('Repeated Cancel while worker shutdown is pending is idempotent',async()=>{const h=harness({waitRender:true,waitDestroy:true});await until(()=>h.order.includes('render:1'));const first=h.cancel();await h.cancel();h.destroyGate.resolve();await first;await h.completion;assert.equal(h.counters.destroy,1);assert.equal(h.posts.filter(p=>p.route==='cancel').length,1);});
test('Cancel after page uploads but during cleanup cannot report success',async()=>{const h=harness({waitDestroy:true});await until(()=>h.counters.destroy===1);const cancel=h.cancel();h.destroyGate.resolve();await cancel;await h.completion;assert.equal(h.counters.destroy,1);assert.equal(doneCount(h),0);assert.equal(errorPosts(h).length,0);});
test('Cleanup failure is handled once without a second unhandled rejection',async()=>{const h=harness({destroyError:true});await h.completion;assert.equal(h.counters.destroy,1);assert.equal(errorPosts(h).length,1);assert.equal(errorPosts(h)[0].body.message,'worker cleanup failed');assert.equal(doneCount(h),0);});
test('Cleanup failure cannot overwrite the primary rendering error',async()=>{const h=harness({pageError:true,destroyError:true});await h.completion;assert.equal(errorPosts(h).length,1);assert.equal(errorPosts(h)[0].body.message,'page failed');assert.equal(h.counters.destroy,1);});
test('Synchronous getDocument failure reports without inventing a worker',async()=>{const h=harness({syncLoadError:true});await h.completion;assert.equal(errorPosts(h)[0].body.message,'getDocument failed');assert.equal(h.counters.destroy,0);});
test('Mismatched PDF.js version fails before loading any document',async()=>{const h=harness({wrongVersion:true});await h.completion;assert.match(errorPosts(h)[0].body.message,/version differ/);assert.equal(h.counters.getDocument,0);});
