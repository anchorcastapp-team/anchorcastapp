'use strict';
const fs=require('node:fs'),path=require('node:path'),vm=require('node:vm');
const root=path.resolve(__dirname,'..');
function section(source,start,end){const a=source.indexOf(start),b=source.indexOf(end,a+start.length);if(a<0||b<a)throw Error(`Missing production section ${start}`);return source.slice(a,b);}
function harness(options={}) {
  let now=options.now ?? 1700000000000,tid=0,lineNo=0,translation=options.translation || 'TEST';
  let timers=[], fetchImpl=options.fetch || (async()=>({ok:false,status:503}));
  const hits=[];
  const ctx=vm.createContext({console:{log(){},warn(){}},
    Date:class extends Date {static now(){return now;}},AbortController,
    setTimeout(fn,ms=0){timers.push({id:++tid,at:now+ms,fn});return tid;},
    clearTimeout(id){timers=timers.filter(t=>t.id!==id);},setInterval(){return 0;},clearInterval(){},
    fetch:(...args)=>fetchImpl(...args),window:{electronAPI:options.electronAPI || {}},
    ...options.context });
  for(const file of ['bible.js','scripture-references.js','detection-policy.js','detection-groups.js','auto-scripture.js','ai-detection.js','transcript-memory.js'])
    vm.runInContext(fs.readFileSync(path.join(root,'src/renderer/js',file),'utf8'),ctx,{filename:file});
  const db=ctx.window.BibleDB,ai=ctx.window.AIDetection;
  const ready=ai.init(options.apiKey || '',d=>{const old=hits.find(x=>x.eventKey===d.eventKey);if(d.isUpdate&&old)Object.assign(old,d);else if(d.action==='supersede'&&old)old.status='superseded';else hits.push(d);return true;},{getTranslation:()=>translation});
  ai.setEnabled(!!options.online);
  function advance(ms){const target=now+ms;let t;while((t=timers.filter(t=>t.at<=target).sort((a,b)=>a.at-b.at)[0])){timers=timers.filter(x=>x.id!==t.id);now=t.at;t.fn();}now=target;}
  function line(text,ms=2500,meta={}){lineNo++;ai.processText(text,!!options.online,{id:meta.id || `line-${lineNo}`,time:now,...meta});advance(ms);}
  return {ctx,db,ai,hits,ready,advance,line,now:()=>now,setTranslation:v=>translation=v,
    setFetch:f=>fetchImpl=f,eval:s=>vm.runInContext(s,ctx), pendingTimers:()=>timers.length};
}
function fillReferences(h,refs,translation='TEST'){
  const data=refs.map(ref=>{const p=h.db.parseReference(ref);return {b:p.bookIdx+1,c:p.chapter,v:p.verse,t:`Fixture text for ${ref}; this is not a Bible translation.`};});
  h.db.loadFromJSON(data,translation);return data;
}
module.exports={harness,fillReferences,section,root};
