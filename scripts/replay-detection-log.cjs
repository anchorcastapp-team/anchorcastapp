#!/usr/bin/env node
'use strict';
// Local-only replay using logged finalized-line timings, not microphone audio.
// A caller supplies their own licensed Bible file; no Bible is bundled here.
const fs=require('node:fs'),path=require('node:path');
const {harness}=require('./detection-test-harness.cjs');
(async()=>{
 const args=process.argv.slice(2),opts={};
 if(!args.length||args.includes('--help')){console.log('Usage: node scripts/replay-detection-log.cjs --log diagnostics.json --bible MY_BIBLE.json --translation KJ21 --output replay.json\nLocal detection only. Output contains transcript excerpts; review before sharing.');return;}
 for(let i=0;i<args.length;i+=2){if(!['--log','--bible','--translation','--output'].includes(args[i])||!args[i+1])throw Error(`Invalid argument: ${args[i]}`);opts[args[i].slice(2)]=args[i+1];}
 for(const name of ['log','bible','translation','output'])if(!opts[name])throw Error(`Missing --${name}`);
 const output=path.resolve(opts.output);if([opts.log,opts.bible].some(f=>path.resolve(f)===output))throw Error('Output must not overwrite an input.');
 const data=JSON.parse(fs.readFileSync(opts.log,'utf8').replace(/^\uFEFF/,''));
 const lines=(data.events||[]).filter(e=>e.code==='line-received');
 if(!lines.length||lines.length>100000)throw Error('Expected between 1 and 100000 line-received events.');
 for(let i=0;i<lines.length;i++)if(!Number.isFinite(lines[i].at)||typeof lines[i].sourceText!=='string'||(i&&lines[i].at<lines[i-1].at))throw Error(`Invalid line event ${i+1}`);
 const bible=JSON.parse(fs.readFileSync(opts.bible,'utf8').replace(/^\uFEFF/,''));if(!Array.isArray(bible))throw Error('Expected flat [{b,c,v,t},...] Bible JSON.');
 const translation=opts.translation.toUpperCase();const h=harness({now:lines[0].at,translation});await h.ready;
 const verseCount=h.db.loadFromJSON(bible,translation);if(!verseCount)throw Error('Bible contains no loadable verse records.');
 for(let i=0;i<lines.length;i++){const e=lines[i];h.line(e.sourceText,i+1<lines.length?lines[i+1].at-e.at:2000,{id:e.sourceLineId||`replay-${i}`,time:e.at});}
 h.advance(2000);await h.ai.flushPending();
 const counts={};for(const d of h.hits.filter(d=>d.status!=='superseded'))counts[d.ref]=(counts[d.ref]||0)+1;
 const groups=h.ctx.window.DetectionGroups.annotate(h.hits,h.ctx.window.DetectionGroups.build(h.hits));
 const report={revision:h.ai.getDiagnostics().revision,appVersion:h.ai.getDiagnostics().appVersion,groupCount:groups.groups.length,groups:groups.groups.map(g=>({ref:g.label,kind:g.kind,matches:g.count})),lineCount:lines.length,bibleTranslation:translation,bibleVerseCount:verseCount,
  originalReportedTranslation:data.bible?.translation||null,timing:'Logged line-received timestamps',eventCount:h.hits.length,uniqueReferenceCount:Object.keys(counts).length,counts,
  limitations:'Offline finalized-text replay, no new provider calls or original audio. A different supplied Bible translation can change quotation results. Event counts are not an accuracy score.',events:h.hits,diagnostics:h.ai.getDiagnostics()};
 fs.writeFileSync(output,JSON.stringify(report,null,2));console.log(`Replayed ${lines.length} lines against ${translation}; saved ${h.hits.length} occurrence records (${Object.keys(counts).length} unique references) to ${output}`);
})().catch(e=>{console.error(`Replay failed: ${e.message}`);process.exitCode=1;});
