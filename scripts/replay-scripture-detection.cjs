#!/usr/bin/env node
'use strict';
// Offline replay of finalized text through the production Scripture detector.
// Does not test audio recognition, Electron, or a remote AI API. No tokens needed.
const fs=require('node:fs'),path=require('node:path');
const {harness}=require('./detection-test-harness.cjs');
function usage(){console.log(`Usage:
  node scripts/replay-scripture-detection.cjs --transcript sermon.txt --bible MY_BIBLE.json --translation KJ21 --output replay.json [--interval-ms 2500]

The Bible must use AnchorCast's flat [{b,c,v,t},...] format and must be a file
that you are authorized to use. Transcript may be plain text, or one JSON
transcript object (or a one-item array) with a text field. The interval is
synthetic; plain text has no original audio timings. Output contains sermon
excerpts and should be reviewed before sharing.`);}
(async()=>{
 const argv=process.argv.slice(2),opts={};
 if(argv.includes('--help')||!argv.length){usage();return;}
 for(let i=0;i<argv.length;i+=2){const key=argv[i],value=argv[i+1];
  if(!['--transcript','--bible','--translation','--output','--interval-ms'].includes(key)||!value||value.startsWith('--'))throw new Error(`Invalid argument: ${key}`);
  opts[key.slice(2)]=value;
 }
 for(const key of ['transcript','bible','translation','output'])if(!opts[key])throw new Error(`Missing --${key}`);
 const interval=Number(opts['interval-ms']||2500);
 if(!Number.isInteger(interval)||interval<1||interval>60000)throw new Error('--interval-ms must be an integer from 1 to 60000.');
 const output=path.resolve(opts.output);
 if([opts.transcript,opts.bible].some(p=>path.resolve(p)===output))throw new Error('Output must not overwrite an input file.');
 let text=fs.readFileSync(opts.transcript,'utf8').replace(/^\uFEFF/,'');
 if(path.extname(opts.transcript).toLowerCase()==='.json'){
  let data=JSON.parse(text);if(Array.isArray(data)){if(data.length!==1)throw new Error('Export one transcript session before replaying.');data=data[0];}
  if(typeof data?.text!=='string')throw new Error('Transcript JSON must contain a text field.');text=data.text;
 }
 const bible=JSON.parse(fs.readFileSync(opts.bible,'utf8').replace(/^\uFEFF/,''));
 if(!Array.isArray(bible))throw new Error('Bible must be a flat AnchorCast [{b,c,v,t},...] array.');
 const translation=opts.translation.toUpperCase();
 const h=harness({translation});await h.ready;const verses=h.db.loadFromJSON(bible,translation);
 const lines=text.split(/\r?\n/),nonempty=lines.filter(l=>l.trim()).length;
 console.log(`Replaying ${nonempty} finalized text lines against ${translation} (${verses} supplied verses); synthetic ${interval}ms spacing.`);
 for(let i=0;i<lines.length;i++)if(lines[i].trim())h.line(lines[i],interval,{id:`line-${i+1}`});
 h.advance(3000);await h.ai.flushPending();
 const counts={};for(const d of h.hits)counts[d.ref]=(counts[d.ref]||0)+1;
 const report={revision:'detection-confirmation-v2',inputLineCount:lines.length,nonemptyLines:nonempty,translation,
  loadedVerseCount:verses,syntheticIntervalMs:interval,eventCount:h.hits.length,uniqueReferenceCount:Object.keys(counts).length,counts,
  limitation:'Offline finalized-text replay with synthetic timing; not an audio/native-app test or accuracy score. Explicit references are not silently corrected from quotations.',
  hits:h.hits,diagnostics:h.ai.getDiagnostics()};
 fs.writeFileSync(output,JSON.stringify(report,null,2));
 console.log(`Saved ${report.eventCount} events, ${report.uniqueReferenceCount} distinct references to ${output}.`);
 console.log('Repeated source occurrences are retained. Review the output for private sermon excerpts before sharing.');
})().catch(e=>{console.error(`Replay failed: ${e.message}`);process.exitCode=1;});
