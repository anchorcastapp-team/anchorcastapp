'use strict';
// Stdio test fixture, not an application server or shipped endpoint.
const readline=require('node:readline'),{RecorderService}=require('../src/sermon-audio-recorder');
const service=new RecorderService({directory:process.argv[2],encoder:()=>process.env.AUDIO_TEST_FFMPEG||'/usr/bin/ffmpeg'});let folderOpened=0;
const lines=readline.createInterface({input:process.stdin,crlfDelay:Infinity});let tail=Promise.resolve();
lines.on('line',line=>{tail=tail.then(async()=>{try{const {method,data={}}=JSON.parse(line);let result={};
 if(method==='info')result={available:true,recordings:await service.list()};
 else if(method==='permission')result={allowed:true};
 else if(method==='begin')result=await service.begin(data);
 else if(method==='append')result=await service.append({...data,pcm:new Uint8Array(data.pcm)});
 else if(method==='finish')result=await service.finish(data);
 else if(method==='saveCopy')result={cancelled:true};
 else if(method==='openFolder')result={opened:++folderOpened};
 else if(method==='state')result={active:!!service.active,samples:service.active?.samples,opened:folderOpened};
 else throw Error('Unknown test command');
 console.log(JSON.stringify({success:true,...result}));
 }catch(e){console.log(JSON.stringify({success:false,error:e.message}));}});});
process.on('SIGTERM',async()=>{if(service.active)await service.finish({id:service.active.id,interrupted:true}).catch(()=>{});process.exit(0);});
