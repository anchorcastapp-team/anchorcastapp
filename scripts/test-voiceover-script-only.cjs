'use strict';
// No real microphone, credentials or speech-provider calls. Temp data only.
const test = require('node:test'), assert = require('node:assert/strict');
const fs = require('node:fs'), fsp = fs.promises, os = require('node:os'), path = require('node:path');
const { execFileSync } = require('node:child_process');
const C = require('../src/recording-branding-config');
const { BrandingService } = require('../src/recording-branding');
const legacy = require('./fixtures/voiceover-legacy-defaults.json');
const clone = x => JSON.parse(JSON.stringify(x));
const oldSignature = (c, slot, imported = false) => C.digest(imported ? { text: C.resolvedText(c, slot, {allowEmpty:true}) } : {
  text:C.resolvedText(c, slot), voice:c.voice, speed:c.speed, instructions:c.instructions, model:'gpt-4o-mini-tts', disclosure:1
});
async function fixture(t, config = legacy, clips = {}, samplesRevision) {
  const directory = await fsp.mkdtemp(path.join(os.tmpdir(), 'ac-script-only-'));
  t.after(() => fsp.rm(directory, { recursive:true, force:true }));
  let requests = 0, reads = 0;
  const recordings = { directory:path.join(directory,'Recordings'), sourceFile:async()=>{ reads++; throw Error('Raw file should not be read for stale clips'); } };
  const service = new BrandingService({directory,recordings,speak:async()=>{ requests++; throw Error('No cloud request permitted'); }});
  await fsp.mkdir(service.assets,{recursive:true});
  const saved = {schema:1,revision:7,config:clone(config),clips:clone(clips),customMusic:{displayName:'User track',file:'music-'+'c'.repeat(32)+'.wav'}};
  if(samplesRevision !== undefined) saved.samplesRevision=samplesRevision;
  const bytes=JSON.stringify(saved,null,2)+'\n'; await fsp.writeFile(service.configFile,bytes);
  for(const clip of Object.values(clips)) {
    await fsp.writeFile(path.join(service.assets,clip.file),Buffer.alloc(300,5));
    if(clip.mix) await fsp.writeFile(path.join(service.assets,clip.mix.file),Buffer.alloc(400,6));
  }
  return {service,saved,bytes,requests:()=>requests,reads:()=>reads,recordings,directory};
}
function clipFor(c,slot,source='openai') {
  const clip = {file:'voice-'+(slot==='intro'?'a':'b').repeat(32)+'.wav',seconds:1,source,signature:oldSignature(c,slot,source==='imported'),generatedAt:'2026-10-15T00:00:00.000Z'};
  clip.mix={file:'mix-'+(slot==='intro'?'a':'b').repeat(32)+'.mp3',seconds:1,signature:C.mixSignature(c,clip,null)};
  return clip;
}
for(const slot of ['intro','outro']) {
  test(`${slot}: speech request contains exactly the editable script`,()=>{
    const c=C.defaults(),p=C.speechPayload(c,slot);
    assert.equal(p.input,c[slot+'Text']); assert(!/AI.narrated|AI.generated/.test(p.input));
    assert.equal(p.model,'gpt-4o-mini-tts');assert.equal(p.voice,'onyx');assert.equal(p.response_format,'mp3');
  });
  test(`${slot}: custom punctuation and text survive without added words`,()=>{
    const text="Today’s message: faith, hope & love. Thank you!",c=C.validate({...C.defaults(),[slot+'Text']:text});
    assert.equal(C.speechPayload(c,slot).input,text);
  });
  test(`${slot}: updated generated signature cannot reuse prefaced audio`,()=>{
    const c={...C.defaults(),introText:'Welcome.',outroText:'Thank you.',instructions:legacy.instructions};
    assert.notEqual(C.textSignature(c,slot),oldSignature(c,slot));
  });
  test(`${slot}: imported signature is unchanged by the speech-format update`,()=>{
    const c=C.defaults();assert.equal(C.textSignature(c,slot,true),oldSignature(c,slot,true));
  });
}
test('New examples name no church and need no contact placeholders',()=>{
  const c=C.defaults();for(const slot of ['intro','outro']){assert(!/Lighthouse|Fremont|Redeemed|\[/.test(c[slot+'Text']));assert(C.speechPayload(c,slot).input.length>50);}
  for(const key of ['phone','email','platform','handle'])assert.equal(c[key],'');
});
test('Explicit user-written AI wording is not stripped from their script',()=>{
  const c={...C.defaults(),introText:'This podcast uses AI narration. Welcome.'};assert.equal(C.speechPayload(c,'intro').input,c.introText);
});
test('Contact substitutions add no automatic speech before or after the script',()=>{
  const c=C.validate({...C.defaults(),outroText:'Call [phone number], email [email address], or follow [platform] @[handle].',phone:'555 0100',email:'info@example.test',platform:'YouTube',handle:'@example'});
  assert.equal(C.speechPayload(c,'outro').input,'Call 555 0100, email info@example.test, or follow YouTube @example.');
});
test('Known legacy samples and direction migrate without modifying the input',()=>{
  const old=clone(legacy),result=C.migrateLegacyDefaults(old);
  assert.equal(result.config.introText,C.INTRO);assert.equal(result.config.outroText,C.OUTRO);assert.equal(result.config.instructions,C.STYLE);
  assert.deepEqual(result.changedKeys,['introText','outroText','instructions']);assert.deepEqual(old,legacy);
});
test('Formatting-only legacy variants migrate; changed wording does not',()=>{
  const c={...legacy,introText:legacy.introText.replace(/’/g,"'").replace(/ /g,'  '),outroText:legacy.outroText+' Thank you.'};
  const r=C.migrateLegacyDefaults(c);assert.equal(r.config.introText,C.INTRO);assert.equal(r.config.outroText,c.outroText);
});
test('Custom scripts, voice direction, contact information and audio mix preferences survive',()=>{
  const c=C.validate({...legacy,introText:'My opening.',outroText:'My ending.',instructions:'Speak gently and slowly.',phone:'555 1234',email:'hi@example.test',platform:'My platform',handle:'user',voice:'ash',musicVolume:22,speed:1.05});
  assert.deepEqual(C.migrateLegacyDefaults(c).config,c);
});
test('Blank scripts are an intentional choice and remain blank',()=>{
  const r=C.migrateLegacyDefaults({...legacy,introText:'',outroText:''});assert.equal(r.config.introText,'');assert.equal(r.config.outroText,'');
});
test('Imported narration text is not silently swapped for the new sample',()=>{
  const r=C.migrateLegacyDefaults(legacy,{intro:{source:'imported'},outro:{source:'imported'}});
  assert.equal(r.config.introText,legacy.introText);assert.equal(r.config.outroText,legacy.outroText);assert.equal(r.config.instructions,C.STYLE);
});
test('First load migrates saved legacy samples once, making an exact backup',async t=>{
  const f=await fixture(t),s=await f.service.state();assert.equal(s.config.introText,C.INTRO);assert.equal(s.config.outroText,C.OUTRO);assert.equal(s.revision,8);
  assert.equal(await fsp.readFile(path.join(f.directory,'recording-settings.before-script-only-v1.json'),'utf8'),f.bytes);
  const saved=JSON.parse(await fsp.readFile(f.service.configFile,'utf8'));assert.equal(saved.samplesRevision,C.SAMPLES_REVISION);assert.deepEqual(saved.customMusic,f.saved.customMusic);assert.equal(f.requests(),0);
  assert.deepEqual(s.samples,{introText:C.INTRO,outroText:C.OUTRO});
});
test('Concurrent initial reads share one migration and revision',async t=>{
  const f=await fixture(t);const r=await Promise.all([f.service.state(),f.service.state(),f.service.state()]);
  assert.deepEqual(r.map(s=>s.revision),[8,8,8]);assert.equal((await fsp.readdir(f.directory)).filter(n=>n.includes('before-script-only')).length,1);
});
test('Reload does not repeat migration or overwrite a deliberate later script choice',async t=>{
  const f=await fixture(t),first=await f.service.state();const saved=await f.service.save({revision:first.revision,config:{...first.config,introText:legacy.introText}});
  const before=await fsp.readFile(f.service.configFile,'utf8');const next=new BrandingService({directory:f.directory,recordings:f.recordings});const state=await next.state();
  assert.equal(state.revision,saved.revision);assert.equal(state.config.introText,legacy.introText);assert.equal(await fsp.readFile(f.service.configFile,'utf8'),before);
});
test('Existing migration backup is never overwritten',async t=>{
  const f=await fixture(t),file=path.join(f.directory,'recording-settings.before-script-only-v1.json');await fsp.writeFile(file,'previous backup');await f.service.state();assert.equal(await fsp.readFile(file,'utf8'),'previous backup');
});
for(const slot of ['intro','outro'])test(`${slot}: prefaced cached audio is retained but cannot be previewed, remixed or exported`,async t=>{
  const c={...legacy,outroText:'My custom ending.',music:'none'},clip=clipFor(c,slot);const f=await fixture(t,c,{[slot]:clip});
  const s=await f.service.state();assert.equal(s.clips[slot].ready,false);assert.equal(s.clips[slot].needsRegeneration,true);assert.equal(s.clips[slot].voiceCurrent,false);assert.match(s.clips[slot].state,/Generate voice again/);
  await assert.rejects(f.service.preview({slot}),/Prepare/);await assert.rejects(f.service.prepare({slot,revision:s.revision}),/Generate.*again/);
  await assert.rejects(f.service.compose({name:'anything.mp3',[slot]:true}),/not ready/);assert.equal(f.reads(),0);assert.equal(f.requests(),0);
  assert.deepEqual(await fsp.readFile(path.join(f.service.assets,clip.file)),Buffer.alloc(300,5));assert.deepEqual(await fsp.readFile(path.join(f.service.assets,clip.mix.file)),Buffer.alloc(400,6));
});
test('Existing valid imported voice/mix stays reusable after migration',async t=>{
  const c={...legacy,introText:'My recorded intro.',outroText:'My closing.',music:'none'},clip=clipFor(c,'intro','imported'),f=await fixture(t,c,{intro:clip});
  const s=await f.service.state();assert.equal(s.clips.intro.needsRegeneration,false);assert.equal(s.clips.intro.ready,true);assert.equal(s.config.introText,c.introText);assert.equal(f.requests(),0);
});
test('Malformed stored configuration is not overwritten by migration',async t=>{
  const f=await fixture(t);await fsp.writeFile(f.service.configFile,'{broken');await assert.rejects(f.service.state(),/not replaced/);assert.equal(await fsp.readFile(f.service.configFile,'utf8'),'{broken');assert(!fs.existsSync(path.join(f.directory,'recording-settings.before-script-only-v1.json')));
});
test('A failed regeneration does not delete or mark the old clip current',async t=>{
  const c={...legacy,introText:'My intro.',outroText:'My outro.',music:'none'},clip=clipFor(c,'intro'),f=await fixture(t,c,{intro:clip});f.service.encoder=()=>'/not-needed';const s=await f.service.state();
  await assert.rejects(f.service.generate({slot:'intro',consent:true,revision:s.revision},'test-placeholder'),/No cloud/);const end=await f.service.state();assert(end.clips.intro.needsRegeneration);assert.equal(end.revision,s.revision);assert(fs.existsSync(path.join(f.service.assets,clip.file)));
});
let encoder=process.env.AUDIO_TEST_FFMPEG;if(!encoder&&process.platform==='linux'&&fs.existsSync('/usr/bin/ffmpeg'))encoder='/usr/bin/ffmpeg';
if(!encoder)try{encoder=require('../src/sermon-audio-recorder').bundledEncoder();}catch(_){}
for(const slot of ['intro','outro'])test(`${slot}: new synthetic test generation sends script only and reuses it without a second request`,{skip:!encoder},async t=>{
  const c={...C.defaults(),music:'none'},f=await fixture(t,c,{},C.SAMPLES_REVISION);const mp3=path.join(f.directory,'test-tone.mp3');
  execFileSync(encoder,['-v','error','-f','lavfi','-i','sine=frequency=440:duration=0.5:sample_rate=44100','-ac','1','-c:a','libmp3lame','-y',mp3]);
  let calls=0;f.service.encoder=()=>encoder;f.service.speak=async({payload})=>{calls++;assert.equal(payload.input,c[slot+'Text']);return fsp.readFile(mp3);};
  const before=await f.service.state(),state=await f.service.generate({slot,consent:true,revision:before.revision},'fake-not-a-real-key');
  assert(state.clips[slot].ready);assert(!state.clips[slot].needsRegeneration);assert.equal((await f.service.load()).clips[slot].speechFormat,C.SPEECH_FORMAT);
  const preview=await f.service.preview({slot});assert(preview.bytes.length>200);await f.service.prepare({slot,revision:state.revision});assert.equal(calls,1);
});
