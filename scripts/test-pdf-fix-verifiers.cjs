'use strict';
/** Verifier fixtures only. These tests do not run an installed app or render PDFs. */
const test=require('node:test'),assert=require('node:assert/strict'),fs=require('node:fs'),path=require('node:path'),os=require('node:os'),crypto=require('node:crypto'),{spawnSync}=require('node:child_process');
const ROOT=path.resolve(__dirname,'..');
function json(file,value){fs.mkdirSync(path.dirname(file),{recursive:true});fs.writeFileSync(file,JSON.stringify(value,null,2)+'\n');}
function fixture(t){
 const root=fs.mkdtempSync(path.join(os.tmpdir(),'ac-pdf-verifier-fixture-'));t.after(()=>fs.rmSync(root,{recursive:true,force:true}));
 const manifest=JSON.parse(fs.readFileSync(path.join(ROOT,'PRESENTATIONS_PATCH_MANIFEST.json'),'utf8'));
 for(const file of Object.keys(manifest.files)) {const dst=path.join(root,file);fs.mkdirSync(path.dirname(dst),{recursive:true});fs.copyFileSync(path.join(ROOT,file),dst);}
 json(path.join(root,'PRESENTATIONS_PATCH_MANIFEST.json'),manifest);
 json(path.join(root,'package.json'),{name:'anchorcast',version:'1.9.0'});
 json(path.join(root,'package-lock.json'),{version:'1.9.0',packages:{'':{version:'1.9.0'}}});
 // Syntax/shape fixtures for the verifier, not a native Electron process.
 fs.writeFileSync(path.join(root,'src/main.js'),"if(false){require('./presentation-library').install({getRendererPort:()=>0,getMainWindow:()=>null,getEditorWindow:()=>null,getPythonCandidates:()=>[]});}\n");
 const preload="module.exports={getPresentations:()=>{},getCreatedPresentations:()=>{},saveCreatedPresentations:()=>{},deletePresentation:()=>{},getPathForFile:()=>{},importThemeBgFile:()=>{}};\n";
 fs.writeFileSync(path.join(root,'preload.js'),preload);fs.writeFileSync(path.join(root,'src/preload.js'),preload);
 const assets=path.join(root,'assets/pdfjs');const files={};
 for(const [name,value] of Object.entries({'package.json':JSON.stringify({version:require('../src/presentation-pdf').PDFJS_VERSION}),'legacy/build/pdf.mjs':'// TEST FIXTURE ONLY','legacy/build/pdf.worker.mjs':'// TEST FIXTURE ONLY','LICENSE':'TEST FIXTURE','cmaps/test.bin':'test','standard_fonts/test.bin':'test','wasm/test.bin':'test'})){
  const dst=path.join(assets,name);fs.mkdirSync(path.dirname(dst),{recursive:true});fs.writeFileSync(dst,value);files[name]=crypto.createHash('sha256').update(value).digest('hex');
 }
 json(path.join(assets,'ANCHORCAST_PDF_BUNDLE.json'),{version:require('../src/presentation-pdf').PDFJS_VERSION,files});
 for(const family of ['mac','win'])json(path.join(root,'electron-builder-'+family+'-full.json'),{files:['assets/**/*'],beforePack:'scripts/check-pdf-renderer-build.cjs'});
 return root;
}
function run(root,script,args=[]){const r=spawnSync(process.execPath,[path.join(root,'scripts',script),...args],{encoding:'utf8',timeout:15000});assert.equal(r.error,undefined);return {status:r.status,text:r.stdout+r.stderr};}
test('Refreshed manifest verifies the exact current source without editing metadata',t=>{const root=fixture(t),before=fs.readFileSync(path.join(root,'package.json'),'utf8');const r=run(root,'verify-presentations.cjs');assert.equal(r.status,0,r.text);assert.equal(fs.readFileSync(path.join(root,'package.json'),'utf8'),before);});
test('Stale manifest is rejected before comparing stale file hashes',t=>{const root=fixture(t);json(path.join(root,'PRESENTATIONS_PATCH_MANIFEST.json'),{revision:'old',files:{'old-file.js':{sha256:'wrong'}}});const r=run(root,'verify-presentations.cjs');assert.equal(r.status,1);assert.match(r.text,/earlier manifest/);assert.doesNotMatch(r.text,/FAIL old-file\.js/);});
test('Refreshed verifier still rejects changed runtime file content',t=>{const root=fixture(t);fs.appendFileSync(path.join(root,'src/pdf-renderer/render.mjs'),'\n// unexpected modification\n');const r=run(root,'verify-presentations.cjs');assert.equal(r.status,1);assert.match(r.text,/FAIL src\/pdf-renderer\/render\.mjs.*File differs/);});
test('Release metadata remains a real check, not waived by a source correction',t=>{const root=fixture(t);json(path.join(root,'package.json'),{name:'anchorcast',version:'1.8.2'});json(path.join(root,'package-lock.json'),{version:'1.8.2',packages:{'':{version:'1.8.2'}}});const r=run(root,'verify-presentations.cjs');assert.equal(r.status,1);assert.match(r.text,/FAIL Application version/);assert.match(r.text,/FAIL Root lockfile application version/);});
test('Mac-only verification does not pretend that Windows packaging was verified',t=>{const root=fixture(t);json(path.join(root,'electron-builder-win-full.json'),{files:['assets/**/*']});const mac=run(root,'verify-pdf-renderer.cjs',['--platform=mac']);assert.equal(mac.status,0,mac.text);assert.match(mac.text,/Other installer platforms were not checked/);assert.doesNotMatch(mac.text,/PASS electron-builder-win/);const all=run(root,'verify-pdf-renderer.cjs',['--platform=all']);assert.equal(all.status,1);assert.match(all.text,/FAIL electron-builder-win/);});
test('Mac build guard is still required when selecting Mac',t=>{const root=fixture(t);json(path.join(root,'electron-builder-mac-full.json'),{files:['assets/**/*']});const r=run(root,'verify-pdf-renderer.cjs',['--platform=mac']);assert.equal(r.status,1);assert.match(r.text,/FAIL electron-builder-mac.*beforePack/);});
test('Unknown verification platform fails instead of selecting no checks',t=>{const root=fixture(t),r=run(root,'verify-pdf-renderer.cjs',['--platform=unknown']);assert.equal(r.status,1);assert.match(r.text,/Usage:/);});
test('No matching installer configuration is not treated as verified',t=>{const root=fixture(t);fs.unlinkSync(path.join(root,'electron-builder-mac-full.json'));const r=run(root,'verify-pdf-renderer.cjs',['--platform=mac']);assert.equal(r.status,1);assert.match(r.text,/No matching electron-builder configuration/);});
