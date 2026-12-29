'use strict';
// UI contract test only: synthetic PDF.js module. This DOES NOT test real PDF decoding.
const fs=require('node:fs'),path=require('node:path'),os=require('node:os');
const {startJob,PDFJS_VERSION}=require('../src/presentation-pdf');
const mode=process.argv[2]||'success',root=fs.mkdtempSync(path.join(os.tmpdir(),'ac-pdf-ui-'));
const pkg=path.join(root,'pdfjs');fs.mkdirSync(path.join(pkg,'legacy/build'),{recursive:true});
const moduleText=`
export const version=${JSON.stringify(PDFJS_VERSION)};
export const GlobalWorkerOptions={};
export const VerbosityLevel={ERRORS:0};export const AnnotationMode={ENABLE:1};
export function getDocument(options){
 window.__pdfOptions=options;
 const doc={numPages:2,async getPage(i){return {getViewport({scale}){return {width:960*scale,height:540*scale}},render({canvasContext,viewport}){canvasContext.fillStyle=i===1?'#223355':'#225533';canvasContext.fillRect(0,0,viewport.width,viewport.height);window.__pdfProxy=doc;
 return {promise:new Promise(resolve=>setTimeout(resolve,${mode==='cancel'?4000:1500})),cancel(){}}},cleanup(){}}}};
 window.__pdfProxy=doc;
 return {promise:${mode==='password'?"Promise.reject(Object.assign(new Error('password'),{name:'PasswordException'}))":"Promise.resolve(doc)"},async destroy(){window.__taskDestroyed=(window.__taskDestroyed||0)+1;}};
}
`;
fs.writeFileSync(path.join(pkg,'legacy/build/pdf.mjs'),moduleText);
startJob({input:path.join(__dirname,'fixtures/presentations/restart-test.pdf'),outDir:path.join(root,'slides'),packageRoot:pkg}).then(async j=>{
 console.log(JSON.stringify({url:j.url,root}));
 try{const r=await j.result;console.log(JSON.stringify({result:r,files:fs.readdirSync(path.join(root,'slides'))}));await j.close(true);}
 catch(e){console.log(JSON.stringify({error:e.code,message:e.message}));await j.close(false);}
 fs.rmSync(root,{recursive:true,force:true});
});
