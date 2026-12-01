// Test-only disk bridge. Each invocation is a fresh Node process (no Electron).
'use strict';
const fs=require('node:fs'),path=require('node:path');
const root=process.argv[2],req=JSON.parse(fs.readFileSync(0,'utf8'));
const options={dataDir:path.join(root,'Data'),presentationDir:path.join(root,'Presentation')};
const {createStore}=require('../src/presentation-library');
const store=createStore(options),pic=path.join(__dirname,'fixtures/presentations/picture.png');
(async()=>{
 let result;
 switch(req.method){
  case 'seed': {
    const dir=path.join(options.presentationDir,'101');fs.mkdirSync(dir,{recursive:true});
    for(const f of ['slide-01.png','slide-02.png'])fs.copyFileSync(pic,path.join(dir,f));
    fs.writeFileSync(path.join(options.dataDir,'presentations.json'),JSON.stringify([{id:101,name:'Imported PowerPoint — restart test',outDir:dir,slideCount:2}]));
    store.saveCreated({operation:'upsert',presentation:{id:202,name:'Created message — saved title & picture',slides:[{title:'Welcome back',body:'This text survives restarting AnchorCast.',bg:'#14263e',objects:undefined},{bg:'#112030',objects:[{type:'image',src:'data:image/png;base64,'+fs.readFileSync(pic).toString('base64'),x:200,y:120,w:1500,h:800}]}]}});
    result=true;break;}
  case 'getPresentations':result=store.imported();break;
  case 'getCreatedPresentations':result=store.read('created');break;
  case 'getPresentationSlides':result=store.getSlides(req.payload.id);break;
  case 'deletePresentation':result=store.remove(req.payload);break;
  case 'saveCreatedPresentations':result=store.saveCreated(req.payload);break;
  case 'importThemeBgFile':{
    const dir=path.join(root,'Images');fs.mkdirSync(dir,{recursive:true});const dest=path.join(dir,'persisted-test-image.png');fs.copyFileSync(req.payload,dest);result={filePath:dest};break;}
  default:throw Error('Unknown test method');
 }
 console.log(JSON.stringify({result}));
})().catch(e=>{console.log(JSON.stringify({error:e.message}));process.exitCode=1;});
