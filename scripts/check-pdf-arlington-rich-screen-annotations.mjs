import assert from 'node:assert/strict';
import {execFile,execFileSync} from 'node:child_process';
import {createHash} from 'node:crypto';
import {existsSync,mkdirSync,readFileSync,writeFileSync} from 'node:fs';
import {createServer} from 'node:http';
import {join,resolve} from 'node:path';
import {pathToFileURL} from 'node:url';
import {promisify} from 'node:util';
import {createCanvas,DOMMatrix,Image,loadImage} from '@napi-rs/canvas';
import {build} from 'esbuild';

const [inputArg,outputArg]=process.argv.slice(2);
const tree=resolve(process.env.MOKREW_DOCUMENT_TREE??'dist/tree');
const input=resolve(inputArg??'../../test_echo_code/test1/__echoink_document_fixtures__/pdf/arlington-rich-screen-annotations');
const output=resolve(outputArg??'dist/test-results/pdf-arlington-rich-screen-annotations/package');
const packages=join(tree,'node_modules/@mokrew');
const pdf=join(packages,'growth.document.pdf/dist');
const runtime=join(pdf,'engine/pdfRuntime');
const load=(root,file)=>import(pathToFileURL(join(root,file)).href);
const {create}=await load(pdf,'format.js');
const {parsePdfDocumentModel}=await load(runtime,'document/pdfDocumentModel.js');
const {createPdfIncrementalUpdate}=await load(runtime,'document/pdfIncrementalUpdate.js');
const {createPdfPreviewDocumentSource}=await load(runtime,'pdfEngine.js');
const {renderPdfPageToCanvas}=await load(join(packages,'document/dist/canvas'),'pdfCanvasDevice.js');
const engine=create({context:async()=>({createCanvas,DOMMatrix,Image})},{existsSync,readFileSync},{spawn:undefined});
const qpdf=join(packages,'sand.process/qpdf/bin/qpdf');
const hash=bytes=>createHash('sha256').update(bytes).digest('hex');
const manifest=JSON.parse(readFileSync(join(input,'rich-screen-source.json'),'utf8'));
const {refs,attachments,art,bg}=manifest;
const source=join(input,manifest.filename), bytes=readFileSync(source);
const reopened=join(output,'rich-screen-native-reopened.pdf');
const offsets={rich:[20,16],screen:[27,16]};
const refText=ref=>`${ref.objectNumber}:${ref.generationNumber}`;
const annotationId=ref=>'annot:'+refText(ref);
const original=parsePdfDocumentModel(bytes);
const instances=[['rich','RichMedia'],['screen','Screen']];
const browserRuntime={window:{Image,DOMMatrix,DOMException},document:{createElement:()=>createCanvas(1,1)}};
const multiply=ink=>ink.map((v,i)=>Math.round(v*bg[i]/255));
const screen=ink=>ink.map((v,i)=>Math.round(255-(255-v)*(255-bg[i])/255));
mkdirSync(output,{recursive:true});
assert.equal(hash(bytes),manifest.sha256);
assert.equal(original.header.version,manifest.version);
execFileSync(qpdf,['--check',source]);

async function raster(path,bytes,layers) {
  const opened=createPdfPreviewDocumentSource(path,bytes,{layers});
  const preview=await opened.createPreviewSnapshot(()=>'',{pageOffset:0,pageLimit:1});
  const canvas=createCanvas(1,1);
  await renderPdfPageToCanvas({canvas,page:preview.pages[0],renderResources:preview.renderResources,scale:1,browserRuntime});
  return canvas;
}
function pixel(canvas,x,y) {
  return [...canvas.getContext('2d').getImageData(x,canvas.height-y,1,1).data];
}
function compare(canvas,x,y,expected) {
  const actual=pixel(canvas,x,y);
  assert.ok([...expected,255].every((channel,i)=>Math.abs(actual[i]-channel)<=4),JSON.stringify({x,y,actual,expected}));
}

const open=(id,data)=>engine.open({id,name:manifest.filename,bytes:data,history:[],cursor:0,cleanCursor:0});
async function project(id,moved) {
  const snapshot=await engine.project(id,{page:1});
  const cases=[];
  for(const [key,subtype] of instances) {
    const ref=refs[key];
    const annotation=snapshot.annotationIndex.find(row=>row.id===annotationId(ref));
    const shift=moved?offsets[key]:[0,0];
    assert.equal(annotation.subtype,subtype);
    assert.deepEqual(annotation.rect,manifest[key+'Rect'].map((p,i)=>p+shift[i%2]));
    assert.deepEqual(annotation.border,[3,2,11]);
    assert.deepEqual(annotation.borderDash,[4,2]);
    assert.deepEqual(annotation.color,[1,0,1]);
    assert.equal(annotation.opacity,.4);
    assert.equal(annotation.language,'en-GB');
    assert.equal(annotation.modifiedAt,'D:20261203161000Z');
    assert.equal(annotation.optionalContentRef,refText(refs[key+'Layer']));
    const element=snapshot.logicalStructure.elements.find(row=>row.kids?.some(kid=>kid.kind==='object'&&kid.ref===refText(ref)));
    assert.equal(element.type,'Figure');
    assert.equal(snapshot.logicalStructure.parentTree.entries.find(row=>row.key===annotation.structParent).elementRefs[0],element.ref);
    const companion=attachments[key+'Companion'];
    const attached=snapshot.attachments.find(row=>row.filename===companion.file);
    assert.equal(attached.associations[0].ownerRef,refText(ref));
    assert.equal(attached.associations[0].ownerSubtype,subtype);
    assert.equal(hash((await engine.asset(id,attached.resourceId)).bytes),companion.sha256);
    const details=annotation.specialized;
    if(key==='rich') {
      assert.equal(annotation.appearanceState,'Poster');
      const config=details.configurations[0];
      assert.equal(config.type,'Video');
      assert.equal(config.instances[0].type,'Video');
      assert.equal(config.instances[0].asset.fileRef,refText(attachments.richClip.spec));
      assert.equal(details.controls.configuration,refText(refs.configuration));
      assert.deepEqual([details.controls.activation,details.controls.deactivation,details.controls.style],['XA','XD','Windowed']);
    } else {
      assert.equal(details.renditions[0].rendition.kind,'MR');
      assert.equal(details.renditions[0].rendition.controls.volume,60);
    }
    const media=key==='rich'?details.assets[0]:details.renditions[0].rendition.asset;
    const {resourceId}=media.playback;
    const data=await engine.asset(id,resourceId);
    assert.equal(data.mimeType,'video/mp4');
    assert.equal(hash(data.bytes),attachments[key+'Clip'].sha256);
    cases.push({key,annotation,resourceId,base64:data.bytes.toString('base64')});
  }
  return cases;
}

await open('before',bytes);
const casesBefore=await project('before',false);
const before=await raster(source,bytes);
const probes=[[38,99,multiply(art.rich),'rich'],[113,109,multiply(art.richStripe),'rich'],[216,99,screen(art.screen),'screen']];
for (const [x,y,target] of probes) compare(before,x,y,target);
const richHidden=await raster(source,bytes,{visibility:{['ocg:'+refText(refs.richLayer)]:false}});
compare(richHidden,38,99,bg);
compare(richHidden,216,99,screen(art.screen));
const screenHidden=await raster(source,bytes,{visibility:{['ocg:'+refText(refs.screenLayer)]:false}});
compare(screenHidden,38,99,multiply(art.rich));
compare(screenHidden,216,99,bg);

const updatedBytes=patches=>createPdfIncrementalUpdate(original,{objects:patches.map(([key,edit])=>{
  const ref=refs[key], value=original.resolve(ref);
  return {ref,value:{...value,entries:edit({...value.entries})}};
})});
const ignored=updatedBytes(instances.map(([key])=>[key,entries=>{
  for(const item of ['Border','C','ca','CA']) delete entries[item];
  return entries;
}]));
assert.deepEqual((await raster(source,ignored)).toBuffer('image/png'),before.toBuffer('image/png'));
const alternate=updatedBytes([['rich',entries=>({...entries,AS:{kind:'name',value:'Alternate'}})]]);
compare(await raster(source,alternate),38,99,multiply(art.alternate));
const noBlend=updatedBytes(instances.map(([key])=>[key,entries=>({...entries,BM:{kind:'name',value:'Normal'}})]));
const normal=await raster(source,noBlend);
compare(normal,38,99,art.rich);
compare(normal,216,99,art.screen);

for(const [key] of instances) {
  const [x,y]=manifest[key+'Rect'], [dx,dy]=offsets[key];
  engine.apply('before',{kind:'pdf.moveAnnotation',pageNumber:1,annotationId:annotationId(refs[key]),x:x+dx,y:y+dy});
}
assert.equal(engine.undo('before'),true);
assert.equal(engine.redo('before'),true);
await project('before',true);
const saved=Buffer.from(await engine.serialize('before',false));
assert.deepEqual(saved.subarray(0,bytes.length),bytes);
writeFileSync(reopened,saved);
execFileSync(qpdf,['--check',reopened]);
const after=parsePdfDocumentModel(saved);
assert.equal(after.header.version,manifest.version);
for (const [key,ref] of Object.entries(refs)) {
  const actual=after.resolve(ref), prior=original.resolve(ref);
  if(key==='rich'||key==='screen') {
    const {Rect: actualRect,...actualEntries}=actual.entries;
    const {Rect: priorRect,...priorEntries}=prior.entries;
    assert.notDeepEqual(actualRect,priorRect);
    assert.deepEqual(actualEntries,priorEntries);
  } else assert.deepEqual(actual,prior);
}
await open('reopened',saved);
const casesAfter=await project('reopened',true);
const afterSurface=await raster(reopened,saved);
for (const [x,y,target,key] of probes) {
  const [dx,dy]=offsets[key];
  compare(afterSurface,x+dx,y+dy,target);
}
compare(afterSurface,38,99,bg);
compare(afterSurface,216,99,bg);
const proof=path=>execFileSync('pdftoppm',['-r','72','-f','2','-l','2','-singlefile','-png',path]);
const png=proof(source);
assert.deepEqual(proof(reopened),png);
const image=await loadImage(png);
const independent=createCanvas(image.width,image.height);
independent.getContext('2d').drawImage(image,0,0);
for (const [x,y,target] of probes) compare(independent,x,y,target);
writeFileSync(join(output,'before-echo.png'),before.toBuffer('image/png'));
writeFileSync(join(output,'reopened-echo.png'),afterSurface.toBuffer('image/png'));
writeFileSync(join(output,'independent-poppler-proof.png'),png);

const compiled=await build({entryPoints:[join(packages,'growth.web/dist/ui/office-pdf-catalog.js')],
  bundle:true,platform:'browser',format:'esm',write:false,nodePaths:[join(tree,'node_modules')]});
const browser=String.raw`
import {showPdfSpecialAnnotations} from '/catalog.js';
const docs=await fetch('/cases').then(response=>response.json());
const expect=(ok,message)=>{if(!ok)throw new Error(message);};
const wait=async check=>{for(let i=0;i<175;i++){if(check())return;await new Promise(r=>setTimeout(r,24));}throw new Error('Timed out');};
const pixel=video=>{
  const canvas=document.createElement('canvas');canvas.width=160;canvas.height=88;
  const ctx=canvas.getContext('2d');ctx.drawImage(video,0,0);
  return [...ctx.getImageData(80,44,1,1).data];
};
window.run=async()=>{
  const results=[];
  for(const [revision,assets] of Object.entries(docs)) {
    for(const {key,annotation,resourceId,base64} of assets) {
      let loads=0;
      showPdfSpecialAnnotations({language:'en-GB'},[annotation],async request=>{
        expect(request===resourceId,'Click referenced the wrong native asset');
        loads++;return {mime:'video/mp4',base64};
      });
      const dialog=document.querySelector('dialog[open]');
      expect(loads===0,'Resource loaded before explicit click');
      const button=dialog.querySelector('[data-pdf-media-name]');
      expect(button&&button.dataset.pdfMediaName==='inspection-'+key+'-video.mp4','Wrong movie label');
      button.click();
      await wait(()=>dialog.querySelector('video')?.readyState>=2);
      const video=dialog.querySelector('video');
      video.currentTime=.25;
      await wait(()=>!video.seeking&&video.readyState>=2&&pixel(video)[0]>175);
      const opening=pixel(video);
      expect(opening[0]>175 && opening[1]<90,'Expected the red opening frame: '+key+' '+opening);
      const window=dialog.querySelector('[data-pdf-media-surface]');
      if(key==='rich') expect(window?.clientWidth===320&&window.clientHeight===176,'RichMedia window does not match PDF points');
      else expect(!window && Math.abs(video.volume-.6)<.01,'Screen embedded player or volume differs');
      video.currentTime=1.2;
      await wait(()=>!video.seeking&&video.readyState>=2);
      await video.play();
      await wait(()=>video.currentTime>1.4);
      video.pause();
      const played=pixel(video);
      expect(played[1]>130&&played[0]<95,'Expected green video while playing');
      results.push({revision,key,loads,opening,played,position:video.currentTime,window:window?[window.clientWidth,window.clientHeight]:null});
      dialog.close();
      await wait(()=>!dialog.isConnected);
    }
  }
  return results;
};`;
const routes={
  '/':['text/html','<!doctype html><script type="module" src="/test.js"></script>'],
  '/catalog.js':['text/javascript',compiled.outputFiles[0].text],
  '/test.js':['text/javascript',browser],
  '/cases':['application/json',JSON.stringify({before:casesBefore,reopened:casesAfter})],
};
const server=createServer((request,response)=>{
  const item=routes[request.url];
  if(!item) { response.writeHead(404).end();return; }
  response.writeHead(200,{'Content-Type':item[0]}).end(item[1]);
});
await new Promise(done=>server.listen(0,'127.0.0.1',done));
try {
  const child=join(output,'rich-screen-electron.cjs');
  writeFileSync(child,`const {app,BrowserWindow}=require('electron');
app.setPath('userData',${JSON.stringify(join(output,'rich-screen-profile'))});
app.whenReady().then(async()=>{
  const window=new BrowserWindow({show:false,width:1080,height:700,webPreferences:{autoplayPolicy:'no-user-gesture-required',backgroundThrottling:false}});
  try {
    await window.loadURL('http://127.0.0.1:${server.address().port}/');
    const result=await window.webContents.executeJavaScript('(async()=>{try{for(let i=0;!window.run&&i<120;i++)await new Promise(r=>setTimeout(r,20));return {rows:await window.run()};}catch(error){return {error:error.stack};}})()',true);
    if(result.error)throw new Error(result.error);
    console.log(JSON.stringify(result.rows));app.exit(0);
  } catch(error){console.error(error);app.exit(1);}
});`);
  const electron=process.env.MOKREW_ELECTRON??resolve('node_modules/electron/dist/Electron.app/Contents/MacOS/Electron');
  const {stdout}=await promisify(execFile)(electron,[child,'--headless','--disable-gpu'],{timeout:35000});
  const observed=JSON.parse(stdout.trim());
  assert.equal(observed.length,4);
  assert.ok(observed.every(item=>item.loads===1));
  assert.deepEqual(observed.slice(2).map(row=>[row.key,row.opening,row.played]),observed.slice(0,2).map(row=>[row.key,row.opening,row.played]));
  const lock=join(tree,'tree-lock.json');
  writeFileSync(join(output,'roundtrip.json'),JSON.stringify({
    summary:{treeLock:existsSync(lock)?hash(readFileSync(lock)):undefined,fixtures:1,verified:1},
    results:[{status:'verified',source,sourceSha256:hash(bytes),reopened,reopenedSha256:hash(saved),pages:2,version:manifest.version,
      operation:'native-richmedia-and-screen-annotation-moves-and-media-preservation',renderers:['mokrew canvas','Poppler composite reference','Chromium MP4']}],
    observed,
  },null,2)+'\n');
  console.log('RichMedia and Screen annotations passed scoped playback, appearance, associated files and native save/reopen.');
} finally { server.close(); }
