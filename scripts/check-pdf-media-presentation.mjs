import assert from 'node:assert/strict';
import { execFile, execFileSync } from 'node:child_process';
import { createHash } from 'node:crypto';
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { createServer } from 'node:http';
import { join,resolve } from 'node:path';
import { pathToFileURL } from 'node:url';
import { promisify } from 'node:util';
import { build } from 'esbuild';
import { createCanvas,DOMMatrix,Image } from '@napi-rs/canvas';

const fixtures=resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/pdf/arlington-media-playback');
const output=resolve(process.argv[3] ?? 'dist/test-results/pdf-batch92/verified/media-presentation');
const tree=resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree');
const packages=join(tree,'node_modules/@mokrew');
const runtime=join(packages,'growth.document.pdf/dist/engine/pdfRuntime');
const load=(base,path)=>import(pathToFileURL(join(base,path)).href);
const {parsePdfDocumentModel}=await load(runtime,'document/pdfDocumentModel.js');
const {createPdfPreviewDocumentSource}=await load(runtime,'pdfEngine.js');
const {createPdf2DocumentSession}=await load(runtime,'editing/pdfDocumentSession.js');
const {createPdfIncrementalUpdate}=await load(runtime,'document/pdfIncrementalUpdate.js');
const {snapshotPdfSpecialAnnotation,readPdfEmbeddedMediaResource}=await load(runtime,'document/pdfSpecialAnnotationStructure.js');
const {renderPdfPageToCanvas}=await load(join(packages,'document/dist/canvas'),'pdfCanvasDevice.js');
const digest=bytes=>createHash('sha256').update(bytes).digest('hex');
const manifest=JSON.parse(readFileSync(join(fixtures,'media-source.json'),'utf8'));
const file=join(fixtures,manifest.pdfName);
const bytes=readFileSync(file);
assert.equal(digest(bytes),manifest.sha256);
mkdirSync(output,{recursive:true});

function inspect(pdf,expectedDuration=1.375) {
  const model=parsePdfDocumentModel(pdf);
  const page=model.getPages()[0];
  const [screen,rich]=model.resolve(page.dict.entries.Annots);
  const screenDetails=snapshotPdfSpecialAnnotation(model,screen,'Screen',page);
  const richDetails=snapshotPdfSpecialAnnotation(model,rich,'RichMedia',page);
  const [legacy,active]=screenDetails.renditions[0].rendition.options;
  assert.equal(legacy.playerLists[0].required[0].id,'vnd.adobe.swname:ADBE_Acrobat');
  assert.deepEqual(legacy.playerLists[0].required[0].upper,[12,0]);
  assert.equal(active.playerLists[0].excluded[0].id,'vnd.adobe.swname:RNWK_RealPlayer');
  assert.equal(active.baseURL,'https://example.org/harbour-signals/');
  assert.deepEqual(active.range,{start:1,end:3});
  assert.deepEqual(active.controls.duration,{mode:'T',seconds:expectedDuration});
  assert.equal(active.controls.volume,50);
  assert.equal(active.presentation.mode,0);
  assert.equal(active.presentation.floating.position,8);
  assert.deepEqual(active.presentation.floating.dimensions,[350,235]);
  assert.equal(richDetails.controls.style,'Windowed');
  assert.deepEqual(richDetails.controls.window.width,{default:240,min:96,max:480});
  assert.equal(richDetails.controls.window.position.horizontal,'Center');
  const resourceId=active.asset.playback.resourceId;
  const media=readPdfEmbeddedMediaResource(model,resourceId);
  assert.equal(digest(media.bytes),manifest.assetSha256);
  return {asset:{resourceId,mime:media.mimeType,base64:media.bytes.toString('base64')},expectedDuration,
    screen:{subtype:'Screen',pageNumber:1,specialized:screenDetails},
    rich:{subtype:'RichMedia',pageNumber:1,specialized:richDetails}};
}

const before=inspect(bytes);
const native=createPdf2DocumentSession(file,bytes);
assert.equal(native.apply({kind:'pdf.setMetadata',values:{Title:'Reviewed harbour playback'}}).changed,true);
const reopenedBytes=Buffer.from(native.save());
native.close();
assert.deepEqual(reopenedBytes.subarray(0,bytes.length),bytes);
assert.deepEqual(readFileSync(file),bytes);
const reopenedPath=join(output,'native-reopened-media-presentation.pdf');
writeFileSync(reopenedPath,reopenedBytes);
const after=inspect(reopenedBytes);
assert.deepEqual(after,before);

// Exercise a direct native AST edit of the duration value in addition to the ordinary save session.
const model=parsePdfDocumentModel(reopenedBytes);
const page=model.getPages()[0];
const [screen]=model.resolve(page.dict.entries.Annots);
const action=model.resolve(model.resolve(screen).entries.A);
const selector=model.resolve(action.entries.R);
const [,activeRef]=model.resolve(selector.entries.R);
const active=model.resolve(activeRef);
const play=model.resolve(active.entries.P);
const required=model.resolve(play.entries.MH);
const duration=model.resolve(required.entries.D);
const span=model.resolve(duration.entries.T);
const replace=(dictionary,key,value)=>({kind:'dict',entries:{...dictionary.entries,[key]:value}});
const nextDuration=replace(duration,'T',replace(span,'V',0.5));
const adjusted=replace(active,'P',replace(play,'MH',replace(required,'D',nextDuration)));
const editedBytes=createPdfIncrementalUpdate(model,{objects:[{ref:activeRef,value:adjusted}]});
const editedPath=join(output,'native-edited-media-duration.pdf');
writeFileSync(editedPath,editedBytes);
const durationEdit=inspect(editedBytes,0.5);
assert.equal(durationEdit.asset.base64,before.asset.base64);

const assetPath=join(output,'embedded-signal.webm');
writeFileSync(assetPath,Buffer.from(before.asset.base64,'base64'));
const independent=JSON.parse(execFileSync('ffprobe',['-v','error','-show_chapters','-show_format','-show_frames','-show_entries',
  'frame=best_effort_timestamp_time:chapter=start_time,end_time:chapter_tags=title:format=duration','-of','json',assetPath],{encoding:'utf8'}));
assert.deepEqual(independent.frames,manifest.frames);
assert.deepEqual(independent.chapters,manifest.chapters);

const options={window:{Image,DOMException,DOMMatrix},document:{createElement:()=>createCanvas(1,1)}};
async function renderPoster(input,buffer) {
  const canvas=createCanvas(1,1);
  const preview=await createPdfPreviewDocumentSource(input,buffer).createPreviewSnapshot(()=>'',{pageLimit:1});
  await renderPdfPageToCanvas({canvas,page:preview.pages[0],renderResources:preview.renderResources,scale:1,browserRuntime:options});
  const image=canvas.getContext('2d').getImageData(33,155,1,1).data;
  assert.ok(image[2]>image[0]*1.7 && image[3]===255,'normal appearance paints a real blue control');
  return canvas.toBuffer('image/png');
}
const poster=await renderPoster(file,bytes);
assert.deepEqual(await renderPoster(reopenedPath,reopenedBytes),poster);
assert.deepEqual(await renderPoster(editedPath,editedBytes),poster);
writeFileSync(join(output,'echo-poster.png'),poster);
const referencePoster=input=>execFileSync('pdftoppm',['-r','72','-f','1','-l','1','-singlefile','-png',input],{stdio:['ignore','pipe','pipe']});
const referencePng=referencePoster(file);
assert.deepEqual(referencePoster(reopenedPath),referencePng);
assert.deepEqual(referencePoster(editedPath),referencePng);
writeFileSync(join(output,'poppler-poster.png'),referencePng);

const ui=await build({entryPoints:[join(packages,'growth.web/dist/ui/office-pdf-catalog.js')],bundle:true,format:'esm',
  platform:'browser',nodePaths:[join(tree,'node_modules')],write:false});
const testScript=String.raw`
import { showPdfSpecialAnnotations } from '/catalog.js';
const wait = async predicate => {
  const deadline=performance.now()+6000;
  while (performance.now()<deadline) {
    if (predicate()) return;
    await new Promise(resolve=>setTimeout(resolve,25));
  }
  throw new Error('Media state did not arrive');
};
const require = (ok,message) => { if (!ok) throw new Error(message); };
const pixel = media => {
  const canvas=document.createElement('canvas');
  canvas.width=media.videoWidth; canvas.height=media.videoHeight;
  const context=canvas.getContext('2d');
  context.drawImage(media,0,0);
  return Array.from(context.getImageData(80,50,1,1).data);
};
const source=await fetch('/input').then(response=>response.json());
window.runTest=async () => {
  const result=[];
  for (const [revision,documentState] of Object.entries(source)) {
    const loads=[];
    const read=id=>{
      loads.push(id);
      require(id===documentState.asset.resourceId,'Requested media id differs');
      return Promise.resolve(documentState.asset);
    };
    showPdfSpecialAnnotations({language:'en-US'},[documentState.screen],read);
    const dialog=document.querySelector('dialog');
    require(dialog.querySelectorAll('[data-pdf-media-name]').length===1,'selector exposes exactly one reachable clip');
    require(loads.length===0,'media loaded before user action');
    dialog.querySelector('[data-pdf-media-name]').click();
    await wait(()=>dialog.querySelector('video')?.readyState>=2 && Math.abs(dialog.querySelector('video').currentTime-1)<.06);
    const video=dialog.querySelector('video');
    const panel=dialog.querySelector('[data-pdf-media-window]');
    const surface=dialog.querySelector('[data-pdf-media-surface]');
    require(panel.textContent.includes('Frame and chapter clip'),'Localized floating title did not render');
    require(surface.clientWidth===350 && surface.clientHeight===235,'Wrong floating window size');
    require(getComputedStyle(surface).backgroundColor==='rgba(18, 46, 71, 0.75)','Wrong floating window background');
    require(surface.getBoundingClientRect().x>innerWidth/2 && surface.getBoundingClientRect().y>innerHeight/2,'Wrong lower-right positioning');
    const initial=pixel(video);
    require(initial[1]>180 && initial[0]<80 && initial[2]<80,'Frame 8 is not green: '+initial);
    require(video.paused && Math.abs(video.volume-.5)<.01,'Initial playback state/volume does not match PDF');
    await video.play();
    const expectedEnd=1+documentState.expectedDuration;
    await wait(()=>video.paused && Math.abs(video.currentTime-expectedEnd)<.055);
    const final=pixel(video);
    require(expectedEnd>2 ? final[2]>150 && final[0]<90 : final[1]>180 && final[0]<80,
      'Native duration should determine which frame is visible at the end: '+final);
    result.push({revision,mode:'Screen',initial,final,stop:video.currentTime,loads:loads.length,width:surface.clientWidth});
    dialog.close();
    await wait(()=>!dialog.isConnected);
    showPdfSpecialAnnotations({language:'en-US'},[documentState.rich],read);
    const richDialog=document.querySelector('dialog');
    richDialog.querySelector('[data-pdf-media-name]').click();
    await wait(()=>richDialog.querySelector('video')?.readyState>=2);
    const rich=richDialog.querySelector('video');
    const richSurface=richDialog.querySelector('[data-pdf-media-surface]');
    require(richSurface.clientWidth===320 && richSurface.clientHeight===200,'RichMedia width and height do not match the PDF points');
    require(Math.abs(richSurface.getBoundingClientRect().x+160-innerWidth/2)<10,'RichMedia horizontal alignment is not centered');
    const reference=pixel(rich);
    require(reference[0]>170 && reference[1]<80,'Incorrect first frame: '+reference);
    result.push({revision,mode:'RichMedia',reference,width:richSurface.clientWidth,height:richSurface.clientHeight});
    richDialog.close();
    await wait(()=>!richDialog.isConnected);
  }
  return result;
};
`;
const body={
  '/input':['application/json',JSON.stringify({before,after,durationEdit})],
  '/catalog.js':['text/javascript',ui.outputFiles[0].text],
  '/test.js':['text/javascript',testScript],
  '/':['text/html','<!doctype html><meta charset="utf-8"><script type="module" src="/test.js"></script>'],
};
const server=createServer((request,response)=>{
  const item=body[request.url];
  if (!item) { response.writeHead(404); response.end(); return; }
  response.writeHead(200,{'Content-Type':item[0]}); response.end(item[1]);
});
await new Promise(resolve=>server.listen(0,'127.0.0.1',resolve));
try {
  const child=join(output,'electron.cjs');
  writeFileSync(child,`const {app,BrowserWindow}=require('electron');
app.setPath('userData',${JSON.stringify(join(output,'electron-profile'))});
app.whenReady().then(async()=>{
  const window=new BrowserWindow({show:false,width:1240,height:850,webPreferences:{autoplayPolicy:'no-user-gesture-required',backgroundThrottling:false}});
  try {
    await window.loadURL('http://127.0.0.1:${server.address().port}/');
    const result=await window.webContents.executeJavaScript('(async()=>{ try { for(let i=0;!window.runTest && i<100;i++) await new Promise(resolve=>setTimeout(resolve,25)); return {observed:await window.runTest()}; } catch(error) { return {error:error.stack}; } })()',true);
    if (result.error) throw new Error(result.error);
    console.log(JSON.stringify(result.observed)); app.exit(0);
  } catch (error) { console.error(error); app.exit(1); }
});`);
  const electron=process.env.MOKREW_ELECTRON ?? resolve('node_modules/electron/dist/Electron.app/Contents/MacOS/Electron');
  const {stdout}=await promisify(execFile)(electron,[child,'--headless','--disable-gpu'],{timeout:25000,maxBuffer:4*1024*1024});
  const observed=JSON.parse(stdout.trim());
  assert.equal(observed.length,6);
  writeFileSync(join(output,'verified-media-presentation.json'),JSON.stringify({sha256:manifest.sha256,reopened:digest(reopenedBytes),
    nativeDurationEdit:digest(editedBytes),independentFrames:independent.frames.length,independentChapters:independent.chapters.length,observed},null,2)+'\n');
  console.log(JSON.stringify(observed,null,2));
} finally { server.close(); }
