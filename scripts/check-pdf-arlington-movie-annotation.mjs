import assert from 'node:assert/strict';
import {execFile,execFileSync} from 'node:child_process';
import {createHash} from 'node:crypto';
import {existsSync,mkdirSync,readFileSync,writeFileSync} from 'node:fs';
import {createServer} from 'node:http';
import {createRequire} from 'node:module';
import {join,resolve} from 'node:path';
import {pathToFileURL} from 'node:url';
import {promisify} from 'node:util';
import {createCanvas,DOMMatrix,Image,loadImage} from '@napi-rs/canvas';
import {build} from 'esbuild';

const [inputArg,outputArg]=process.argv.slice(2);
const tree=resolve(process.env.MOKREW_DOCUMENT_TREE??'dist/tree');
const input=resolve(inputArg??'../../test_echo_code/test1/__echoink_document_fixtures__/pdf/arlington-legacy-movie');
const output=resolve(outputArg??'dist/test-results/pdf-arlington-legacy-movie/package');
const packages=join(tree,'node_modules/@mokrew');
const pdf=join(packages,'growth.document.pdf/dist');
const document=join(packages,'document/dist');
const load=(root,file)=>import(pathToFileURL(join(root,file)).href);
const {create}=await load(pdf,'format.js');
const runtime=join(pdf,'engine/pdfRuntime');
const {createPdfIncrementalUpdate}=await load(runtime,'document/pdfIncrementalUpdate.js');
const {parsePdfDocumentModel}=await load(runtime,'document/pdfDocumentModel.js');
const {createPdfPreviewDocumentSource}=await load(runtime,'pdfEngine.js');
const {replacePdfImageUrls}=await load(document,'canvas/images.js');
const {renderPdfPageToCanvas}=await load(document,'canvas/pdfCanvasDevice.js');
const engine=create({context:async()=>({createCanvas,DOMMatrix,Image})},{existsSync,readFileSync},{spawn:undefined});
const qpdf=join(packages,'sand.process/qpdf/bin/qpdf');
const hash=bytes=>createHash('sha256').update(bytes).digest('hex');
const manifest=JSON.parse(readFileSync(join(input,'movie-source.json'),'utf8'));
assert.equal(hash(readFileSync(join(input,'harbor-signal.mp4'))),manifest.videoSha256);
const cases={};
const results=[];
mkdirSync(output,{recursive:true});

const refText=ref=>`${ref.objectNumber}:${ref.generationNumber}`;
const idOf=ref=>'annot:'+refText(ref);
const browserRuntime={window:{Image,DOMMatrix,DOMException},document:{createElement:()=>createCanvas(1,1)}};
const environmentBonds={requireById:id=>({
  'mokrew.trait.environment.filesystem':{existsSync,readFileSync},
  'mokrew.trait.environment.module':{createRequire},
})[id]};

async function raster(file,bytes,layers) {
  const source=createPdfPreviewDocumentSource(file,bytes,{environmentBonds,layers});
  const snap=await source.createPreviewSnapshot((_,resource)=>'echo-resource:'+resource,{pageOffset:0,pageLimit:1});
  const page=await replacePdfImageUrls(snap.pages[0],async resource=>{
    const img=await source.readImageResourceBuffer(resource);
    return 'data:'+img.mimeType+';base64,'+Buffer.from(img.buffer).toString('base64');
  });
  const canvas=createCanvas(1,1);
  await renderPdfPageToCanvas({canvas,page,renderResources:snap.renderResources,scale:1,browserRuntime});
  return canvas;
}

function pixel(canvas,x,y) {
  return [...canvas.getContext('2d').getImageData(x,canvas.height-y,1,1).data];
}
function near(pixel,expected,tolerance=4) {
  assert.ok([...expected,255].every((value,index)=>Math.abs(value-pixel[index])<=tolerance),JSON.stringify({pixel,expected,tolerance}));
}
const multiply=(backdrop,ink)=>ink.map((item,index)=>Math.round(item*backdrop[index]/255));

for(const record of manifest.files) {
  const modern=record.version==='2.0';
  const assetKey=modern?'v20':'v17';
  const {main,disabled,video,active,poster,layer,transcript}=record.refs;
  const file=join(input,record.filename), bytes=readFileSync(file);
  assert.equal(hash(bytes),record.sha256);
  const pre=parsePdfDocumentModel(bytes);
  assert.equal(pre.header.version,record.version);
  const original=assetKey+'-original';
  const loaded=async(id,raw)=>engine.open({id,name:record.filename,bytes:raw,history:[],cursor:0,cleanCursor:0});
  await loaded(original,bytes);
  async function graph(id,edited) {
    const snapshot=await engine.project(id,{page:1});
    const note=snapshot.annotationIndex.find(row=>row.id===idOf(main));
    const disabledNote=snapshot.annotationIndex.find(row=>row.id===idOf(disabled));
    assert.equal(note.contents,'Three colored harbor signal states');
    assert.equal(note.name,'harbor-signal-video');
    assert.equal(note.modifiedAt,'D:20261203144000Z');
    assert.deepEqual(note.rect,edited?[66,88,226,176]:record.placement);
    assert.deepEqual(note.border,[2,2,9]);
    assert.deepEqual(note.color,[1,0,1]);
    assert.equal(disabledNote.specialized.controls.enabled,false);
    assert.equal(disabledNote.specialized.asset.playback,undefined);
    assert.deepEqual(note.specialized.aspect,[160,88]);
    assert.deepEqual(note.specialized.poster,{ref:refText(poster),width:2,height:1});
    assert.deepEqual(note.specialized.controls,{rate:1.25,volume:.4,mode:'Once',showControls:false,synchronous:false,
      start:[1200,1000],duration:[600,1000],scale:[2,1],position:[.2,.8]});
    assert.deepEqual(note.specialized.timing,{start:1.2,duration:.6});
    const clip=await engine.asset(id,note.specialized.asset.playback.resourceId);
    assert.equal(clip.mimeType,'video/mp4');
    assert.equal(hash(clip.bytes),manifest.videoSha256);
    if (modern) {
      assert.equal(note.appearanceState,'Signal');
      assert.equal(note.structParent,0);
      assert.equal(note.opacity,.2);
      assert.equal(note.language,'en-GB');
      assert.equal(note.optionalContentRef,refText(layer));
      const figure=snapshot.logicalStructure.elements.find(row=>row.type==='Figure');
      assert.equal(figure.kids[0].ref,refText(main));
      assert.equal(snapshot.logicalStructure.parentTree.entries.find(row=>row.key===0).elementRefs[0],figure.ref);
      const attached=snapshot.attachments.find(row=>row.filename==='harbor-signal.vtt');
      assert.equal(attached.associations[0].ownerRef,refText(main));
      assert.equal(attached.association,'Supplement');
      assert.equal(hash((await engine.asset(id,attached.resourceId)).bytes),record.transcriptHash);
    }
    const disabledId='embedded-media:'+refText(record.refs.disabledData);
    assert.notEqual(disabledId,note.specialized.asset.playback.resourceId);
    assert.equal(await engine.asset(id,disabledId),undefined);
    return {note,disabledNote,base64:clip.bytes.toString('base64')};
  }
  cases[original]=await graph(original,false);
  const openBefore=await raster(file,bytes);
  const colors=record.colors;
  near(pixel(openBefore,72,92),modern?multiply(colors.bg,colors.cover):colors.cover);
  near(pixel(openBefore,151,92),modern?multiply(colors.bg,colors.coverAccent):colors.coverAccent);
  if(modern) {
    const hidden=await raster(file,bytes,{visibility:{['ocg:'+refText(layer)]:false}});
    near(pixel(hidden,72,92),colors.bg);
    const baseAnn=pre.resolve(main);
    const sourceEntries={...baseAnn.entries};
    for (const ignored of ['Border','C','CA','ca']) delete sourceEntries[ignored];
    const omitted=createPdfIncrementalUpdate(pre,{objects:[{ref:main,value:{...baseAnn,entries:sourceEntries}}]});
    assert.deepEqual((await raster(file,omitted)).toBuffer('image/png'),openBefore.toBuffer('image/png'));
    const modified=createPdfIncrementalUpdate(pre,{objects:[{ref:main,value:{...baseAnn,entries:{...baseAnn.entries,AS:{kind:'name',value:'Alternate'}}}}]});
    near(pixel(await raster(file,modified),72,92),multiply(colors.bg,colors.alternate));
  }
  engine.apply(original,{kind:'pdf.moveAnnotation',pageNumber:1,annotationId:idOf(main),x:66,y:88});
  assert.equal(engine.undo(original),true);
  assert.equal(engine.redo(original),true);
  await graph(original,true);
  const saved=Buffer.from(await engine.serialize(original,false));
  assert.deepEqual(saved.subarray(0,bytes.length),bytes);
  const reopened=join(output,assetKey+'-native-reopened.pdf');
  writeFileSync(reopened,saved);
  execFileSync(qpdf,['--check',reopened]);
  const after=parsePdfDocumentModel(saved);
  const keep=[video,record.refs.disabledVideo,active,poster,transcript,record.refs.data,record.refs.disabledData].filter(Boolean);
  for(const ref of keep) assert.deepEqual(after.resolve(ref),pre.resolve(ref));
  const afterKey=assetKey+'-reopened';
  await loaded(afterKey,saved);
  cases[afterKey]=await graph(afterKey,true);
  const renderAfter=await raster(reopened,saved);
  near(pixel(renderAfter,72,105),modern?multiply(colors.bg,colors.cover):colors.cover);
  near(pixel(renderAfter,53,105),colors.bg);
  writeFileSync(join(output,assetKey+'-before-echo.png'),openBefore.toBuffer('image/png'));
  writeFileSync(join(output,assetKey+'-reopened-echo.png'),renderAfter.toBuffer('image/png'));
  const poppler=execFileSync('pdftoppm',['-r','72','-singlefile','-png',reopened]);
  writeFileSync(join(output,assetKey+'-reopened-poppler.png'),poppler);
  const png=await loadImage(poppler);
  const surface=createCanvas(png.width,png.height);
  surface.getContext('2d').drawImage(png,0,0);
  if (modern) near(pixel(surface,90,103),colors.cover,8);
  results.push({status:'verified',source:file,sourceSha256:hash(bytes),reopened,reopenedSha256:hash(saved),pages:1,version:record.version});
}

const mediaBytes=Buffer.from(cases['v20-original'].base64,'base64');
const samplePath=join(output,'from-app-embedded.mp4');
writeFileSync(samplePath,mediaBytes);
const ffprobe=JSON.parse(execFileSync('ffprobe',['-v','error','-show_entries','stream=codec_name,width,height,time_base,duration','-of','json',samplePath]));
assert.deepEqual(ffprobe.streams.map(({codec_name})=>codec_name),['h264','aac']);
assert.equal(ffprobe.streams[0].width,160);
assert.equal(ffprobe.streams[0].height,88);
for (const [time,dominant] of [[.4,0],[1.4,1],[2.4,2]]) {
  const frame=execFileSync('ffmpeg',['-v','error','-ss',String(time),'-i',samplePath,'-frames:v','1','-f','rawvideo','-pix_fmt','rgb24','pipe:1']);
  const center=[...frame.subarray((44*160+80)*3,(44*160+80)*3+3)];
  assert.equal(center.indexOf(Math.max(...center)),dominant);
}

const renderer=await build({entryPoints:[join(packages,'growth.web/dist/ui/office-pdf-catalog.js')],
  bundle:true,platform:'browser',format:'esm',write:false,nodePaths:[join(tree,'node_modules')]});
const browser=String.raw`
import {showPdfSpecialAnnotations} from '/catalog.js';
const cases=await fetch('/cases').then(response=>response.json());
const expect=(ok,message)=>{if(!ok)throw new Error(message);};
const wait=async (check,diagnostic=()=> 'Timed out')=>{
  for(let i=0;i<175;i++){if(check())return;await new Promise(r=>setTimeout(r,24));}
  throw new Error(diagnostic());
};
const pixel=video=>{
  const canvas=document.createElement('canvas');canvas.width=160;canvas.height=88;
  const ctx=canvas.getContext('2d');ctx.drawImage(video,0,0);
  return [...ctx.getImageData(80,44,1,1).data];
};
window.run=async()=>{
  const observations=[];
  for(const [caseId,{note,disabledNote,base64}] of Object.entries(cases)) {
    let loads=0;
    showPdfSpecialAnnotations({language:'en-GB'},[note,disabledNote],async resource=>{
      expect(resource===note.specialized.asset.playback.resourceId,'Unexpected PDF asset requested');
      loads++;return {mime:'video/mp4',base64};
    });
    const dialog=document.querySelector('dialog[open]');
    expect(loads===0,'Movie resource was requested before user choice');
    const controls=[...dialog.querySelectorAll('[data-pdf-media-name]')];
    expect(controls.length===1,'Disabled movie still has a play button');
    controls[0].click();
    await wait(()=>dialog.querySelector('video')?.readyState>=2 && dialog.querySelector('video').currentTime>=1.19);
    const video=dialog.querySelector('video');
    const panel=dialog.querySelector('[data-pdf-media-window]');
    const surface=dialog.querySelector('[data-pdf-media-surface]');
    expect(surface.clientWidth===320&&surface.clientHeight===176,'Expected Aspect scaled by FWScale');
    const box=surface.parentElement.getBoundingClientRect();
    const bounds=panel.getBoundingClientRect();
    const padding=12;
    const horizontal=(box.left-bounds.left-padding)/(bounds.width-box.width-padding*2);
    const vertical=(box.top-bounds.top-padding)/(bounds.height-box.height-padding*2);
    expect(Math.abs(horizontal-.2)<.015&&Math.abs(vertical-.2)<.015,'FWPosition differs '+[horizontal,vertical]);
    const initial={time:video.currentTime,volume:video.volume,rate:video.playbackRate,controls:video.controls,
      floating:!!panel,pixel:pixel(video),window:[surface.clientWidth,surface.clientHeight],position:[horizontal,vertical]};
    expect(initial.pixel[1]>135&&initial.pixel[0]<95,'Wrong initial frame at movie start: '+initial.pixel);
    const describe=operation=>caseId+' '+operation+': '+JSON.stringify({time:video.currentTime,paused:video.paused,
      seeking:video.seeking,readyState:video.readyState});
    // Let the player finish its own end-clamping seek before testing a second seek.
    await wait(()=>video.paused&&!video.seeking&&video.readyState>=2&&Math.abs(video.currentTime-1.8)<.045,
      ()=>describe('waiting for the segment to stop'));
    const stop=video.currentTime;
    const final=pixel(video);
    expect(final[1]>135&&final[0]<95,'Wrong final frame at movie duration: '+final);
    video.currentTime=2.6;
    await wait(()=>!video.seeking&&video.readyState>=2&&Math.abs(video.currentTime-1.8)<.045,
      ()=>describe('waiting for seek to clamp back to the segment end'));
    observations.push({caseId,initial,stop,final,loads,controls:controls.length,duration:video.duration,width:video.videoWidth,height:video.videoHeight});
    dialog.close();
    await wait(()=>!dialog.isConnected);
  }
  return observations;
};`;
const routes={
  '/':['text/html','<!doctype html><script type="module" src="/test.js"></script>'],
  '/catalog.js':['text/javascript',renderer.outputFiles[0].text],
  '/test.js':['text/javascript',browser],
  '/cases':['application/json',JSON.stringify(cases)],
};
const server=createServer((request,response)=>{
  const item=routes[request.url];
  if(!item) {response.writeHead(404).end();return;}
  response.writeHead(200,{'Content-Type':item[0]}).end(item[1]);
});
await new Promise(done=>server.listen(0,'127.0.0.1',done));
try {
  const child=join(output,'movie-electron.cjs');
  writeFileSync(child,`const {app,BrowserWindow}=require('electron');
app.setPath('userData',${JSON.stringify(join(output,'movie-profile'))});
app.whenReady().then(async()=>{
  const window=new BrowserWindow({show:false,width:1100,height:780,webPreferences:{autoplayPolicy:'no-user-gesture-required',backgroundThrottling:false}});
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
  for(const row of observed) {
    assert.equal(row.duration,3);assert.equal(row.width,160);assert.equal(row.height,88);
    assert.equal(row.initial.floating,true);
    assert.equal(row.initial.controls,false);
    assert.equal(row.initial.volume,.4);
    assert.equal(row.initial.rate,1.25);
    assert.ok(Math.abs(row.initial.time-1.2)<.15);
    assert.ok(Math.abs(row.stop-1.8)<.045);
    assert.equal(row.controls,1);
  }
  const lock=join(tree,'tree-lock.json');
  const summary={treeLock:existsSync(lock)?hash(readFileSync(lock)):undefined,fixtures:results.length,verified:results.length};
  writeFileSync(join(output,'roundtrip.json'),JSON.stringify({summary,results,ffprobe,observed},null,2)+'\n');
  console.log('Embedded Movie poster, playback segment, floating window, disabled activation and native reopen verified.');
} finally { server.close(); }
