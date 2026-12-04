import assert from 'node:assert/strict';
import {execFile,spawnSync} from 'node:child_process';
import {createHash} from 'node:crypto';
import {existsSync,mkdirSync,readFileSync,writeFileSync} from 'node:fs';
import {join,resolve} from 'node:path';
import {pathToFileURL} from 'node:url';
import {promisify} from 'node:util';
import {createCanvas,DOMMatrix,Image,loadImage} from '@napi-rs/canvas';
import {build} from 'esbuild';

const input=resolve(process.argv[2]??'../../test_echo_code/test1/__echoink_document_fixtures__/pdf/arlington-v002-media');
const output=resolve(process.argv[3]??'dist/test-results/pdf-v002-media/navigation');
const tree=resolve(process.env.MOKREW_DOCUMENT_TREE??'dist/tree');
const packages=join(tree,'node_modules/@mokrew');
const pdf=join(packages,'growth.document.pdf/dist');
const load=(root,file)=>import(pathToFileURL(join(root,file)).href);
const {create}=await load(pdf,'format.js');
const {parsePdfDocumentModel}=await load(pdf,'engine/pdfRuntime/document/pdfDocumentModel.js');
const {decodePdfTextString}=await load(pdf,'engine/pdfRuntime/syntax/pdfTextString.js');
const {resolvePdfEmbeddedNavigation}=await load(pdf,'engine/pdfRuntime/document/pdfEmbeddedNavigation.js');
const {readPdfInitialModelSource}=await load(pdf,'engine/pdfRuntime/document/pdfSpecialAnnotationStructure.js');
const {renderPdfPageToCanvas}=await load(join(packages,'document/dist/canvas'),'pdfCanvasDevice.js');
const qpdf=process.env.MOKREW_QPDF??join(tree,'node_modules/@mokrew/sand.process/qpdf/bin/qpdf');
const manifest=JSON.parse(readFileSync(join(input,'navigation-media-source.json'),'utf8'));
const {refs}=manifest;
const source=join(input,manifest.filename), original=readFileSync(source);
const reopened=join(output,manifest.filename.replace('.pdf','-native-reopened.pdf'));
const hash=bytes=>createHash('sha256').update(bytes).digest('hex');
const ref=object=>`${object.objectNumber}:${object.generationNumber}`;
const id=object=>'annot:'+ref(object);
const format=create({context:async()=>({createCanvas,DOMMatrix,Image})},{existsSync,readFileSync},{});
const browserRuntime={window:{Image,DOMMatrix,DOMException},document:{createElement:()=>createCanvas(1,1)}};
const paint={background:[245,247,252],screen:[166,217,204],link:[153,204,217],watermark:[219,179,110],terminal:[33,158,97]};
const actions={Script:'JavaScript','3D view':'GoTo3DView','Document part':'GoToDp','Import form data':'ImportData',
  'Launch document':'Launch','Movie by title':'Movie','Sound preferences':'Sound','Submit form data':'SubmitForm',
  'Article thread':'Thread','Media command':'RichMediaExecute','Website reference':'URI'};
const moves=[
  {kind:'pdf.moveAnnotation',pageNumber:1,annotationId:id(refs.screenRefs.selector),x:46,y:201},
  {kind:'pdf.moveAnnotation',pageNumber:3,annotationId:id(refs.goEmbedded),x:148,y:106},
  {kind:'pdf.moveAnnotation',pageNumber:2,annotationId:id(refs.rich),x:162,y:28},
  {kind:'pdf.setFormFieldValue',fieldName:'InspectionStatus',value:'Verified'},
];
const open=(name,bytes)=>format.open({id:name,name:manifest.filename,bytes,history:[],cursor:0,cleanCursor:0});

function command(executable,args,options={}) {
  const result=spawnSync(executable,args,{maxBuffer:16*1024*1024,timeout:20000,...options});
  if (result.error) throw result.error;
  assert.equal(result.status,0,`${executable}: ${result.stderr.toString()}`);
  return result;
}

async function pixel(png,x,y,color) {
  const image=await loadImage(png), canvas=createCanvas(image.width,image.height);
  const context=canvas.getContext('2d');
  context.drawImage(image,0,0);
  const actual=[...context.getImageData(Math.floor(x*image.width/560),Math.floor((388-y)*image.height/388),1,1).data];
  assert.ok([...color,255].every((v,i)=>Math.abs(actual[i]-v)<=3),JSON.stringify({x,y,actual,wanted:color}));
  return actual;
}

async function raster(phase,page,print=false) {
  const snapshot=await format.project(phase,{page,print});
  const canvas=createCanvas(1,1);
  await renderPdfPageToCanvas({canvas,page:snapshot.pages[0],renderResources:snapshot.renderResources,browserRuntime,scale:1});
  return canvas.toBuffer('image/png');
}

async function inspect(phase,bytes,isMoved) {
  const model=parsePdfDocumentModel(bytes), page=await format.project(phase,{page:1});
  assert.equal(model.header.version,manifest.version);
  assert.equal(model.getPages().length,manifest.pages);
  assert.deepEqual(page.conformance.diagnostics,[]);
  const [thread]=page.catalogResources.articleThreads;
  assert.deepEqual([thread.closed,thread.title,thread.metadata.author],[true,'Inspection article','Harbour laboratory']);
  assert.deepEqual(thread.beads.map(({pageNumber,readingOrder})=>[pageNumber,readingOrder]),[[3,1],[4,1]]);
  assert.deepEqual(page.documentParts.issues,[]);
  assert.equal(page.documentParts.nodes.find(node=>node.ref===ref(refs.part2)).pageStart,3);
  const named=new Map(page.nameTrees.map(tree=>[tree.name,tree.entries]));
  assert.deepEqual(named.get('Pages').map(({key})=>key),['inspection-origin']);
  assert.deepEqual(named.get('Templates').map(({key})=>key),['inspection-template']);
  assert.deepEqual(named.get('Renditions').map(({key})=>decodePdfTextString(key)),['Inspection replay']);
  assert.equal(model.resolve(refs.namedTemplate).entries.Type.value,'Template');
  assert.ok(!model.getPages().some(entry=>ref(entry.pageRef)===ref(refs.namedTemplate)));
  assert.equal(page.formFields[0].value,isMoved?'Verified':'Pending');
  assert.equal(model.resolve(refs.widget).entries.V,page.formFields[0].value);
  assert.ok(model.resolve(model.resolve(refs.widget).entries.AP.entries.N).data.length>0);
  const annotations=Object.fromEntries(Object.entries({...refs.screenRefs,rich:refs.rich,sound:refs.soundAnnot,movie:refs.movie,model:refs.modelAnnot})
    .map(([name,pointer])=>[name,page.annotationIndex.find(annotation=>annotation.id===id(pointer))]));
  assert.deepEqual(annotations.selector.rect,isMoved?[46,201,276,240]:[32,248,262,287]);
  assert.deepEqual(annotations.rich.rect,isMoved?[162,28,330,64]:[158,42,326,78]);
  const [{rendition:selector}]=annotations.selector.specialized.renditions;
  const [base,player,live,chosen]=selector.options;
  assert.equal(base.externalBaseRequired,true);
  assert.deepEqual(player.playerLists[0].required[0].lower,[7,6]);
  assert.equal(live.asset.embedded,false);
  assert.equal(live.asset.playback,undefined);
  assert.equal(model.resolve(refs.liveSpec).entries.V,true);
  assert.equal(model.resolve(refs.liveSpec).entries.FS.value,'URL');
  assert.deepEqual(chosen.controls,{automatic:true,repeat:2.5,fit:2,duration:{mode:'T',seconds:.62}});
  assert.equal(annotations.paused.specialized.renditions[0].rendition.controls.automatic,false);
  assert.equal(annotations.rich.specialized.controls.scriptDeclarations,0);
  assert.deepEqual(annotations.movie.specialized.timing,{start:.8,duration:.9});
  const registry=await format.project(phase,{view:'actions'});
  assert.equal(registry.limited,false);
  const byLabel={};
  for(const [label,type] of Object.entries(actions)) {
    const {trigger,action,continuations}=registry.actions.find(row=>row.trigger.owner===ref(refs.actionRefs[label]));
    assert.deepEqual([trigger.scope,trigger.page,trigger.event,action.type],['annotation',2,'activate',type]);
    assert.deepEqual(continuations,[{event:'after-action',after:action.id,action:ref(refs.follow),order:1}]);
    assert.equal(action.linkedActions[0].action.destination.pageNumber,3);
    byLabel[label]=action;
  }
  assert.equal(byLabel.Script.script,'void 0;');
  assert.equal(byLabel['Document part'].partRef,ref(refs.part2));
  assert.deepEqual(byLabel['Article thread'].thread,{ref:ref(refs.thread)});
  assert.deepEqual(byLabel['Article thread'].bead,{ref:ref(refs.bead2)});
  assert.deepEqual(byLabel['Media command'].command.argument,['review',2,true]);
  assert.deepEqual(byLabel['Submit form data'].fieldRefs,[ref(refs.widget)]);
  assert.equal(byLabel['Submit form data'].file.fileSystem,'URL');
  assert.equal(byLabel['3D view'].view.name,'parallel');
  assert.equal(byLabel['Movie by title'].annotationTitle,annotations.movie.title);
  assert.equal(byLabel['Sound preferences'].sound.ref,ref(refs.sound));
  assert.equal(byLabel['Sound preferences'].volume,.65);
  assert.equal(byLabel['Sound preferences'].repeat,true);
  const navigation=(await format.project(phase,{page:3})).pages[0].annotations;
  const local=navigation.find(annotation=>annotation.id===id(refs.goLocal));
  assert.equal(local.action.destination.pageNumber,2);
  assert.equal(local.priorAction.uri,'https://example.invalid/old-inspection');
  assert.equal(navigation.find(annotation=>annotation.id===id(refs.goEmbedded)).rect[0],isMoved?148:72);
  assert.equal(page.openAction,undefined);
  assert.equal(page.additionalActions,undefined);

  const terminal=resolvePdfEmbeddedNavigation(model,3,id(refs.goEmbedded));
  assert.equal(hash(terminal.model.originalBytes),manifest.targetSha256);
  const branchData=page.attachments.find(file=>file.filename==='branch.pdf');
  const branch=parsePdfDocumentModel(Buffer.from((await format.asset(phase,branchData.resourceId)).bytes));
  assert.deepEqual(model.resolve(refs.branchSpec).entries.ID,branch.trailer.entries.ID);
  const tailSpec=branch.resolve(branch.resolve(branch.catalog.entries.Names).entries.EmbeddedFiles).entries.Names[1];
  assert.deepEqual(branch.resolve(tailSpec).entries.ID,terminal.model.trailer.entries.ID);
  const preview=await format.project(phase,{view:'embedded-link',page:3,annotationId:id(refs.goEmbedded)});
  assert.deepEqual([preview.name,preview.page,preview.total],['terminal.pdf',2,2]);
  const terminalPng=Buffer.from(preview.image,'base64');
  await pixel(terminalPng,110,162,paint.terminal);
  writeFileSync(join(output,phase+'-embedded-target.png'),terminalPng);
  const modelAsset=annotations.model.specialized.asset.ref;
  assert.equal(hash(readPdfInitialModelSource(model,id(refs.modelAnnot),modelAsset).bytes),manifest.geometrySha256);
  const modelPreview=await format.project(phase,{view:'model-preview',annotationId:id(refs.modelAnnot),assetRef:modelAsset});
  assert.deepEqual([modelPreview.format,modelPreview.name,modelPreview.projection,modelPreview.renderedPrimitives],['U3D','Parallel inspection','O',1]);
  const modelPng=Buffer.from(modelPreview.image,'base64');
  writeFileSync(join(output,phase+'-3d-view.png'),modelPng);

  const media={};
  for(const item of [chosen.asset,annotations.rich.specialized.assets[0],annotations.movie.specialized.asset,annotations.sound.specialized.stream]) {
    const {resourceId}=item.playback;
    const {bytes,mimeType}=await format.asset(phase,resourceId);
    media[resourceId]={mime:mimeType,base64:Buffer.from(bytes).toString('base64')};
    if(mimeType==='video/mp4') assert.equal(hash(bytes),manifest.clipSha256);
    else {
      assert.equal(mimeType,'audio/wav');
      const pcm=command('ffmpeg',['-v','error','-i','pipe:0','-f','s16le','pipe:1'],{input:bytes}).stdout;
      assert.equal(pcm.length,32000);
      assert.equal(pcm.readInt16LE(18),Math.round(13000*Math.sin(9*2*Math.PI*440/16000)));
      writeFileSync(join(output,phase+'-sound.wav'),bytes);
    }
  }
  const fdf=page.attachments.find(file=>file.filename==='inspection-review.fdf');
  assert.equal(hash((await format.asset(phase,fdf.resourceId)).bytes),manifest.reviewDataSha256);
  return {annotations,media,registry:byLabel,terminal:hash(terminalPng),model:hash(modelPng)};
}

async function renderPages(phase,file,isMoved) {
  const pages=[];
  for(let page=1;page<=manifest.pages;page++) {
    const png=await raster(phase,page);
    const reference=command('pdftoppm',['-r','72','-f',String(page),'-l',String(page),'-singlefile','-png',file]);
    await pixel(png,546,17,paint.background);
    await pixel(reference.stdout,546,17,paint.background);
    if(page===1) {
      await pixel(png,76,213,isMoved?paint.screen:paint.background);
      await pixel(png,76,255,isMoved?paint.background:paint.screen);
      await pixel(reference.stdout,76,213,isMoved?paint.screen:paint.background);
    }
    if(page===3) await pixel(png,169,112,isMoved?paint.link:paint.background);
    if(page===4) {
      const print=await raster(phase,page,true);
      await pixel(png,353,85,paint.background);
      await pixel(print,353,85,paint.watermark);
      writeFileSync(join(output,phase+'-4-print.png'),print);
    }
    writeFileSync(join(output,phase+'-'+page+'-echo.png'),png);
    writeFileSync(join(output,phase+'-'+page+'-poppler.png'),reference.stdout);
    pages.push({page,echo:hash(png),poppler:hash(reference.stdout),diagnostics:reference.stderr.toString().trim().split('\n').filter(Boolean)});
  }
  return pages;
}

const exercisePlayback=String.raw`async function exercisePlayback(cases) {
  const app={language:'en-US'};
  const rows=[];
  const verify=(condition,message)=>{if(!condition) throw new Error(message);};
  async function wait(test,description) {
    for(let attempt=0;attempt<260;attempt++) {
      if(test()) return;
      await new Promise(resolve=>setTimeout(resolve,15));
    }
    throw new Error(description);
  }
  function sample(video) {
    const canvas=document.createElement('canvas');
    canvas.width=video.videoWidth; canvas.height=video.videoHeight;
    const context=canvas.getContext('2d');
    context.drawImage(video,0,0);
    return [...context.getImageData(50,20,1,1).data];
  }
  for(const [phase,state] of Object.entries(cases)) {
    for(const kind of ['selector','paused','rich','movie','sound']) {
      const requests=[];
      EchoMediaInspector.showPdfSpecialAnnotations(app,[state.annotations[kind]],async id=>{
        requests.push(id);
        verify(state.media[id],phase+' '+kind+': unexpected resource '+id);
        return state.media[id];
      });
      const dialog=document.querySelector('dialog[open]');
      const buttons=dialog.querySelectorAll('[data-pdf-media-name]');
      verify(buttons.length===1&&requests.length===0,phase+' '+kind+': unexpected fallback or early resource read');
      buttons[0].click();
      const read=()=>dialog.querySelector(kind==='sound'?'audio':'video');
      await wait(()=>read()?.readyState>=2,phase+' '+kind+': media failed to decode');
      const media=read();
      verify(requests.length===1,phase+' '+kind+': repeated resource access');
      if(kind==='selector'||kind==='paused') {
        const surface=dialog.querySelector('[data-pdf-media-surface]');
        verify(surface?.style.width==='230px'&&surface.style.height==='142px',phase+' '+kind+': wrong floating size');
        verify(dialog.querySelector('[data-pdf-media-window]').textContent.includes('Inspection playback'),phase+' '+kind+': missing title');
      }
      let observed;
      if(kind==='selector') {
        verify(media.style.objectFit==='fill',phase+': selected an ineligible profile');
        await wait(()=>media.currentTime>.10&&!media.paused,phase+': automatic profile did not start');
        const color=sample(media);
        verify(color[0]>190&&color[1]<120,phase+': wrong first video frame');
        let maximum=media.currentTime, previous=maximum, repeats=0;
        await wait(()=>{
          const current=media.currentTime;
          if(current<previous-.25) repeats++;
          maximum=Math.max(current,maximum); previous=current;
          return repeats===2&&media.paused&&current>.26;
        },phase+': timed fractional playback did not stop after two repeats');
        verify(maximum>=.55&&maximum<=.7&&Math.abs(media.currentTime-.31)<.045,phase+': timing outside authored bounds');
        observed={automatic:true,repeats,color,fit:media.style.objectFit,fractionalEnd:.31};
      } else if(kind==='paused') {
        const initial=media.currentTime;
        await new Promise(resolve=>setTimeout(resolve,90));
        verify(media.paused&&Math.abs(media.currentTime-initial)<.01&&initial<.1,
          phase+': paused profile advanced without a play command '+JSON.stringify({initial,current:media.currentTime,paused:media.paused}));
        const color=sample(media);
        verify(color[0]>190&&color[1]<120,phase+': paused first frame not decoded');
        await media.play();
        await wait(()=>media.currentTime>.12,phase+': paused profile did not start');
        observed={automatic:false,color};
      } else if(kind==='movie') {
        await wait(()=>media.currentTime>1.34&&sample(media)[1]>150,phase+': legacy movie never reached its second frame');
        const color=sample(media);
        await wait(()=>media.paused&&media.currentTime>1.64,phase+': legacy movie failed to stop');
        verify(Math.abs(media.currentTime-1.7)<.08,phase+': movie duration was not honored');
        observed={color,authoredEnd:1.7};
      } else if(kind==='rich') {
        await media.play();
        await wait(()=>media.currentTime>1.34&&sample(media)[1]>150,phase+': rich video never reached its second frame');
        observed={color:sample(media)};
      } else {
        await media.play();
        await wait(()=>media.currentTime>.12,phase+': legacy audio did not advance');
        verify(Math.abs(media.duration-1)<.02,phase+': legacy audio duration changed');
        observed={duration:media.duration};
      }
      rows.push({phase,kind,...observed});
      dialog.close();
      await wait(()=>!dialog.isConnected,phase+' '+kind+': player did not close');
    }
  }
  return rows;
}`;

async function browserMedia() {
  const module=await build({entryPoints:[join(packages,'growth.web/dist/ui/office-pdf-catalog.js')],
    bundle:true,platform:'browser',format:'iife',globalName:'EchoMediaInspector',write:false,nodePaths:[join(tree,'node_modules')]});
  const driver=join(output,'playback.electron.cjs');
  const application=`
const {app,BrowserWindow,session}=require('electron');
app.setPath('userData',${JSON.stringify(join(output,'playback-profile'))});
app.whenReady().then(async()=>{
  const attempts=[];
  session.defaultSession.webRequest.onBeforeRequest({urls:['http://*/*','https://*/*']},(details,done)=>{
    attempts.push(details.url);
    done({cancel:true});
  });
  const window=new BrowserWindow({show:false,width:1000,height:760,webPreferences:{
    autoplayPolicy:'no-user-gesture-required',backgroundThrottling:false,nodeIntegration:false,sandbox:true,
  }});
  window.webContents.setWindowOpenHandler(()=>({action:'deny'}));
  window.webContents.on('will-navigate',event=>event.preventDefault());
  try {
    await window.loadURL('data:text/html,<!doctype html><title>Embedded PDF playback</title>');
    await window.webContents.executeJavaScript(${JSON.stringify(module.outputFiles[0].text)});
    const rows=await window.webContents.executeJavaScript(${JSON.stringify('('+exercisePlayback+')('+JSON.stringify({
      source:{annotations:before.annotations,media:before.media},reopened:{annotations:after.annotations,media:after.media},
    })+')')},true);
    console.log(JSON.stringify({rows,attempts}));
    app.exit(0);
  } catch(error) { console.error(error); app.exit(1); }
});`;
  writeFileSync(driver,application);
  const electron=process.env.MOKREW_ELECTRON??resolve('node_modules/electron/dist/Electron.app/Contents/MacOS/Electron');
  const {stdout}=await promisify(execFile)(electron,[driver,'--headless','--disable-gpu','--disable-background-networking'],{timeout:40000});
  const {rows,attempts}=JSON.parse(stdout.trim());
  assert.deepEqual(attempts,[]);
  assert.equal(rows.length,10);
  const playback=phase=>rows.filter(row=>row.phase===phase).map(({phase:_,...row})=>row);
  assert.deepEqual(playback('source'),playback('reopened'));
  return {rows,attempts};
}

mkdirSync(output,{recursive:true});
assert.equal(hash(original),manifest.sha256);
command(qpdf,['--check',source]);
let before,after,sourceRender,reopenedRender,saved;
try {
  await open('source',original);
  before=await inspect('source',original,false);
  sourceRender=await renderPages('source',source,false);
  for(const move of moves) assert.equal(format.apply('source',move).changed,true);
  assert.equal(format.undo('source'),true);
  assert.equal((await format.project('source',{page:4})).formFields[0].value,'Pending');
  assert.equal(format.redo('source'),true);
  saved=Buffer.from(await format.serialize('source',false));
  assert.deepEqual(saved.subarray(0,original.length),original);
  writeFileSync(reopened,saved);
  command(qpdf,['--check',reopened]);
  await open('reopened',saved);
  after=await inspect('reopened',saved,true);
  reopenedRender=await renderPages('reopened',reopened,true);
  for(const key of ['media','registry','terminal','model']) assert.deepEqual(after[key],before[key]);
  const next=parsePdfDocumentModel(saved), base=parsePdfDocumentModel(original);
  for(const key of ['goLocal','target','thread','threadMetadata','partRoot','namedTemplate','selector','file','sound']) {
    assert.deepEqual(next.resolve(refs[key]),base.resolve(refs[key]));
  }
  assert.deepEqual(readFileSync(source),original);
} finally {await format.release();}

const result={status:'verified',source,sourceSha256:hash(original),reopened,reopenedSha256:hash(saved),pages:manifest.pages,
  version:manifest.version,operation:'native annotation relocation and form editing',renderers:['mokrew canvas','Poppler'],
  sourceRender,reopenedRender,actions:Object.values(actions),terminalSha256:before.terminal,modelPreviewSha256:before.model};
const report=join(output,'roundtrip.json');
const treeLock=readFileSync(join(tree,'tree-lock.sha256'),'utf8').trim();
const summary={treeLock,files:1,verified:1,unverified:0};
const playback=await browserMedia();
writeFileSync(join(output,'playback.json'),JSON.stringify(playback,null,2)+'\n');
result.renderers.push('Electron embedded media');
writeFileSync(report,JSON.stringify({summary,results:[result]},null,2)+'\n');
console.log('Verified native PDF edit/save/reopen, five rendered pages, nested navigation, 3D, and local media playback.');
