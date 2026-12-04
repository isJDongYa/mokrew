import assert from 'node:assert/strict';
import {execFile,execFileSync,spawn} from 'node:child_process';
import {createHash} from 'node:crypto';
import {existsSync,mkdirSync,readFileSync,writeFileSync} from 'node:fs';
import {createServer} from 'node:http';
import {createRequire} from 'node:module';
import {join,resolve} from 'node:path';
import {pathToFileURL} from 'node:url';
import {promisify} from 'node:util';

const require=createRequire(resolve('package.json'));
const {createCanvas,DOMMatrix,Image,loadImage}=require('@napi-rs/canvas');
const {build}=require('esbuild');
const [inputArg,outputArg]=process.argv.slice(2);
const tree=resolve(process.env.MOKREW_DOCUMENT_TREE??'dist/tree');
const input=resolve(inputArg??'../../test_echo_code/test1/__echoink_document_fixtures__/pdf/arlington-sound-markup');
const output=resolve(outputArg??'dist/test-results/pdf-arlington-sound-markup');
const packages=join(tree,'node_modules/@mokrew');
const pdf=join(packages,'growth.document.pdf/dist');
const runtime=join(pdf,'engine/pdfRuntime');
const load=(root,file)=>import(pathToFileURL(join(root,file)).href);
const {create}=await load(pdf,'format.js');
const {parsePdfDocumentModel}=await load(runtime,'document/pdfDocumentModel.js');
const {effectivePdfVersion}=await load(runtime,'document/pdfDocumentHeader.js');
const {decodePdfEmbeddedStreamData}=await load(runtime,'filters/pdfEmbeddedStreamData.js');
const {createPdfIncrementalUpdate}=await load(runtime,'document/pdfIncrementalUpdate.js');
const driver=create({context:async()=>({createCanvas,DOMMatrix,Image})},{existsSync,readFileSync},{spawn});
const qpdf=join(packages,'sand.process/qpdf/bin/qpdf');
const manifest=JSON.parse(readFileSync(join(input,'sound-markup-source.json'),'utf8'));
const {refs,rate,duration,pitches,background,ink,stripe,rect,move}=manifest;
const source=join(input,manifest.filename);
const bytes=readFileSync(source);
const reopened=join(output,'valve-sound-native-reopened.pdf');
const hash=bytes=>createHash('sha256').update(bytes).digest('hex');
const key=ref=>ref.objectNumber+':'+ref.generationNumber;
const annotationId='annot:'+key(refs.sound);
const original=parsePdfDocumentModel(bytes);
const signal=new AbortController().signal;
const open=(id,data)=>driver.open({id,name:manifest.filename,bytes:data,history:[],cursor:0,cleanCursor:0});
const shell=(program,args,input)=>execFileSync(program,args,{input,stdio:['pipe','pipe','pipe'],timeout:25000,maxBuffer:8*1024*1024});
const checks=path=>shell(qpdf,['--check',path]);
const multiply=fg=>fg.map((value,index)=>Math.round(value*background[index]/255));
const expectedAudio=shell('ffmpeg',['-v','error','-f','s16be','-ar',String(rate),'-ac','1','-i','pipe:0','-f','s16le','pipe:1'],
  decodePdfEmbeddedStreamData(original.objects,original.resolve(refs.audio)));
mkdirSync(output,{recursive:true});
assert.equal(hash(bytes),manifest.sha256);
assert.equal(effectivePdfVersion(original),manifest.version);
checks(source);
assert.equal(hash(decodePdfEmbeddedStreamData(original.objects,original.resolve(refs.audio))),manifest.pcmSha256);
assert.equal(hash(original.resolve(refs.artwork).data),manifest.modelSha256);

function patch(data,ref,edit) {
  const document=parsePdfDocumentModel(data);
  const value=document.resolve(ref);
  return createPdfIncrementalUpdate(document,{objects:[{ref,value:{...value,entries:edit({...value.entries})}}]});
}
async function pixels(png,x,y,expected) {
  const image=await loadImage(png);
  const canvas=createCanvas(image.width,image.height);
  const context=canvas.getContext('2d');
  context.drawImage(image,0,0);
  const sx=image.width/manifest.size[0], sy=image.height/manifest.size[1];
  const actual=[...context.getImageData(Math.round(x*sx),Math.round(image.height-y*sy),1,1).data];
  assert.ok([...expected,255].every((value,index)=>Math.abs(value-actual[index])<=4),JSON.stringify({x,y,expected,actual}));
  return actual;
}
const render=async id=>Buffer.from((await driver.render(id,1,signal)).bytes);
const renderPatched=async (id,data)=>{
  await open(id,data);
  return render(id);
};
async function project(id,{moved=false,intentPresent=true,visible=true}={}) {
  const snapshot=await driver.project(id,{page:1});
  const annotation=snapshot.annotationIndex.find(item=>item.id===annotationId);
  assert.equal(annotation.subtype,'Sound');
  assert.equal(annotation.language,'en-GB');
  assert.equal(annotation.contents,'Two reference tones for the valve close-up.');
  assert.equal(annotation.intent,intentPresent?'Sound':undefined);
  assert.deepEqual(annotation.rect,rect.map((value,index)=>value+(moved?move[index%2]:0)));
  assert.deepEqual(annotation.modelMarkup,{
    annotationRef:key(refs.modelAnnot),viewRef:key(refs.closeup),viewName:'Valve close-up',visibleInInitialView:visible,
  });
  const file=snapshot.attachments.find(row=>row.filename===manifest.transcript.name);
  assert.ok(file,'Sound-associated transcript must be listed');
  assert.ok(file.associations.some(association=>association.ownerRef===key(refs.sound)
    && association.ownerSubtype==='Sound'));
  assert.equal(file.association,'Supplement');
  const attached=await driver.asset(id,file.resourceId);
  assert.equal(attached.mimeType,'text/plain');
  assert.equal(hash(attached.bytes),manifest.transcript.sha256);
  assert.equal(new TextDecoder().decode(attached.bytes),manifest.transcript.text);
  const {resourceId}=annotation.specialized.stream.playback;
  const resource=await driver.asset(id,resourceId);
  assert.equal(resource.mimeType,'audio/wav');
  const wave=Buffer.from(resource.bytes);
  const decoded=shell('ffmpeg',['-v','error','-f','wav','-i','pipe:0','-f','s16le','pipe:1'],wave);
  assert.deepEqual(decoded,expectedAudio);
  const metadata=JSON.parse(shell('ffprobe',['-v','error','-f','wav','-show_entries','stream=sample_rate,channels,codec_name',
    '-of','json','pipe:0'],wave)).streams[0];
  assert.deepEqual(metadata,{codec_name:'pcm_s16le',sample_rate:String(rate),channels:1});
  return {annotation,resourceId,base64:wave.toString('base64'),pcmSha256:hash(decoded),transcriptSha256:hash(attached.bytes)};
}

await open('original',bytes);
const before=await project('original');
const originalPng=await render('original');
const point=[rect[0]+50,rect[1]+5], stripePoint=[rect[0]+101,rect[1]+5];
const blend=await pixels(originalPng,...point,multiply(ink));
await pixels(originalPng,...stripePoint,multiply(stripe));

const noCa=patch(bytes,refs.sound,entries=>{delete entries.ca;return entries;});
assert.deepEqual(await renderPatched('no-ca',noCa),originalPng);
const noIntent=patch(bytes,refs.sound,entries=>{delete entries.IT;return entries;});
assert.deepEqual(await renderPatched('no-intent',noIntent),originalPng);
const generic=await project('no-intent',{intentPresent:false});
assert.equal(generic.pcmSha256,before.pcmSha256);

const normal=patch(bytes,refs.sound,entries=>({...entries,BM:{kind:'name',value:'Normal'}}));
const normalColour=await pixels(await renderPatched('normal',normal),...point,ink);
const otherView=data=>patch(data,refs.modelAnnot,entries=>({...entries,'3DV':refs.overview}));
const hidden=await renderPatched('housing-view',otherView(bytes));
await project('housing-view',{visible:false});
const hiddenColour=await pixels(hidden,...point,background);
const visibleColour=await pixels(originalPng,242,117,[61,84,115]);
assert.deepEqual(await pixels(hidden,242,117,[61,84,115]),visibleColour);
const sameNameDifferentObject=patch(bytes,refs.overview,()=>original.resolve(refs.closeup).entries);
const shadow=await renderPatched('cloned-view',otherView(sameNameDifferentObject));
await project('cloned-view',{visible:false});
await pixels(shadow,...point,background);

driver.apply('original',{kind:'pdf.moveAnnotation',pageNumber:1,annotationId,x:rect[0]+move[0],y:rect[1]+move[1]});
assert.equal(driver.undo('original'),true);
assert.equal(driver.redo('original'),true);
await project('original',{moved:true});
const saved=Buffer.from(await driver.serialize('original',false));
assert.deepEqual(saved.subarray(0,bytes.length),bytes);
writeFileSync(reopened,saved);
checks(reopened);
const after=parsePdfDocumentModel(saved);
assert.equal(effectivePdfVersion(after),manifest.version);
assert.equal(after.getPages().length,2);
for (const [label,ref] of Object.entries(refs)) {
  const oldEntry=original.resolve(ref), newEntry=after.resolve(ref);
  if (label==='sound') assert.deepEqual(newEntry.entries,{...oldEntry.entries,Rect:rect.map((value,index)=>value+move[index%2])});
  else assert.deepEqual(newEntry,oldEntry);
}
await open('reopened',saved);
const roundtrip=await project('reopened',{moved:true});
const reopenedPng=await render('reopened');
const movedPoint=point.map((value,index)=>value+move[index]);
await pixels(reopenedPng,...movedPoint,multiply(ink));
await pixels(reopenedPng,...point,background);
const reopenedOther=await renderPatched('reopened-housing-view',otherView(saved));
await project('reopened-housing-view',{moved:true,visible:false});
await pixels(reopenedOther,...movedPoint,background);

const independent=path=>shell('pdftoppm',['-r','72','-f','2','-l','2','-singlefile','-png',path]);
const refPng=independent(source);
assert.deepEqual(independent(reopened),refPng);
const referenceColour=await pixels(refPng,...point,multiply(ink));
await pixels(refPng,...stripePoint,multiply(stripe));
for (const [label,png] of Object.entries({original:originalPng,reopened:reopenedPng,hidden,independent:refPng})) {
  writeFileSync(join(output,label+'.png'),png);
}

async function bundle(file) {
  const compiled=await build({entryPoints:[join(packages,'growth.web/dist/ui',file)],
    bundle:true,platform:'browser',format:'esm',write:false,nodePaths:[join(tree,'node_modules')]});
  return compiled.outputFiles[0].text;
}
const [catalogModule,reviewModule]=await Promise.all([bundle('office-pdf-catalog.js'),bundle('pdf-review-panel.js')]);
const browser=String.raw`
import {showPdfSpecialAnnotations} from '/catalog.js';
import {mountPdfReview} from '/review.js';
const {rows,pitches,duration}=await fetch('/cases').then(response=>response.json());
const check=(ok,message)=>{if(!ok)throw new Error(message);};
const wait=async (fn,message)=>{
  for(let n=0;n<280;n++){
    if(fn())return;
    await new Promise(resolve=>setTimeout(resolve,25));
  }
  throw new Error(message);
};
window.run=async()=>{
  const result=[];
  for(const [revision,{annotation,resourceId,base64}] of Object.entries(rows)) {
    const review=document.createElement('div');
    document.body.append(review);
    mountPdfReview({language:'en-US'},review,[annotation],annotation.id,'',()=>{},()=>{},async()=>{},new Set(),()=>{});
    const reviewRow=review.querySelector('[data-pdf-review-annotation]');
    const description=reviewRow.querySelector('.pdf-review-description');
    const details=reviewRow.querySelector('.muted');
    check(reviewRow.lang==='en-GB'&&description.matches(':lang(en-GB)')&&details.matches(':lang(en-US)'),
      'Review text does not expose the annotation language separately from UI metadata');
    check(description.textContent===annotation.contents&&reviewRow.getAttribute('aria-label')===annotation.contents,
      'Review is not presenting the original note text');
    const reviewLanguage=reviewRow.lang;
    review.remove();
    let loads=0;
    showPdfSpecialAnnotations({language:'en-GB'},[annotation],async requested=>{
      check(requested===resourceId,'Wrong Sound resource requested');loads++;
      return {mime:'audio/wav',base64};
    });
    const dialog=document.querySelector('dialog[open]');
    check(loads===0&&!dialog.querySelector('audio'),'Sound loaded before user action');
    dialog.querySelector('[data-pdf-special-annotation="Sound"] [data-pdf-media-name]').click();
    await wait(()=>dialog.querySelector('audio')?.readyState>=2,'Sound failed to load');
    const audio=dialog.querySelector('audio');
    check(audio.controls&&Math.abs(audio.duration-duration)<.02,'Unexpected Sound duration or controls');
    const context=new AudioContext();
    const analyser=context.createAnalyser();
    analyser.fftSize=4096;
    analyser.smoothingTimeConstant=0;
    context.createMediaElementSource(audio).connect(analyser).connect(context.destination);
    await context.resume();
    await audio.play();
    const frequencies=[];
    for(const [index,expected] of pitches.entries()) {
      await wait(()=>audio.currentTime>index+.3,'Sound playback did not advance to tone '+index);
      const values=new Float32Array(analyser.frequencyBinCount);
      analyser.getFloatFrequencyData(values);
      let peakIndex=0;
      for(let i=1;i<values.length;i++)if(values[i]>values[peakIndex])peakIndex=i;
      const peak=Math.round(peakIndex*context.sampleRate/analyser.fftSize);
      check(Math.abs(peak-expected)<16,'Wrong played tone '+peak+' at '+audio.currentTime);
      frequencies.push(peak);
    }
    check(!audio.paused&&loads===1,'Sound unexpectedly paused or loaded twice');
    audio.pause();
    await context.close();
    dialog.close();
    await wait(()=>!dialog.isConnected,'Sound inspector failed to close');
    result.push({revision,loads,frequencies,reviewLanguage});
  }
  return result;
};`;
const assets={
  '/':['text/html','<!doctype html><script type="module" src="/test.js"></script>'],
  '/catalog.js':['text/javascript',catalogModule],
  '/review.js':['text/javascript',reviewModule],
  '/test.js':['text/javascript',browser],
  '/cases':['application/json',JSON.stringify({rows:{original:before,reopened:roundtrip},pitches,duration})],
};
const server=createServer((request,response)=>{
  const asset=assets[request.url];
  if (!asset) {response.writeHead(404).end();return;}
  response.writeHead(200,{'Content-Type':asset[0]}).end(asset[1]);
});
await new Promise(done=>server.listen(0,'127.0.0.1',done));
try {
  const main=join(output,'sound-proof.cjs');
  writeFileSync(main,`const {app,BrowserWindow}=require('electron');
app.setPath('userData',${JSON.stringify(join(output,'sound-markup-profile'))});
app.whenReady().then(async()=>{
  const window=new BrowserWindow({show:false,width:960,height:640,webPreferences:{autoplayPolicy:'no-user-gesture-required',backgroundThrottling:false}});
  try {
    await window.loadURL('http://127.0.0.1:${server.address().port}/');
    const result=await window.webContents.executeJavaScript('(async()=>{try{for(let i=0;!window.run&&i<200;i++)await new Promise(r=>setTimeout(r,25));return {rows:await window.run()};}catch(error){return {error:error.stack};}})()',true);
    if(result.error)throw new Error(result.error);
    console.log(JSON.stringify(result.rows));app.exit(0);
  } catch(error){console.error(error);app.exit(1);}
});`);
  const electron=process.env.MOKREW_ELECTRON??resolve('node_modules/electron/dist/Electron.app/Contents/MacOS/Electron');
  const {stdout}=await promisify(execFile)(electron,[main,'--headless','--disable-gpu'],{timeout:55000});
  const observed=JSON.parse(stdout.trim());
  assert.equal(observed.length,2);
  assert.deepEqual(observed[0].frequencies,observed[1].frequencies);
  const lock=join(tree,'tree-lock.json');
  writeFileSync(join(output,'roundtrip.json'),JSON.stringify({
    summary:{treeLock:existsSync(lock)?hash(readFileSync(lock)):undefined,fixtures:1,verified:1},
    results:[{status:'verified',source,sourceSha256:hash(bytes),reopened,reopenedSha256:hash(saved),pages:2,
      version:manifest.version,operation:'native-sound-annotation-move-and-recording-view-preservation',
      renderers:['mokrew canvas','Poppler independent compositing reference','FFmpeg PCM','Chromium Web Audio']}],
    keys:{
      AF:{status:'verified',association:'Supplement',transcriptSha256:before.transcriptSha256},
      ca:{status:'verified',mode:'Authored AP precedence. Removing annotation ca produces identical pixels.'},
      BM:{status:'verified',mode:'Multiply',blend,normalColour,referenceColour},
      Lang:{status:'verified',annotation:'en-GB',catalog:'en-US',browserReviewLanguage:observed.map(row=>row.reviewLanguage)},
      IT:{status:'verified',mode:'Explicit subtype intent equals generic note with IT absent.',value:'Sound'},
      ExData:{status:'verified',subtype:'Markup3D',view:'Valve close-up',hiddenColour,clonedViewHidden:true},
    },
    observed,pcmSha256:before.pcmSha256,
  },null,2)+'\n');
  console.log('Sound markup: six scoped entries, real PCM playback, original and reopened view gating and native annotation movement verified.');
} finally {server.close();}
