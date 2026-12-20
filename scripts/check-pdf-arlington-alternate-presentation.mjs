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

const input=resolve(process.argv[2]??'../../test_echo_code/test1/__echoink_document_fixtures__/pdf/arlington-alternate-presentation');
const output=resolve(process.argv[3]??'dist/test-results/pdf-arlington-alternate-presentation/package');
const tree=resolve(process.env.MOKREW_DOCUMENT_TREE??'dist/tree');
const packages=join(tree,'node_modules/@mokrew');
const pdf=join(packages,'growth.document.pdf/dist');
const load=file=>import(pathToFileURL(join(pdf,file)).href);
const {create}=await load('format.js');
const {parsePdfDocumentModel}=await load('engine/pdfRuntime/document/pdfDocumentModel.js');
const {createPdfIncrementalUpdate}=await load('engine/pdfRuntime/document/pdfIncrementalUpdate.js');
const format=create({context:async()=>({createCanvas,DOMMatrix,Image})},{existsSync,readFileSync},{spawn:undefined});
const qpdf=process.env.MOKREW_QPDF??join(packages,'sand.process/qpdf/bin/qpdf');
const hash=bytes=>createHash('sha256').update(bytes).digest('hex');
const manifest=JSON.parse(readFileSync(join(input,'alternate-presentation-source.json'),'utf8'));
const source=join(input,manifest.filename);
const bytes=readFileSync(source);
const target=join(output,'harbor-alternate-presentation-native-reopened.pdf');
const currentTitle='Harbor alternate route reviewed';
const preview={view:'alternate-presentation-preview',presentationId:'alternate-presentation:0'};
const open=(id,raw,extra={})=>format.open({id,name:manifest.filename,bytes:raw,history:[],cursor:0,cleanCursor:0,...extra});
const project=id=>format.project(id,{page:1});
mkdirSync(output,{recursive:true});
assert.equal(hash(bytes),manifest.sha256);
await open('original',bytes);
const before=await project('original');
const previewBefore=await format.project('original',preview);
const entries=before.catalogResources.alternatePresentations;
assert.deepEqual(entries,[{id:preview.presentationId,ref:'7:0',name:manifest.displayName,startResource:manifest.resourceName,
  resourceNames:['beacon.png',manifest.resourceName],previewable:true}]);
assert.match(previewBefore.svg,/<title>Alternate route \/ 航线<\/title>/u);
format.apply('original',{kind:'pdf.setMetadata',values:{Title:currentTitle}});
assert.equal(format.undo('original'),true);
assert.equal(format.redo('original'),true);
const saved=Buffer.from(await format.serialize('original',false));
format.close('original');
assert.deepEqual(saved.subarray(0,bytes.length),bytes);
writeFileSync(target,saved);
execFileSync(qpdf,['--check',source]);
execFileSync(qpdf,['--check',target]);
const originalModel=parsePdfDocumentModel(bytes);
const reopenedModel=parsePdfDocumentModel(saved);
assert.equal(originalModel.header.version,manifest.version);
assert.equal(reopenedModel.header.version,manifest.version);
for (let number=5;number<=13;number++) assert.deepEqual(reopenedModel.objects.get(number+' 0').value,originalModel.objects.get(number+' 0').value);
await open('reopened',saved);
const after=await project('reopened');
const previewAfter=await format.project('reopened',preview);
assert.equal(after.documentInfo.Title,currentTitle);
assert.deepEqual(after.catalogResources.alternatePresentations,entries);
assert.deepEqual(previewAfter,previewBefore);
await assert.rejects(format.project('reopened',{...preview,presentationId:'alternate-presentation:987'}),/SVG/u);

const ref={kind:'ref',objectNumber:7,generationNumber:0};
const definition=originalModel.resolve(ref);
const wrongRoot=createPdfIncrementalUpdate(originalModel,{objects:[{ref,value:{...definition,entries:{
  ...definition.entries,StartResource:'missing.svg',
}}}]});
await open('invalid',wrongRoot);
const invalid=await project('invalid');
assert.equal(invalid.catalogResources.alternatePresentations[0].previewable,false);
await assert.rejects(format.project('invalid',preview),/SVG/u);
const old=Buffer.from(bytes);
old.write('1.3',5,'ascii');
await open('old',old);
assert.deepEqual((await project('old')).catalogResources.alternatePresentations,[]);
await assert.rejects(format.project('old',preview),/SVG/u);

const limitedFile=join(output,'limited-copy.pdf');
const owner='fixture-owner-pass', reader='fixture-reader-pass';
execFileSync(qpdf,['--encrypt',reader,owner,'256','--extract=n','--',source,limitedFile]);
await open('limited',readFileSync(limitedFile),{password:reader});
assert.equal((await project('limited')).pdfAccess.copy,false);
await assert.rejects(format.project('limited',preview),/权限/u);

const probes=[[10,10],[40,32],[152,97],[89,151],[240,138],[290,150],[307,174]];
const reference={};
for(const [name,file] of [['original',source],['reopened',target]]) {
  const png=execFileSync('pdftoppm',['-r','72','-singlefile','-png',file]);
  writeFileSync(join(output,name+'-fallback-poppler.png'),png);
  const image=await loadImage(png);
  const canvas=createCanvas(image.width,image.height);
  const context=canvas.getContext('2d');
  context.drawImage(image,0,0);
  reference[name]=probes.map(([x,y])=>[...context.getImageData(x,y,1,1).data]);
}
assert.deepEqual(reference.original,reference.reopened);
assert.deepEqual(reference.original,[[232,243,246,255],[24,72,104,255],[248,195,78,255],
  [63,149,172,255],[204,90,70,255],[63,149,172,255],[232,243,246,255]]);

const web=join(packages,'growth.web');
const bundle=await build({entryPoints:[join(web,'dist/ui/office-pdf-catalog.js'),join(web,'dist/ui/pdf-alternate-presentation.js')],
  nodePaths:[join(tree,'node_modules')],outdir:output,bundle:true,format:'esm',platform:'browser',write:false});
const values={original:{snapshot:before,media:previewBefore},reopened:{snapshot:after,media:previewAfter},invalid:{snapshot:invalid}};
const browser=String.raw`
import {showPdfCatalogDetails} from '/office-pdf-catalog.js';
import {staticPdfPresentationImage} from '/pdf-alternate-presentation.js';
const {cases,probes}=await fetch('/values').then(response=>response.json());
const assert=(condition,message)=>{if(!condition)throw new Error(message);};
const until=async fn=>{for(let i=0;i<200;i++){const value=fn();if(value)return value;await new Promise(r=>setTimeout(r,20));}throw new Error('Slide did not display');};
window.run=async()=>{
  const results={};
  for(const [key,{snapshot,media}] of Object.entries(cases)) {
    let requests=0;
    showPdfCatalogDetails({language:'zh-CN'},snapshot,undefined,undefined,async id=>{
      assert(id==='alternate-presentation:0','Button lost native presentation id');
      requests++;return media;
    });
    const modal=document.querySelector('.pdf-catalog-details[open]');
    const button=modal.querySelector('button[aria-label^="预览首页"]');
    assert(!modal.querySelector('.pdf-alternate-presentation img')&&requests===0,'Opening slide should require activation');
    if(media) {
      assert(modal.textContent.includes('航线.svg'),'UTF-8 resource name missing from catalog');
      button.click();
      const img=await until(()=>modal.querySelector('.pdf-alternate-presentation img'));
      assert(img.naturalWidth===320&&img.naturalHeight===196&&requests===1,'Embedded slide did not decode');
      const bitmap=document.createElement('canvas');
      bitmap.width=img.naturalWidth;bitmap.height=img.naturalHeight;
      const context=bitmap.getContext('2d'); context.drawImage(img,0,0);
      results[key]={png:bitmap.toDataURL().split(',')[1],pixels:probes.map(([x,y])=>[...context.getImageData(x,y,1,1).data])};
    } else {
      assert(!button && modal.textContent.includes('没有可预览的本地 SVG 首页'),'Missing resource was offered for launch');
    }
    modal.close();
  }
  const root='<svg xmlns="http://www.w3.org/2000/svg" width="12" height="12">';
  for(const content of ['<script>void 0</script>','<rect onload="void 0"/>','<image href="/never-requested"/>',
    '<use href="/never-requested#x"/>','<rect fill="url(/never-requested)"/>','<foreignObject/>','<style/>','<animate/>']) {
    assert(!staticPdfPresentationImage(root+content+'</svg>'),'Unsafe SVG accepted: '+content);
  }
  assert(!staticPdfPresentationImage('<?xml-stylesheet href="/never-requested"?>'+root+'</svg>'),'External stylesheet accepted');
  assert(!staticPdfPresentationImage('<!DOCTYPE svg>'+root+'</svg>'),'SVG DTD accepted');
  assert(!staticPdfPresentationImage(root+'<rect></svg>'),'Malformed SVG accepted');
  assert(staticPdfPresentationImage(root+'<defs><linearGradient id="safe"><stop stop-color="#fff"/></linearGradient></defs><rect fill="url(#safe)"/></svg>'),'Local gradient rejected');
  return results;
};`;

const routes=new Map([
  ['/', ['text/html','<!doctype html><meta charset="utf-8"><link rel="stylesheet" href="/panels.css"><script type="module" src="/test.js"></script>']],
  ['/test.js',['text/javascript',browser]],
  ['/values',['application/json',JSON.stringify({cases:values,probes})]],
  ['/panels.css',['text/css',readFileSync(join(web,'assets/panels.css'))]],
]);
for(const result of bundle.outputFiles) routes.set('/'+result.path.split('/').at(-1),['text/javascript',result.text]);
let externalRequests=0;
const server=createServer((request,response)=>{
  if(request.url.startsWith('/never-requested')) externalRequests++;
  const result=routes.get(request.url);
  if(!result) {response.writeHead(404).end();return;}
  response.writeHead(200,{'Content-Type':result[0]});
  response.end(result[1]);
});
await new Promise(done=>server.listen(0,'127.0.0.1',done));
try {
  const child=join(output,'alternate-presentation-electron.cjs');
  writeFileSync(child,`const {app,BrowserWindow}=require('electron');
app.setPath('userData',${JSON.stringify(join(output,'slideshow-profile'))});
app.whenReady().then(async()=>{
  const window=new BrowserWindow({show:false,webPreferences:{backgroundThrottling:false}});
  try {
    await window.loadURL('http://127.0.0.1:${server.address().port}/');
    const result=await window.webContents.executeJavaScript('(async()=>{try{for(let i=0;!window.run&&i<150;i++)await new Promise(r=>setTimeout(r,20));return {result:await window.run()};}catch(error){return {error:error.stack};}})()');
    if(result.error)throw new Error(result.error);
    console.log(JSON.stringify(result.result));app.exit(0);
  } catch(error){console.error(error);app.exit(1);}
});`);
  const executable=process.env.MOKREW_ELECTRON??resolve('node_modules/electron/dist/Electron.app/Contents/MacOS/Electron');
  const {stdout}=await promisify(execFile)(executable,[child,'--headless','--disable-gpu'],{timeout:20000});
  const observed=JSON.parse(stdout.trim());
  assert.equal(externalRequests,0);
  for(const key of ['original','reopened']) {
    assert.deepEqual(observed[key].pixels,reference[key]);
    writeFileSync(join(output,key+'-slide-electron.png'),Buffer.from(observed[key].png,'base64'));
  }
  assert.equal(observed.original.png,observed.reopened.png);
  const lock=join(tree,'tree-lock.json');
  writeFileSync(join(output,'roundtrip.json'),JSON.stringify({
    summary:{treeLock:existsSync(lock)?hash(readFileSync(lock)):undefined,fixtures:1,verified:1},
    results:[{status:'verified',source,sourceSha256:hash(bytes),reopened:target,reopenedSha256:hash(saved),pages:1,
      operation:'native-title-edit-svg-opening-slide',renderers:['Chromium inspector','Poppler fallback'],probes}],
  },null,2)+'\n');
  console.log('Verified legacy PDF slideshow opening SVG in Electron before and after native save with independent Poppler pixels.');
} finally { server.close(); }
