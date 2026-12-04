import assert from 'node:assert/strict';
import { execFile } from 'node:child_process';
import { createHash } from 'node:crypto';
import { mkdirSync,readFileSync,writeFileSync } from 'node:fs';
import { createServer } from 'node:http';
import { join,resolve } from 'node:path';
import { pathToFileURL } from 'node:url';
import { promisify } from 'node:util';
import { build } from 'esbuild';

const fixtures=resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/pdf/arlington-collection-navigator');
const output=resolve(process.argv[3] ?? 'dist/test-results/pdf-batch92/verified/collection-navigator');
const tree=resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree');
const packages=join(tree,'node_modules/@mokrew');
const runtime=join(packages,'growth.document.pdf/dist/engine/pdfRuntime');
const load=path=>import(pathToFileURL(join(runtime,path)).href);
const {parsePdfDocumentModel}=await load('document/pdfDocumentModel.js');
const {createPdf2DocumentSession}=await load('editing/pdfDocumentSession.js');
const {createPdfIncrementalUpdate}=await load('document/pdfIncrementalUpdate.js');
const {readPdfDocumentBuffer}=await load('pdfEngine.js');
const hash=bytes=>createHash('sha256').update(bytes).digest('hex');
const manifest=JSON.parse(readFileSync(join(fixtures,'fixture-source.json'),'utf8'));
const input=join(fixtures,'portfolio-collection-views.pdf');
const bytes=readFileSync(input);
assert.equal(hash(bytes),manifest.sha256);
mkdirSync(output,{recursive:true});

const before=await readPdfDocumentBuffer(input,bytes);
const collection=before.catalogResources.collection;
assert.deepEqual(collection.navigator,{layouts:['Tree','D'],selected:'Tree'});
assert.deepEqual(collection.folders.map(item=>[item.id,item.parentId,item.name]),[
  [0,undefined,'Harbor station'],[1,0,'Survey'],[2,0,'Readings'],
]);
assert.deepEqual([...before.attachments].map(attachment=>[attachment.filename,attachment.collectionFolderId]),[['Survey.pdf',1],['Notes.txt',2]]);
const session=createPdf2DocumentSession(input,bytes);
const first=before.attachments[0];
assert.equal(session.apply({kind:'pdf.updateAttachment',attachmentId:first.id,filename:'Revised chart.pdf'}).changed,true);
const saved=session.save();
const beforeAsset=session.readPreviewResource(first.resourceId).bytes;
session.close();
const outputPath=join(output,'native-navigator-reopened.pdf');
writeFileSync(outputPath,saved);
const after=await readPdfDocumentBuffer(outputPath,saved);
assert.deepEqual(after.catalogResources.collection.navigator,collection.navigator);
assert.deepEqual(after.catalogResources.collection.folders,collection.folders);
assert.deepEqual(after.attachments.map(attachment=>[attachment.filename,attachment.collectionFolderId]),[['Revised chart.pdf',1],['Notes.txt',2]]);
const opened=createPdf2DocumentSession(outputPath,saved);
assert.deepEqual(opened.readPreviewResource(after.attachments[0].resourceId).bytes,beforeAsset);
opened.close();

const model=parsePdfDocumentModel(bytes);
const navigatorRef=model.resolve(model.catalog.entries.Collection).entries.Navigator;
assert.equal(navigatorRef.kind,'ref');
const describe=(layouts)=>createPdfIncrementalUpdate(model,{objects:[{ref:navigatorRef,value:{kind:'dict',entries:{
  Type:{kind:'name',value:'Navigator'},
  Layout:Array.isArray(layouts) ? layouts.map(value=>({kind:'name',value})) : {kind:'name',value:layouts},
}}}]});
const fallback=await readPdfDocumentBuffer(input,describe(['FilmStrip','D','Tree']));
assert.deepEqual(fallback.catalogResources.collection.navigator,{layouts:['FilmStrip','D','Tree'],selected:'D'});
const preferred=await readPdfDocumentBuffer(input,describe(['Linear','Tree','D']));
assert.equal(preferred.catalogResources.collection.navigator.selected,'Tree');
const single=await readPdfDocumentBuffer(input,describe('Tree'));
assert.deepEqual(single.catalogResources.collection.navigator,{layouts:['Tree'],selected:'Tree'});
const legacy=Buffer.from(bytes); legacy.write('1.7',5,'ascii');
assert.equal((await readPdfDocumentBuffer(input,legacy)).catalogResources.collection.navigator,undefined);
assert.deepEqual(readFileSync(input),bytes);

const cases=Object.fromEntries(Object.entries({before,after,fallback,preferred}).map(([key,snapshot])=>[key,{
  attachments:snapshot.attachments,collection:snapshot.catalogResources.collection,
}]));
const compiled=await build({entryPoints:[join(packages,'growth.web/dist/ui/pdf-attachments.js')],bundle:true,format:'esm',
  platform:'browser',nodePaths:[join(tree,'node_modules')],write:false});
const browser=String.raw`
import { mountPdfAttachments } from '/attachments.js';
const cases=await fetch('/values.json').then(response=>response.json());
const assert=(condition,message)=>{if(!condition)throw new Error(message);};
window.run=async()=>{
  const root=document.querySelector('main');
  const results={};
  for(const [key,state] of Object.entries(cases)) {
    root.replaceChildren();
    const opened=[];
    const closed=new Set();
    const mount=()=>mountPdfAttachments(root,state.attachments,state.collection,(name,id)=>opened.push([name,id]),closed);
    mount();
    const expected=key==='fallback'?'D':'Tree';
    assert(root.dataset.pdfCollectionLayout===expected,'incorrect negotiated layout for '+key);
    const button=[...root.querySelectorAll('button')].find(entry=>entry.textContent.includes(key==='after'?'Revised chart.pdf':'Survey.pdf'));
    assert(button,'chart button missing');
    if(expected==='Tree') {
      const folder=root.querySelector('[data-pdf-collection-folder="1"]');
      assert(folder.parentElement.dataset.pdfCollectionFolder==='0' && folder.contains(button),'chart is not under survey folder and root');
      await new Promise(resolve=>{folder.addEventListener('toggle',resolve,{once:true}); folder.querySelector('summary').click();});
      assert(!folder.open && !button.getClientRects().length,'folder collapse did not hide its file');
      root.replaceChildren(); mount();
      const reopened=root.querySelector('[data-pdf-collection-folder="1"]');
      await new Promise(resolve=>{reopened.addEventListener('toggle',resolve,{once:true}); reopened.querySelector('summary').click();});
      assert(reopened.open,'folder did not reopen after a render');
    } else assert(!root.querySelector('details'),'Details fallback should show flat file list');
    root.querySelector('button').click();
    assert(opened[0]?.[1]===state.attachments[0].resourceId,'click lost the real native attachment resource ID');
    results[key]={layout:expected,folderCount:root.querySelectorAll('details').length,download:opened[0]};
  }
  return results;
};`;
const routes={
  '/':['text/html','<!doctype html><meta charset="utf-8"><link rel="stylesheet" href="/panels.css"><main></main><script type="module" src="/test.js"></script>'],
  '/attachments.js':['text/javascript',compiled.outputFiles[0].text], '/test.js':['text/javascript',browser],
  '/values.json':['application/json',JSON.stringify(cases)],
  '/panels.css':['text/css',readFileSync(join(packages,'growth.web/assets/panels.css'))],
};
const server=createServer((request,response)=>{
  const item=routes[request.url];
  if(!item){response.writeHead(404);response.end();return;}
  response.writeHead(200,{'Content-Type':item[0]});response.end(item[1]);
});
await new Promise(resolve=>server.listen(0,'127.0.0.1',resolve));
try {
  const child=join(output,'navigator-electron.cjs');
  writeFileSync(child,`const {app,BrowserWindow}=require('electron');
app.setPath('userData',${JSON.stringify(join(output,'navigator-profile'))});
app.whenReady().then(async()=>{
  const window=new BrowserWindow({show:false,webPreferences:{backgroundThrottling:false}});
  try {
    await window.loadURL('http://127.0.0.1:${server.address().port}/');
    const result=await window.webContents.executeJavaScript('(async()=>{try{for(let i=0;!window.run&&i<100;i++)await new Promise(resolve=>setTimeout(resolve,20));return {results:await window.run()};}catch(error){return {error:error.stack};}})()');
    if(result.error)throw new Error(result.error);
    console.log(JSON.stringify(result.results));app.exit(0);
  } catch(error){console.error(error);app.exit(1);}
});`);
  const executable=process.env.MOKREW_ELECTRON ?? resolve('node_modules/electron/dist/Electron.app/Contents/MacOS/Electron');
  const {stdout}=await promisify(execFile)(executable,[child,'--headless','--disable-gpu'],{timeout:17000});
  const observed=JSON.parse(stdout.trim());
  assert.equal(observed.before.layout,'Tree');
  assert.equal(observed.after.layout,'Tree');
  assert.equal(observed.fallback.layout,'D');
  writeFileSync(join(output,'verified-navigator.json'),JSON.stringify({sha256:hash(bytes),reopened:hash(saved),
    verifiedAttachment:hash(beforeAsset),observed},null,2)+'\n');
  console.log(JSON.stringify(observed,null,2));
} finally { server.close(); }
