import assert from 'node:assert/strict';
import {test} from 'node:test';
import {readFileSync,writeFileSync,mkdirSync} from 'node:fs';
import {syncBuiltinESMExports,createRequire} from 'node:module';
import {join,resolve} from 'node:path';
import {pathToFileURL} from 'node:url';
import {createHash} from 'node:crypto';

const fixtures=resolve(process.argv[2]),out=resolve(process.argv[3]);
mkdirSync(out,{recursive:true});
const base=resolve(process.env.MOKREW_DOCUMENT_TREE??'dist/tree','node_modules/@mokrew');
const load=(pkg,path)=>import(pathToFileURL(join(base,pkg,'dist',path+'.js')));
const engine=name=>load('growth.document.pdf','engine/pdfRuntime/'+name);
const {parsePdfDocumentAst:parse}=await engine('document/pdfDocumentAst');
const {readPdfAgentAst:read}=await engine('document/pdfAgentAst');
const {createPdfPreviewDocumentSourceFromAst:project}=await engine('pdfEngine');
const {extractPdfActionRegistry:registry}=await engine('document/pdfActionRegistry');
const {renderPdfPageToCanvas:paint}=await load('document','canvas/pdfCanvasDevice');
const require=createRequire(join(base,'growth.document.pdf/dist/format.js'));
const canvas=require('@napi-rs/canvas');
const sha=data=>createHash('sha256').update(data).digest('hex');
const input=name=>readFileSync(join(fixtures,name));
const names=['pdf-64-passive-action-trigger-atlas.pdf','comparison-64-historical-pdf12-actions.pdf',
  'pdf-04-annotations-and-attachment.pdf','pdf-13-actions-and-annotation-properties.pdf',
  'pdf-68-passive-media-and-print-annotations.pdf','pdf-50-canal-native-links-bookmarks-and-text.pdf'];
const samples=names.map(name=>({name,bytes:input(name)}));
for(const path of process.argv.slice(4)) samples.push({name:path,bytes:readFileSync(path)});
const bad=input('comparison-35-pages-inner-count-mismatch.pdf');

test('PDF-K-218 opening, querying and painting passive actions, attachments and links does not invoke host services',async()=>{
  const events=[],guards=[],restore=[],results=[];
  const guard=(object,keys,label)=>{
    for(const key of keys.split(' ')) {
      const saved=Object.getOwnPropertyDescriptor(object,key);
      if (!saved || !saved.writable || typeof saved.value!=='function') continue;
      const id=label+'.'+key;
      guards.push(id);
      object[key]=function(){
        events.push(id);
        throw new Error('Host access during passive PDF inspection: '+id);
      };
      restore.unshift(()=>Object.defineProperty(object,key,saved));
    }
  };
  const png=[];
  try {
    for(const mod of ['fs','fs/promises']) guard(require('node:'+mod),
      'open openSync readFile readFileSync createReadStream writeFile writeFileSync createWriteStream appendFile appendFileSync readdir readdirSync rename renameSync unlink unlinkSync',mod);
    for(const mod of ['http','https','http2','net','tls','dns','dns/promises','dgram'])
      guard(require('node:'+mod),'createConnection connect get request lookup resolve createSocket createServer',mod);
    guard(require('node:net').Socket.prototype,'connect','net.Socket');
    guard(require('node:child_process'),'spawn spawnSync fork exec execSync execFile execFileSync','child_process');
    guard(require('node:worker_threads'),'Worker','worker_threads');
    guard(globalThis,'fetch WebSocket','global');
    syncBuiltinESMExports();
    assert.ok(guards.includes('fs.openSync') && guards.includes('global.fetch') && guards.includes('child_process.spawn'));
    for (const [index,{name,bytes}] of samples.entries()) {
      if(index===samples.length-1) assert.throws(()=>parse(bad),/Count at object 7 0/u);
      const ast=parse(bytes,{documentId:'passive-'+index});
      const actions=registry(ast.model);
      const types=[...new Set(actions.actions.flatMap(row=>[row.action.type,
        ...(row.action.linkedActions??[]).map(item=>item.action?.type).filter(Boolean)]))].sort();
      if (index<2) assert.equal(types.length,index===0?20:2);
      if(!index) for(const type of ['Launch','URI','JavaScript','SubmitForm','GoToR']) assert.ok(types.includes(type));
      const records={};
      for(const scope of ['overview','annotations','attachments','fields','text','objects','search','diagnostics']) {
        const result=read(ast,{scope,...(scope==='search'?{query:'CANAL'}:{})});
        records[scope]=result.items?.length??result.pages?.length??0;
      }
      if(index===2) assert.ok(records.attachments>0);
      if(index===names.length-1) assert.ok(records.text>0);
      const reader=project(name,ast);
      const snapshot=await reader.createPreviewSnapshot(undefined,{pageLimit:1});
      const target=canvas.createCanvas(1,1);
      await paint({canvas:target,page:snapshot.pages[0],renderResources:snapshot.renderResources,scale:.4,
        browserRuntime:{window:{Image:canvas.Image,DOMMatrix:canvas.DOMMatrix,DOMException},
          document:{createElement:()=>canvas.createCanvas(1,1)}}});
      const image=target.toBuffer('image/png');
      assert.ok(image.length>150 && target.width>45);
      png.push(image);
      results.push({name,source:sha(bytes),types,records,width:target.width,height:target.height,render:sha(image)});
    }
  } finally {
    for(const release of restore) release();
    syncBuiltinESMExports();
    writeFileSync(join(out,'passive.json'),JSON.stringify({events,guards,results},null,2));
    png.forEach((image,i)=>writeFileSync(join(out,'page-'+i+'.png'),image));
  }
  assert.deepEqual(events,[]);
  assert.equal(results.length,samples.length);
});
