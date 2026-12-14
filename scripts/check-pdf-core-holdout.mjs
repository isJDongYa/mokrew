import * as fs from 'node:fs';
import {spawnSync} from 'node:child_process';
import assert from 'node:assert/strict';
import {execFileSync} from 'node:child_process';
import {createRequire} from 'node:module';
import {readFileSync,writeFileSync} from 'node:fs';
import {join,resolve} from 'node:path';
import {fileURLToPath,pathToFileURL} from 'node:url';
import {engine,out,parse,sample,sha,save,read} from './pdf-core-runtime.mjs';

const environmentBonds={requireById:id=>id==='mokrew.trait.environment.module'?{createRequire}:
  id==='mokrew.trait.environment.process'?{environment:()=>({ECHO_PDF_SYSTEM_FONT_PATHS:process.env.MOKREW_PDF_TEST_FONT_MAP})}:
  id==='mokrew.trait.environment.filesystem'?fs:undefined};
const base=resolve(process.env.MOKREW_DOCUMENT_TREE??'dist/tree','node_modules/@mokrew');
const load=path=>import(pathToFileURL(join(base,'document/dist/canvas/'+path+'.js')));
const {renderPdfPageToCanvas:paint}=await load('pdfCanvasDevice');
const {replacePdfImageUrls:images}=await load('images');
const {createPdfPreviewDocumentSourceFromAst:reader}=await engine('pdfEngine');
const {createPdf2DocumentSession:open}=await engine('editing/pdfDocumentSession');
const {compilePdfDocumentAst:compile}=await engine('document/pdfDocumentAst');
const {createCanvas,Image,DOMMatrix}=createRequire(join(base,'growth.document.pdf/dist/format.js'))('@napi-rs/canvas');

const dir=resolve(process.env.MOKREW_PDF_CORPUS);
const manifest=readFileSync(join(dir,'manifest.json'));
const digest='824433d56d64038bf73a7fe276a24cedfccfe1a42c12a5b2f7574db9195c0a82';
assert.equal(sha(manifest),digest);
const {samples,policy}=JSON.parse(manifest);
const selected=samples.filter(s=>s.group==='unseen');
assert.equal(selected.length,26);
const {decodePdfTextString:decode}=await engine('syntax/pdfTextString');
const name=s=>s.id.slice(0,16);
const options=process.argv[4];
const source=s=>join(dir,name(s),'source.pdf');
async function measure(spec){
  const filename=name(spec),dest=join(out,filename);
  fs.mkdirSync(dest,{recursive:true});
  const bytes=readFileSync(source(spec));
  assert.equal(sha(bytes),spec.sha256);
  const result={key:filename,sha256:spec.sha256,source:spec.source,ms:{},errors:{}};
  const flush=()=>writeFileSync(join(dest,'measure.json'),JSON.stringify(result));
  const stage=async(k,fn)=>{
    const t=performance.now();
    try{return await fn()}catch(e){
      // Leave the full error in a private file. A message can include original text.
      writeFileSync(join(dest,k+'-error.log'),String(e.stack??e));
      result.errors[k]={type:e.name??'error',code:e.code,at:e.at};
    }finally{
      result.ms[k]=Number((performance.now()-t).toFixed(3));
      result.rss=process.resourceUsage().maxRSS*1024;
      flush();
    }
  };
  // Opening a read-only AST and requesting an editor are different trials.
  const ast=await stage('open',()=>{
    const initial=parse(bytes);
    result.ending=initial.source.ending;
    result.pages=initial.pages.length;
    result.repair=Boolean(initial.source.pageTreeRepairs?.length||initial.source.crossReferenceRepairs?.length);
    result.open=result.pages===spec.pages && !result.repair;
    return initial;
  });
  if(!ast)return;
  await stage('extract',()=>{
    let offset=0,all=[];
    for(;;) {
      const r=read(ast,{scope:'text',page:1,order:'drawing',offset,limit:100},{environmentBonds});
      all.push(...r.items.map(v=>v.text));
      if(r.nextOffset===undefined)break;
      assert.ok(r.nextOffset>offset && r.nextOffset<100000);
      offset=r.nextOffset;
    }
    const raw=all.join('');
    writeFileSync(join(dest,'actual.txt'),raw);
    result.runs=all.length;
  });
  await stage('render',async()=>{
    const view=reader(filename+'.pdf',ast,{environmentBonds});
    const snapshot=await view.createPreviewSnapshot((_,key)=>'echo-resource:'+key,{pageOffset:0,pageLimit:1});
    const page=await images(snapshot.pages[0],async id=>{
      const {buffer,mimeType}=await view.readImageResourceBuffer(id);
      return 'data:'+mimeType+';base64,'+buffer.toString('base64');
    });
    const canvas=createCanvas(1,1);
    await paint({page,canvas,renderResources:snapshot.renderResources,scale:policy.scale,
      browserRuntime:{window:{Image,DOMMatrix,DOMException},document:{createElement:()=>createCanvas(1,1)}}});
    const file=canvas.toBuffer('image/png');
    writeFileSync(join(dest,'actual.png'),file);
    result.rendered=sha(file);
  });
  const doc=await stage('authorizeEdit',()=>open(filename+'.pdf',bytes,{environmentBonds}));
  if(!doc) return;
  const editBase=doc.ast();
  const title='Mokrew inspection '+filename.slice(0,8);
  await stage('edit',()=>{
    const status=doc.apply({operation:'setMetadata',values:{Title:title}});
    assert.equal(status.changed,true);
    const after=doc.ast();
    const get=a=>decode(a.model.resolve(a.model.resolve(a.model.trailer.entries.Info)?.entries?.Title));
    assert.equal(get(after),title);
    assert.deepEqual(after.pages.map(p=>p.pageRef),ast.pages.map(p=>p.pageRef));
    assert.equal(after.contentStreams.size,0);
    result.changed=status.changedNodeIds;
    result.versions=[ast.revision,after.revision];
    doc.undo();
    assert.equal(doc.ast(),editBase);
    doc.redo();
    assert.equal(doc.ast(),after);
    result.history=true;
    assert.equal(sha(compile(ast)),spec.sha256);
  });
  if(result.history && !result.errors.edit) await stage('save',()=>{
    const output=doc.serialize();
    assert.ok(output.subarray(0,bytes.length).equals(bytes));
    const path=join(dest,'saved.pdf');
    writeFileSync(path,output);
    result.written=sha(output);
    const fresh=parse(readFileSync(path));
    assert.equal(decode(fresh.model.resolve(fresh.model.resolve(fresh.model.trailer.entries.Info).entries.Title)),title);
    assert.equal(fresh.pages.length,spec.pages);
    result.reopened=true;
  });
  doc.close();
  assert.equal(sha(readFileSync(source(spec))),spec.sha256);
  flush();
}

if(options)await measure(selected.find(s=>name(s)===options));
else{
  const measures=[];
  for(const spec of selected){
    const id=name(spec);
    const step=spawnSync(process.execPath,[...process.argv.slice(1),id],{encoding:'utf8',timeout:30000,killSignal:'SIGKILL'});
    const file=join(out,id,'measure.json');
    const result=fs.existsSync(file)?JSON.parse(readFileSync(file)):{key:id,sha256:spec.sha256,source:spec.source};
    result.process=step.error?.code??step.signal??step.status;
    if(step.stderr)writeFileSync(join(out,id+'-diagnostics.log'),step.stderr);
    assert.equal(sha(readFileSync(source(spec))),spec.sha256);
    measures.push(result);
    save('holdout',{manifest:digest,measures});
  }
  execFileSync(process.env.MOKREW_PDF_VERIFY_PYTHON??'python3',[fileURLToPath(new URL('check-pdf-core-holdout.py',import.meta.url)),dir,out],{timeout:120000});
  const report=JSON.parse(readFileSync(join(out,'checked.json')));
  assert.equal(report.rows.length,selected.length);
  console.log('Measured',JSON.stringify(report.metrics));
  assert.equal(report.rows.filter(r=>r.sourceIntact && r.bytesValid).length,selected.length);
}
