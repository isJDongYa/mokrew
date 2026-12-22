import { fixtureFiles } from './document-service-fixture.mjs';
import assert from 'node:assert/strict';
import test from 'node:test';
import {execFileSync} from 'node:child_process';
import {existsSync,readFileSync,writeFileSync,unlinkSync} from 'node:fs';
import {join,resolve} from 'node:path';
import {pathToFileURL} from 'node:url';
import {createCanvas,DOMMatrix,Image} from '@napi-rs/canvas';
import {out,engine,sample,save,sha,parse,read} from './pdf-core-runtime.mjs';

const tree=resolve(process.env.MOKREW_DOCUMENT_TREE??'dist/tree','node_modules/@mokrew');
const load=(pkg,name)=>import(pathToFileURL(join(tree,pkg,'dist',name+'.js')));
const {Documents}=await load('growth.documents','documents');
const {Store}=await load('storage','index');
const {files}=await load('sand.file','files');
const {create}=await load('growth.document.pdf','format');
const {PdfExternalXrefRequired}=await engine('document/pdfXref');
const {createPdf2DocumentSession:open}=await engine('editing/pdfDocumentSession');
const {planPdfCompilation}=await engine('document/pdfDocumentCompiler');

test('PDF-K-057 require a fresh companion grant after the main PDF changes and recheck it immediately before publish',async()=>{
  const dir='arlington-v002-external-xref/pdf-1.7/';
  const src=sample(dir+'reference-external.pdf'),companion=sample(dir+'offset-table.bin');
  const path=join(out,'copy.pdf'),side=join(out,'offset-table.bin');
  writeFileSync(path,src);writeFileSync(side,companion);
  const context={session:{id:'workbench'},signal:new AbortController().signal};
  const reads=[];
  let replace=false;
  const fs={...files,readFileSync(p,...args){reads.push(p);return files.readFileSync(p,...args)},
    atomicWrite(p,b,m,check){
      if(replace&&p===path){
        replace=false;
        return files.atomicWrite(p,b,m,(...args)=>{writeFileSync(side,Buffer.alloc(companion.length));check(...args)});
      }
      return files.atomicWrite(p,b,m,check);
    }};
  const start=()=>{
    const store=new Store(join(out,'application'));
    const driver=create({context:async()=>({createCanvas,DOMMatrix,Image})},files,{});
    const docs=new Documents(store,{},{register(){},path:(_,p)=>p},fixtureFiles(fs),{},()=>driver,()=>context);
    return {store,driver,docs,async close(){await docs.close();await driver.release();store.close()}};
  };
  let app=start();
  try{
    const request=(authorized=false)=>app.docs.open({path,...(authorized?{pdfExternalXrefPaths:[side]}:{})},context);
    const required=async()=>{
      reads.length=0;
      await assert.rejects(request(),e=>e instanceof PdfExternalXrefRequired&&e.fileName==='offset-table.bin');
      assert.ok(!reads.includes(side));
    };
    await required();
    const {id}=await request(true);
    assert.ok(reads.includes(side));
    const paint=async()=>sha((await app.driver.render(id,1,context.signal)).bytes);
    const page=await paint();
    const altered=Buffer.concat([src,Buffer.from('\n% new PDF source\n')]);
    writeFileSync(path,altered);
    await required();
    const entry=await request(true);
    assert.equal(entry.id,id);assert.ok(reads.includes(side));
    assert.equal(await paint(),page);
    await app.docs.mode(id,true);
    await app.docs.command(id,{command:{kind:'pdf.setMetadata',values:{Title:'Bound source version'}}});
    replace=true;
    await assert.rejects(app.docs.save(id),/交叉引用/);
    assert.ok(!replace);assert.deepEqual(readFileSync(path),altered);
    writeFileSync(side,companion);
    await app.docs.save(id);
    const stored=readFileSync(path);
    assert.ok(stored.subarray(0,altered.length).equals(altered));
    await app.close();unlinkSync(side);app=start();app.docs.recover();
    reads.length=0;
    assert.equal((await request()).id,id);assert.equal(await paint(),page);
    assert.ok(!reads.includes(side));
    await assert.rejects(app.docs.save(id),/交叉引用/);
    writeFileSync(side,companion);
    const adjacent=join(out,'adjacent.pdf');
    if(existsSync(adjacent))unlinkSync(adjacent);
    await app.docs.save(id,adjacent);
    assert.ok(readFileSync(adjacent).includes(Buffer.from('Bound source version')));
    save('companion',{dir,source:sha(src),companion:sha(companion),altered:sha(altered),saved:sha(stored),page,
      freshGrant:true,lateChangeBlocked:true,recoveredPinned:true,copy:sha(readFileSync(adjacent))});
  }finally{await app.close()}
});
test('PDF-K-057 stale length and first-page hints never override AST order or survive a real rewrite as valid',()=>{
  const name='pdf-38-linearized-first-window-and-hints.pdf',source=sample(name);
  const titles=a=>a.pages.map((_,i)=>read(a,{scope:'text',page:i+1}).items[0].text);
  const expected=['FIELD CALIBRATION','CONTROL CHECK','FINAL HANDOFF'];
  const reports=[];
  for(const [key,value,status] of [['/L 3127','/L 3127','valid'],['/L 3127','/L 3126','stale'],['/O 16','/O 15','invalid']]){
    const input=Buffer.from(source.toString('latin1').replace(key,value),'latin1');
    const s=open(name,input);
    const before=s.ast();
    assert.equal(before.source.linearization.status,status);
    assert.deepEqual(titles(before),expected);
    s.apply({operation:'movePage',pageNumber:1,position:3});
    assert.equal(planPdfCompilation(s.ast(),'incremental').invalidatesLinearization,true);
    const after=[...expected.slice(1),expected[0]];
    assert.deepEqual(titles(s.ast()),after);
    s.undo();assert.deepEqual(titles(s.ast()),expected);
    s.redo();assert.deepEqual(titles(s.ast()),after);
    const dest=join(out,status+'.pdf');
    writeFileSync(dest,Buffer.from(s.save()));s.close();
    const bytes=readFileSync(dest);
    const reloaded=parse(bytes);
    assert.deepEqual(titles(reloaded),after);
    assert.notEqual(reloaded.source.linearization?.status,'valid');
    const external=JSON.parse(execFileSync(process.env.MOKREW_PDF_VERIFY_PYTHON??'python3',['-c',`import pypdf,json,sys
print(json.dumps([p.extract_text().splitlines()[0] for p in pypdf.PdfReader(sys.argv[1],strict=True).pages]))`,dest],{encoding:'utf8'}));
    assert.deepEqual(external,after);
    reports.push({status,source:sha(input),external,after:reloaded.source.linearization?.status??'retired',saved:sha(bytes)});
  }
  save('hint-order',{name,reports});
});
