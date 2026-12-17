import * as fs from 'node:fs';
import {test} from 'node:test';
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
const cohort=JSON.parse(readFileSync(new URL('pdf-core-baseline.json',import.meta.url)));
const short=error=>String(error?.message??error).slice(0,220);
const timed=async(row,key,fn)=>{
  const start=performance.now();
  try {return await fn()} finally {row[key]=Number((performance.now()-start).toFixed(3))}
};

test('PDF-K-221/222/223/226/227/229 frozen denominators across baseline files and independently marked editing targets',async()=>{
  const rows=[];
  if (process.env.MOKREW_PDF_TEST_FONT_MAP) save('font-override',{diagnosticOnly:true,paths:process.env.MOKREW_PDF_TEST_FONT_MAP});
  assert.equal(cohort.count,80);
  assert.equal(new Set(cohort.cases.map(c=>c.name)).size,80);
  for(const spec of cohort.cases) {
    const {name,expected}=spec;
    const row={name,expected,open:'not-run'};
    rows.push(row);
    const input=sample(name);
    assert.equal(sha(input),spec.sha256,name);
    const task=cohort.sampled.find(item=>item.name===name);
    let ast;
    try {
      ast=await timed(row,'openMs',()=>parse(input,{environmentBonds}));
      const diagnostics=read(ast,{scope:'diagnostics'}).items.map(d=>d.code);
      row.diagnostics=diagnostics;
      row.pages=ast.pages.length;
      row.open=expected!=='open'||row.pages!==spec.pages?'mismatch':diagnostics.some(c=>c.includes('recovered'))?'recovered':'opened';
    } catch(error) {
      row.open=expected==='password' && /password|密码/iu.test(String(error))?'password-required':'failed';
      row.reason=short(error);
      continue;
    }
    if (expected!=='open') continue;
    try {
      const result=await timed(row,'textMs',()=>read(ast,{scope:'text',lastPage:ast.pages.length,limit:100}));
      row.text={visited:result.visited,unreadable:result.unreadable,count:result.items.length,complete:result.complete};
      const refuse=cohort.readOnly.find(item=>item.name===name);
      if(refuse) {
        const match=result.items.find(t=>t.text===refuse.text);
        row.restricted=Boolean(match?.reason===refuse.reason && !match.editTarget);
      }
    } catch(error) { row.textError=short(error) }
    if(!task) continue;
    const filename=join(out,name.slice(0,-4));
    try {
      const data=await timed(row,'renderMs',async()=>{
        const view=reader(name,ast,{environmentBonds});
        const snapshot=await view.createPreviewSnapshot((_,key)=>'echo-resource:'+key,{pageOffset:0,pageLimit:1});
        const page=await images(snapshot.pages[0],async id=>{
          const {buffer,mimeType}=await view.readImageResourceBuffer(id);
          return 'data:'+mimeType+';base64,'+buffer.toString('base64');
        });
        const canvas=createCanvas(1,1);
        await paint({page,canvas,renderResources:snapshot.renderResources,scale:cohort.pixelPolicy.scale,
          browserRuntime:{window:{Image,DOMMatrix,DOMException},document:{createElement:()=>createCanvas(1,1)}}});
        return canvas.toBuffer('image/png');
      });
      writeFileSync(filename+'.png',data);
      row.render=sha(data);
    } catch(error) { row.renderError=short(error) }
    try {
      const s=open(name,input,{environmentBonds});
      const root=s.ast();
      const found=read(root,{scope:'text',page:task.page}).items.filter(i=>i.text===task.fromText);
      row.extract=found.length===1;
      row.writable=Boolean(row.extract && found[0].editTarget);
      if(!row.writable) throw new Error(found[0]?.reason??'expected single native target');
      const target=found[0].editTarget;
      const edit={operation:'replaceText',pageNumber:task.page,target,text:task.toText};
      await timed(row,'applyMs',()=>s.apply(edit));
      const dirty=s.ast();
      row.changes=read(dirty,{scope:'compilation'}).objects.map(o=>o.key);
      assert.equal(sha(compile(root)),spec.sha256);
      s.undo();
      assert.equal(s.ast(),root);
      s.redo();
      assert.equal(s.ast(),dirty);
      const output=await timed(row,'compileMs',()=>compile(dirty));
      assert.ok(output.subarray(0,input.length).equals(input));
      writeFileSync(filename+'.pdf',output);
      row.bytes=output.length;
      row.written=sha(output);
      s.close();
      const reopened=parse(readFileSync(filename+'.pdf'));
      row.reopened=read(reopened,{scope:'text',page:task.page}).items.some(i=>i.text===task.toText);
      assert.equal(sha(sample(name)),spec.sha256);
    } catch(error) { row.writeError=short(error) }
  }
  save('cohort',rows);
  execFileSync(process.env.MOKREW_PDF_VERIFY_PYTHON??'python3',[fileURLToPath(new URL('check-pdf-core-oracle.py',import.meta.url)),
    resolve(process.argv[2]),out],{timeout:90000});
  const oracle=JSON.parse(readFileSync(join(out,'oracle.json')));
  const metrics={};
  function measure(name,list,check){
    const selected=list.map(item=>rows.find(row=>row.name===item.name));
    const failed=selected.filter(row=>!check(row,oracle[row.name])).map(row=>row.name);
    metrics[name]={denominator:list.length,passed:list.length-failed.length,failed};
  }
  measure('normalOpen',cohort.cases.filter(c=>c.expected==='open'),r=>r.open==='opened');
  measure('render',cohort.sampled,(r,v)=>v.render.ok);
  measure('extract',cohort.sampled,r=>r.extract);
  measure('nativeEdit',cohort.sampled,r=>r.writable&&r.written);
  measure('write',cohort.sampled,(r,v)=>r.reopened&&v.write.written);
  measure('untouched',cohort.sampled,(r,v)=>r.reopened&&v.write.untouched);
  measure('interoperability',cohort.sampled,(r,v)=>r.reopened&&v.write.ok&&v.write.written&&v.write.untouched);
  const rejected=rows.filter(row=>row.expected==='password'||row.restricted!==undefined).map(row=>({
    name:row.name,result:row.open==='password-required'?'password':row.restricted?'derived-read-only':'unexpected',
  }));
  save('metrics',{metrics,rejected});
  console.log('Measured quality',JSON.stringify({metrics,rejected}));
  assert.ok(rejected.length===2 && rejected.every(r=>r.result!=='unexpected'));
  assert.ok(Object.values(metrics).every(item=>!item.failed.length));
});
