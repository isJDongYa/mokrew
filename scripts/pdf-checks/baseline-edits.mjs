/*!
 * Mokrew
 * Copyright (c) 2026 Chen Jiandong
 * SPDX-License-Identifier: LicenseRef-Mokrew-1.0
 *
 * Licensed under the Mokrew License 1.0.
 * Free for personal, non-commercial use. Commercial use requires prior authorization.
 * Third-party materials retain their own terms.
 * https://github.com/isJDongYa/mokrew/blob/main/LICENSE
 */
import { environmentBonds, raster } from './support/raster.mjs';
import { engine, out, parse, sample, sha, save, read, fixtures, verifier, compile } from './support/runtime.mjs';
import { packageFile } from '../document-check.mjs';
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { fileURLToPath } from 'node:url';

const {createPdf2DocumentSession:open}=await engine('editing/pdfDocumentSession');
const cohort=JSON.parse(readFileSync(new URL('../pdf-core-baseline.json',import.meta.url)));
const short=error=>String(error?.message??error).slice(0,220);
// Physical page 1. Baselines are in the PDF user coordinate system, before
// cropping and rotation. The annotation lists semantic reading order.
const labels={
  '09':[58,694,26,'Helvetica-Bold',['Foreword','System commissioning and change log','Native identity marker P1 / Commissioning record']],
  '35':[32,210,19,'Times-Roman',['FIELD CALIBRATION','Instrument zero verified / Canal team 35','Blue layer must cover red where they overlap.']],
  '36':[34,224,20,'Helvetica',['Harbor syntax reference']],
  '50':[36,234,14,'Helvetica',['A. Portrait crop witness','UPPER RED TIDE LOWER']],
  '57':[45,330,15,'Helvetica',['East canal dock photo register']],
  '67':[46,370,24,'Helvetica',['Harbor shipment','1.','Inspect arrival manifest','2.','Weigh verified cargo','Batch','Recorded mass']],
  '84':[50,442,11,'Helvetica',['Harbor manifest','Vessel','Crates','Code','Gannet','24','0042','37.5','=2+3']],
  '88':[44,443,17,'Helvetica-Bold',['Harbor operations','Gate 2 stays closed until the','second watch arrives.','Departure','Proceed at slack tide.','Maritime clearance granted.']],
};
const grids=[
  [['Harbor manifest',null,null],['Vessel','Crates','Code'],['Gannet','24','0042'],[null,'37.5','=2+3']],
  [['Vessel','Depth','Tide'],['Skua','5.25','High'],['Tern','-3','Low']],
];
function annotate(task,a) {
  const {name,fromText,toText}=task;
  const code=name.slice(4,6);
  const [x,y,size,font,sequence]=labels[code];
  const query=(a,scope)=>read(a,{scope,page:1,limit:100,...(scope==='text'?{fontDiagnostics:true}:{})},{environmentBonds}).items;
  const items=query(a,'text');
  const target=items.find(i=>i.text===fromText);
  const {requested,matched,match,sha256,unmapped,unresolved}=target.fontDiagnostics;
  const expected=code==='35'?[y-8,342-x]:code==='50'?[x-20,y-20]:[x,y];
  assert.deepEqual([target.x,target.y,target.fontSize,target.fontName],[...expected,size,font]);
  assert.deepEqual(items.slice(0,sequence.length).map(i=>i.text),sequence);
  const row={code,name,fromText,toText,x,y,size,font,sequence,display:expected,
    fontEvidence:{requested,matched,match,sha256,unmapped,unresolved},
    immutable:'all other pages and page 1 outside the old/new text union plus 3 pt'};
  if(code==='84'){
    const cells=query(a,'tables');
    assert.equal(cells.length,18);
    for(const [g,kind] of ['structure','ruled'].entries()){
      const group=cells.filter(c=>c.evidence===kind);
      for(const [i,values] of grids[g].entries())for(const [j,text] of values.entries()){
        const c=group.find(c=>c.rowIndex===i+1&&c.columnIndex===j+1);
        assert.equal(c?.text??null,text);
        if(c)assert.deepEqual([c.rowSpan,c.columnSpan],[text==='Gannet'?2:1,text==='Harbor manifest'?3:1]);
      }
    }
    row.grids=grids;
  }
  return {row,target,verify(bytes){
    const b=parse(bytes,{environmentBonds});
    assert.deepEqual(query(b,'text').map(t=>t.text),items.map(t=>t.text===fromText?toText:t.text));
  }};
}

test('PDF-K-221/222/223/226/227/229 frozen denominators across baseline files and independently marked editing targets',async()=>{
  const rows=[],annotations=[];
  assert.equal(cohort.sampled.length,8);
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
      ast=parse(input,{environmentBonds});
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
      const result=read(ast,{scope:'text',lastPage:ast.pages.length,limit:100});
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
      const data=await raster(name,ast,1,cohort.pixelPolicy.scale);
      writeFileSync(filename+'.png',data);
      row.render=sha(data);
    } catch(error) { row.renderError=short(error) }
    try {
      const s=open(name,input,{environmentBonds});
      const root=s.ast();
      const annotation=annotate(task,root);
      const found=read(root,{scope:'text',page:task.page}).items.filter(i=>i.text===task.fromText);
      row.extract=found.length===1;
      row.writable=Boolean(row.extract && found[0].editTarget);
      if(!row.writable) throw new Error(found[0]?.reason??'expected single native target');
      const target=found[0].editTarget;
      assert.deepEqual(annotation.target.editTarget,target);
      const edit={operation:'replaceText',pageNumber:task.page,target,text:task.toText};
      s.apply(edit);
      const dirty=s.ast();
      row.changes=read(dirty,{scope:'compilation'}).objects.map(o=>o.key);
      assert.equal(sha(compile(root)),spec.sha256);
      s.undo();
      assert.equal(s.ast(),root);
      s.redo();
      assert.equal(s.ast(),dirty);
      const output=compile(dirty);
      assert.deepEqual(Buffer.from(s.save()),Buffer.from(output));
      assert.ok(output.subarray(0,input.length).equals(input));
      writeFileSync(filename+'.pdf',output);
      row.bytes=output.length;
      row.written=sha(output);
      s.close();
      const written=readFileSync(filename+'.pdf');
      annotation.verify(written);
      annotations.push({...annotation.row,before:sha(input),after:sha(written)});
      const reopened=parse(written);
      row.reopened=read(reopened,{scope:'text',page:task.page}).items.some(i=>i.text===task.toText);
      assert.equal(sha(sample(name)),spec.sha256);
    } catch(error) { row.writeError=short(error) }
  }
  save('cohort',rows);
  save('annotation',annotations);
  const inspect=file=>fileURLToPath(new URL('./support/'+file,import.meta.url));
  const qpdf=process.env.MOKREW_TEST_QPDF ?? packageFile('sand.process/qpdf/bin/qpdf');
  execFileSync(verifier,[inspect('baseline-output.py'),fixtures,out,qpdf],{timeout:90000});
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
  assert.equal(annotations.length,8);
  execFileSync(verifier,[inspect('baseline-annotations.py'),fixtures,out],{timeout:90000});
  const report=JSON.parse(readFileSync(join(out,'review.json')));
  assert.equal(report.length,8);
});
