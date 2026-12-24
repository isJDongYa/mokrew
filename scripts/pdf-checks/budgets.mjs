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
import assert from 'node:assert/strict';
import { test } from 'node:test';
import { sample, parse, read, save, engine } from './support/runtime.mjs';

const {createPdfRenderDocument}=await engine('pdfEngine');
const {interpretPdfPage}=await engine('content/pdfPageInterpreter');
const inspect=(doc,page)=>interpretPdfPage('',doc,doc.pages[page-1],undefined,undefined,undefined,'hit');
const classic='pdf-35-canal-survey-page-tree.pdf';
const hybrid='pdf-37-hybrid-reference-and-filter-pipeline.pdf';
const image='pdf-57-canal-shared-image-occurrences.pdf';
const stack='pdf-core-mokrew-k063-form-stack-20261214-9db8.pdf';
const loop='pdf-core-mokrew-k059-form-loop-20261214-11bc.pdf';

test('PDF-K-059 budgets apply across sections, compressed objects and streams, including recovery',()=>{
  const stops=[];
  const baseline=parse(sample(classic));
  for(const [file,metric,limit,stage] of [
    [classic,'inputBytes',1,'input'],[classic,'xrefEntries',2,'xref-table'],
    [classic,'objects',2,'indirect-object'],[image,'imagePixels',3000,'image'],
    [hybrid,'objects',13,'object-stream'],[hybrid,'sections',1,'hybrid-xref'],
    [hybrid,'decodedBytes',1,'xref-stream'],[hybrid,'decodedBytes',50,'object-stream'],
    ['comparison-38-startxref-drift.pdf','sections',1,'xref-recovery'],
    ['pdf-26-native-removal-and-revisions.pdf','sections',1,'xref'],
    [classic,'timeoutMs',1,undefined],
  ]){
    const signal=metric==='timeoutMs'?{throwIfAborted(){const end=performance.now()+3;while(performance.now()<end){}}}:undefined;
    assert.throws(()=>parse(sample(file),{parseLimits:{[metric]:limit},signal}),err=>{
      const {code,stage:where,at,count}=err;
      assert.equal(code,'PDF_PARSE_LIMIT');
      assert.equal(err.metric,metric);
      assert.equal(err.limit,limit);
      assert.ok(where && at && count>limit);
      if(stage)assert.equal(where,stage);
      stops.push({file,metric,limit,stage:where,at,count});
      return true;
    });
    const next=parse(sample(classic));
    assert.equal(next.pages.length,baseline.pages.length);
    assert.equal(next.source.digest,baseline.source.digest);
  }
  for(const limit of [0,-1,1.5,NaN])assert.throws(()=>parse(sample(classic),{parseLimits:{sections:limit}}),RangeError);
  const recovered=parse(sample('comparison-38-page-tree-cycle.pdf'));
  assert.deepEqual(recovered.pageTreeRepairs[0].diagnostic.omitted,[{index:1,targetRef:'2:0'}]);
  assert.equal(recovered.pages.length,1);
  save('limits',{stops,reopened:baseline.source.digest,cycle:recovered.pageTreeRepairs[0].diagnostic});
});

test('PDF-K-059 interrupted parsing and Form loops preserve the next page and next document',()=>{
  const bytes=sample(classic),aborts=[];
  for(let i=0;i<40;i++){
    const controller=new AbortController();
    let count=0;
    const signal={throwIfAborted(){if(++count===1+i%15) controller.abort();controller.signal.throwIfAborted()}};
    assert.throws(()=>parse(bytes,{signal}),err=>{
      assert.equal(err.name,'AbortError');
      assert.equal(err.code,'PDF_PARSE_CANCELLED');
      assert.ok(err.at && err.stage);
      aborts.push({at:err.at,stage:err.stage});
      return true;
    });
  }
  assert.ok(aborts.some(x=>x.stage==='indirect-object'));
  const ast=parse(sample(loop)),doc=createPdfRenderDocument(ast,true),errors=[];
  for(const [page,code,at] of [[1,'PDF_CONTENT_CYCLE','7 0 R'],[2,'PDF_CONTENT_LIMIT','24 0 R']]){
    assert.throws(()=>inspect(doc,page),{code,at,stage:'form'});
    const result=read(ast,{scope:'objects',page});
    assert.equal(result.items.length,0);
    assert.equal(result.errors.length,1);
    assert.ok(result.errors[0].reason.endsWith(at));
    errors.push(...result.errors);
  }
  const healthy=inspect(doc,3);
  assert.equal(healthy.formHits.length,1);
  assert.equal(healthy.formHits[0].source.formObjectNumber,24);
  assert.equal(healthy.renderOps.filter(x=>x.type==='fill').length,1);
  assert.ok(healthy.renderOps.some(x=>x.type==='rectangle' && x.x===6 && x.y===6 && x.width===24 && x.height===24));
  const recoveredObjects=read(ast,{scope:'objects',page:3,editHints:true});
  assert.deepEqual(recoveredObjects.items.map(r=>r.type),['path','form']);
  const [inside,outer]=recoveredObjects.items;
  assert.deepEqual(inside.rect,[6,6,30,30]);
  assert.equal(inside.reason,'nested-form-content');
  assert.deepEqual(inside.editing.actions,[]);
  assert.equal(inside.item.source.formPath.calls[0].nodeId,outer.item.source.nodeId);
  assert.equal(outer.item.source.formObjectNumber,24);
  assert.ok(parse(bytes).pages.length);
  save('interrupts',{aborts,errors,ordinary:classic,healthyPage:3});
});

test('PDF-K-063 malformed child q/Q cannot restore or leak into the parent or next page',()=>{
  const ast=parse(sample(stack)),doc=createPdfRenderDocument(ast,true);
  const pages=[1,2,3].map(page=>{
    const physical=inspect(doc,page);
    const semantic=read(ast,{scope:'text',page,order:'drawing'});
    const text=semantic.items.map(i=>[i.text,i.x,i.y,i.fontName,i.fontSize,i.style.charSpacing,i.style.color,i.editorAppearance?.opacity]);
    const diagnostics=physical.diagnostics.map(d=>[d.code,d.stream,d.scope,d.sourceSpan]);
    assert.deepEqual(semantic.contentDiagnostics??[],physical.diagnostics);
    let depth=0;
    for(const op of physical.renderOps){
      if(op.type==='save')depth++;
      if(op.type==='restore')assert.ok(--depth>=0);
    }
    assert.equal(depth,0);
    return {page,text,diagnostics,widths:physical.pathHits.map(x=>x.stroke.width)};
  });
  const [a,b,c]=pages;
  const root=['ROOT',20,185,'Courier',12,1,[.13,.25,.41],1];
  assert.deepEqual(a.text,[root,
    ['INNER',30,140,'Courier',14,2,[1,0,0],.55],
    ['BADGE',30,120,'Helvetica',10,5,[0,0,1],undefined],
    ['RESUME',30,90,'Courier',14,2,[1,0,0],.55],
    ['AFTER',20,40,...root.slice(3)]]);
  assert.deepEqual(a.widths,[4,2]);
  for(const [target,id,scope] of [[a,12,['form']],[b,9,[]]]){
    assert.deepEqual(target.diagnostics.map(q=>q.slice(0,3)),[
      ['pdf-content.unmatched-restore',[id,0],scope],
      ['pdf-content.unclosed-save',[id,0],scope]]);
  }
  assert.deepEqual(c.diagnostics,[]);
  assert.deepEqual(c.text,[root]);
  save('state',{stack,pages});
});
