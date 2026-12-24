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
import { installed } from '../document-check.mjs';
import { compile, engine, out, parse, read, sample, save, sha, verifier } from './support/runtime.mjs';
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { writeFileSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import { execFileSync } from 'node:child_process';

const { createPdfIncrementalUpdate:append } = await installed('document/dist/pdf/document/pdfIncrementalUpdate.js');
const { collectPdfPages } = await installed('document/dist/pdf/document/pdfPageTree.js');
const {createPdf2DocumentSession:open}=await engine('editing/pdfDocumentSession');
const file='pdf-35-canal-survey-page-tree.pdf',source=sample(file);
const original=parse(source);
const ref=objectNumber=>({kind:'ref',objectNumber,generationNumber:0});
const dict=entries=>({kind:'dict',entries});
const write=(file,data)=>{const path=join(out,file);writeFileSync(path,data);return readFileSync(path)};
const strict=bytes=>parse(bytes,{strictPageTree:true});
function inspect(ast) {
  const m=ast.model;
  function count(target,parent) {
    const node=m.resolve(target);
    if (parent) assert.deepEqual(node.entries.Parent,parent);
    if (node.entries.Type.value==='Page') return 1;
    const result=m.resolve(node.entries.Kids).reduce((total,kid)=>total+count(kid,target),0);
    assert.equal(m.resolve(node.entries.Count),result);
    return result;
  }
  assert.equal(count(m.catalog.entries.Pages),ast.pages.length);
  return ast.pages.map(p=>({
    ref:p.pageRef,parent:p.dict.entries.Parent,inherited:p.inheritance.attributes.Resources.inherited,
    font:m.resolve(m.resolve(p.resources.entries.Font).entries.F1).entries.BaseFont.value,
    media:p.mediaBox,crop:p.cropBox,rotation:p.rotation,
    text:read(ast,{scope:'text',page:p.pageNumber}).items.map(i=>i.text)
  }));
}
function facts(rows) {
  return rows.map(({font,media,crop,rotation,text})=>({font,media,crop,rotation,text}));
}
function verifyMove(input,tag,from,to,siblings) {
  const session=open(file,input),first=session.ast(),before=inspect(first),wanted=[...before];
  assert.deepEqual(before.map(r=>r.font),['Times-Roman','Courier','Helvetica']);
  assert.deepEqual(before.map(r=>r.inherited),[true,false,true]);
  wanted.splice(to-1,0,...wanted.splice(from-1,1));
  assert.deepEqual(session.serialize(),input);
  const action=session.apply({operation:'movePage',pageNumber:from,position:to});
  assert.equal(action.changed,true);
  const next=session.ast(),after=inspect(next);
  assert.deepEqual(facts(after),facts(wanted));
  assert.deepEqual(after.map(row=>row.ref),wanted.map(row=>row.ref));
  if (siblings) {
    assert.deepEqual(after,wanted);
    assert.deepEqual(next.model.resolve(ref(7)).entries.Kids,ref(23));
    assert.deepEqual(next.model.resolve(ref(23)),[ref(11),ref(19)]);
    assert.deepEqual(next.model.resolve(ref(7)).entries.Count,ref(24));
    if (input===source) assert.deepEqual([...next.pendingObjects.keys()],['23 0']);
  }
  session.undo();
  assert.equal(session.ast(),first);
  assert.deepEqual(session.serialize(),input);
  session.redo();
  assert.equal(session.ast(),next);
  const incremental=write(tag+'-incremental.pdf',session.serialize());
  const full=write(tag+'-full.pdf',compile(next,{mode:'full'}));
  session.close();
  assert.deepEqual(incremental.subarray(0,input.length),input);
  const reopened=strict(incremental),rebuilt=strict(full);
  assert.deepEqual(inspect(reopened),after);
  assert.deepEqual(facts(inspect(rebuilt)),facts(after));
  for (const copy of [reopened,rebuilt]) assert.equal(copy.pageTreeRepairs.length,0);
  const external=JSON.parse(execFileSync(verifier,['-c',[
    'import json,sys,pikepdf',
    'reports=[]',
    'for source in sys.argv[1:]:',
    ' with pikepdf.open(source,attempt_recovery=False) as d:',
    '  assert not d.check_pdf_syntax()',
    '  reports.append([str(p.Resources.Font.F1.BaseFont)[1:] for p in d.pages])',
    'print(json.dumps(reports))'
  ].join('\n'),join(out,tag+'-incremental.pdf'),join(out,tag+'-full.pdf')],{encoding:'utf8'}));
  for (const fonts of external) assert.deepEqual(fonts,after.map(p=>p.font));
  return {input:sha(input),before,after,incremental:sha(incremental),full:sha(full),external,changed:[...next.pendingObjects.keys()]};
}
test('PDF-S02-013 preserve branch inheritance for a sibling swap and effective values across branches',()=>{
  const siblings=verifyMove(source,'siblings',2,1,true);
  const cross=verifyMove(source,'cross',1,3,false);
  const nullable=append(original.model,{objects:[
    {ref:ref(21),value:dict({...original.model.resolve(ref(21)).entries,Parent:null})},
    {ref:ref(19),value:dict({...original.model.resolve(ref(19)).entries,Resources:null,CropBox:null,Rotate:null})}
  ]});
  const inherited=verifyMove(write('null-parent.pdf',nullable),'inherited',1,3,false);
  save('moves',{siblings,cross,inherited});
});
test('PDF-S02-014 reject exact ancestor edge in strict mode, preserve the array owner in explicit recovery',()=>{
  const circular=write('ancestor.pdf',append(original.model,{objects:[
    {ref:ref(23),value:[ref(19),ref(11),ref(21)]}
  ]}));
  const raw=parse(circular,{repairPageTree:false});
  const failures=[];
  function failure(error) {
    assert.equal(error.code,'pdf-pages.back-edge');
    assert.equal(error.objectRef,'7:0');
    assert.equal(error.targetRef,'21:0');
    assert.equal(error.index,2);
    assert.equal(error.kidsRef,'23:0');
    failures.push({message:error.message,...error});
    return true;
  }
  assert.throws(()=>strict(circular),failure);
  assert.throws(()=>collectPdfPages(raw.model.objects,raw.model.catalog),failure);
  const recovered=parse(circular),overview=read(recovered,{scope:'overview'});
  assert.equal(overview.pageCount,3);
  assert.deepEqual(recovered.pages.map(p=>p.pageRef.objectNumber),[19,11,9]);
  assert.deepEqual(overview.syntax.repairs.pages,[{objectRef:'7:0',omitted:[{index:2,targetRef:'21:0'}],declaredCount:2,recoveredCount:2}]);
  assert.deepEqual(compile(recovered),circular);
  assert.deepEqual(recovered.model.resolve(ref(7)).entries.Kids,ref(23));
  assert.deepEqual(recovered.model.resolve(ref(23)),[ref(19),ref(11)]);
  assert.deepEqual(raw.model.resolve(ref(23)),[ref(19),ref(11),ref(21)]);
  const moved=verifyMove(circular,'repaired',2,1,true);
  save('repair',{source:sha(source),failures,repairs:overview.syntax.repairs.pages,moved});
});

test('PDF-S02-014 one diagnostic can own two frozen repair writes without inventing a page',()=>{
  const m=original.model,edits=[
    {ref:ref(23),value:[ref(21),ref(19),ref(11)]},
    {ref:ref(7),value:dict({...m.resolve(ref(7)).entries,Count:3})},
    {ref:ref(21),value:dict({...m.resolve(ref(21)).entries,Count:4})}
  ];
  const input=write('cycle-count.pdf',append(m,{objects:edits}));
  const ast=parse(input);
  assert.equal(ast.pageTreeRepairs.length,2);
  assert.equal(ast.repairObjects.length,3);
  assert.ok(Object.isFrozen(ast.repairObjects)&&ast.repairObjects.every(item=>Object.isFrozen(item)));
  assert.throws(()=>ast.repairObjects.push({}),TypeError);
  assert.deepEqual(compile(ast),input);
  assert.equal(inspect(ast).length,3);
  const session=open('counts.pdf',input);
  session.apply({operation:'movePage',pageNumber:2,position:1});
  session.undo();
  assert.deepEqual(session.serialize(),input);
  session.redo();
  const saved=write('cycle-count-repaired.pdf',session.serialize());
  session.close();
  const reopened=strict(saved);
  assert.equal(reopened.pageTreeRepairs.length,0);
  assert.deepEqual(inspect(reopened).map(p=>p.ref.objectNumber),[11,19,9]);
  const rootOnly=append(m,{objects:[{ref:ref(21),value:dict({...m.resolve(ref(21)).entries,Kids:[ref(21)]})}]});
  const faults=[];
  for(const reader of [parse,strict]) assert.throws(()=>reader(rootOnly),error=>{
    assert.equal(error.code,'pdf-pages.back-edge');
    assert.equal(error.objectRef,'21:0');
    assert.equal(error.targetRef,'21:0');
    assert.equal(error.index,0);
    faults.push(error.message);
    return true;
  });
  save('counts',{input:sha(input),saved:sha(saved),faults,repairs:ast.source.pageTreeRepairs,
    writes:ast.repairObjects.map(update=>update.ref)});
});
