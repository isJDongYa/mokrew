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
import { compile, engine, out, parse, read, sample, save, sha, verifier } from './support/runtime.mjs';
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { writeFileSync, readFileSync } from 'node:fs';
import { join } from 'node:path';

const {createPdf2DocumentSession:open,previewPdfDocumentAstCommand:preview}=await engine('editing/pdfDocumentSession');
const source=file=>open(file,sample(file));
const fields=ast=>Object.fromEntries(read(ast,{scope:'fields',limit:100}).items.map(f=>[f.name,f]));
const fill=(fieldName,value)=>({operation:'setFormFieldValue',fieldName,value});
const ann=(ast,page)=>read(ast,{scope:'annotations',page,limit:100}).items.map(i=>i.annotation);
const inspect=(file,code)=>JSON.parse(execFileSync(verifier,['-c','import sys,pikepdf as p,json\nd=p.open(sys.argv[1],attempt_recovery=False)\nassert not d.check_pdf_syntax()\n'+code,file],{encoding:'utf8'}));
function apply(s,edit){
  const before=s.ast(),plan=preview(before,edit);
  assert.equal(before,s.ast());
  s.apply(edit);
  const after=s.ast();
  assert.notEqual(before,after);
  assert.deepEqual(plan.pages.map(p=>p.pageRef),after.pages.map(p=>p.pageRef));
  s.undo();assert.equal(s.ast(),before);
  s.redo();assert.equal(s.ast(),after);
  return after;
}
function blocked(s,edit,problem){
  const before=s.ast(),hash=sha(compile(before));
  assert.throws(()=>s.apply(edit),problem);
  assert.equal(s.ast(),before);
  assert.equal(sha(compile(s.ast())),hash);
}
function reopen(s,tag) {
  const file=join(out,tag+'.pdf');
  const bytes=compile(s.ast(),{mode:'full',preservePageTree:false});
  writeFileSync(file,bytes);s.close();
  const ast=parse(readFileSync(file));
  assert.deepEqual(ast.model.objectReferences.unresolved,[]);
  return {ast,file,digest:sha(bytes)};
}

const xfdf=await engine('document/pdfXfdf');
const rules='pdf-core-mokrew-k157-rules-20261214-b4c1.pdf',cycle='pdf-core-mokrew-k157-cycle-20261214-c36e.pdf';
const form='pdf-14-form-tree-and-validation.pdf';
const date='pdf-ui-form-date-calculation-20261210.pdf';
const cached='pdf-73-saved-calculated-fields.pdf';
const remove=(...fieldIds)=>({operation:'deleteFormFields',fieldIds});
test('PDF-K-157/159 strict numeric range, reversed order, dependent calculations and native reset survive a rename',()=>{
  const s=source(rules),initial=fields(s.ast());
  assert.ok(initial.SUM.calculation.order>initial.AVG.calculation.order);
  assert.ok(initial.SUM.calculation.step<initial.AVG.calculation.step);
  apply(s,{operation:'updateFormField',fieldId:initial.a.id,partialName:'amount'});
  blocked(s,remove(initial.a.id),/SUM/);
  blocked(s,fill('amount','2000.25'),/数字/);
  blocked(s,{operation:'batch',edits:[fill('b','100'),fill('amount','-2')]},/数字/);
  const result=fields(apply(s,fill('amount','1234')));
  assert.deepEqual([result.SUM.value,result.AVG.value,result.PRD.value],['1230','613','-4936']);
  blocked(s,fill('b','oops'),/numeric/);
  const {ast,file,digest}=reopen(s,'amount');
  const {serializePdfXfdfFields:serialize}=xfdf;
  const output=serialize(Object.values(fields(ast)));
  assert.match(output,/name="amount"/);
  assert.doesNotMatch(output,/name="a"/);
  const report=inspect(file,`
f={str(o.T):o for o in d.Root.AcroForm.Fields}
assert [str(t) for t in f['amount'].A.Fields]==['amount','b']
assert str(f['SUM'].AA.C.JS)=='AFSimple_Calculate("SUM",["amount","b"]);'
assert b'($1,230.00) Tj' in f['SUM'].AP.N.read_bytes()
assert str(f['AVG'].V)=='613'
print(json.dumps({k:str(v.V) for k,v in f.items()}))`);
  const next=open('amount.pdf',readFileSync(file));
  const reset=fields(apply(next,{operation:'resetForm',fieldNames:['amount']}));
  assert.deepEqual([reset.amount.value,reset.SUM.value,reset.AVG.value],['2.5','-1.5','-2.75']);
  apply(next,remove(...Object.values(reset).map(f=>f.id)));
  const empty=reopen(next,'empty');
  assert.deepEqual(fields(empty.ast),{});
  assert.equal(inspect(empty.file,`
assert not d.Root.AcroForm.Fields and not d.Root.AcroForm.CO
assert not any(p.get('/Annots') for p in d.pages)
print('true')`),true);
  save('native-calculations',{digest,report,steps:[initial.SUM.calculation,initial.AVG.calculation],empty:empty.digest});
});
test('PDF-K-157 cycles reject affected writes, unknown actions stay inert, date failure restores the whole transaction',()=>{
  const cyc=source(cycle),a=cyc.ast();
  assert.deepEqual(['SUM','AVG'].map(key=>fields(a)[key].calculation.status),['cycle-or-dependent','cycle-or-dependent']);
  assert.deepEqual(compile(a),sample(cycle));
  blocked(cyc,fill('a','9'),/循环/);cyc.close();
  const s=source(cached),f=fields(s.ast());
  assert.equal(f.cachedTotal.calculation.status,'unsupported');
  apply(s,fill('quantity','1234'));
  const {ast,digest}=reopen(s,'cached');
  assert.deepEqual(fields(ast).cachedTotal.additionalActions,f.cachedTotal.additionalActions);
  assert.equal(fields(ast).cachedTotal.value,'18.30');
  const d=source(date);
  blocked(d,{operation:'batch',edits:[fill('units_a','7'),fill('inspection_date','2025-02-29')]},/date/);
  apply(d,fill('inspection_date','2028-02-29'));
  assert.equal(fields(reopen(d,'date').ast).inspection_date.value,'2028-02-29');
  save('inert',{digest,cycle:fields(a).SUM.calculation,unsupported:fields(ast).cachedTotal.calculation});
});
test('PDF-K-159 cross-page move updates widget ownership, deletion prunes the final child, undo restores identity',()=>{
  const s=source(form),start=fields(s.ast()),station=start.station,widget=station.widgets[0];
  const move={operation:'updateFormField',pageNumber:1,fieldId:station.id,widgetId:widget.id,targetPageNumber:2,x:30,y:140,width:176,height:22};
  blocked(s,{...move,targetPageNumber:4},/不存在/);
  blocked(s,{...move,x:540},/范围/);
  apply(s,move);
  const {file,ast,digest}=reopen(s,'moved');
  assert.deepEqual(fields(ast).station.widgets.map(w=>[w.pageNumber,w.rect]),[[2,[30,140,206,162]]]);
  assert.equal(inspect(file,`
field=next(f for f in d.Root.AcroForm.Fields if str(f.T)=='station')
widget=field.Kids[0] if '/Kids' in field else field
assert widget.P.objgen==d.pages[1].objgen
assert [sum(a.objgen==widget.objgen for a in page.Annots) for page in d.pages]==[0,1]
print('true')`),true);
  const d=open('moved.pdf',readFileSync(file));
  apply(d,remove(fields(d.ast())['inspection.memo'].id,fields(d.ast()).station.id));
  const after=reopen(d,'removed');
  const names=Object.keys(fields(after.ast));
  assert.deepEqual(names,Object.keys(start).filter(name=>!['station','inspection','inspection.memo'].includes(name)));
  save('ownership',{digest,remaining:names,after:after.digest});
});
