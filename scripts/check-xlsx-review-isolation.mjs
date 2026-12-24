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
import { buildId, installed } from './document-check.mjs';
import assert from 'node:assert/strict';
import {mkdirSync,writeFileSync,readFileSync} from 'node:fs';
import {resolve,join} from 'node:path';
import {createHash} from 'node:crypto';
import {test} from 'node:test';
import {fixture,first,second,set,sheet,ledger,formula,source} from './xlsx-review-fixtures.mjs';
const { createXlsxDocumentSession: open } = await installed('growth.document.xlsx/dist/engine/xlsxRuntime/session.js');
const { CompatibilitySession } = await installed('document/dist/compatibility.js');
const { workbookPolicy } = await installed('growth.document.xlsx/dist/engine/xlsxRuntime/compatibility/profiles.js');
const out=resolve(process.argv[2]);
mkdirSync(out,{recursive:true});
const digest=data=>createHash('sha256').update(data).digest('hex');
const build=buildId();
const read=(book,selector)=>book.readWorkbookView({view:'xlsx-agent-ast',selector:{sheetId:sheet,...selector}}).xlsx;
const cell=(book,cell,sheetId=sheet)=>read(book,{scope:'cell',sheetId,cell}).cell;
function sample(t,key,bytes=fixture(key),options={}) {
  const path=join(out,t.name+'.xlsx');
  writeFileSync(path,bytes);
  const book=open(path,readFileSync(path),{preview:false,...options});
  t.after(()=>book.close());
  const events=[];
  const report=(label,data)=>{
    events.push({label,data,status:book.state()});
    writeFileSync(join(out,t.name+'.json'),JSON.stringify({build,input:digest(bytes),events},null,2));
    assert.equal(digest(readFileSync(path)),digest(bytes));
  };
  const reviews=new CompatibilitySession();
  const adapter={version:'xlsx-interop/2',targets:[first,second],review:(native,request)=>native.reviewWorkbook(request)};
  const query=(review,signal,policy=workbookPolicy,extra={})=>reviews.review('xlsx',book,adapter,policy,
    {origin:{source:'active',revision:book.state().generation,binding:'test-'+t.name,version:digest(bytes)},review,...extra},signal);
  return {book,report,query};
}
for(const [name,key] of [['save-policy','spelling'],['CM-03','prefix']])test(name,async t=>{
  if(key==='prefix'&&!process.env.MOKREW_XLSX_EVIDENCE)return t.skip('Requires the original incoming/Prefix07.xlsx');
  const {book,report,query}=sample(t,key);
  const conflict={rule:'functions',behavior:'conflicting-target',basis:'observed',evidence:'control/other'};
  const inject=target=>[...workbookPolicy(target),conflict,{rule:'functions',basis:'standard',behavior:'standard'}];
  const request={stage:'save',object:sheet+'!B1:D1'};
  const before=book.ast();
  await assert.rejects(query({stage:'copy',targets:[{...first,purpose:'compatible-copy'}]}));
  await assert.rejects(query({...request,targets:[{...first,purpose:'compatible-copy'}]}));
  await assert.rejects(query(request,undefined,workbookPolicy,{destination:'ignored.xlsx'}));

  const observed=await query(request),ambiguous=await query(request,undefined,inject);
  assert.deepEqual(observed.results.map(r=>r.target),[first,second]);
  assert.equal(Object.hasOwn(observed,'copy'),false);
  assert.deepEqual(observed,await query({...request,targets:[first,second]}));
  assert.notEqual(observed.results[0].decisions.find(d=>d.rule==='functions').behavior,
    observed.results[1].decisions.find(d=>d.rule==='functions').behavior);
  for(const row of ambiguous.results){
    assert.ok(row.issues.some(i=>i.code==='rule-conflict'&&i.object==='functions'));
    assert.equal(row.decisions.find(d=>d.rule==='functions').behavior,'standard');
  }
  const unknown=await query({...request,targets:[{...second,version:'unknown'}]});
  assert.ok(unknown.results[0].decisions.every(d=>d.basis!=='observed'));
  assert.equal(book.ast(),before);
  report('observations',{observed,ambiguous,unknown});
});
test('CM-05',async t=>{
  const {book,query,report}=sample(t,'manual');
  book.apply(set('A1',4172));
  const snapshot=()=>({state:book.state(),b:cell(book,'B1'),c:cell(book,'C1'),calc:read(book,{scope:'calculation',cell:'C1'}),
    workbook:book.ast().workbook.calculation});
  const before=snapshot(),root=book.ast();
  const trial=(target,viewId,signal)=>query({stage:'calculate',viewId,object:sheet+'!B1:C1',targets:[target]},signal);
  const cancel=new AbortController(),order=[];
  let release;
  const deferred=new Promise(resolve=>{release=resolve});
  const prior=trial(first,'left',cancel.signal).then(()=>assert.fail(),async e=>{
    await deferred;assert.equal(e.name,'AbortError');order.push('left-aborted');
  });
  const running=trial(second,'right');
  cancel.abort();
  const right=await running;order.push('right');release();await prior;
  const superseded=trial(second,'left').then(()=>assert.fail(),e=>assert.equal(e.code,'DOCUMENT_STALE_REVIEW'));
  const left=await trial(first,'left');await superseded;
  for(const item of [left,right]){
    const decisions=item.results[0].decisions;
    assert.equal(JSON.parse(decisions.find(d=>d.rule.endsWith('!C1')).behavior).value,8346);
    assert.equal(JSON.parse(item.results[0].environment).pending,true);
  }
  assert.notEqual(left.results[0].key,right.results[0].key);
  assert.deepEqual(order,['right','left-aborted']);
  const after=snapshot();
  assert.deepEqual(before,after);assert.equal(book.ast(),root);
  assert.equal(after.b.value,418);assert.equal(after.c.value,836);
  report('windows',{before,after,left,right,order});
});
test('XB-01',t=>{
  const {book,report}=sample(t,'pages',undefined,{paged:true});
  const target={scope:'range',range:'A8192:B8192'};
  const first=read(book,target),second=read(book,target);
  report('materialization',{first,second});
  assert.equal(first.sourceState,'unloaded');assert.equal(second.sourceState,'loaded');
  assert.deepEqual(first.items,second.items);assert.ok(first.items.length);
});
test('XC-04',t=>{
  const {book,report}=sample(t,'manual');
  const update=cmd=>book.apply(cmd);
  update({kind:'workbook.addSheet',name:'Follow'});
  update({kind:'workbook.setCalculation',mode:'auto'});
  update(formula('A1','Data!B1+1',ledger));
  update({kind:'workbook.setCalculation',mode:'manual'});
  update(set('A1',10));
  const check=(label,b,a)=>{
    const data=cell(book,'B1'),follow=cell(book,'A1',ledger);
    report(label,{data,follow,calculation:book.ast().workbook.calculation});
    assert.deepEqual([data.value,follow.value],[b,a]);
  };
  check('pending',418,419);update({kind:'sheet.recalculate',sheetId:ledger});
  check('local',418,12);assert.equal(cell(book,'B1').calculationIssue.code,'MANUAL');
  update({kind:'workbook.recalculate'});check('global',11,12);
  assert.equal(book.ast().workbook.calculation.mode,'manual');
  assert.equal(book.ast().workbook.calculation.calculationCompleted,true);
});
for(const [tag,key] of [['XF-09','restricted'],['XF-10','errors'],['XF-11','tiny']])test(tag,t=>{
  const {book,report}=sample(t,key);
  const snapshot=()=>({a:cell(book,'A1'),b:cell(book,'B1'),c:cell(book,'C1'),
    direct:read(book,{scope:'precedents',cell:'B1'}),state:book.state()});
  const inspect=label=>{
    const before=snapshot(),ast=book.ast();
    const text=before.b.formula.text;
    const risk=read(book,{scope:'compatibility'}).items.find(item=>item.cell==='B1');
    assert.equal(risk.source,text);
    assert.ok(risk.issues.some(issue=>issue.risk==='unrecognized-name'));
    for(const mode of ['incremental','full']){
      const {bytes}=book.compile({mode,inspectCompatibility:true});
      const isolated=open('candidate.xlsx',bytes,{preview:false});
      try{
        const cells=()=>['B1','C1'].map(c=>{
          const v=cell(isolated,c);
          return [v.formula.text,v.valueKind,v.value];
        });
        const expected=[before.b,before.c].map(v=>[v.formula.text,v.valueKind,v.value]);
        assert.deepEqual(cells(),expected);
        if(label==='inactive')isolated.apply(set('A1',1));
        const active=cells();
        if(key==='errors'){assert.equal(active[0][2],'#NUM!');assert.equal(active[1][2],77)}
        if(key==='tiny'){assert.ok(active[0][2]>0);assert.equal(active[1][2],true)}
        if(key==='restricted')assert.equal(active[0][2],3*0.1);
        // Compare one non-equivalent alternative under the same condition,
        // including an error-code distinction and a sub-display precision tail.
        const alternative={errors:'(105-0)/0*360/(45100-45000)',restricted:'INT(0.3/0.1)*0.1',tiny:'1-FDIST(1E-20,2,2)'}[key];
        isolated.apply(formula('B1','IF(A1=1,'+alternative+',-1)'));
        const compared=cells();
        assert.notDeepEqual(active[0].slice(1),compared[0].slice(1));
        if(key==='tiny')assert.notEqual(active[1][2],compared[1][2]);
        isolated.undo();assert.deepEqual(cells(),active);
        report(label+'-'+mode,{before,risk,active,compared});
      }finally{isolated.close()}
    }
    assert.equal(book.ast(),ast);assert.deepEqual(snapshot(),before);
  };
  inspect('inactive');book.apply(set('A1',1));inspect('active');
});
