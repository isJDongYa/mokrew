import assert from 'node:assert/strict';
import {mkdirSync,writeFileSync,readFileSync} from 'node:fs';
import {resolve,join} from 'node:path';
import {createHash} from 'node:crypto';
import {test} from 'node:test';
import {fixture,first,second,set,sheet,ledger,formula,source} from './xlsx-review-fixtures.mjs';
import {createXlsxDocumentSession as open} from '../dist/tree/node_modules/@mokrew/growth.document.xlsx/dist/engine/xlsxRuntime/session.js';
import {CompatibilitySession} from '../dist/tree/node_modules/@mokrew/document/dist/compatibility.js';
import {workbookPolicy} from '../dist/tree/node_modules/@mokrew/growth.document.xlsx/dist/engine/xlsxRuntime/render/workbookTarget.js';
import {planCompatibility, sameCopyResult} from '../dist/tree/node_modules/@mokrew/growth.document.xlsx/dist/engine/xlsxRuntime/ast/compatibility.js';
import {calculateXlsxModel} from '../dist/tree/node_modules/@mokrew/growth.document.xlsx/dist/engine/xlsxRuntime/spreadsheet/formulaCalculation.js';

const out=resolve(process.argv[2]);
mkdirSync(out,{recursive:true});
const digest=data=>createHash('sha256').update(data).digest('hex');
const build=readFileSync('dist/tree/tree-lock.sha256','utf8').trim();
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
  const adapter={version:'xlsx-interop/2',review:(native,request)=>native.reviewWorkbook(request)};
  const query=(review,signal,policy=workbookPolicy,extra={})=>reviews.review('xlsx',book,adapter,policy,
    {origin:{source:'active',revision:book.state().generation,binding:'test-'+t.name,version:digest(bytes)},review,...extra},signal);
  return {book,report,query};
}
test('CM-03',async t=>{
  const {book,report,query}=sample(t,'prefix');
  const conflict={rule:'functions',behavior:'conflicting-target',basis:'observed',evidence:'control/other'};
  const inject=target=>[...workbookPolicy(target),conflict,{rule:'functions',basis:'standard',behavior:'standard'}];
  const request={stage:'save',targets:[first,second],object:sheet+'!B1:D1'};
  const before=book.ast();
  const observed=await query(request),ambiguous=await query(request,undefined,inject);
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
    const plan=planCompatibility(ast);
    assert.equal(plan.commands.length,1);
    const calc=calculateXlsxModel(ast.workbook,ast.worksheets,ast.sharedStrings,{snapshot:true});
    const pairs=plan.branches.map(({source,replacement})=>({source,replacement,
      original:calc.previewAt(sheet,'B1',source).value,variant:calc.previewAt(sheet,'B1',replacement).value}));
    assert.ok(pairs.some(row=>!sameCopyResult(row.original,row.variant)));
    assert.throws(()=>book.compile({target:'compatible-copy'}),{code:'XLSX_UNSAFE_COMPATIBLE_COPY',reason:'different'});
    assert.equal(book.ast(),ast);assert.deepEqual(snapshot(),before);
    const isolated=open('candidate.xlsx',fixture(key),{preview:false});
    try{
      isolated.apply(set('A1',1));
      const old=[cell(isolated,'B1'),cell(isolated,'C1')];
      isolated.apply(plan.commands[0]);
      const candidate=[cell(isolated,'B1'),cell(isolated,'C1')];
      report(label,{before,pairs,old,candidate});
      assert.notDeepEqual([old[0].valueKind,old[0].value],[candidate[0].valueKind,candidate[0].value]);
      if(key==='errors')assert.equal(old[1].value,77);
      if(key==='tiny')assert.notEqual(old[1].value,candidate[1].value);
      assert.deepEqual(snapshot(),before);
    }finally{isolated.close()}
  };
  inspect('inactive');book.apply(set('A1',1));inspect('active');
  const number=value=>({kind:'number',value});
  for(const [x,y] of [[1e-20,0],[1,1+Number.EPSILON],[0.1+0.2,0.3]]){
    assert.equal(x.toFixed(4),y.toFixed(4));assert.equal(sameCopyResult(number(x),number(y)),false);
  }
  assert.equal(sameCopyResult({kind:'error',code:'#NUM!'},{kind:'text',value:'#NUM!'}),false);
});
