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
import { packageFile } from './document-check.mjs';
import { test } from 'node:test';
import assert from 'node:assert/strict';
import {join} from 'node:path';
import {pathToFileURL} from 'node:url';
import {createRequire} from 'node:module';
const root=process.cwd();
const req=createRequire(join(root,'package.json'));
const {zipSync,unzipSync}=req('fflate');
const toolsPath=packageFile('');
const {createXlsxDocumentSession:open,createEmptyXlsxDocumentSession:blank}=await import(pathToFileURL(join(toolsPath,'growth.document.xlsx/dist/engine/xlsxRuntime/session.js')));
const sid='workbook:sheet:1';
const set=(cell,value,sheet=sid)=>({kind:'sheet.setCell',cell,value,sheet});
const formula=(cell,text,sheet=sid)=>({...set(cell,null,sheet),formula:{kind:'normal',text}});
const run=(s,...commands)=>s.apply({kind:'document.batch',commands});
const read=(s,selector)=>s.readWorkbookView({view:'xlsx-agent-ast',selector}).xlsx;
const cell=(s,cell,sheetId=sid)=>read(s,{scope:'cell',cell,sheetId}).cell;
const val=(b,address,sheet)=>cell(b,address,sheet).value;
const grid=(s,row=1,count=4,column=1,width=5,sheet=sid)=>s.readWorkbookView({view:'grid',sheet,rowStart:row,rowCount:count,columnStart:column,columnCount:width}).rows.flatMap(r=>r.cells);
const bytes=(s,mode='incremental')=>s.compile({mode}).bytes;
const reopen=(s,options)=>open('roundtrip.xlsx',s.serialize(),options);
const makeGrid=(N=3400,row=(i)=>'<row r="'+i+'"><c r="A'+i+'"><v>'+i+'</v></c></row>')=>{
 const z=unzipSync(blank().serialize());
 const body=Array.from({length:N},(_,i)=>row(i+1)).join('');
 z['xl/worksheets/sheet1.xml']=Buffer.from('<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>'+body+'</sheetData></worksheet>');
 return Buffer.from(zipSync(z,{level:1}));
};

const values=(s,...cells)=>cells.map(c=>val(s,c));
const base=()=>{const s=blank();run(s,set('A1',2),formula('B1','A1*5'));return s};
const copy={kind:'sheet.copyCell',sourceSheetId:sid,destinationSheetId:sid,sourceCell:'B1',destinationCell:'C1',paste:'values'};
const summary=(s,ranges,options={})=>s.readWorkbookView({view:'selection-summary',sheet:sid,ranges,...options});

test('K2-001/003 automatic batch reads calculation checkpoints and rolls back as one edit',()=>{
  for(const op of [copy,{...copy,kind:'sheet.copyRange',sourceCell:undefined,range:'B1:B2'}]){
    const s=base();
    const before=s.state();
    const batch={kind:'document.batch',commands:[set('A1',4),op]};
    const plan=s.prepare(batch);
    assert.deepEqual(s.state(),before);
    const edit=s.commit(plan.token);
    assert.deepEqual(edit.calculations.map(c=>c.evaluatedFormulas),op.kind==='sheet.copyCell'?[1,0]:[1,1]);
    for(const b of [s,reopen(s),open('full.xlsx',bytes(s,'full'))])assert.deepEqual(values(b,'A1','B1','C1'),[4,20,20]);
    assert.equal(s.undo(),true);
    assert.deepEqual(values(s,'A1','B1','C1'),[2,10,null]);
    const pin=s.state();
    assert.throws(()=>run(s,...batch.commands,set('XFE1',3)));
    assert.deepEqual(s.state(),pin);
    assert.equal(s.redo(),true);
    assert.equal(val(s,'C1'),20);
    s.apply({kind:'workbook.setCalculation',mode:'manual'});
    assert.throws(()=>run(s,set('A1',6),op),{code:'XLSX_VALUE_UNAVAILABLE',commandIndex:1});
    assert.equal(val(s,'A1'),4);
  }
});
test('K2-002 formula sort sees preceding edits before key extraction',()=>{
  const s=blank();
  run(s,...[3,2,1].flatMap((v,i)=>[set('A'+(i+1),v),formula('B'+(i+1),'A'+(i+1)+'+1')]));
  run(s,set('A1',-1),{kind:'sheet.sortRange',sheetId:sid,range:'A1:B3',keys:[{column:2,order:'ascending'}]});
  for(const b of [s,reopen(s)])assert.deepEqual(values(b,'A1','A2','A3','B1','B2','B3'),[-1,1,2,0,2,3]);
  s.undo();
  assert.deepEqual(values(s,'B1','B2','B3'),[4,3,2]);
});
test('K2-004/005/006 OOXML text round trips reversibly and invalid inputs are atomic',()=>{
  const strings=['\0','a\u0003b','甲\r乙','x\r\ny','\n\t','a _x0041_ _x005F_ _x0003_','🪐e\u0301','\ufffe'];
  for(const paged of [false,true]){
    const s=open('p.xlsx',makeGrid(3600),{paged});
    run(s,...strings.map((text,i)=>set('B'+(i+1),text)));
    const t=reopen(reopen(s,{paged}),{paged});
    strings.forEach((text,i)=>assert.equal(val(t,'B'+(i+1)),text));
    for(const bad of ['\ud800','\udfff']){
      const pin=s.state();
      assert.throws(()=>run(s,set('A1',11),set('B1',bad)),{code:'XLSX_INVALID_ARGUMENT'});
      assert.deepEqual(s.state(),pin);
    }
  }
  const s=blank();
  run(s,formula('A1','CHAR(2)'),formula('A2','UNICHAR(3)'),formula('A3','A1&"_x0002_"'));
  const t=reopen(s);
  assert.deepEqual(values(t,'A1','A2','A3'),['\x02','\x03','\x02_x0002_']);
  t.apply({kind:'workbook.recalculate'});
  assert.equal(val(reopen(t),'A3'),'\x02_x0002_');
});
test('K2-007 late rollback cannot replace a newer generation',()=>{
  const s=blank();s.apply(set('A1',0));
  const handle=s.applyDerived(set('A1',1));
  s.apply(set('B1',7));
  const pin=s.state();handle.rollback();handle.rollback();
  assert.deepEqual(s.state(),pin);
  assert.equal(val(s,'B1'),7);assert.equal(s.historyInfo().redo,0);
  assert.ok(s.undo());assert.ok(s.redo());assert.equal(val(s,'B1'),7);
});
test('K2-008/009/016 changes survive history trimming, undo, redo and branching',()=>{
  const s=blank();s.apply(set('A1',1));s.apply(set('A2',2));
  for(const action of ['undo','redo','undo']){
    assert.ok(s[action]());
    const page=read(s,{scope:'changes'});
    assert.equal(page.direction,action);
    assert.deepEqual(page.items,['xlsx:cell:'+sid+':A2']);
  }
  const old=s.state();
  s.apply(set('B1',34));assert.throws(()=>s.changes(old),{code:'XLSX_STALE_REVISION'});
  for(const historyByteLimit of [0,10,100000]){
  const t=blank('p.xlsx',{historyByteLimit});
  const edit=run(t,...Array.from({length:120},(_,i)=>set('A'+(2*i+1),i)));
  assert.equal(t.historyInfo().undo,historyByteLimit===100000?1:0);
  const items=[];
  let offset=0;
  do{
    const page=read(t,{scope:'changes',offset,limit:19});
    items.push(...page.items);offset=page.nextOffset;
  }while(offset!=null);
  assert.equal(items.length,edit.summary.nodeCount);
  assert.equal(new Set(items).size,120);
  }
});
test('K2-010/048/049 save requires a live compilation receipt and reports both baselines',()=>{
  const s=base(),old=s.compile().revision;
  assert.throws(()=>s.restoreCleanCursor(),{code:'XLSX_STALE_REVISION'});
  s.apply(set('A1',7));
  for(const receipt of [old,{generation:old.generation},undefined,s.state(),base().compile().revision])
    assert.throws(()=>s.acceptSaved(receipt),{code:'XLSX_STALE_REVISION'});
  assert.equal(s.state().dirty,true);
  s.apply({kind:'workbook.addSheet',name:'Test'});
  const first=s.compile();
  s.acceptSaved(first.revision);
  assert.equal(s.state().dirty,false);
  assert.throws(()=>s.acceptSaved(first.revision),{code:'XLSX_STALE_REVISION'});
  s.apply(set('A1',4,s.ast().workbook.sheets[1].id));
  const second=s.compile(),before=unzipSync(first.bytes),after=unzipSync(second.bytes);
  const changed=[...new Set([...Object.keys(before),...Object.keys(after)])].filter(k=>
    !before[k]||!after[k]||!Buffer.from(before[k]).equals(after[k])).sort();
  assert.deepEqual(second.report.changedSinceSaved,changed);
  assert.ok(!changed.includes('xl/worksheets/sheet1.xml'));
  assert.ok(second.report.changed.includes('xl/worksheets/sheet1.xml'));
  assert.deepEqual(s.serialize(),second.bytes);
});
test('K2-011/012 no preview and manual calculation have explicit value policies',()=>{
  const s=reopen(base(),{preview:false});
  assert.equal(val(s,'B1'),10);
  assert.throws(()=>grid(s),{code:'XLSX_PREVIEW_DISABLED'});
  assert.equal(summary(s,['A1:B1']).sum,12);
  assert.equal(summary(s,['C1:D1']).count,0);
  const t=base();t.apply({kind:'workbook.setCalculation',mode:'manual'});t.apply(set('A1',4));
  const area={sheetId:sid,range:'A1:B1'};
  assert.equal(grid(t,1,1,2,1)[0].calculationIssue.code,'MANUAL');
  assert.throws(()=>t.exportDelimited(area),{code:'XLSX_VALUE_UNAVAILABLE'});
  const csv=t.exportDelimited({...area,resultPolicy:'cached'});
  assert.deepEqual(csv.losses.find(x=>x.kind==='stale-results').cells,[{cell:'B1',reason:'MANUAL'}]);
  t.apply({kind:'workbook.recalculate'});
  assert.equal(t.exportDelimited(area).bytes.toString(),'"4","20"\r\n');
});
test('K2-013/014 numeric precision survives window merge and all permutations',async()=>{
  const {NumericSum}=await import(pathToFileURL(join(toolsPath,'growth.document.xlsx/dist/engine/xlsxRuntime/ast/accumulator.js')));
  for(const a of [1e16,1,-1e16])for(const b of [1e16,1,-1e16].filter(v=>v!==a)){
    const c=[1e16,1,-1e16].find(v=>v!==a&&v!==b),s=blank();
    run(s,set('A1',a),set('A2',b),set('A3',c),formula('B1','SUM(A1:A3)'),formula('B2','AVERAGE(A1:A3)'));
    assert.deepEqual(values(s,'B1','B2'),[1,1/3]);
    assert.equal(summary(s,['A1:A3','A2:A3']).sum,1);
  }
  for(const paged of [true,false]){
    const s=open('p.xlsx',makeGrid(3600),{paged});
    run(s,set('A2047',1e16),set('A2048',1),set('A2049',-1e16));
    const ranges=['A1:XFD1048576'];
    const first=summary(s,ranges,{windowed:true});
    const last=summary(s,ranges,{windowed:true,nextRow:first.nextRow,expected:first.expected});
    for(const pages of [[first,last],[last,first]]){
      const sum=new NumericSum();
      for(const p of pages)for(const item of p.sumComponents)sum.add(item);
      assert.equal(sum.total(),6475657);
    }
    assert.equal(summary(s,ranges).sum,6475657);
    s.apply(set('A4',9));
    assert.throws(()=>summary(s,ranges,{windowed:true,nextRow:first.nextRow,expected:first.expected}),{code:'XLSX_STALE_REVISION'});
  }
});
test('K2-015/017/018/019 detached AST details, handles, availability and Unicode pages',()=>{
  const s=base(), handle=s.observeCell(sid,'A1');
  s.apply({...copy,destinationCell:'A1',paste:'formats'});
  assert.equal(s.resolveCell(handle).cell,'A1');
  const note='字'.repeat(63)+'🐱'+'中文😀'.repeat(50);
  s.apply({kind:'sheet.setComment',sheetId:sid,cell:'A1',text:{kind:'plain',text:note},author:'Local'});
  const t=reopen(s,{preview:false});
  const id=read(t,{scope:'objects',sheetId:sid}).items.find(o=>o.kind==='note').id;
  let offset=0,whole='';
  do{
    const page=read(t,{scope:'object',query:id,sheetId:sid,offset,limit:1});
    assert.equal(page.total,note.length);
    assert.equal(page.text.isWellFormed(),true);
    whole+=page.text; offset=page.nextOffset;
  }while(offset!=null);
  assert.equal(whole,note);
  assert.throws(()=>read(t,{scope:'object',query:id,sheetId:sid,offset:64}));
  const info=()=>read(t,{scope:'details',sheetId:sid,cell:'A1'});
  const pin=t.state();
  const result=info();
  assert.equal(result.numberFormat,'General');
  Reflect.set(result.style.font,'name','changed');
  assert.notEqual(info().style.font.name,'changed');
  const commandKind='sheet.setCell';
  const get=b=>read(b,{scope:'availability',commandKind,sheetId:sid});
  assert.equal(get(t).loadMode,'full');
  assert.equal(get(open('locked.xlsx',s.serialize(),{authorize:()=>false})).status,'forbidden');
  assert.deepEqual(t.state(),pin);
});
test('K2-020 stale selection and edit plans cannot be resumed across feed revisions',()=>{
  const s=base();
  const q=summary(s,['A1:B1'],{windowed:true});
  const pending=s.prepare(set('A1',7));
  const prev=s.state(),history=s.historyInfo();
  for(const value of [11,19]){
    const payload=JSON.stringify({program:'stockprice.rtd',server:'NASD',topics:[{arguments:['X'],value}]});
    s.readWorkbookView({view:'rtd-feed',connection:'test',payload});
  }
  assert.throws(()=>summary(s,['A1:B1'],{windowed:true,expected:q.expected}),{code:'XLSX_STALE_REVISION'});
  assert.throws(()=>s.commit(pending.token));
  assert.deepEqual(s.state(),prev);assert.deepEqual(s.historyInfo(),history);
});
test('K2-024 explicit and inherited protocol versions reject malformed inputs before publishing',()=>{
  const s=base(), pin=s.state();
  for(const bad of [{...set('A1',{}),commandVersion:1},{...set('A1',1),commandVersion:2},
    {kind:'document.batch',commands:[set('A1',4),{...set('B1',3),sourceTree:{}}],commandVersion:1},
    {kind:'document.batch',commands:[set('A1',4),{...set('B1',3),requires:['unknown']}]}]){
      assert.throws(()=>s.apply(bad));assert.deepEqual(s.state(),pin);
  }
  s.apply({...set('A1',8),commandVersion:1,requires:['typedCells']});
  assert.equal(val(s,'B1'),40);
});
test('K2-031/044 sheet-order references and formula text invalidate even if scalar value is unchanged',()=>{
  const s=blank();
  run(s,formula('A1','1+1'),set('A2','=1+1'),formula('B1','ISFORMULA(A1)'),formula('B2','ISFORMULA(A2)'),
    formula('C1','FORMULATEXT(A1)'),formula('C2','SHEETS()'),formula('C3','SHEET()'));
  assert.deepEqual(values(s,'B1','B2','C1','C2','C3'),[true,false,'=1+1',1,1]);
  s.apply(formula('A1','1*2'));
  assert.equal(val(s,'C1'),'=1*2');
  s.apply({kind:'workbook.addSheet',name:'new'});
  s.apply({kind:'workbook.moveSheet',sheetId:sid,position:1});
  for(const b of [s,reopen(s)])assert.deepEqual(values(b,'C1','C2','C3'),['=1*2',2,2]);
  s.undo();assert.equal(val(s,'C3'),1);
  s.undo();assert.equal(val(s,'C2'),1);
});
test('K2-031..037 omitted arguments, arrays, 48-bit integers, statistics and bounded XML',()=>{
  const s=blank();
  const examples=[
    ['LAMBDA(xx,yy,ISOMITTED(yy))(1,)',true],['LAMBDA(xx,yy,ISOMITTED(yy))(1,"")',false],
    ['XOR({TRUE,FALSE,TRUE})',false],['SUM(MAKEARRAY(2,3,LAMBDA(rr,cc,rr+cc)))',21],
    ['SUM(CHOOSEROWS({1,2;3,4},-1,1,1))',13],['SUM(DROP({1;2;3},1))',5],
    ['SUM(MUNIT(3))',3],['MUNIT(0)','#VALUE!'],['BITLSHIFT(1,40)',2**40],
    ['BITAND(281474976710656,1)','#NUM!'],['BITRSHIFT(281474976710655,45)',7],['BASE(4294967296,16)','100000000'],
    ['GAMMA(0)','#NUM!'],['SUM(MODE.MULT({1,2,1,2}))',3],
    ['FILTERXML("<r><i>12</i></r>","/r/i")',12],['FILTERXML("<!DOCTYPE z><z>1</z>","/z")','#VALUE!'],
    ['FILTERXML("<r><i x=""3"">a</i></r>","//i/@x")',3],
  ];
  run(s,...examples.map(([f],i)=>formula('A'+(i+1),f)));
  for(const b of [s,reopen(s)])examples.forEach(([f,expected],i)=>assert.equal(val(b,'A'+(i+1)),expected,f));
});
test('K2-053 promotion is reversible, atomic and preserves pending edits',()=>{
  const source=makeGrid(3600);
  for (const paged of [true,false]){
    const s=open('p.xlsx',source,{paged});
    s.apply(set('A3',16));
    const h=s.observeCell(sid,'A3');
    s.apply(formula('B3','A3/2'));
    assert.equal(val(s,'B3'),8);
    assert.equal(s.ast().paged,false);
    s.apply({kind:'workbook.renameSheet',sheetId:sid,name:'Updated'});
    assert.equal(reopen(s).ast().workbook.sheets[0].name,'Updated');
    s.undo();s.undo();assert.equal(s.ast().paged,paged);
    assert.equal(s.resolveCell(h).cell,'A3');assert.equal(val(s,'A3'),16);
    s.redo();assert.equal(val(reopen(s),'B3'),8);
  }
  const s=open('p.xlsx',source,{paged:true,maxPromotionCells:100});
  s.apply(set('A3',16));const pin=s.state(),history=s.historyInfo();
  assert.throws(()=>s.apply(formula('B3','A3/2')),{code:'XLSX_GRID_NEEDS_FULL_LOAD'});
  assert.deepEqual(s.state(),pin);assert.deepEqual(s.historyInfo(),history);
  assert.equal(val(reopen(s),'A3'),16);
});
test('K2-054 unrelated large sheet stays paged across edits to a small sheet',()=>{
  const mix=(N)=>{
const s=blank();s.apply({kind:'workbook.addSheet',name:'Cheap'});s.apply({kind:'workbook.addSheet',name:'Isolated'});
const sheets=s.ast().workbook.sheets;
const z=unzipSync(s.serialize());z[sheets[0].partPath]=unzipSync(makeGrid(N))['xl/worksheets/sheet1.xml'];return {source:Buffer.from(zipSync(z)),small:sheets[1].id,third:sheets[2].id}};
const {source,small}=mix(3600);const s=open('mixed.xlsx',source,{paged:true,maxPromotionCells:100,preview:false});
const ops=[set('A3',53),set('A1',9,small),{kind:'sheet.setRangeStyle',sheetId:small,range:'A1',style:{font:{bold:true}}},{kind:'sheet.insertRows',sheetId:small,beforeRow:1,count:1}];

  for(const op of ops){s.apply(op);assert.equal(s.ast().paged,true)}
  for(const b of [s,reopen(s,{paged:true})])assert.deepEqual([val(b,'A3'),val(b,'A2',small)],[53,9]);
});
test('K2-055 filter, edit, clear, insert, sort, edit and undo on pages',()=>{
  const input=makeGrid(3600);
const s=open('g.xlsx',input,{paged:true});
const filter={kind:'sheet.setAutoFilterColumn',sheetId:sid,reference:'A1:A3600',columnId:0};
const ops=[{...filter,criteria:{kind:'values',values:['2','3']}},set('A3',77),{...filter,criteria:null},{kind:'sheet.insertRows',sheetId:sid,beforeRow:2,count:1},{kind:'sheet.sortRange',sheetId:sid,range:'A3:A3601',keys:[{column:1,order:'ascending'}]},set('A4',888)];
  const hidden=()=>!!s.ast().worksheets.get(sid).rows[2]?.hidden;
  s.apply(ops[0]);assert.equal(hidden(),false);
  s.apply(ops[1]);assert.equal(hidden(),true);
  assert.ok(reopen(s,{paged:true}).ast().worksheets.get(sid).rows[2].hidden);
  s.apply(ops[2]);assert.equal(hidden(),false);
  for(const op of ops.slice(3))s.apply(op);
  assert.equal(val(reopen(s),'A4'),888);
  s.undo();assert.equal(val(s,'A4'),4);
  assert.equal(s.ast().paged,true);
});
test('K2-056 an update adjacent to a partial block only invalidates its own inputs',()=>{
  const N=10000; const input=makeGrid(N+1,i=>i===N+1?'<row r="'+i+'"><c r="A'+i+'"><f>SUM(A1:A'+N+')</f><v>'+(N*(N+1)/2)+'</v></c></row>':'<row r="'+i+'"><c r="A'+i+'"><v>'+i+'</v></c></row>');const s=open('p.xlsx',input,{paged:true,preview:false});
  assert.equal(s.apply(set('A3',10)).calculations[0].indexedCells,N);
  const hot=s.apply(set('A3',2)).calculations[0];
  assert.equal(hot.indexedCells,512);assert.equal(hot.reusedBlocks,19);
  assert.equal(val(reopen(s),'A'+(N+1)),N*(N+1)/2-1);
});

test('K2-015/019 an address guard expires after sort and load preflight uses the actual arguments',()=>{
  const s=blank();run(s,set('A1',2),set('A2',1));
  const locate=()=>read(s,{scope:'cell',sheetId:sid,cell:'A1',locator:true}).precondition;
  const preconditions=[locate()];
  s.apply({kind:'sheet.sortRange',sheetId:sid,range:'A1:A2',keys:[{column:1,order:'ascending'}]});
  const pin=s.state();
  assert.throws(()=>s.apply({...set('A1',9),preconditions}),{code:'XLSX_PRECONDITION'});
  assert.deepEqual(s.state(),pin);
  s.apply({...set('A1',9),preconditions:[locate()]});
  const t=open('p.xlsx',makeGrid(3600),{paged:true,maxPromotionCells:100});
  const check=parameters=>read(t,{scope:'availability',sheetId:sid,commandKind:'sheet.setCell',parameters});
  const plan=check({cell:'B3',formula:{kind:'normal',text:'A3/2'}});
  assert.equal(plan.code,'XLSX_GRID_NEEDS_FULL_LOAD');
  assert.throws(()=>t.apply(formula('B3','A3/2')),{code:plan.code});
  assert.equal(check({cell:'A3',value:5}).expansionCells,0);
  assert.equal(t.state().generation,0);
});
test('K2-027 rate residuals, two roots, impossible loan, Gaussian tails and complex components',()=>{
  const samples=['RATE(12,-100,1200)','RATE(12,-100,1100)','RATE(12,100,1200)','RATE(12,-100,1199.999999)',
    'RATE(2,230,-100,-362,0,0.1)','RATE(2,230,-100,-362,0,0.2)','ZTEST({3,6,7,8,6,5,4,2,1,9},4)',
    'ZTEST({1},1)','ZTEST({4,6},15,2)','IMSQRT("3-4j")','IMSQRT("4i")','IMSQRT(-4)','IMSQRT(9)'];
  const s=blank();run(s,...samples.map((f,i)=>formula('A'+(i+1),f)));
  for(const b of [s,reopen(s)]){
    for(const [index,principal] of [[1,1200],[2,1100],[4,1199.999999]]){
      const rate=val(b,'A'+index);
      let balance=principal;
      for(let month=1;month<=12;month++)balance=balance*(1+rate)-100;
      assert.ok(Math.abs(balance)<1e-8);
    }
    assert.equal(val(b,'A3'),'#NUM!');
    for(const i of [5,6]){
      const rate=val(b,'A'+i);
      assert.ok(Math.abs(rate-(i-4)/10)<1e-13);
      assert.ok(Math.abs(-100*(1+rate)**2+230*(2+rate)-362)<1e-10);
    }
    // Independent normal-tail reference from erfc(z/sqrt(2))/2.
    assert.ok(Math.abs(val(b,'A7')-0.09057419685136384)<1e-13);
    assert.equal(val(b,'A8'),'#DIV/0!');
    assert.ok(Math.abs(val(b,'A9')-0.9999999999992313)<2e-15);
    assert.equal(val(b,'A10'),'2-j');
    const parts=val(b,'A11').slice(0,-1).split('+').map(Number);
    assert.equal(parts.length,2);
    for(const v of parts)assert.ok(Math.abs(v-Math.SQRT2)<1e-14);
    assert.equal(val(b,'A12'),'2i');assert.equal(val(b,'A13'),'3');
  }
});
test('K2-036 additive ETS handles aligned, periodic, missing, duplicate and shuffled samples',async()=>{
  const {forecastSeries}=await import(pathToFileURL(join(toolsPath,'growth.document.xlsx/dist/engine/xlsxRuntime/spreadsheet/formulaForecast.js')));
  const base={times:[1,2,3,4],values:[2,4,6,8],target:5,period:0,fill:1,aggregation:1};
  for(const item of [base,{...base,times:[4,2,1,3],values:[8,4,2,6]},
    {...base,times:[1,3,4],values:[2,6,8]},{...base,times:[1,2,2,3,4],values:[2,5,3,6,8]}]){
    assert.equal(forecastSeries(item),10);
    assert.equal(forecastSeries({...item,level:0.95}),0);
    assert.equal(forecastSeries({...item,metric:7}),0);
    assert.equal(forecastSeries({...item,metric:8}),1);
  }
  assert.equal(forecastSeries({...base,times:[1,2,3,4,5,6],values:[1,3,1,3,1,3],period:1,metric:0,target:undefined}),2);
  assert.equal(forecastSeries({...base,times:[1,2,3,50]}),'#NUM!');
  assert.throws(()=>forecastSeries({...base,signal:AbortSignal.abort()}));
});

test('K2-002 stable sort keeps record data, blank and equal cross-sheet formula keys',()=>{
  const s=blank();
  s.apply({kind:'workbook.addSheet',name:'Rates'});
  const other=s.ast().workbook.sheets[1].id;
  run(s,set('A1',1,other),...[3,1,1,2].flatMap((n,i)=>[
    set('A'+(i+1),n),formula('B'+(i+1),'A'+(i+1)+'+Rates!$A$1'),set('C'+(i+1),'key'+i)
  ]),set('C5','empty'));
  const op={kind:'sheet.sortRange',sheetId:sid,range:'A1:C5',keys:[{column:2,order:'ascending'}]};
  run(s,set('A1',-1,other),op);
  const inspect=b=>[1,2,3,4,5].map(i=>values(b,'A'+i,'B'+i,'C'+i));
  const expected=[[1,0,'key1'],[1,0,'key2'],[2,1,'key3'],[3,2,'key0'],[null,null,'empty']];
  assert.deepEqual(inspect(s),expected);
  s.undo();assert.equal(val(s,'C1'),'key0');
  s.redo();assert.deepEqual(inspect(reopen(s)),expected);
});
test('K2-004/005 shared, rich and imported strings keep controls and literal escape sequences',()=>{
  const text='甲\x00乙\x03\t\r\n_x0003_🐠',s=blank();
  const rich={kind:'rich',text,runs:[{text}]};
  const shared=(cell,item)=>({kind:'sheet.setSharedString',sheetId:sid,cell,item});
  run(s,shared('A1',{kind:'plain',text}),shared('A2',rich),
    {kind:'sheet.setTypedCell',sheetId:sid,cell:'B1',content:{kind:'inlineString',value:rich}},
    {...copy,sourceCell:'A1',destinationCell:'C1'},
    {kind:'workbook.importDelimitedSheet',name:'Data',values:[[text]]});
  for(const b of [s,reopen(reopen(s))]){
    assert.deepEqual(values(b,'A1','A2','B1','C1'),Array(4).fill(text));
    assert.equal(val(b,'A1',b.ast().workbook.sheets[1].id),text);
  }
  const pin=s.state();
  assert.throws(()=>s.apply(shared('A2',{kind:'plain',text:'A\ud800'})),{code:'XLSX_INVALID_ARGUMENT',cell:'A2',offset:1});
  assert.deepEqual(s.state(),pin);
});
test('K2-007 intervening history transitions, confirmations and close revoke rollback rights',()=>{
  for(const mode of ['undo','redo','save','evict','close']){
    const s=blank('derived.xlsx',{historyLimit:1});
    s.apply(set('A1',0));const op=s.applyDerived(set('A1',1));
    if(mode==='save')s.acceptSaved(s.compile().revision);
    if(mode==='evict'){s.apply(set('B1',7));s.apply(set('B2',8))}
    if(mode==='undo'||mode==='redo'){s.undo();if(mode==='redo')s.redo()}
    if(mode==='close'){s.close();op.rollback();op.rollback();continue}
    const pin=s.state(),history=s.historyInfo();
    op.rollback();op.rollback();
    assert.deepEqual(s.state(),pin);
    assert.deepEqual(s.historyInfo(),history);
    assert.ok(history.bytes>=0);
  }
});

const mkReadCases=()=>{
 const common={sheetId:sid,range:'A1:B4'};
 return [
  {kind:'sheet.sortRange',...common,keys:[{column:2,order:'ascending'}],hasHeader:true},
  {kind:'sheet.filterRange',...common,column:2,acceptedValues:['6'],hasHeader:true},
  {kind:'sheet.removeDuplicates',...common,columns:[2],hasHeader:true},
  {kind:'sheet.textToColumns',sheetId:sid,range:'B2:B4',destination:'H2',delimiter:',',columns:['text']},
  {kind:'sheet.setAutoFilterColumn',sheetId:sid,columnId:1,criteria:{kind:'values',values:['6']}},
  {kind:'sheet.categorizedSubtotal',...common,destination:'H2',groupColumn:1,operation:'SUM',columns:[2]},
  {kind:'sheet.consolidateRanges',sheetId:sid,destination:'H2',useTopRow:true,useLeftColumn:true,operation:'SUM',sources:[common,{...common,range:'D1:E4'}]},
  {kind:'sheet.createPivotTable',sheetId:sid,sourceSheetId:sid,range:'A1:C4',destination:'H2',rowField:0,columnField:2,valueField:1,name:'ReadCheckpoint',subtotal:'sum'},
 ];
};
function readCase(c) {
 const s=blank();
 run(s,{kind:'sheet.setRange',sheet:sid,startCell:'A1',values:[['Group','Qty','Type','Group','Qty'],['West',null,'A','West',2],['East',6,'B','East',1],['West',4,'C','West',3]]},set('F2',5),formula('B2','F2*2'));
 if(c.kind==='sheet.setAutoFilterColumn')s.apply({...c,reference:'A1:B4',criteria:{kind:'values',values:['10','6','4']}});
 return s;
}
test('K2-003 all current-value commands compare batch and split including errors, spill and manual reads',()=>{
  const project=s=>{
    const sh=s.ast().worksheets.get(sid);
    return {cells:sh.cells.map(({reference,content,formula})=>[reference,content,formula?.text]),
      rows:sh.rows.map(({index,hidden})=>[index,!!hidden]),
      filter:sh.autoFilter?.reference,pivots:sh.pivotTables?.length};
  };
  for(const c of mkReadCases()){
    const t=readCase(c);
    t.apply({kind:'workbook.setCalculation',mode:'manual'});
    const pin=t.state();
    assert.throws(()=>run(t,set('F2',3),c),{code:'XLSX_VALUE_UNAVAILABLE',commandIndex:1});
    assert.deepEqual(t.state(),pin);
    for(const change of [set('F2',3),formula('B2','1/0'),formula('B2','SEQUENCE(2)')]){
      const batch=readCase(c), split=readCase(c);
      split.apply(change);
      if(c.kind==='sheet.sortRange' && change.formula?.text==='SEQUENCE(2)'){
        const before=batch.state();
        assert.throws(()=>run(batch,change,c),{commandIndex:1});
        assert.throws(()=>split.apply(c),{commandIndex:0});
        assert.deepEqual(batch.state(),before);
        continue;
      }
      const before=batch.state();
      const plan=batch.prepare({kind:'document.batch',commands:[change,c]});
      assert.deepEqual(batch.state(),before);
      batch.commit(plan.token);
      split.apply(c);
      assert.deepEqual(project(batch),project(split),c.kind);
      assert.deepEqual(project(reopen(batch)),project(reopen(split)),c.kind);
      assert.ok(batch.undo());
      assert.equal(val(batch,'B2'),10);
    }
  }
});
test('K2-015 cell handles report expiration without retaining deleted contents',()=>{
  const s=base(),h=s.observeCell(sid,'A1');
  s.apply({...copy,sourceCell:'A1',destinationCell:'C1',paste:'formats'});
  assert.equal(s.resolveCell(h).cell,'A1');
  s.apply({...copy,sourceCell:'A1',destinationCell:'C1'});
  assert.notEqual(s.observeCell(sid,'C1'),h);
  s.apply({kind:'sheet.deleteRows',sheetId:sid,startRow:1,count:1});
  assert.equal(s.resolveCell(h),undefined);
  assert.equal(s.resolveCell(h,{explain:true}).reason,'deleted');
  assert.ok(s.undo());
  assert.equal(s.resolveCell(h).cell,'A1');
  assert.ok(s.redo());
  assert.equal(s.resolveCell(h,{explain:true}).reason,'history-transition');
});
test('K2-017 conditional priority and live validation are available with preview disabled',()=>{
  const b=blank();b.apply(set('A1',2));
  b.apply({kind:'sheet.setDataValidation',sheetId:sid,source:'base',type:'list',ranges:['A1'],formula1:'"Ready,Hold"'});
  for (let i=1;i<3;i++) b.apply({kind:'sheet.setConditionalFormattingRule',sheetId:sid,ranges:['A1'],
    type:'expression',priority:i,formulas:['A1>'+String(i-1)],format:{fill:i===1?'#fff29a':'#11ffaa'}});
  const s=reopen(b,{preview:false}), info=()=>read(s,{scope:'details',sheetId:sid,cell:'A1'});
  const d=info();
  assert.equal(d.validation,'invalid');
  assert.equal(d.items[0].reason,'not-in-list');
  assert.deepEqual(d.items.slice(1).map(rule=>rule.priority),[1,2]);
  assert.equal(d.style.fill.background.rgb,'FFFFF29A');
  s.apply(set('A1','Ready'));
  assert.equal(info().validation,'valid');
  s.undo();
  assert.deepEqual(info(),d);
});
test('K2-018 150 notes are stable across AST pages and expose only their requested text',()=>{
  const s=blank();
  run(s,...Array.from({length:150},(_,i)=>({kind:'sheet.setComment',sheetId:sid,cell:'A'+(i+1),
    text:{kind:'plain',text:'备注 '+i+' 🐱'},author:'Local'})));
  const t=reopen(s,{preview:false}),before=t.state(), notes=new Set();
  let offset=0;
  do{
    const p=read(t,{scope:'objects',sheetId:sid,offset,limit:17});
    for(const item of p.items) if(item.kind==='note'){
      const note=read(t,{scope:'object',sheetId:sid,query:item.id});
      assert.equal(note.text,'备注 '+(Number(note.reference.slice(1))-1)+' 🐱');
      notes.add(item.id);
    }
    offset=p.nextOffset;
  }while(offset!=null);
  assert.equal(notes.size,150);
  assert.deepEqual(t.state(),before);
});

test('K2-005 formula results containing XML controls survive references, spills and two saves',()=>{
  let s=blank();
  const expressions=['VSTACK(CHAR(2),UNICHAR(3))','A1&A2','B1&"_x0002_"'];
  run(s,...expressions.map((expr,i)=>formula('ABC'[i]+'1',expr)));
  for(let i=0;i<3;i++){
    assert.deepEqual(values(s,'A1','A2','B1','C1'),['\x02','\x03','\x02\x03','\x02\x03_x0002_']);
    assert.equal(cell(s,'C1').resultSource,i===0?'calculated':'part-cache');
    assert.equal(cell(s,'C1').formula.text,expressions[2]);
    s.apply({kind:'workbook.recalculate'});
    s=reopen(s);
  }
});
test('K2-011/012 stale values, missing caches, real errors and blocked formulas stay distinct',()=>{
  const s=reopen(base(),{preview:false}),area={sheetId:sid,range:'B1:B2'};
  const inspect=(b,q)=>read(b,{scope:'search',target:'value',query:q}).items.find(i=>i.reference==='B1');
  assert.equal(inspect(s,'10').value,10);
  assert.equal(read(s,{scope:'range',...area}).items[0].value,10);
  const t=base();
  run(t,formula('D1','1/0'),formula('E1','WEBSERVICE("offline")'));
  const dump=(range,policy)=>t.exportDelimited({sheetId:sid,range,resultPolicy:policy}).bytes.toString();
  assert.equal(dump('D1'),'"#DIV/0!"\r\n');
  assert.equal(cell(t,'D1').calculationIssue,undefined);
  assert.equal(cell(t,'E1').calculationIssue.code,'#BLOCKED!');
  assert.throws(()=>dump('E1','cached'),{code:'XLSX_VALUE_UNAVAILABLE'});
  t.apply({kind:'workbook.setCalculation',mode:'manual'});
  run(t,set('A1',4),formula('B2','1+1'));
  const excerpt=()=>t.readWorkbookView({view:'selection-reference',sheet:sid,ranges:['B1:B2'],materialize:true}).text;
  const views=q=>[cell(t,'B1'),inspect(t,q),read(t,{scope:'range',...area}).items[0],grid(t,1,1,2,1)[0]];
  for(const v of views('10'))assert.equal(v.calculationIssue.code,'MANUAL');
  assert.equal(cell(t,'B2').resultSource,'missing');
  assert.throws(()=>dump('B2','cached'),{code:'XLSX_VALUE_UNAVAILABLE'});
  assert.match(excerpt(),/未重算/u);
  assert.throws(()=>t.apply(copy),{code:'XLSX_VALUE_UNAVAILABLE'});
  t.apply({kind:'workbook.recalculate'});
  for(const v of views('20')){
    assert.equal(v.calculationIssue,undefined);assert.equal(Number(v.value),20);
  }
  assert.match(excerpt(),/20/u);
  assert.equal(cell(t,'E1').calculationIssue.code,'#BLOCKED!');
  assert.equal(dump('B1'),'"20"\r\n');
  t.apply(copy);
  assert.equal(val(t,'C1'),20);
  t.apply(set('A1',7));
  assert.equal(cell(t,'B1').calculationIssue.code,'MANUAL');
});
test('K2-013/014 decimal sums and summary windows preserve residuals across cuts and cancellation',async()=>{
  const {NumericSum}=await import(pathToFileURL(join(toolsPath,'growth.document.xlsx/dist/engine/xlsxRuntime/ast/accumulator.js')));
  const t=blank();
  run(t,{kind:'sheet.setRange',sheet:sid,startCell:'A1',values:Array.from({length:100},()=>[.01])},
    formula('B1','SUM(A1:A100)'),formula('B2','SUBTOTAL(9,A1:A100)'),formula('B3','AGGREGATE(9,0,A1:A100)'));
  assert.deepEqual(values(reopen(t),'B1','B2','B3'),[1,1,1]);
  for(const preview of [false,true]){
    const s=open('summary.xlsx',makeGrid(3600),{paged:true,preview});
    run(s,set('A2047',1e16),set('A2048',1),set('A2049',-1e16));
    const ranges=['A1:A3600','A2047:A2049'];
    for(const windowRows of [511,1024,2047,2048]){
      const parts=[], opts={windowRows,windowed:true};
      let nextRow,expected;
      do{
        const p=summary(s,ranges,{...opts,expected,nextRow});
        parts.push(p);nextRow=p.nextRow;expected=p.expected;
      }while(nextRow!=null);
      const merged=new NumericSum(),count=parts.reduce((n,p)=>n+p.numeric,0);
      for(const p of parts.reverse())for(const a of p.sumComponents)merged.add(a);
      assert.equal(merged.total(),6475657);assert.equal(count,3600);
      assert.equal(merged.total()/count,summary(s,ranges).average);
      assert.throws(()=>summary(s,ranges,{...opts,nextRow:2,expected,signal:AbortSignal.abort()}),{name:'AbortError'});
    }
  }
});

test('K2-036 forecasts share a bounded fit and a history change invalidates all four outputs',async()=>{
  const {forecastSeries}=await import(pathToFileURL(join(toolsPath,'growth.document.xlsx/dist/engine/xlsxRuntime/spreadsheet/formulaForecast.js')));
  const cache={},opts={cache,times:[1,2,3,4,5,6,7,8],values:[2,4,6,8,10,12,14,16],target:9,period:1,fill:1,aggregation:1};
  assert.equal(forecastSeries(opts),18);
  assert.equal(forecastSeries({...opts,metric:0}),0);
  assert.equal(forecastSeries({...opts,metric:7}),0);
  assert.equal(forecastSeries({...opts,level:0.95}),0);
  assert.equal(cache.fits,1);
  forecastSeries({...opts,values:[2,4,6,8,10,12,14,19]});
  assert.equal(cache.fits,2);
  assert.throws(()=>forecastSeries({...opts,signal:AbortSignal.abort()}));
  const b=blank();
  const inputs=opts.values.map((v,i)=>[i+1,v]);
  run(b,{kind:'sheet.setRange',sheet:sid,startCell:'A1',values:inputs},
    formula('D1','FORECAST.ETS(9,B1:B8,A1:A8)'),formula('D2','FORECAST.ETS.CONFINT(9,B1:B8,A1:A8)'),
    formula('D3','FORECAST.ETS.SEASONALITY(B1:B8,A1:A8)'),formula('D4','FORECAST.ETS.STAT(B1:B8,A1:A8,7)'));
  const outputs=book=>values(book,'D1','D2','D3','D4');
  assert.deepEqual(outputs(b),[18,0,0,0]);
  const update=b.apply(set('B8',19));
  assert.equal(update.calculations[0].evaluatedFormulas,4);
  const changed=outputs(b);
  assert.ok(changed[0]>18 && changed[1]>0 && changed[3]>0);
  const reopened=reopen(b);
  reopened.apply({kind:'workbook.recalculate'});
  assert.deepEqual(outputs(reopened),changed);
  assert.ok(b.undo());assert.deepEqual(outputs(b),[18,0,0,0]);
});

test('K2-026 TRANSPOSE preserves per-element errors in both native array kinds',()=>{
  for(const kind of ['array','dynamicArray']){
    const b=blank();
    b.apply({...set('G11',null),formula:{kind,range:'G11:H12',text:'TRANSPOSE({1,#N/A;3,4})'}});
    for(const s of [b,reopen(reopen(b))]){
      assert.deepEqual(values(s,'G11','H11','G12','H12'),[1,3,'#N/A',4]);
      assert.equal(cell(s,'H12').formulaMembership.masterCell,'G11');
    }
  }
});
