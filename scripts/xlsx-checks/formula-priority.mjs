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
import { installed, documentCheck } from '../document-check.mjs';
import assert from 'node:assert/strict';
import {readFileSync} from 'node:fs';
import { join } from 'node:path';
import {test} from 'node:test';
import {strFromU8,unzipSync} from 'fflate';
import {samples,withFormulas,path} from '../xlsx-formula-priority-cases.mjs';
import { xlsxPart, createXlsxDocumentSession as open } from '../xlsx-session.mjs';

const checkFiles = documentCheck('xlsx', 'formula-priority');

const fixtures=checkFiles.fixtures;
const {readWorkbookView:view}=await xlsxPart('render/workbenchProjection.js');
const {inspectWorkbookAuthoredExtensions:inspect}=await xlsxPart('spreadsheet/workbookExtensionInspection.js');
const {editableXlsxFormula}=await installed('xlsx-shared/dist/formula-entry.js');
const file='xlsx-04-tables-validation-review.xlsx';
const bytes=readFileSync(join(fixtures,file)),sheet='workbook:sheet:1';
const get=(doc,id,key=sheet)=>doc.ast().worksheets.get(key).cells.find(c=>c.reference===id);
const value=(doc,id,key)=>{const c=get(doc,id,key)?.content;return c?.value?.text??c?.value??c?.code};
const set=(doc,cell,value)=>doc.apply({kind:'sheet.setCell',sheet,cell,value});
const fx=(doc,cell,text)=>doc.apply({kind:'sheet.setCell',sheet,cell,value:null,formula:{kind:'normal',text}});
const grid=doc=>Object.fromEntries(view(doc.ast(),{view:'grid',sheet,rowStart:1,rowCount:164,columnStart:1,columnCount:18}).rows.flatMap(r=>r.cells.map(c=>[c.ref,c])));
const calc=doc=>view(doc.ast(),{view:'workbench'}).workbook.calculation;
const preview=(doc,formula,args=[],cell='I5')=>view(doc.ast(),{view:'formula-preview',sheet,formula,args,cell});
const compare=(actual,wanted,label)=>{
  if(typeof wanted==='number') assert.ok(typeof actual==='number' && Math.abs(actual-wanted)<1e-9,label+' expected '+wanted+' got '+actual);
  else assert.equal(actual,wanted,label);
};
const base=samples.filter(([k])=>!k.startsWith('H')||Number(k.slice(1))<=130);
const changed=base.filter(([, , , before,after])=>before!==after);
const stale='H5 N5 O5 H6 H10 N10 O10 H28 H29 H30 H59 H60 H62 H64 H65 H66 H67 H68 H69 H70 H75 H76'.split(' ');
const formulas=data=>strFromU8(unzipSync(data)[path]).match(/<x:f(?: .*?)?(?:\/>|>.*?<\/x:f>)/gu);
const source=withFormulas(bytes,base);
test('F001 F003 F004 F006 F009 F010 F011 F017 F026 F033 F065 — External 04, all 51 changes and 141 formula nodes',()=>{
  assert.equal(changed.length,51);
  assert.equal(stale.length,22);
  assert.equal(formulas(source).length,141);
  const doc=open(file,source),opened=open(file,source);
  for(const [k,,t,before] of changed) compare(value(doc,k),t==='n'?Number(before):before,k+' original');
  const local=new Map(Object.entries({
    H79:2,H82:-3,H83:-2,H84:-3,H101:24,H102:0.341344746068543,H103:1/Math.sqrt(2*Math.PI),
    H104:10,H105:9,H107:0.715356905970663,H121:'abc',
  }));
  const verify=(q,recalculated=false)=>{
    const cells=grid(q);
    for(const [k,,type,,after] of base) {
      if(recalculated&&local.has(k)){
        assert.equal(after,'#NAME?');
        compare(value(q,k),local.get(k),k);
        continue;
      }
      if(k==='H111'||k==='H112'){
        const parts=input=>String(input).match(/[+-]?\d+\.\d+/gu)?.map(Number);
        assert.ok(value(q,k).endsWith('i'));
        const got=parts(value(q,k)),want=parts(after);
        assert.equal(got.length,2);
        for(let i=0;i<2;i++)assert.ok(Math.abs(got[i]-want[i])<2e-15,k);
        continue;
      }
      // Keep the External #NAME? observation intact. These four now have a
      // local additive ETS model, tested against synthetic data separately.
      if(['H117','H118','H119','H120'].includes(k)){
        assert.equal(after,'#NAME?');
        const result=value(q,k);
        assert.ok(Number.isFinite(result),k);
        if(k==='H118')assert.ok(result>=0);
        if(k==='H119')assert.ok(Number.isInteger(result));
        if(k==='H120')assert.ok(result>=0&&result<=1);
        continue;
      }
      compare(value(q,k),type==='b'?after==='1':type==='n'?Number(after):after,k);
    }
    for(const [k] of changed) assert.equal(cells[k].calculationIssue,undefined,k);
    for(const k of stale) assert.ok(changed.some(([key])=>key===k),k);
    for(const k of 'H4 H5 H6 H7 H8 H9 H10 H11 H25 H28 H29 H30 H31 H48 H49 H50 H51 H55 H56 H57 H58 H71 H72 H73 H74 H124 H127'.split(' ')) {
      assert.equal(cells[k].calculationIssue,undefined,k);
    }
    for(const [ref,range] of Object.entries({J4:'J4:J5',K4:'K4:K5',L4:'L4:L7',M4:'M4:M6',N4:'N4:N5',O4:'O4:O5'})) {
      const anchor=get(q,ref).formula;
      assert.equal(anchor.kind,'dynamicArray');
      assert.equal(anchor.range.reference,range);
    }
    assert.equal(cells.O10.formulaBarValue,'=SUM(O4#)');
    for(const ref of ['P4','Q4','P10','H32','H33','H34','H36','H37','H38']) assert.equal(cells[ref].calculationIssue,undefined,ref);
  };
  set(doc,'C5',20);
  verify(doc);
  doc.apply({kind:'workbook.recalculate'});
  verify(doc,true);
  const saved=doc.save();
  assert.deepEqual(formulas(saved),formulas(source));
  const again=open(file,saved);
  verify(again,true);
  for(const k of ['H32','H33','H61','H77','P4','Q4','P10']) {
    const original=get(opened,k),cell=get(again,k);
    assert.equal(cell.storageType,original.storageType,k);
    assert.deepEqual(cell.content,original.content,k);
  }
  assert.equal(get(again,'O10').formula.masterCell,'J10');
  again.close();doc.close();opened.close();
});
test('F002 F003 F004 F005 F006 F061 F065 — cached, pending, dependent and real error states remain distinct',()=>{
  const rows=[
    ['H5','_xlfn.MISSING(C5)','n','18.2'],['H6','_xlfn.MISSING(C5)','n',null],
    ['H7','H5+1','n','19.2'],['H8','IFERROR(H6,0)','n',null],['H9','ISERROR(H6)','b','0'],
    ['H10','SUM(H5:H6)','n',null],['H11','_xlfn.MAXIFS(C4:C7,D4:D7,H5)','n',null],
    ['H12','IF(FALSE,H5,123)','n',null],['H13','IFERROR(1/0,0)','n',null],['H14','1/0','n',null],['H15','""','n',null],
  ];
  const data=withFormulas(bytes,rows);
  const doc=open(file,data);
  assert.equal(calc(doc).storedCalculationCompleted,true);
  assert.equal(calc(doc).calculationCompleted,false);
  doc.apply({kind:'workbook.recalculate'});
  const local=new Map(Object.entries({
    H79:2,H82:-3,H83:-2,H84:-3,H101:24,H102:0.341344746068543,H103:1/Math.sqrt(2*Math.PI),
    H104:10,H105:9,H107:0.715356905970663,H121:'abc',
  }));
  const verify=(q,recalculated=false)=>{
    const cells=grid(q);
    assert.equal(calc(q).unavailableCount,7);
    assert.equal(calc(q).calculationCompleted,false);
    assert.equal(cells.H5.calculationIssue.state,'cached');
    assert.equal(cells.H6.calculationIssue.state,'pending');
    assert.equal(cells.H6.occupied,true);
    assert.equal(cells.H6.calculationIssue.name,'MISSING');
    assert.equal(cells.H7.calculationIssue.source,'Review!H5');
    assert.equal(cells.H8.calculationIssue.source,'Review!H6');
    assert.equal(cells.H9.calculationIssue.state,'cached');
    assert.equal(cells.H10.calculationIssue.state,'pending');
    assert.equal(cells.H7.value,'19.2');
    assert.equal(cells.H8.value,'');
    assert.equal(cells.H10.value,'');
    assert.equal(cells.H12.value,'123');
    assert.equal(cells.H13.value,'0');
    assert.equal(cells.H14.value,'#DIV/0!');
    assert.equal(cells.H15.value,'');
    for(const k of ['H12','H13','H14','H15']) assert.equal(cells[k].calculationIssue,undefined);
    const audit=direction=>view(q.ast(),{view:'formulaAudit',sheet,cell:'H7',direction});
    assert.equal(audit('precedents').calculationIssue.source,'Review!H5');
    assert.deepEqual(audit('errors').targets.filter(t=>t.calculationIssue).map(t=>t.start).sort(),rows.slice(0,7).map(r=>r[0]).sort());
    const report=inspect(new Map(),[],{},q.ast());
    const item=report.find(row=>row.reference==='H11');
    assert.equal(report.find(row=>row.reference==='H10').functionSupport,'blocked');
    assert.equal(item.functionSupport,'blocked');
    assert.match(item.functionDependency,/Review!H5.*MISSING/u);
  };
  verify(doc,true);
  const saved=doc.save();
  assert.deepEqual(formulas(saved),formulas(data));
  const again=open(file,saved);
  verify(again,true);
  fx(again,'H5','MAXIFS(C4:C7,D4:D7,"Pending")');
  fx(again,'H6','MINIFS(C4:C7,D4:D7,"Pending")');
  set(again,'C5',20);
  assert.equal(calc(again).unavailableCount??0,0);
  assert.equal(calc(again).calculationCompleted,true);
  assert.equal(value(again,'H7'),21);
  assert.equal(value(again,'H8'),18.2);
  assert.equal(value(again,'H9'),false);
  compare(value(again,'H10'),38.2,'SUM');
  doc.close();again.close();
});
test('F001 F002 F003 F004 F009 F011 F017 F018 F026 — new inputs without formula caches',()=>{
  const doc=open(file,bytes,{formulaEnvironment:{locale:'zh-CN'}});
  const expected={
    H4:38.2,H5:20,H6:18.2,H7:38.2,H8:19.1,H9:2,H10:74,H11:74,
    H28:21,H29:20,H30:38.2,H31:false,H48:true,H49:38.2,H50:38.2,H51:2,H124:2,H127:2,
    H147:0,H152:38.2,H155:35.8,
  };
  for(const k of Object.keys(expected)) fx(doc,k,editableXlsxFormula(samples.find(([key])=>k===key)[1]));
  assert.equal(value(doc,'H5'),18.2);
  assert.equal(value(doc,'H6'),17.6);
  fx(doc,'N4','TAKE(C4:C7,2)');
  fx(doc,'O4','VSTACK(C4,C5)');
  fx(doc,'N10','SUM(N4#)');
  fx(doc,'O10','SUM(O4#)');
  set(doc,'C5',20);
  for(const [k,want] of Object.entries({...expected,N4:17,N5:20,O4:17,O5:20,N10:37,O10:37})) compare(value(doc,k),want,k);
  fx(doc,'H5','MAXIFS(C4:C7,D4:D7,"Pending",C4:C7,"<19")');
  compare(value(doc,'H5'),18.2,'second condition');
  compare(value(doc,'H28'),19.2,'H28 after edit');
  set(doc,'C5',18.2);
  set(doc,'C6',20);
  assert.equal(value(doc,'H5'),18.2);
  fx(doc,'H5','MAXIFS(C4:C7,D4:D7,"Pending")');
  assert.equal(value(doc,'H5'),20);
  assert.equal(value(doc,'H6'),18.2);
  fx(doc,'I2','RMB(1234.56,2)');
  fx(doc,'I3','DOLLAR(1234.56,2)');
  fx(doc,'I4','RMB(-1234.56,0)');
  fx(doc,'I5','RMB(1234567,0)');
  const again=open(file,doc.save(),{formulaEnvironment:{locale:'zh-CN'}});
  for(const q of [doc,again]) {
    for(const [ref,amount] of Object.entries({I2:'￥1,234.56',I3:'￥1,234.56',I4:'￥-1,235',I5:'￥1,234,567'})) {
      assert.equal(value(q,ref),amount);
      assert.equal(get(q,ref).content.kind,'formulaString');
    }
  }
  const en=open(file,doc.save(),{formulaEnvironment:{locale:'en-US'}});
  en.apply({kind:'workbook.recalculate'});
  assert.equal(value(en,'I2'),'￥1,234.56');
  assert.equal(value(en,'I3'),'$1,234.56');
  en.close();again.close();doc.close();
});

test('F009 F010 F011 F017 — error cases, row visibility, ranking, matching and numeric comparison',()=>{
  const q=open(file,bytes);
  for(const [ref,x] of [['J1','*'],['J2','?'],['J3','a'],['J4','']]) set(q,ref,x);
  const expect=(formula,answer)=>{
    const p=preview(q,'='+formula).result;
    assert.equal(p.pending,undefined,formula);
    compare(typeof answer==='number'?Number(p.value):p.value,answer,formula);
  };
  expect('COUNTIF(J1:J5,"~*")',1);
  expect('COUNTIF(J1:J5,"~?")',1);
  expect('COUNTIF(J1:J5,"")',2);
  expect('MAXIFS(C4:C7,D4:D7,"Missing")',0);
  expect('MINIFS(C4:C7,D4:D6,"Pending")','#VALUE!');
  for(const formula of ['0.1+0.2=0.3','-0.1-0.2=-0.3','0.1+0.2<>0.3000000000001','10^15+1=10^15','999999999999999=999999999999998','10^14+1<>10^14','1+2E-15=1','1+5E-15<>1','1E-16<>0']) expect(formula,'TRUE');
  expect('IF(0.1+0.2=0.3,"ok","no")','"ok"');
  set(q,'I1',3);set(q,'I2',8);
  fx(q,'I3','SUBTOTAL(9,I1:I2)');fx(q,'I4','1/0');
  expect('MAXIFS(I1:I4,D4:D7,"Reviewed")','#DIV/0!');
  expect('MINIFS(I1:I4,D4:D7,"Pending")',8);
  expect('AGGREGATE(9,0,I1:I4)','#DIV/0!');
  expect('AGGREGATE(9,2,I1:I4)',11);
  expect('AGGREGATE(9,6,I1:I4)',22);
  expect('AGGREGATE(14,6,I1:I4,2)',8);
  expect('AGGREGATE(15,2,I1:I4,1)',3);
  expect('AGGREGATE(13,0,{2;2;9})',2);
  expect('AGGREGATE(16,0,{1;3;7},0.5)',3);
  expect('AGGREGATE(9,8,I1:I2)','#VALUE!');
  q.apply({kind:'sheet.setAutoFilterColumn',sheetId:sheet,reference:'A3:F7',columnId:3,criteria:{kind:'values',values:['Pending'],blank:false}});
  expect('AGGREGATE(9,6,C4:C7)',71.6);
  expect('AGGREGATE(9,7,C4:C7)',35.8);
  q.apply({kind:'sheet.setRowProperties',sheetId:sheet,row:5,hidden:true});
  for(let i=0;i<8;i++) expect('AGGREGATE(9,'+i+',C4:C7)',i%2?18.2:71.6);
  expect('SUBTOTAL(9,C4:C7)',35.8);
  expect('SUBTOTAL(109,C4:C7)',18.2);
  q.close();
});

test('a single-cell AutoSum draft may replace a value, but direct edits cannot overwrite it',()=>{
  const book=open(file,bytes);
  const range='C7';
  const plan=book.readWorkbookView({view:'auto-sum-plan',sheet,range});
  assert.deepEqual(plan.plan,[{cell:range,formula:'SUM(C4:C6)'}]);
  assert.throws(()=>book.apply({kind:'sheet.autoSumSelection',sheetId:sheet,range}),/覆盖/u);
  assert.equal(book.state().revision,0);
  book.close();
});

test('F038 F039 F042 F043 F061 — read-only trials, clean formulas and capability inventory',()=>{
  let randomCalls=0;
  const q=open(file,withFormulas(bytes,samples),{random:()=>{randomCalls++;return 0.4}});
  set(q,'C5',20);
  fx(q,'I12','RAND()');
  const previous=q.state(),beforeCalls=randomCalls,original=q.ast();
  const args=['C4:C7','D4:D7','"Pending"'];
  const trial=items=>preview(q,'=MAXIFS('+items.join(',')+')',items,'H5');
  const first=trial(args);
  assert.equal(first.result.value,'20');
  assert.match(first.args[0].value,/17.*20.*18.2.*18.8/u);
  assert.match(first.args[1].value,/Reviewed.*Pending/u);
  assert.equal(first.args[2].value,'"Pending"');
  assert.equal(trial([...args,'C4:C7','"<19"']).result.value,'18.2');
  assert.equal(trial([...args.slice(0,2),'"Pending']).args[2].invalid,true);
  assert.equal(preview(q,'=RAND()').result.volatile,true);
  assert.equal(preview(q,'=IFERROR(FUNCTIONNOTLOCAL(1),0)').result.pending,'FUNCTIONNOTLOCAL');
  assert.equal(preview(q,'=IFERROR(1/0,0)').result.value,'0');
  assert.equal(q.ast(),original);
  assert.deepEqual(q.state(),previous);
  assert.equal(randomCalls,beforeCalls);
  assert.equal(value(q,'H28'),21);
  const cells=grid(q);
  for(const [k,f] of Object.entries({H5:'=MAXIFS(C4:C7,D4:D7,"Pending")',H25:'=LET(x,C5,x*2)',
    H55:'=SUM(FILTER(C4:C7,D4:D7="Pending"))',H139:'=ROWS(GROUPBY(D4:D7,C4:C7,SUM,0,0))',J10:'=SUM(J4#)'})) {
    assert.equal(cells[k].formulaBarValue,f);
  }
  assert.equal(editableXlsxFormula('=_xlfn.LET(_xlpm.x,"_xlpm.x _xlfn.FOO()",_xlpm.x&my_xlfn.name)'),
    '=LET(x,"_xlpm.x _xlfn.FOO()",x&my_xlfn.name)');
  assert.equal(editableXlsxFormula('=_xlfn.Name+MyTable[_xlfn.Foo]'),'=_xlfn.Name+MyTable[_xlfn.Foo]');
  const extensions=inspect(new Map(),[],{},q.ast());
  const entries=ref=>extensions.filter(row=>row.reference===ref);
  for(const k of ['H5','H12','H13','H75']) assert.equal(entries(k)[0].functionSupport,'recalculate',k);
  assert.equal(entries('H32')[0].functionSupport,'recalculate');
  assert.equal(entries('H61')[0].functionSupport,'recalculate');
  assert.equal(entries('H133')[0].functionSupport,'recalculate');
  assert.equal(entries('H139')[0].functionSupport,'recalculate');
  assert.deepEqual(entries('H75').map(row=>row.title),['_xlfn.REDUCE','_xlfn.LAMBDA']);
  assert.equal(value(q,'H131'),'￥1,234.56');
  assert.equal(cells.H139.calculationIssue,undefined);
  assert.equal(value(q,'H139'),2);
  assert.equal(editableXlsxFormula('=_xlpm.Project+_xleta.Project'), '=_xlpm.Project+_xleta.Project');
  const errors=view(q.ast(),{view:'formulaAudit',sheet,cell:'H144',direction:'errors'}).targets.filter(t=>t.start==='H144');
  assert.equal(errors.length,1);
  assert.equal(errors[0].calculationIssue,undefined);
  assert.match(errors[0].error,/#VALUE!/u);
  q.close();
});
test('F048 F049 — header and zero, single, horizontal and multi-column sums',()=>{
  const name='xlsx-46-retention-grid-workbench.xlsx',q=open(name,readFileSync(join(fixtures,name)));
  const id=q.ast().workbook.sheets.find(s=>s.name==='Audited shifts').id;
  const plan=range=>view(q.ast(),{view:'auto-sum-plan',sheet:id,range}).plan;
  assert.deepEqual(plan('B5'),[{cell:'B5',formula:'SUM(B2:B4)'}]);
  assert.deepEqual(plan('C4'),[{cell:'C4',formula:'SUM(B4:B4)'}]);
  assert.deepEqual(plan('B2:C5'),[{cell:'B5',formula:'SUM(B2:B4)'},{cell:'C5',formula:'SUM(C2:C4)'}]);
  assert.equal(q.state().revision,0);
  const filtered=open(name,readFileSync(join(fixtures,name)));
  filtered.apply({kind:'sheet.setAutoFilterColumn',sheetId:id,reference:'A1:B4',columnId:0,criteria:{kind:'values',values:['Evening','Reserve'],blank:false}});
  const query={view:'auto-sum-plan',sheet:id,range:'B5'};
  assert.equal(view(filtered.ast(),query).plan[0].formula,'SUBTOTAL(9,B2:B4)');
  filtered.apply({kind:'sheet.autoSumSelection',sheetId:id,range:'B5'});
  assert.equal(value(filtered,'B5',id),35);
  filtered.close();
  q.apply({kind:'sheet.autoSumSelection',sheetId:id,range:'B5'});
  assert.equal(get(q,'B5',id).formula.text,'SUM(B2:B4)');
  assert.equal(value(q,'B5',id),50);
  q.apply({kind:'sheet.setCell',sheet:id,cell:'B1',value:500});
  assert.equal(value(q,'B5',id),50);
  assert.equal(get(q,'B5',id).formula.text,'SUM(B2:B4)');
  q.close();
});

test('Local extensions recalculate as formula nodes on edit, save and reload',()=>{
  const doc=open(file,bytes);
  set(doc,'C5',20);
  const suite=samples.filter(([ref])=>/^H1(3[2-9]|4[0-6])$/u.test(ref));
  for(const [id,source] of suite) fx(doc,id,editableXlsxFormula('='+source).slice(1));
  function verify(session) {
    const cells=grid(session);
    for (const [id,source,type,,expected] of suite) {
      compare(value(session,id),type==='n'?+expected:expected,id);
      assert.equal(cells[id].calculationIssue,undefined,id);
      if (session!==doc && (source.includes('_wpsfn.')||source.includes('_xleta.'))) assert.equal(get(session,id).formula.text,source);
    }
  }
  verify(doc);
  fx(doc,'L5','GROUPBY(D4:D7,C4:C7,SUM,0,0)');
  fx(doc,'P5','REPTARRAY(C4:C5,2,2)');
  const verifySpill=q=>{
    for (const [id,result] of Object.entries({L5:'Pending',M5:38.2,L6:'Reviewed',M6:35.8,P5:17,Q5:17,P6:20,Q6:20,P7:17,Q8:20})) compare(value(q,id),result,id);
  };
  verifySpill(doc);
  const saved=open(file,doc.save());
  verify(saved);verifySpill(saved);
  fx(saved,'P5','REPTARRAY(C4:C5,1,1)');
  assert.equal(value(saved,'P7'),undefined);
  saved.undo();verifySpill(saved);
  doc.close();saved.close();
});
