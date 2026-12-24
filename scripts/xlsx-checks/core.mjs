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
import { documentCheck } from '../document-check.mjs';
const checkFiles = documentCheck('xlsx', 'core');
import { xlsxPart } from '../xlsx-session.mjs';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { test } from 'node:test';
import { unzipSync,zipSync } from 'fflate';
import { createXlsxDocumentSession } from '../xlsx-session.mjs';
const { readXlsxAgentView,readXlsxAgentSelection } = await xlsxPart('ast/agentView.js');

const fixtures = checkFiles.fixtures;
const original = readFileSync(join(fixtures,'xlsx-05-formula-references-and-errors.xlsx'));
const first = 'workbook:sheet:1', second = 'workbook:sheet:2';
const open = (bytes=original) => createXlsxDocumentSession('core.xlsx',bytes);
const read = (s,selector) => s.readWorkbookView({view:'xlsx-agent-ast',selector}).xlsx;
const cell = (s,sheetId,cell) => read(s,{scope:'cell',sheetId,cell}).cell;
const set = (cell,value,sheet=second) => ({kind:'sheet.setCell',sheet,cell,value});
const insert = {kind:'sheet.insertRows',sheetId:second,beforeRow:5,count:3};
function fixture(extra='') {
  const parts = unzipSync(original);
  const xml = body => Buffer.from('<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'+body+'</worksheet>');
  const workbook = Buffer.from(parts['xl/workbook.xml']).toString()
    .replace('name="Inputs"','name="明细"').replace('name="Calculations"','name="汇总"')
    .replace('</x:workbook>','<x:definedNames><x:definedName name="Amounts">明细!$B$2:$B$7</x:definedName></x:definedNames></x:workbook>');
  parts['xl/workbook.xml'] = Buffer.from(workbook);
  parts['xl/worksheets/sheet1.xml'] = xml(`<sheetData>
    <row r="1"><c r="A1"><f>明细!$B$5</f><v>40</v></c><c r="Z1"><v>99</v></c></row>
    <row r="2"><c r="A2"><f>SUM(明细!B2:B7)</f><v>210</v></c></row>
    <row r="3"><c r="A3"><f>SUM(Amounts)</f><v>210</v></c></row>
    <row r="4"><c r="A4" t="str"><f>"明细!B5"</f><v>明细!B5</v></c></row>
  </sheetData>`);
  const rows = [2,3,4,5,6,7].map(i=>`<row r="${i}"><c r="A${i}"><v>${i-1}</v></c><c r="B${i}"><v>${10*(i-1)}</v></c>${i===5?'<c r="C5"><f>$B$5+B5</f><v>80</v></c>':''}</row>`).join('');
  parts['xl/worksheets/sheet2.xml'] = xml(`<sheetData>
    <row r="1"><c r="A1" t="inlineStr"><is><t>编号</t></is></c><c r="B1" t="inlineStr"><is><t>金额</t></is></c></row>
    ${rows}<row r="9"><c r="B9"><f>SUM(B2:B7)</f><v>210</v></c></row>
  </sheetData><mergeCells count="1"><mergeCell ref="E6:F6"/></mergeCells>
  <conditionalFormatting sqref="B2:B7"><cfRule type="expression" priority="1"><formula>B2&gt;35</formula></cfRule></conditionalFormatting>
  <dataValidations count="1"><dataValidation type="whole" operator="greaterThan" showErrorMessage="1" sqref="B2:B7">
    <formula1>0</formula1></dataValidation></dataValidations>${extra}`);
  return Buffer.from(zipSync(parts));
}

test('XLSX-K-051/052 dynamic scalar dependencies survive repeated writes and invalidate on a formula edit',()=>{
  const s = open(), initial = s.ast();
  for (const [index,value] of [20,3,1,28].entries()) {
    const {calculations:[stats]} = s.apply(set('B4',value));
    assert.equal(stats.reusedBindings,index!==0);
    assert.equal(stats.parsedFormulas,index ? 0 : 8);
    assert.equal(stats.indexedCells,index ? 0 : 154);
    assert.equal(stats.evaluatedFormulas,5);
    assert.equal(cell(s,first,'C4').value,value+43);
    assert.equal(s.ast().source,initial.source);
    assert.equal(initial.worksheets.get(second).cells.find(c=>c.reference==='B4').content.value,12);
  }
  assert.equal(s.apply({kind:'workbook.recalculate'}).changed,false);
  const changed=s.apply({...set('C4',null,first),formula:{kind:'normal',text:'Inputs!B5*3'}});
  assert.equal(changed.calculations[0].reusedBindings,false);
  const expected=cell(s,second,'B5').value*3;
  s.apply(set('B4',92));
  assert.equal(cell(s,first,'C4').value,expected);
  s.apply(set('B5',7));
  assert.equal(cell(s,first,'C4').value,21);
  assert.equal(cell(open(s.serialize()),first,'C4').value,21);
});

test('XLSX-K-012/031/158 sparse reads, range bounds and single-transaction 10,000-cell write',t=>{
  const s = open(), start=performance.now();
  const result=s.apply({kind:'sheet.setRange',sheet:second,startCell:'A101',
    values:Array.from({length:1000},(_,r)=>Array.from({length:10},(_,c)=>r*10+c))});
  const edited=performance.now();
  assert.equal(s.state().generation,1);
  assert.equal(result.changedNodeIds.filter(id=>id.startsWith('xlsx:cell:')).length,10000);
  const file=s.serialize(),saved=performance.now();
  t.diagnostic('10000 cells, edit '+(edited-start).toFixed(1)+' ms, serialize '+(saved-edited).toFixed(1)+' ms');
  const originalParts=unzipSync(original), actualParts=unzipSync(file);
  for (const path of Object.keys(actualParts)) {
    if (!Buffer.from(actualParts[path]).equals(originalParts[path])) assert.ok(result.changedParts.includes(path),path);
  }
  for (const book of [s,open(file)]) {
    const sheet=read(book,{scope:'sheet',sheetId:second});
    assert.equal(sheet.sheet.materializedRows,1016);
    assert.equal(sheet.sheet.dimension,'A1:J1100');
    assert.equal(cell(book,second,'J1100').value,9999);
    assert.equal(cell(book,second,'J1101').present,false);
  }
  s.undo();
  assert.deepEqual(s.serialize(),original);
  s.apply(set('XFD1048576',0));
  const range={scope:'range',sheetId:second,range:'XFD1:XFD1048576'};
  assert.deepEqual(read(s,range).items.map(x=>x.value),[0]);
  s.apply(set('XFD1048576',null));
  assert.equal(read(s,range).total,0);
  assert.equal(read(s,{scope:'sheet',sheetId:second}).sheet.materializedRows,16);
});

test('XLSX-K-151/155/157/158 AST reads without a preview, compiler, or file and with mutable responses',()=>{
  const s=open(fixture());
  const long='📝'.repeat(180)+'末尾';
  s.apply({kind:'sheet.setRange',sheet:second,startCell:'A100001',values:[[long,false,0,'','0012','=2+2']]});
  const before=s.ast(), state=s.state(), bytes=s.serialize();
  const ast={...before,get preview(){throw new Error('preview read');}};
  const query=selector=>readXlsxAgentView(ast,selector).xlsx;
  const range={scope:'range',sheetId:second,range:'A100001:G100001'};
  const cells=query(range).items;
  assert.equal(cells[0].valueLength,long.length);
  assert.deepEqual(cells.slice(1).map(x=>x.value),[false,0,'','0012','=2+2']);
  assert.equal(query({scope:'cell',sheetId:second,cell:'A100001'}).cell.value,long);
  assert.equal(query({scope:'search',target:'value',query:'末尾'}).items[0].reference,'A100001');
  assert.equal(query({scope:'search',target:'formula',query:'明细!$B$5'}).items[0].reference,'A1');
  assert.equal(query({scope:'cell',sheetId:first,cell:'A2'}).cell.value,210);
  const selection={sheet:second,ranges:['A100001:F100001'],materialize:true};
  assert.equal(readXlsxAgentSelection(ast,selection).text,[long,'FALSE','0','','0012','=2+2'].join('\t'));
  const rules={scope:'objects',sheetId:second};
  const rule=()=>query(rules).items.find(x=>x.kind==='dataValidation');
  rule().ranges[0]='A1';
  assert.deepEqual(rule().ranges,['B2:B7']);
  for (const scope of ['overview','names','extensions','package']) query({scope});
  for (const scope of ['sheet','tables']) query({scope,sheetId:second});
  assert.equal(s.ast(),before);
  assert.deepEqual(s.state(),state);
  assert.deepEqual(s.serialize(),bytes);
});

test('XLSX-K-015/017 stale versions, cross-session approvals and failed batches cannot publish',()=>{
  const s=open(fixture()), other=open(fixture()), initial=s.state(), before=s.ast();
  const command=set('B4',7);
  const {approval}=s.readWorkbookView({view:'validateInput',command});
  assert.throws(()=>other.apply({...command,validationApproval:approval}));
  assert.throws(()=>s.apply({...command,validationApproval:{...approval,proof:'forged'}}));
  assert.throws(()=>s.apply({kind:'document.batch',commands:[command,set('B5',-1)]}));
  assert.equal(s.ast(),before);
  assert.deepEqual(s.state(),initial);
  s.apply({...command,validationApproval:approval},initial);
  s.undo();
  assert.throws(()=>s.apply(command,initial),{code:'XLSX_STALE_REVISION'});
  assert.throws(()=>s.apply({...command,validationApproval:approval}));
  const latest=s.state();
  assert.throws(()=>s.apply(command,{...latest,id:other.state().id}),{code:'XLSX_STALE_REVISION'});
  s.apply(set('B4',16),latest);
  assert.equal(cell(s,second,'B4').value,16);
  assert.equal(s.state().canRedo,false);
});

test('XLSX-V12 row insertion relocates AST references, rules and pending caches before compilation',()=>{
  const input=fixture(), s=open(input), initial=s.ast();
  const summary=(book,total)=>{
    const amount=cell(book,second,'B8');
    assert.equal(amount.value,40);
    assert.equal(cell(book,second,'A8').value,4);
    assert.equal(cell(book,second,'C8').formula.text,'$B$8+B8');
    assert.equal(cell(book,second,'C8').value,80);
    assert.equal(cell(book,second,'B12').formula.text,'SUM(B2:B10)');
    assert.equal(cell(book,second,'B12').value,total);
    assert.equal(cell(book,first,'A1').formula.text,'明细!$B$8');
    assert.equal(cell(book,first,'A1').value,40);
    assert.equal(cell(book,first,'A2').formula.text,'SUM(明细!B2:B10)');
    assert.equal(cell(book,first,'A2').value,total);
    assert.equal(cell(book,first,'A3').value,total);
    assert.equal(cell(book,first,'A4').value,'明细!B5');
    assert.equal(cell(book,first,'A4').formula.text,'"明细!B5"');
    assert.equal(cell(book,first,'Z1').value,99);
    assert.equal(read(book,{scope:'names'}).items[0].formula,'明细!$B$2:$B$10');
    const objects=read(book,{scope:'objects',sheetId:second}).items;
    assert.equal(objects.find(x=>x.kind==='merge').reference,'E9:F9');
    for (const kind of ['dataValidation','conditionalFormattingRule']) {
      assert.deepEqual(objects.find(x=>x.kind===kind).ranges,['B2:B10']);
    }
    const rule=book.ast().worksheets.get(second).conditionalFormattingRules[0];
    assert.deepEqual(rule.formulas,['B2>35']);
  };
  s.apply(insert);
  assert.ok(s.ast().source===initial.source,'a domain insertion must not reparse the workbook');
  summary(s,210);
  for (const address of ['B5','B6','B7']) assert.equal(cell(s,second,address).present,false);
  assert.throws(()=>s.apply(set('B5',-1)));
  assert.equal(s.state().revision,1);
  const result=s.apply({kind:'sheet.setRange',sheet:second,startCell:'B5',values:[[1],[2],[3]]});
  assert.equal(result.calculations[0].targetedFormulas,3);
  summary(s,216);
  s.undo(); summary(s,210);
  s.undo(); assert.equal(s.ast(),initial); assert.deepEqual(s.serialize(),input);
  s.redo(); s.redo(); summary(s,216);
  assert.equal(s.state().revision,2);
  summary(open(s.serialize()),216);
});

test('XLSX-K-071 insertion is a grid ordering barrier and rejects overflow atomically',()=>{
  const s=open(fixture());
  s.apply(set('B5',41));
  s.apply(insert);
  s.apply(set('B5',1));
  for (const book of [s,open(s.serialize())]) {
    assert.equal(cell(book,second,'B8').value,41);
    assert.equal(cell(book,second,'B5').value,1);
    assert.equal(cell(book,second,'C8').value,82);
    assert.equal(cell(book,second,'B12').value,212);
    assert.equal(cell(book,first,'A1').value,41);
  }
  const start=s.ast().source;
  s.apply({kind:'sheet.insertColumns',sheetId:second,beforeColumn:2,count:2});
  assert.ok(s.ast().source===start);
  for (const book of [s,open(s.serialize())]) {
    assert.equal(cell(book,second,'D8').value,41);
    assert.equal(cell(book,second,'E8').formula.text,'$D$8+D8');
    assert.equal(cell(book,first,'A1').formula.text,'明细!$D$8');
    assert.equal(cell(book,first,'A3').value,212);
  }
  s.apply(set('XFD1048576',5));
  const before=s.ast();
  assert.throws(()=>s.apply(insert),/overflow/);
  assert.throws(()=>s.apply({kind:'sheet.insertColumns',sheetId:second,beforeColumn:1,count:1}),/overflow/);
  assert.equal(s.ast(),before);
});

test('XLSX-K-004 snapshot indexes and nested edits cannot be changed via a retained handle',()=>{
  const s=open(fixture()), a=s.ast(), w=a.worksheets.get(second);
  assert.throws(()=>a.worksheets.delete(second),TypeError);
  assert.throws(()=>w.cellPresentations.clear(),TypeError);
  assert.throws(()=>w.layout.rows.set(5,{}),TypeError);
  assert.throws(()=>{w.cells[0].content.value.text='bad'},TypeError);
  const command={kind:'sheet.setTypedCell',sheetId:second,cell:'B5',content:{kind:'number',value:99}};
  const res=s.apply(command);
  command.content.value=400;
  assert.throws(()=>{res.structuralChanges[0].after.content.value=-5},TypeError);
  assert.equal(cell(s,second,'B5').value,99);
  s.serialize(); s.undo(); assert.equal(s.ast(),a); assert.equal(cell(s,second,'B5').value,40);
  s.redo(); assert.equal(cell(s,second,'B5').value,99);
});

test('XLSX-K-122 inserting then filling is one atomic history step including validation',()=>{
  const s=open(fixture()), before=s.ast(), state=s.state();
  const fill = v=>({kind:'sheet.setRange',sheet:second,startCell:'B5',values:[[1],[2],[v]]});
  const batch = v=>({kind:'document.batch',commands:[insert,fill(v)]});
  assert.throws(()=>s.apply(batch(-1)));
  assert.equal(s.ast(),before);
  assert.deepEqual(s.state(),state);
  s.apply(batch(3));
  assert.equal(cell(s,first,'A3').value,216);
  assert.equal(s.state().revision,1);
  s.undo();
  assert.equal(s.ast(),before);
  s.redo();
  assert.equal(cell(open(s.serialize()),first,'A3').value,216);
});

test('XLSX-K-155/160 whole columns, manual caches, unreadable sheets and truncation',()=>{
  const s=open(fixture());
  s.apply(set('XFD1',false)); s.apply(set('XFD1048576',0));
  assert.deepEqual(read(s,{scope:'range',sheetId:second,range:'$XFD:$XFD'}).items.map(x=>x.value),[false,0]);
  assert.equal(read(s,{scope:'range',sheetId:second,range:'1048576:1048576'}).items[0].value,0);
  assert.throws(()=>read(s,{scope:'range',sheetId:second,range:'A:XFE'}));
  s.apply({kind:'workbook.setCalculation',mode:'manual'});
  s.apply(set('B5',42));
  const cached=cell(s,first,'A1');
  assert.equal(cached.value,40);
  assert.equal(cached.calculationIssue.code,'MANUAL');
  assert.match(s.readWorkbookView({view:'selection-reference',sheet:first,ranges:['A1'],materialize:true}).text,/未重算/u);
  s.apply({kind:'workbook.recalculate'});
  assert.equal(cell(s,first,'A1').value,42);
  assert.equal(cell(s,first,'A1').calculationIssue,undefined);
  const ast=s.ast();
  const worksheets=new Map(ast.worksheets);
  worksheets.set(first,{...worksheets.get(first),opaqueSource:true});
  worksheets.set(second,{...worksheets.get(second),extensions:[{id:'large',items:Array(1024).fill('X'.repeat(3000))}]});
  const query=selector=>readXlsxAgentView({...ast,worksheets},selector).xlsx;
  assert.throws(()=>query({scope:'cell',sheetId:first,cell:'A1'}),/无法解析/u);
  assert.equal(query({scope:'search',query:'42'}).incomplete,true);
  const ext=query({scope:'extensions',sheetId:second}).items[0];
  assert.ok(ext.truncated && JSON.stringify(ext).length < 5000);
});

test('XLSX-K-006/071/151 names, links, ranges and relationships in one AST before save',()=>{
  const s=open(fixture()), base=s.ast();
  const local={kind:'sheet.setHyperlink',sheetId:first,range:'A5',location:'明细!B5',tooltip:'Jump'};
  const external={kind:'sheet.setHyperlink',sheetId:second,range:'B5',target:'https://example.com/report',location:'明细!B5'};
  const link=(book,sheetId)=>read(book,{scope:'objects',sheetId}).items.find(item=>item.kind==='hyperlink');
  const relationships=book=>read(book,{scope:'package',part:'xl/worksheets/sheet2.xml'}).items.filter(r=>r.mode==='External');
  assert.throws(()=>s.apply({...external,target:'javascript:blocked()'}),/blocked/u);
  s.apply(local);
  assert.equal(s.apply(local).changed,false);
  s.apply(external);
  s.apply({...external,range:'B6'});
  assert.equal(relationships(s).length,1);
  assert.equal(link(s,second).relationshipId,relationships(s)[0].id);
  assert.throws(()=>s.apply({...local,range:'A4:A5'}),/overlaps/u);
  s.apply(insert);
  assert.equal(link(s,first).location,'明细!B8');
  assert.equal(link(s,second).reference,'B8');
  assert.throws(()=>s.apply({kind:'workbook.renameSheet',sheetId:second,name:'汇总'}),/Duplicate/u);
  const name="明细 O'Brien";
  s.apply({kind:'workbook.renameSheet',sheetId:second,name});
  assert.equal(s.ast().source,base.source);
  assert.equal(s.ast().preview.workbook.sheets[1].name,name);
  assert.equal(s.ast().preview.workbook.sheets[1].rows.find(row=>row.index===8).cells[1].hyperlink.target,external.target);
  const compare=book=>{
    assert.equal(read(book,{scope:'sheet',sheetId:second}).sheet.name,name);
    assert.equal(link(book,first).location,"'明细 O''Brien'!B8");
    assert.equal(link(book,second).target,external.target);
    assert.equal(link(book,second).location,'明细!B5');
    assert.equal(cell(book,first,'A1').formula.text,"'明细 O''Brien'!$B$8");
    assert.equal(cell(book,first,'A4').formula.text,'"明细!B5"');
    assert.equal(read(book,{scope:'names'}).items[0].formula,"'明细 O''Brien'!$B$2:$B$10");
    assert.equal(relationships(book).length,1);
    assert.equal(relationships(book)[0].id,link(book,second).relationshipId);
  };
  compare(s);
  compare(open(s.serialize()));
  s.apply({kind:'sheet.deleteHyperlink',sheetId:second,range:'B8'});
  assert.equal(relationships(s).length,1);
  s.apply({kind:'sheet.deleteHyperlink',sheetId:second,range:'B9'});
  for (const book of [s,open(s.serialize())]) {
    assert.equal(relationships(book).length,0);
    assert.equal(link(book,second),undefined);
  }
});

test('XLSX-K-155 blank, absent, empty string, boolean, zero, date, error and blocked formula keep separate semantics',()=>{
  const s=open();
  const typed=(cell,content)=>({kind:'sheet.setTypedCell',sheetId:second,cell,content});
  s.apply({kind:'document.batch',commands:[
    typed('B4',{kind:'blank'}),set('M1',''),set('M2',false),set('M3',0),
    typed('M4',{kind:'date',iso:'2026-01-30'}),typed('M5',{kind:'error',code:'#N/A'}),
    {...set('M6',null),formula:{kind:'normal',text:'_xlfn.NOLOCAL(5)'}},
  ]});
  for (const book of [s,open(s.serialize())]) {
    assert.equal(cell(book,second,'B4').present,true);
    assert.equal(cell(book,second,'B4').valueKind,'blank');
    assert.equal(cell(book,second,'M7').present,false);
    const area=read(book,{scope:'range',sheetId:second,range:'M1:M6'}).items;
    assert.deepEqual(area.slice(0,5).map(c=>[c.valueKind,c.value]),[
      ['inlineString',''],['boolean',false],['number',0],['date','2026-01-30'],['error','#N/A']]);
    assert.equal(area[5].calculationIssue.state,'pending');
    assert.equal(area[5].value,null);
    const issue=read(book,{scope:'diagnostics',sheetId:second}).items.find(x=>x.cell==='M6' && x.kind==='formula');
    assert.equal(issue.state,'pending');
    assert.equal(issue.source,'Inputs!M6');
  }
});

test('XLSX-K-154 cross-locate rules, objects, relationships, read-only sheets and damaged grids',()=>{
  const load=name=>createXlsxDocumentSession(name,readFileSync(join(fixtures,name)));
  const macro=load('xlsx-44-legacy-macrosheet-identities.xlsm');
  const overview=read(macro,{scope:'overview'});
  for (const sheet of overview.items.filter(s=>s.kind!=='worksheet')) {
    assert.equal(sheet.readOnly,true);
    assert.equal(sheet.capabilities.content,sheet.kind==='chartSheet'?'chart-read-only':'preserve-only');
    if (sheet.kind==='macroSheet') assert.equal(sheet.capabilities.execution,'blocked');
    const sheetId=sheet.id;
    assert.equal(read(macro,{scope:'sheet',sheetId}).incomplete,true);
    assert.throws(()=>read(macro,{scope:'search',sheetId,query:'text'}),/没有可读取/u);
    assert.throws(()=>read(macro,{scope:'cell',sheetId,cell:'A1'}),/没有可读取/u);
  }
  const catalog=load('xlsx-04-tables-validation-review.xlsx');
  const table=read(catalog,{scope:'tables',sheetId:first}).items[0];
  assert.ok(table.id && table.range && table.partPath);
  assert.equal(read(catalog,{scope:'package',part:table.partPath}).part.path,table.partPath);
  const ids=read(catalog,{scope:'objects',sheetId:first}).items;
  for(const kind of ['merge','threadedComment','dataValidation','conditionalFormattingRule']) {
    const object=ids.find(item=>item.kind===kind);
    assert.ok(object.id && (object.reference || object.ranges));
  }
  const drawing=load('xlsx-112-native-relative-owners.xlsx');
  const sheets=read(drawing,{scope:'overview'}).items;
  const drawings=sheets.flatMap(s=>read(drawing,{scope:'objects',sheetId:s.id}).items).filter(obj=>obj.kind==='drawing');
  assert.ok(drawings.length);
  for(const item of drawings) {
    assert.ok(item.id && item.anchor);
    assert.equal(read(drawing,{scope:'package',part:item.drawingPartPath}).part.path,item.drawingPartPath);
  }
  const extensions=sheets.flatMap(s=>read(drawing,{scope:'extensions',sheetId:s.id}).items);
  assert.ok(extensions.some(item=>item.id && item.uri && item.policy));
  const parts=unzipSync(original);
  parts['xl/worksheets/sheet2.xml']=Buffer.from('<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="3"><c r="A2"><v>8</v></c></row></sheetData></worksheet>');
  const broken=open(zipSync(parts));
  const detail=read(broken,{scope:'sheet',sheetId:second});
  assert.equal(detail.sheet.grid,'unreadable');
  assert.equal(detail.incomplete,true);
  assert.equal(detail.total,undefined);
  assert.equal(detail.sheet.materializedCells,undefined);
  assert.deepEqual(read(broken,{scope:'search',query:'test'}).unreadableSheetIds,[second]);
  const diagnostic=read(broken,{scope:'diagnostics',sheetId:second}).items;
  assert.ok(diagnostic.some(d=>d.kind==='parse' && d.message.includes('A2')));
  assert.ok(diagnostic.some(d=>d.kind==='unreadable' && d.sheetId===second));
  assert.throws(()=>cell(broken,second,'A2'),/无法解析/u);
});
