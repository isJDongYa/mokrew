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
import { createEmptyXlsxDocumentSession as blank, createXlsxDocumentSession as open, xlsxSchemaCheck, xlsxReference } from '../xlsx-session.mjs';
// Per-key sorting and CT_SortState persistence. No writes to source fixtures.
import {test} from 'node:test';
import {spawnSync} from 'node:child_process';
import assert from 'node:assert/strict';
import {readFileSync} from 'node:fs';
import {resolve} from 'node:path';
import {unzipSync,zipSync,strFromU8,strToU8} from 'fflate';

const runFiles=xlsxSchemaCheck('sort-options');
const original=readFileSync(resolve(runFiles.fixtures,'xlsx-04-tables-validation-review.xlsx'));
const name='sort.xlsx',sheetId='workbook:sheet:1',pagePart='xl/worksheets/sheet1.xml',tablePart='xl/tables/table1.xml';
const options={preview:false};
const page=s=>s.ast().worksheets.get(sheetId),table=s=>page(s).tables[0];
const cell=(s,cell)=>s.readWorkbookView({view:'xlsx-agent-ast',selector:{scope:'cell',sheetId,cell}}).xlsx.cell.value;
const write=(s,values)=>s.apply({kind:'sheet.setRange',sheet:sheetId,startCell:'A1',values});
const key=(column,order='ascending',props={})=>({column,order,...props});
const sort=(range,keys,props={})=>({kind:'sheet.sortRange',sheetId,range,keys,...props});
const values=(s,column,first,last)=>Array.from({length:last-first+1},(_,i)=>cell(s,column+(first+i)));
const bytes=s=>s.compile({mode:'full'}).bytes;
const run=(data,fn)=>{
  const s=data?open(name,data,options):blank(name,options);
  try{fn(s)}finally{s.close()}
};
function verify(s,check,xml=()=>{}){
  check(s);
  for(const mode of ['incremental','full']){
    const {bytes,report}=s.compile({mode});
    if(mode==='incremental')assert.deepEqual(report.unplanned,[]);
    const parts=unzipSync(bytes);
    xml(file=>strFromU8(parts[file]));
    run(bytes,check);
  }
}
function reject(s,command,pattern){
  const before=s.state();
  assert.throws(()=>s.apply(command),pattern);
  assert.deepEqual(s.state(),before);
}
const ids=(s,expected)=>assert.deepEqual(values(s,'A',4,21),expected.map(i=>'RV-'+i));
const reviewOrder=[18,17,15,14,12,11,9,8,6,5,3,2,16,13,10,7,4,1];
const reviewKeys=[key(4),key(3,'descending')];
function validateTable(xml,strict=false){
  const root=runFiles.schema;
  const check=spawnSync('xmllint',['--nonet','--noout','--schema',resolve(root,strict?'schema1':'schema4','sml.xsd'),'-'],{input:xml});
  assert.equal(check.status,0,check.stderr?.toString());
}
const reviewSort=(s,keys=reviewKeys)=>s.apply(sort('A3:F21',keys,{tableId:table(s).id,hasHeader:true}));

test('04 Review without filter arrows: Status ascending and Reading descending, native table sort, undo/redo',()=>run(original,s=>{
  assert.equal(table(s).autoFilter,false);
  const reference=xlsxReference('sort','srlevelsout.xlsx');
  const expected=[];
  run(readFileSync(reference),b=>{
    for(const column of 'ABCDEF')expected.push(values(b,column,4,21));
  });
  reviewSort(s);
  const check=b=>{
    ids(b,reviewOrder);
    for(const [i,column] of [...'ABCDEF'].entries())assert.deepEqual(values(b,column,4,21),expected[i]);
    assert.equal(table(b).autoFilter,false);
    assert.equal(table(b).sortState.reference,'A4:F21');
    assert.deepEqual(table(b).sortState.conditions.map(c=>[c.reference,c.descending]),[['D4:D21',false],['C4:C21',true]]);
    assert.equal(page(b).sortState,undefined);
    assert.equal(cell(b,'C3'),'Reading');
    assert.equal(cell(b,'C4'),27.2);
    assert.equal(cell(b,'C21'),17);
  };
  verify(s,check,xml=>{
    validateTable(xml(tablePart));
    assert.doesNotMatch(xml(tablePart),/<(?:\w+:)?autoFilter\b/u);
    assert.match(xml(tablePart),/<(?:\w+:)?sortState ref="A4:F21".*?<(?:\w+:)?tableColumns/su);
    assert.doesNotMatch(xml(pagePart),/<(?:\w+:)?sortState\b/u);
  });
  assert.ok(s.undo());ids(s,Array.from({length:18},(_,i)=>i+1));
  assert.ok(s.redo());check(s);
}));

test('04 unscoped full table sort resolves the table without enabling its filter',()=>run(original,s=>{
  s.apply(sort('A3:F21',reviewKeys,{hasHeader:true}));
  verify(s,b=>{
    ids(b,reviewOrder);
    assert.equal(cell(b,'C3'),'Reading');
    assert.equal(table(b).autoFilter,false);
    assert.equal(table(b).sortState.reference,'A4:F21');
    assert.equal(page(b).sortState,undefined);
  });
}));

const tableCommand=(name='Data',range='A3:B6',options={})=>({
  kind:'sheet.addTable',sheetId,name,range,autoFilter:false,columns:[{name:'Key'},{name:'Value'}],...options
});
const records=[['Key','Value'],['C',3],['A',2],['B',1]];
const setRecords=startCell=>({kind:'sheet.setRange',sheet:sheetId,startCell,values:records});
const unsafe={code:'XLSX_TABLE_SORT_RANGE'};

test('whole-column clipping, partial table and wrong header flag reject before any data or style change',()=>run(null,s=>{
  s.apply(setRecords('A3'));
  s.apply(tableCommand());
  const before=s.ast();
  // A1:B6 is the range produced by clipping the whole-column selection A:B.
  for(const range of ['A1:B6','A2:B7','A3:C6','A3:A6','A4:A6','A4:B5','A3:B5','B4:C5']){
    reject(s,sort(range,[key(1)],{hasHeader:false}),unsafe);
    reject(s,sort(range,[key(1,'ascending',{sortBy:'cellColor',color:'#CDABEF'})],{hasHeader:true}),unsafe);
  }
  reject(s,sort('A3:B6',[key(1)],{hasHeader:false}),unsafe);
  reject(s,sort('A4:B6',[key(1)],{hasHeader:true}),unsafe);
  assert.equal(s.ast(),before);
  verify(s,b=>{
    assert.equal(table(b).range,'A3:B6');
    assert.equal(table(b).sortState,undefined);
    assert.equal(page(b).sortState,undefined);
    assert.deepEqual(page(b).cells.map(c=>c.reference),['A3','B3','A4','B4','A5','B5','A6','B6']);
    assert.deepEqual(values(b,'A',3,6),['Key','C','A','B']);
    assert.deepEqual(values(b,'B',3,6),['Value',3,2,1]);
  });
}));

test('same-batch table creation rolls back when an unscoped sort crosses its boundary',()=>run(null,s=>{
  reject(s,{kind:'document.batch',commands:[setRecords('A3'),tableCommand(),sort('A1:B6',[key(1)])]},unsafe);
  assert.equal(page(s).tables.length,0);
  assert.equal(page(s).cells.length,0);
}));

test('cross-table sort refuses two owners, adjacent ordinary range keeps its own worksheet sort',()=>run(null,s=>{
  s.apply(setRecords('A3'));
  s.apply(setRecords('C3'));
  s.apply(setRecords('E3'));
  s.apply(tableCommand());
  s.apply(tableCommand('Other','E3:F6'));
  reject(s,sort('A3:F6',[key(1)],{hasHeader:true}),unsafe);
  reject(s,sort('A3:F6',[key(1)],{tableId:table(s).id}),unsafe);
  reject(s,sort('C3:D6',[key(1)],{tableId:table(s).id}));
  s.apply(sort('C3:D6',[key(1)],{hasHeader:true}));
  s.apply(sort('A4:B6',[key(1)],{hasHeader:false}));
  verify(s,b=>{
    assert.deepEqual(values(b,'A',3,6),['Key','A','B','C']);
    assert.deepEqual(values(b,'C',3,6),['Key','A','B','C']);
    assert.deepEqual(values(b,'E',3,6),['Key','C','A','B']);
    assert.equal(page(b).sortState.reference,'C3:D6');
    assert.equal(table(b).sortState.reference,'A4:B6');
    assert.equal(page(b).tables[1].sortState,undefined);
  });
}));

for(const withFilter of [false,true])test('infer header, exclude totals and retain sort owner, filter='+withFilter,()=>run(null,s=>{
  write(s,[...records,['Total',6]]);
  s.apply(tableCommand('Data','A1:B5',{totalsRowCount:1,autoFilter:withFilter}));
  reject(s,sort('A2:B5',[key(1)]),unsafe);
  reject(s,sort('A4:B5',[key(1)]),unsafe);
  s.apply(sort('A1:B5',[key(1)]));
  assert.deepEqual(values(s,'A',1,5),['Key','A','B','C','Total']);
  s.apply(sort('A1:B4',[key(1,'descending')],{hasHeader:true}));
  assert.deepEqual(values(s,'A',1,5),['Key','C','B','A','Total']);
  s.apply(sort('A2:B4',[key(2)],{hasHeader:false}));
  verify(s,b=>{
    assert.deepEqual(values(b,'A',1,5),['Key','B','A','C','Total']);
    assert.deepEqual(values(b,'B',1,5),['Value',1,2,3,6]);
    assert.equal(page(b).sortState,undefined);
    const state=(withFilter?table(b).filter:table(b)).sortState;
    assert.equal(state.reference,withFilter?'A1:B4':'A2:B4');
    assert.equal(state.conditions[0].reference,'B2:B4');
  });
}));

test('headerless complete table starts at the first record and ends before totals',()=>run(null,s=>{
  write(s,[...records.slice(1),['Total',6]]);
  s.apply(tableCommand('Data','A1:B4',{headerRowCount:0,totalsRowCount:1}));
  reject(s,sort('A1:B4',[key(1)],{hasHeader:true}),unsafe);
  s.apply(sort('A1:B4',[key(1)]));
  verify(s,b=>{
    assert.deepEqual(values(b,'A',1,4),['A','B','C','Total']);
    assert.equal(table(b).sortState.reference,'A1:B3');
    assert.equal(table(b).sortState.conditions[0].reference,'A1:A3');
  });
}));

for(const withFilter of [false,true])test('04 preserve '+(withFilter?'nested':'direct')+' sort extension on replacement',()=>{
  let seed;
  run(original,s=>{
    if(withFilter)s.apply({kind:'sheet.updateTable',sheetId,tableId:table(s).id,autoFilter:true});
    reviewSort(s);
    const parts=unzipSync(bytes(s));
    const xml=strFromU8(parts[tablePart]);
    const extra='<x:extLst><x:ext uri="{5D798AA5-DBC5-4847-81B2-4F52CB82542B}"><keep:marker flag="retain"/></x:ext></x:extLst>';
    parts[tablePart]=strToU8(xml.replace('<x:sortState ','<x:sortState xmlns:keep="urn:mokrew-test" ').replace('</x:sortState>',extra+'</x:sortState>'));
    seed=zipSync(parts);
  });
  run(seed,s=>{
    reviewSort(s,[key(3)]);
    verify(s,b=>{
      ids(b,Array.from({length:18},(_,i)=>i+1));
      assert.equal(table(b).autoFilter,withFilter);
      const state=(withFilter?table(b).filter:table(b)).sortState;
      assert.equal(state.reference,withFilter?'A3:F21':'A4:F21');
      assert.equal(state.conditions[0].reference,'C4:C21');
      assert.equal(state.conditions.length,1);
    },xml=>{
      const part=xml(tablePart);
      assert.equal(part.match(/<x:sortState\b/gu)?.length,1);
      assert.match(part,/xmlns:keep="urn:mokrew-test"/u);
      assert.match(part,/<keep:marker flag="retain"/u);
    });
  });
});

for(const withFilter of [false,true])test('table totals never move, filter='+withFilter,()=>run(null,s=>{
  write(s,[['Item','Order'],['A',4],['B',2],['C',3],['Total',9]]);
  s.apply({kind:'sheet.addTable',sheetId,name:'Sales',range:'A1:B5',totalsRowCount:1,autoFilter:withFilter,
    columns:[{name:'Item',totalsRowLabel:'Total'},{name:'Order'}]});
  const options={tableId:table(s).id,hasHeader:true};
  s.apply(sort('A1:B5',[key(2,'descending')],options));
  verify(s,b=>{
    assert.deepEqual(values(b,'A',1,5),['Item','A','C','B','Total']);
    const state=(withFilter?table(b).filter:table(b)).sortState;
    assert.equal(state.reference,withFilter?'A1:B4':'A2:B4');
    assert.equal(state.conditions[0].reference,'B2:B4');
  });
  s.apply(sort('A1:B4',[key(2)],options));
  assert.deepEqual(values(s,'A',1,5),['Item','B','C','A','Total']);
  for(const address of ['A1:A4','A1:B3','A1:B6'])reject(s,sort(address,[key(1)],options));
}));

for(const [method,expected] of [['pinYin',['安','八','二','铜','一']],['stroke',['一','二','八','安','铜']]])
  test('Chinese collation '+method,()=>run(null,s=>{
    write(s,[['八'],['一'],['安'],['铜'],['二']]);
    s.apply(sort('A1:A5',[key(1)],{sortMethod:method}));
    verify(s,b=>{
      assert.deepEqual(values(b,'A',1,5),expected);
      assert.equal(page(b).sortState.sortMethod,method);
    },xml=>assert.ok(xml(pagePart).includes('sortMethod="'+method+'"')));
  }));

for(const sensitive of [false,true])test('case and stable ties, caseSensitive='+sensitive,()=>run(null,s=>{
  const input=['A','a','A','b','B'];
  write(s,input.map((v,i)=>[v,i]));
  s.apply(sort('A1:B5',[key(1)],{caseSensitive:sensitive}));
  verify(s,b=>{
    assert.deepEqual(values(b,'B',1,5),sensitive?[1,0,2,3,4]:[0,1,2,3,4]);
    assert.equal(page(b).sortState.caseSensitive,sensitive);
  },xml=>assert.ok(xml(pagePart).includes('caseSensitive="'+Number(sensitive)+'"')));
}));

for(const order of ['ascending','descending'])test('custom sequence, blanks, unlisted values and XML '+order,()=>run(null,s=>{
  const customList='Z&B,Other,Next';
  write(s,[['A',1],['z&b',2],['Next',3],[null,4],['Other',5],['Z&B',6],['C',7]]);
  s.apply(sort('A1:B7',[key(1,order,{customList})]));
  verify(s,b=>{
    assert.deepEqual(values(b,'B',1,7),order==='ascending'?[2,6,5,3,1,7,4]:[3,5,2,6,7,1,4]);
    assert.equal(page(b).sortState.conditions[0].customList,customList);
  },xml=>assert.match(xml(pagePart),/customList="Z&amp;B,Other,Next"/u));
}));

for(const [sortBy,color] of [['cellColor','#F9D4BC'],['fontColor','#7B3500']])test('04 conditional '+sortBy,()=>run(original,s=>{
  reviewSort(s,[key(3,'ascending',{sortBy,color})]);
  verify(s,b=>{
    ids(b,[13,14,15,16,17,18,...Array.from({length:12},(_,i)=>i+1)]);
    const rule=table(b).sortState.conditions[0];
    assert.equal(rule.sortBy,sortBy);assert.ok(Number.isInteger(rule.differentialFormatId));
  });
}));

for(const [order,reverse,stop,expected] of [
  ['ascending',false,false,['High','Low','Middle','None']],['descending',false,false,['Low','Middle','None','High']],
  ['ascending',true,false,['Low','Middle','High','None']],['ascending',false,true,['Low','Middle','High','None']],
])test('visual icon '+order+' reverse='+reverse+' stopIfTrue='+stop,()=>run(null,s=>{
  write(s,[[0,'Low'],[20,'Middle'],[30,'High'],[40,'None']]);
  const rule={kind:'sheet.setConditionalFormattingRule',sheetId,ranges:['A1:A3']};
  if(stop)s.apply({...rule,type:'expression',priority:1,formulas:['A1>25'],stopIfTrue:true,format:{bold:true}});
  const visual={kind:'iconSet',iconSet:'3Arrows',reverse,thresholds:[{type:'min'},{type:'num',value:'15'},{type:'num',value:'25'}]};
  s.apply({...rule,type:'iconSet',priority:stop?2:1,visual});
  s.apply(sort('A1:B4',[key(1,order,{sortBy:'icon',iconSet:'3Arrows',iconId:2})]));
  verify(s,b=>{
    assert.deepEqual(values(b,'B',1,4),expected);
    const [c]=page(b).sortState.conditions;
    assert.deepEqual([c.sortBy,c.iconSet,c.iconId],['icon','3Arrows',2]);
    assert.equal(page(b).conditionalFormattingRules.length,stop?2:1);
  },xml=>assert.match(xml(pagePart),/sortBy="icon"[^>]*iconSet="3Arrows" iconId="2"/u));
}));

test('invalid parameters reject atomically',()=>run(original,s=>{
  const opts={tableId:table(s).id,hasHeader:true};
  for(const opt of [{caseSensitive:1},{hasHeader:'true'},{hasHeader:false},{sortMethod:'none'},{sortMethod:'pinyin'},{tableId:'missing'}])
    reject(s,sort('A3:F21',[key(1)],{...opts,...opt}));
  for(const props of [{customList:''},{customList:42},{customList:'A,a'},{customList:'A, ,B'},{customList:'A,\x00B'},
    {sortBy:'icon',iconSet:'3Arrows',iconId:3},{sortBy:'icon',iconSet:'3Arrows'},{sortBy:'icon',iconSet:'3Stars',iconId:0},
    {sortBy:'icon',iconSet:'4Rating',iconId:-1},{sortBy:'icon',iconSet:'5Arrows',iconId:1.5},{sortBy:'icon',iconSet:'3Flags',iconId:'0'},
    {sortBy:'fontColor',color:'#FF0000',customList:'A,B'},{sortBy:'value',iconId:1},{sortBy:'other'},{sortBy:'cellColor',color:'bad'}])
    reject(s,sort('A3:F21',[key(1,'ascending',props)],opts));
  ids(s,Array.from({length:18},(_,i)=>i+1));
  assert.equal(table(s).sortState,undefined);
}));

test('paged numeric sort refuses unsupported options rather than silently dropping them',()=>{
  let parts;run(null,s=>{parts=unzipSync(bytes(s))});
  const rows=Array.from({length:3600},(_,i)=>'<row r="'+(i+1)+'"><c r="A'+(i+1)+'"><v>'+(i+1)+'</v></c></row>').join('');
  parts[pagePart]=strToU8('<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>'+rows+'</sheetData></worksheet>');
  const s=open(name,zipSync(parts),{...options,paged:true});
  try{
    assert.ok(page(s).pages);
    const cmd=sort('A1:A3600',[key(1,'descending')]);
    for(const edit of [{tableId:'unknown'},{tableId:''},{caseSensitive:true},{sortMethod:'stroke'},{keys:[key(1,'ascending',{customList:'1,2'})]},
      {keys:[key(1,'ascending',{sortBy:'icon',iconSet:'3Arrows',iconId:1})]},{keys:[key(1,'ascending',{sortBy:'cellColor',color:'#00FF00'})]}])
      reject(s,{...cmd,...edit},{code:'XLSX_GRID_NEEDS_FULL_LOAD'});
    s.apply(cmd);
    assert.equal(cell(s,'A1'),3600);
  }finally{s.close()}
});

for(const strict of [false,true])test('native table direct sort with ordered list, icon and collation, strict='+strict,()=>run(null,s=>{
  if(strict)s.apply({kind:'document.setConformance',conformance:'strict'});
  write(s,[['Item','Rank'],['A',2],['C',3],['B',1]]);
  s.apply({kind:'sheet.addTable',sheetId,name:'Data',range:'A1:B4',autoFilter:false,columns:[{name:'Item'},{name:'Rank'}]});
  const keys=[key(1,'ascending',{customList:'B,A,C'}),key(2,'descending',{sortBy:'icon',iconSet:'3Arrows',iconId:1})];
  s.apply(sort('A1:B4',keys,{hasHeader:true,tableId:table(s).id,sortMethod:'stroke',caseSensitive:true}));
  verify(s,b=>{
    const state=table(b).sortState;
    assert.deepEqual(values(b,'A',1,4),['Item','B','A','C']);
    assert.equal(state.caseSensitive,true);
    assert.equal(state.sortMethod,'stroke');
    assert.equal(state.conditions[0].customList,'B,A,C');
    assert.equal(state.conditions[1].iconSet,'3Arrows');
    assert.equal(state.conditions[1].iconId,1);
  },xml=>validateTable(xml(tablePart),strict));
}));
