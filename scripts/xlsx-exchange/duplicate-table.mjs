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
import { xlsxPart, xlsxReference } from '../xlsx-session.mjs';
import { documentCheck } from '../document-check.mjs';
import assert from 'node:assert/strict';
import {test} from 'node:test';
import {readFileSync} from 'node:fs';
import {resolve} from 'node:path';
import {unzipSync,zipSync,strFromU8,strToU8} from 'fflate';
import {blank,open,sheet as sheetId,read,range,set,formula,sha} from '../xlsx-function-roundtrip.mjs';

const runFiles=documentCheck('xlsx','duplicate-table');
const {applyXlsxRemoveDuplicatesEdit}=await xlsxPart('spreadsheet/dataToolsEditor.js');
const name='xlsx-04-tables-validation-review.xlsx',dir=runFiles.fixtures;
const input=resolve(dir,name),source=readFileSync(input),initialHash=sha(source);
const external=xlsxReference('duplicates','drdel.xlsx');
const pagePart='xl/worksheets/sheet1.xml',tablePart='xl/tables/table1.xml';
const page=s=>s.ast().worksheets.get(sheetId),table=s=>page(s).tables[0];
const cell=(s,address)=>read(s,address).value;
const edit=(kind,props)=>({kind:'sheet.'+kind,sheetId,...props});
const remove=(columns=[2],range='A3:F21',props={})=>edit('removeDuplicates',{columns,range,...props});
const preview=(s,command)=>s.readWorkbookView({...command,view:'duplicateRows'});
const run=(fn,bytes=source)=>{
  const s=bytes?open(name,bytes):blank(name);
  try{fn(s)}finally{s.close()}
};
const matrix=(s,first,last,columns='ABCDEF')=>Array.from({length:last-first+1},(_,i)=>[...columns].map(c=>cell(s,c+(i+first))));
const review=s=>({
  ref:table(s).range,name:table(s).name,values:matrix(s,3,6),
  conditions:page(s).conditionalFormattingRules.map(r=>[r.ranges,r.type,r.operator,r.formulas]),
  validations:page(s).dataValidations.map(v=>[v.ranges,v.type,v.operator,v.formula1]),
  comments:page(s).comments.map(c=>[c.reference,c.author.name,c.text.text]),
  threads:page(s).reviewConversations.map(t=>[t.reference,t.messages.map(m=>m.text)]),
});
function verify(s,fn,xml=()=>{}){
  fn(s);
  for(const mode of ['incremental','full']){
    const {bytes,report}=s.compile({mode});
    if(mode==='incremental')assert.deepEqual(report.unplanned,[]);
    const parts=unzipSync(bytes);
    xml(file=>strFromU8(parts[file]),parts);
    run(t=>{
      fn(t);
      t.apply({kind:'workbook.recalculate'});
      fn(t);
    },bytes);
  }

}
const reject=(s,command,code)=>{
  const before=s.ast(),state=s.state();
  assert.throws(()=>s.apply(command),code?{code}:undefined);
  assert.equal(s.ast(),before);
  assert.deepEqual(s.state(),state);
};
const keep=['RV-1','RV-2','RV-3'];
const ids=(s,first,last)=>matrix(s,first,last,'A').flat();
const trimmed=(s,totals=false)=>{
  assert.equal(table(s).name,'ReviewRecords');
  assert.equal(table(s).range,totals?'A3:F7':'A3:F6');
  assert.deepEqual(ids(s,4,6),keep);
  assert.deepEqual(page(s).comments.map(c=>c.reference),['F4']);
  assert.deepEqual(page(s).reviewConversations.map(c=>c.reference),['F4']);
  assert.deepEqual(page(s).conditionalFormattingRules[0].ranges,['C4:C6']);
  assert.deepEqual(page(s).dataValidations[0].ranges,['D4:D6']);
  assert.deepEqual(page(s).dataValidations[0].formula1,'"Pending,Reviewed,Follow-up"');
  assert.ok(page(s).cells.every(c=>c.column>6||c.row<=(totals?7:6)||!c.content&&!c.formula));
};
let expected;
run(s=>{
  const r=review(s);
  expected={...r,ref:'A3:F6',conditions:r.conditions.map(([, ...v])=>[['C4:C6'],...v]),
    validations:r.validations.map(([, ...v])=>[['D4:D6'],...v])};
});
test('VM External saved comparison on 04 retains legacy F4 but drops the conversation parts',()=>{
  const bytes=readFileSync(external);
  const related=bytes=>Object.keys(unzipSync(bytes)).filter(p=>/^xl\/(?:threadedcomments|persons)\//iu.test(p));
  assert.equal(related(source).length,2);
  assert.deepEqual(related(bytes),[]);
  run(t=>assert.deepEqual(review(t),{...expected,threads:[]}),bytes);
  assert.equal(sha(bytes),sha(readFileSync(external)));
});

for(const [columns,area,props] of [[[2],'A3:F21',{hasHeader:true}],[[2,4],'A3:F21',{}],
  [[2],'A4:F21',{hasHeader:false}],[[2],'A3:F21',{hasHeader:false}]]){
  test('04 Station '+JSON.stringify({columns,area,props})+' contracts table and rules, undo/redo',()=>run(s=>{
    const cmd=remove(columns,area,props),before=s.ast(),snapshot=s.state();
    const p=preview(s,cmd);
    assert.equal(p.removed,15);
    assert.equal(p.retained,props.hasHeader===false&&area==='A3:F21'?4:3);
    assert.deepEqual(s.state(),snapshot);
    assert.equal(s.ast(),before);
    s.apply(cmd);
    const check=t=>{trimmed(t);assert.deepEqual(review(t),expected)};
    verify(s,check,(xml,parts)=>{
      assert.match(xml(tablePart),/ref="A3:F6"/u);
      assert.match(xml(pagePart),/sqref="C4:C6"/u);
      assert.match(xml(pagePart),/sqref="D4:D6"/u);
      for(const [path,data] of Object.entries(unzipSync(source))){
        if(/(?:threadedcomment|comments|persons|\.vml)/iu.test(path))assert.deepEqual(parts[path],data,path);
      }
    });
    assert.ok(s.undo());
    assert.equal(s.ast(),before);
    assert.equal(table(s).range,'A3:F21');
    assert.deepEqual(ids(s,4,21),Array.from({length:18},(_,i)=>'RV-'+(i+1)));
    assert.deepEqual(page(s).dataValidations[0].ranges,['D4:D21']);
    assert.deepEqual(page(s).conditionalFormattingRules[0].ranges,['C4:C21']);
    assert.ok(s.redo());check(s);
    const state=s.state(),dirty=s.ast();
    s.apply(remove(columns,'A3:F6'));
    assert.equal(s.ast(),dirty);
    assert.deepEqual(s.state(),state);
    assert.equal(sha(readFileSync(input)),initialHash);
  }));
}

test('04 unique keys and comparison including headings leave the source unchanged',()=>run(s=>{
  for(const hasHeader of [true,false]){
    const cmd=remove([1],'A3:F21',{hasHeader});
    const state=s.state(),before=s.ast(),p=preview(s,cmd);
    assert.equal(p.retained,hasHeader?18:19);
    assert.equal(p.removed,0);
    s.apply(cmd);
    assert.equal(s.ast(),before);
    assert.deepEqual(s.state(),state);
    assert.equal(s.undo(),false);
  }
}));

test('04 rejects incorrect owner, partial columns, missing rows and header collision atomically',()=>run(s=>{
  for(const area of ['A1:F21','A3:F22','A3:D21','B4:F21','A5:F21','A4:F20'])
    reject(s,remove([2],area),'XLSX_TABLE_DUPLICATES_RANGE');
  reject(s,remove([2],'A3:F21',{tableId:'not-this-table'}),'XLSX_TABLE_DUPLICATES_RANGE');
  reject(s,remove([2],'A4:F21',{hasHeader:true}));
  s.apply(set('B8','Station'));
  const cmd=remove([2],'A3:F21',{hasHeader:false});
  assert.ok(preview(s,cmd).groups.some(g=>g.rows.includes(3)));
  reject(s,cmd,'XLSX_TABLE_DUPLICATES_HEADER');
  s.apply({...cmd,hasHeader:true});
  verify(s,t=>assert.deepEqual(ids(t,4,7),[...keep,'RV-5']));
}));

const arrows=s=>s.apply(edit('updateTable',{tableId:table(s).id,autoFilter:true}));
const totals=s=>s.apply(edit('manageStructuredTable',{tableId:table(s).id,action:'totals',show:true,label:'Total'}));
const sort=s=>s.apply(edit('sortRange',{range:table(s).range,hasHeader:true,tableId:table(s).id,caseSensitive:true,sortMethod:'stroke',
  keys:[{column:3,order:'ascending'},{column:2,order:'descending'}]}));
for(const nested of [false,true])for(const summary of [false,true]){
  test('04 retain native two-key sort and optional totals, filter='+nested+', totals='+summary,()=>run(s=>{
    if(nested)arrows(s);
    if(summary)totals(s);
    sort(s);
    const previous=s.ast();
    const area=table(s).range;
    s.apply(remove([2,4],area));
    verify(s,t=>{
      trimmed(t,summary);
      assert.equal(table(t).autoFilter,nested);
      assert.equal(table(t).filter?.reference,nested?'A3:F6':undefined);
      const state=nested?table(t).filter.sortState:table(t).sortState;
      assert.equal(state.reference,nested?'A3:F6':'A4:F6');
      assert.deepEqual(state.conditions.map(c=>[c.reference,c.descending]),[['C4:C6',false],['B4:B6',true]]);
      assert.equal(state.caseSensitive,true);
      assert.equal(state.sortMethod,'stroke');
      assert.equal(page(t).sortState,undefined);
      if(summary){
        assert.equal(cell(t,'A7'),'Total');
        assert.equal(read(t,'F7').formula.text,'SUBTOTAL(103,ReviewRecords[Remarks])');
        assert.equal(cell(t,'F7'),3);
        assert.equal(cell(t,'F22'),null);
      }
    },xml=>{
      const tableXml=xml(tablePart);
      assert.equal(tableXml.match(/<(?:\w+:)?sortState\b/gu)?.length,1);
      assert.match(tableXml,/ref="C4:C6"/u);
      assert.match(tableXml,/ref="B4:B6"/u);
      assert.doesNotMatch(tableXml,/ref="[ABC]3?:[ABCDEF]21"/u);
    });
    assert.ok(s.undo());assert.equal(s.ast(),previous);
    if(summary)assert.equal(cell(s,'F22'),18);
  }));
}

test('04 active filter does not leak excluded records into visible rows',()=>run(s=>{
  arrows(s);
  s.apply(edit('setAutoFilterColumn',{tableId:table(s).id,reference:'A3:F21',columnId:3,
    criteria:{kind:'values',values:['Pending'],blank:false}}));
  assert.ok(page(s).rows.some(r=>r.hidden));
  reject(s,remove(),'XLSX_TABLE_DUPLICATES_FILTER');
  s.apply(edit('setAutoFilterColumn',{tableId:table(s).id,reference:'A3:F21',columnId:3,criteria:null}));
  s.apply(remove());
  verify(s,t=>{trimmed(t);assert.equal(table(t).filter.reference,'A3:F6')});
}));

test('04 reject unsupported links, moving comments, manual hidden rows and unsafe totals',()=>run(s=>{
  for(const [cmd,code] of [
    [edit('setHyperlink',{range:'E7',target:'https://example.invalid/row'}),'XLSX_TABLE_DUPLICATES_LINK'],
    [edit('setComment',{cell:'C8',author:'Reviewer',text:{kind:'plain',text:'Keep this note'}}),'XLSX_TABLE_DUPLICATES_NOTE'],
    [edit('setRowProperties',{row:7,hidden:true}),'XLSX_TABLE_DUPLICATES_HIDDEN'],
  ]){
    s.apply(cmd);
    reject(s,remove(),code);
    assert.ok(s.undo());
  }
  totals(s);
  s.apply(formula('C22','SUM(C4:C21)'));
  reject(s,remove(),'XLSX_TABLE_DUPLICATES_TOTAL');
}));

test('04 archive adapter uses the same table/rule plan and reports modified parts',()=>{
  const parts=new Map(Object.entries(unzipSync(source)));
  assert.deepEqual(applyXlsxRemoveDuplicatesEdit(parts,remove([1])),[]);
  const paths=applyXlsxRemoveDuplicatesEdit(parts,remove());
  assert.ok(paths.includes(pagePart)&&paths.includes(tablePart));
  run(t=>{trimmed(t);assert.deepEqual(review(t),expected)},zipSync(Object.fromEntries(parts)));
});

test('single-record result uses canonical rule and sort addresses',()=>run(s=>{
  sort(s);
  s.apply(range('B4',Array.from({length:18},()=>['One'])));
  s.apply(remove());
  verify(s,t=>{
    assert.equal(table(t).range,'A3:F4');
    assert.deepEqual(table(t).sortState.conditions.map(c=>c.reference),['C4','B4']);
    assert.deepEqual(page(t).conditionalFormattingRules[0].ranges,['C4']);
    assert.deepEqual(page(t).dataValidations[0].ranges,['D4']);
    assert.equal(cell(t,'A4'),'RV-1');
    assert.equal(cell(t,'A5'),null);
  });
}));

test('direct sort extension and custom list stay attached, partial sort rejected atomically',()=>{
  let sorted;
  run(s=>{
    s.apply(edit('sortRange',{tableId:table(s).id,range:table(s).range,hasHeader:true,
      keys:[{column:3,order:'ascending'},{column:4,order:'ascending',customList:'Reviewed,Pending,Follow-up'}]}));
    sorted=s.compile({mode:'full'}).bytes;
  });
  const parts=unzipSync(sorted);
  const xml=strFromU8(parts[tablePart]);
  const marker='<x:extLst><x:ext uri="{5D798AA5-DBC5-4847-81B2-4F52CB82542B}"><d:marker xmlns:d="urn:mokrew-test" keep="yes"/></x:ext></x:extLst>';
  assert.ok(xml.includes('</x:sortState>'));
  parts[tablePart]=strToU8(xml.replace('</x:sortState>',marker+'</x:sortState>'));
  run(s=>{
    s.apply(remove());
    verify(s,t=>{
      trimmed(t);
      const state=table(t).sortState;
      assert.equal(state.reference,'A4:F6');
      assert.equal(state.conditions[1].reference,'D4:D6');
      assert.equal(state.conditions[1].customList,'Reviewed,Pending,Follow-up');
    },part=>assert.match(part(tablePart),/<d:marker\b[^>]*keep="yes"/u));
  },zipSync(parts));
  parts[tablePart]=strToU8(xml.replace('C4:C21','C4:C10'));
  run(s=>reject(s,remove(),'XLSX_TABLE_DUPLICATES_SORT'),zipSync(parts));
});

test('headerless records compact in order, retain adjacent values and translate record formulas',()=>run(s=>{
  s.apply(range('A1',[['A',1,'p'],['A',2,'q'],['B',3,'r'],['B',4,'s']]));
  s.apply(edit('addTable',{name:'Keys',range:'A1:B4',autoFilter:false,headerRowCount:0,
    columns:[{name:'Item'},{name:'Amount'}]}));
  s.apply(formula('B3','LEN(A3)+2'));
  s.apply(edit('setHyperlink',{range:'C3',target:'https://example.invalid/adjacent'}));
  s.apply(remove([1],'A1:B4'));
  verify(s,t=>{
    assert.equal(table(t).range,'A1:B2');
    assert.deepEqual(matrix(t,1,4,'ABC'),[['A',1,'p'],['B',3,'q'],[null,null,'r'],[null,null,'s']]);
    assert.equal(read(t,'B2').formula.text,'LEN(A2)+2');
    assert.equal(page(t).hyperlinks[0].reference,'C3');
  });
},null));
