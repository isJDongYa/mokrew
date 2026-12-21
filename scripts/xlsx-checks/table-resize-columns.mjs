import { documentCheck } from '../document-check.mjs';
import assert from 'node:assert/strict';
import {test} from 'node:test';
import {readFileSync,writeFileSync} from 'node:fs';
import {strFromU8,strToU8,unzipSync,zipSync} from 'fflate';
import {resolve} from 'node:path';
import {blank,open,formula,range,read,sheet,sha} from '../xlsx-function-roundtrip.mjs';

const checkFiles = documentCheck('xlsx', 'table-resize-columns');
// U-K04. Resize from the left without moving the identities of existing columns.

const path=resolve(checkFiles.fixtures,'xlsx-04-tables-validation-review.xlsx');
const page=s=>s.ast().worksheets.get(sheet);
const table=s=>page(s).tables[0];
const resize=(s,range)=>s.apply({kind:'sheet.manageStructuredTable',action:'resize',range,sheetId:sheet,tableId:table(s).id});
const columns=s=>table(s).columns.map(c=>[c.id,c.name]);
function round(s,verify){
  verify(s);
  for(const mode of ['incremental','full']){
    const {bytes,report}=s.compile({mode});
    if(mode==='incremental')assert.deepEqual(report.unplanned,[]);
    const file=open('reopened.xlsx',bytes,{preview:false});
    try{verify(file)}finally{file.close()}
  }
}
function reject(s,ref,reason){
  const before=sha(s.serialize());
  assert.throws(()=>resize(s,ref),reason);
  assert.equal(sha(s.serialize()),before);
}

test('U-K04 · shrink Review from the left and preserve the ids, body and undo history',()=>{
  const s=open(path,readFileSync(path),{preview:false});
  try{
    const names=columns(s);
    const firstColumn=Array.from({length:18},(_,i)=>read(s,'A'+(i+4)).value);
    resize(s,'A3:F22');
    resize(s,'B3:F22');
    const check=t=>{
      assert.equal(table(t).range,'B3:F22');
      assert.deepEqual(columns(t),names.slice(1));
      assert.equal(read(t,'A3').value??null,null);
      assert.deepEqual(Array.from({length:18},(_,i)=>read(t,'A'+(i+4)).value),firstColumn);
      assert.equal(read(t,'B3').value,'Station');
      assert.equal(read(t,'C5').value,17.6);
    };
    round(s,check);
    writeFileSync(resolve(checkFiles.output,'left.xlsx'),s.serialize());
    s.undo();
    assert.equal(read(s,'A3').value,'Record');
    assert.deepEqual(columns(s),names);
    s.redo();
    check(s);
  }finally{s.close()}
});

test('U-K04 · adding left columns preserves native ids, calculated columns and filter positions',()=>{
  const s=blank('Grid.xlsx',{preview:false});
  try{
    s.apply(range('A3',[['Owner','Item','Score','Total'],['Ada','a',2,0],['Ben','b',4,0]]));
    s.apply({kind:'sheet.manageStructuredTable',action:'create',sheetId:sheet,header:true,range:'B3:D5',name:'Orders'});
    s.apply({kind:'sheet.manageStructuredTable',action:'column-formula',sheetId:sheet,column:2,formula:'=[@Score]*2',tableId:table(s).id});
    s.apply({kind:'sheet.setAutoFilterColumn',sheetId:sheet,tableId:table(s).id,reference:'B3:D5',columnId:1,criteria:{kind:'values',values:['2']}});
    const prior=columns(s);
    resize(s,'A3:D6');
    round(s,t=>{
      assert.equal(table(t).filter.reference,'A3:D6');
      assert.equal(table(t).filter.columns[0].columnId,2);
      assert.deepEqual(columns(t),[[4,'Owner'],...prior]);
      assert.equal(table(t).columns[3].calculatedColumnFormula.text,'[@Score]*2');
      assert.equal(read(t,'D6').formula.text,'[@Score]*2');
      assert.equal(read(t,'C5').value,4);
      assert.equal(read(t,'A4').value,'Ada');
    });
    resize(s,'B3:D6');
    round(s,t=>{
      assert.deepEqual(columns(t),prior);
      assert.equal(table(t).filter.columns[0].columnId,1);
      assert.equal(read(t,'A4').value,'Ada');
    });
  }finally{s.close()}
});

test('U-K04 · reject invalid geometry, referenced or filtered removals and overwritten header inputs',()=>{
  const s=open(path,readFileSync(path),{preview:false});
  try{
    for(const ref of ['A4:F22','J3:L22','A3:F3'])reject(s,ref,/标题行/);
    s.apply(formula('H5','COUNTA(ReviewRecords[Record])'));
    reject(s,'B3:F22',/结构化公式引用/);
    s.undo();
    s.apply({kind:'sheet.updateTable',sheetId:sheet,tableId:table(s).id,autoFilter:true});
    s.apply({kind:'sheet.setAutoFilterColumn',sheetId:sheet,tableId:table(s).id,reference:'A3:F21',columnId:0,criteria:{kind:'values',values:['RV-1']}});
    reject(s,'B3:F22',/active filter/);
    s.undo();
    s.apply(formula('G3','1+2'));
    reject(s,'A3:G21',/表头/);
    s.undo();
    s.apply(range('G3',[['Record']]));
    reject(s,'A3:G21',/表头/);
  }finally{s.close()}
});

function groupedColumn(ref='C3:C6',kind='shared'){
  const s=blank('Orders.xlsx',{preview:false});
  try{
    s.apply(range('A2',[['Label','Units','Total'],['A',2,null],['B',3,null],['C',5,null],['D',7,null]]));
    s.apply({kind:'sheet.manageStructuredTable',action:'create',sheetId:sheet,header:true,range:'A2:C6',name:'Orders'});
    if(ref.startsWith('B3:'))s.apply(range('B3',[[null],[null],[null],[null]]));
    s.apply({kind:'sheet.setCell',sheet,cell:'E3',value:null,formula:{kind:'shared',sharedIndex:1,range:'E3:E6',text:'B3*3'}});
    s.apply({kind:'sheet.setCell',sheet,cell:ref.split(':')[0],value:null,
      formula:{kind,range:ref,...(kind==='shared'?{sharedIndex:2,text:'B3+1'}:{text:'B3:B6+1'})}});
    s.apply({kind:'sheet.setRowProperties',sheetId:sheet,row:5,hidden:true});
    s.apply(formula('F3','SUM(Orders[Total])'));
    return s.serialize();
  }finally{s.close()}
}
const replaceColumn=s=>s.apply({kind:'sheet.manageStructuredTable',action:'column-formula',sheetId:sheet,
  tableId:table(s).id,column:2,formula:'=[@Units]*2'});

test('A calculated column replaces a complete sparse shared group, including hidden rows, as one edit',()=>{
  const parts=unzipSync(groupedColumn());
  const path='xl/worksheets/sheet1.xml',xml=strFromU8(parts[path]);
  // A manual override inside the declared shared range has no shared formula.
  const sparse=xml.replace(/(<c r="C4">)<f [^>]+\/>/u,'$1');
  assert.notEqual(sparse,xml);
  parts[path]=strToU8(sparse);
  const s=open('Orders.xlsx',zipSync(parts),{preview:false});
  const cell=(t,ref)=>page(t).cells.find(item=>item.reference===ref);
  const check=t=>{
    assert.equal(table(t).columns[2].calculatedColumnFormula.text,'[@Units]*2');
    assert.equal(t.readWorkbookView({view:'workbench'}).workbook.sheets[0].layout.rows.find(item=>item.row===5).hidden,true);
    for(const [i,value] of [4,6,10,14].entries()){
      const ref='C'+(i+3);
      assert.equal(cell(t,ref).formula.kind,'normal');
      assert.equal(cell(t,ref).formula.text,'[@Units]*2');
      assert.equal(read(t,ref).value,value,ref);
    }
    assert.equal(read(t,'F3').value,34);
    assert.equal(cell(t,'E6').formula.masterCell,'E3');
    assert.equal(read(t,'E6').value,21);
  };
  try{
    const prior=sha(s.serialize());
    assert.equal(cell(s,'C4').formula,undefined);
    assert.equal(cell(s,'C5').formula.masterCell,'C3');
    replaceColumn(s);
    round(s,check);
    s.undo();
    assert.equal(sha(s.serialize()),prior);
    s.redo();
    check(s);
  }finally{s.close()}
});

test('Reject calculated columns that split a shared group or overwrite an array',()=>{
  for(const [ref,kind] of [['B3:C6','shared'],['C3:D6','shared'],['C3:C7','shared'],['C3:C6','array']]){
    const s=open('Orders.xlsx',groupedColumn(ref,kind),{preview:false});
    try{
      const prior=sha(s.serialize());
      assert.throws(()=>replaceColumn(s),/公式组/u,ref);
      assert.equal(sha(s.serialize()),prior);
    }finally{s.close()}
  }
});
