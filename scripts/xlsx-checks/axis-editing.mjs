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
import assert from 'node:assert/strict';
import { test } from 'node:test';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import { createXlsxDocumentSession as open, createEmptyXlsxDocumentSession as blank } from '../xlsx-session.mjs';

const file = 'grid.xlsx', sheetId = 'workbook:sheet:1', part = 'xl/worksheets/sheet1.xml';
const model = s => s.ast().worksheets.get(sheetId);
const agent = (s, scope, options = {}) => s.readWorkbookView({
  view: 'xlsx-agent-ast', selector: {scope, sheetId, ...options},
}).xlsx;
const read = (s, cell) => agent(s,'cell',{cell}).cell;
const action = (op,fields) => ({kind:'sheet.'+op,sheetId,...fields});
const edit = (s, op, fields) => s.apply(action(op,fields));
const set = (s, cell, value, formula) => s.apply({kind:'sheet.setCell',sheet:sheetId,cell,value,
  ...(formula && {formula:{kind:'normal',text:formula}})});
const style = (s, range, style) => edit(s,'setRangeStyle',{range,style});
const verifyBoth = (s, verify, opts={preview:false}) => {
  verify(s);
  for (const mode of ['incremental','full']) {
    const bytes = s.compile({mode}).bytes;
    const copy = open(file,bytes,opts);
    try { verify(copy,unzipSync(bytes)); } finally { copy.close(); }
  }
};

const other='workbook:sheet:2';
const absolute=ref=>ref.replace(/([A-Z]+)(\d+)/g,(_,column,row)=>'$'+column+'$'+row);
const otherCell=s=>agent(s,'cell',{sheetId:other,cell:'A1'}).cell;
const cross=(s,formula)=>s.apply({kind:'sheet.setCell',sheet:other,cell:'A1',value:null,formula:{kind:'normal',text:formula}});
const addData=(s,startCell,values)=>s.apply({kind:'sheet.setRange',sheet:sheetId,startCell,values});
const addShape=(s,row,column,name='Test')=>edit(s,'addShape',{name,
  anchor:{kind:'oneCell',from:{row,column},width:60,height:50}});
const move=(s,axis,start,count,before,overwrite)=>edit(s,axis==='row'?'moveRows':'moveColumns',{
  [axis==='row'?'startRow':'startColumn']:start,count,before,...(overwrite!==undefined && {overwrite})});
const asColumn=n=>String.fromCharCode(64+n);

function regionBook(preview=false) {
  const s=blank(file,{preview});
  s.apply({kind:'workbook.addSheet',name:'Other'});
  addData(s,'B2',[[1,2,3],[4,5,6],[7,8,9]]);
  cross(s,'SUM(Sheet1!$B$2:$D$4)');
  s.apply({kind:'workbook.upsertDefinedName',name:'DataSet',formula:'Sheet1!$B$2:$D$4'});
  edit(s,'setConditionalFormattingRule',{ranges:['B2:D4'],type:'expression',priority:1,
    formulas:['B2>0'],format:{fill:'#fff29a'}});
  edit(s,'setDataValidation',{source:'base',type:'custom',ranges:['B2:D4'],formula1:'B2>0'});
  return s;
}
function checkRegion(v,range,total){
  assert.equal(otherCell(v).formula.text,'SUM(Sheet1!'+absolute(range)+')');
  assert.equal(otherCell(v).value,total);
  assert.equal(v.ast().workbook.definedNames[0].formula,'Sheet1!'+absolute(range));
  const {conditionalFormattingRules:[cf],dataValidations:[dv]}=model(v);
  assert.deepEqual(cf.ranges,[range]);
  assert.deepEqual(dv.ranges,[range]);
  assert.deepEqual(cf.formulas,[range.split(':')[0]+'>0']);
  assert.equal(dv.formula1,range.split(':')[0]+'>0');
}

for(const axis of ['row','column']) for(const insertion of [true,false]) for(const index of [2,3,4]){
  const row=axis==='row',unit=row?'Row':'Column';
  const op=(insertion?'insert':'delete')+unit+'s';
  test('C-041 '+op+' at '+index+' retargets cross-sheet dependencies, rules, names and handles',()=>{
    const s=regionBook(index===2);
    const source=s.observeCell(sheetId,'C3');
    const ruleId=model(s).conditionalFormattingRules[0].id;
    const range=insertion?(row?(index===2?'B3:D5':'B2:D5'):(index===2?'C2:E4':'B2:E4')):(row?'B2:D3':'B2:C4');
    const total=insertion?45:45-(row?[6,15,24]:[12,15,18])[index-2];
    const next=insertion?(index>3?'C3':row?'C4':'D3'):index===3?undefined:index===4?'C3':row?'C2':'B3';
    edit(s,op,{[(insertion?'before':'start')+unit]:index,count:1});
    assert.equal(s.resolveCell(source)?.cell,next);
    verifyBoth(s,v=>{
      checkRegion(v,range,total);
      assert.equal(model(v).conditionalFormattingRules[0].id,ruleId);
    });
    assert.ok(s.undo());
    assert.equal(s.resolveCell(source).cell,'C3');
    checkRegion(s,'B2:D4',45);
    assert.ok(s.redo());
    checkRegion(s,range,total);
    s.close();
  });
}

test('C-041 right and up shifts carry table filters, drawings, comments and rule origins',()=>{
  const s=regionBook();
  addData(s,'G2',[['City','Total'],['East',5],['West',9]]);
  edit(s,'manageStructuredTable',{action:'create',range:'G2:H4',header:true,name:'Sales'});
  edit(s,'setComment',{cell:'C3',author:'Local',text:{kind:'plain',text:'follow'}});
  addShape(s,3,3);
  addShape(s,6,8,'Outside');
  const tracked=s.observeCell(sheetId,'C3');
  edit(s,'insertCells',{range:'B2:B4',direction:'right'});
  assert.equal(s.resolveCell(tracked).cell,'D3');
  function checkObjects(v,row){
    const sheet=model(v);
    assert.equal(sheet.tables[0].range,'H2:I4');
    assert.equal(sheet.tables[0].filter.reference,'H2:I4');
    assert.equal(read(v,'H2').value,'City');
    assert.equal(read(v,'I4').value,9);
    const anchors=sheet.drawings.map(d=>[d.anchor.from.row,d.anchor.from.column]);
    assert.deepEqual(anchors,[[row,4],[6,8]]);
    assert.equal(sheet.comments[0].reference,'D'+row);
  }
  verifyBoth(s,v=>{checkRegion(v,'C2:E4',45);checkObjects(v,3)});
  edit(s,'deleteCells',{range:'C2:E2',direction:'up'});
  assert.equal(s.resolveCell(tracked).cell,'D2');
  verifyBoth(s,v=>{checkRegion(v,'C2:E3',39);checkObjects(v,2)});
  assert.ok(s.undo());
  checkObjects(s,3);
  const prior=s.ast();
  assert.throws(()=>edit(s,'insertCells',{range:'A3',direction:'right'}),/结构化表格/u);
  assert.equal(s.ast(),prior);
  s.close();
});

test('C-041 insert/delete rows and columns inside a table synchronize headers and filter scopes',()=>{
  const s=blank(file,{preview:false});
  addData(s,'B2',[['City','Total'],['East',5],['West',9]]);
  edit(s,'manageStructuredTable',{action:'create',range:'B2:C4',header:true,name:'Sales'});
  const id=model(s).tables[0].id;
  edit(s,'insertColumns',{beforeColumn:3,count:1});
  edit(s,'insertRows',{beforeRow:4,count:1});
  function check(v,ref,header){
    const table=model(v).tables[0];
    assert.equal(table.id,id);
    assert.equal(table.range,ref);
    assert.equal(table.filter.reference,ref);
    assert.deepEqual(table.columns.map(c=>c.name),header);
    assert.deepEqual(header.map((_,i)=>read(v,asColumn(i+2)+'2').value),header);
  }
  verifyBoth(s,v=>check(v,'B2:D5',['City','Column2','Total']));
  edit(s,'deleteColumns',{startColumn:3,count:1});
  edit(s,'deleteRows',{startRow:4,count:1});
  verifyBoth(s,v=>check(v,'B2:C4',['City','Total']));
  const before=s.ast();
  assert.throws(()=>edit(s,'deleteRows',{startRow:2,count:1}),/标题行/u);
  assert.equal(s.ast(),before);
  s.close();
});

test('C-041 single-consumer pivot moves as whole rectangles, refresh and undo preserve cache ownership',()=>{
  const s=blank(file,{preview:false});
  addData(s,'B2',[['City','Total'],['East',5],['West',9]]);
  edit(s,'createPivotTable',{sourceSheetId:sheetId,range:'B2:C4',destination:'H2',
    rowField:0,columnField:null,valueField:1,subtotal:'sum',name:'Ports'});
  const pivotId=s.ast().workbook.advancedData.pivotTables[0].id;
  function check(v,source,result){
    const {pivotTables:[table],pivotCacheDefinitions:[cache]}=v.ast().workbook.advancedData;
    assert.equal(table.id,pivotId);
    assert.equal(table.location.reference,result);
    assert.equal(cache.source.reference,source);
    assert.equal(table.cachePartPath,cache.partPath);
    assert.equal(read(v,result.split(':')[1]).value,14);
  }
  edit(s,'insertRows',{beforeRow:2,count:1});
  edit(s,'insertColumns',{beforeColumn:2,count:1});
  verifyBoth(s,v=>check(v,'C3:D5','I3:J6'));
  edit(s,'deleteCells',{range:'C2:D2',direction:'up'});
  edit(s,'insertCells',{range:'G3:G6',direction:'right'});
  verifyBoth(s,v=>check(v,'C2:D4','J3:K6'));
  assert.ok(s.undo());
  check(s,'C2:D4','I3:J6');
  assert.ok(s.redo());
  const before=s.ast();
  assert.throws(()=>edit(s,'deleteRows',{startRow:3,count:1}),{code:'XLSX_BOUND_OBJECT'});
  assert.throws(()=>edit(s,'insertRows',{beforeRow:6,count:1}),{code:'XLSX_BOUND_OBJECT'});
  assert.throws(()=>edit(s,'insertCells',{range:'C3',direction:'right'}),{code:'XLSX_BOUND_OBJECT'});
  assert.equal(s.ast(),before);
  set(s,'D4',19);
  edit(s,'refreshPivotCache',{pivotId});
  verifyBoth(s,v=>assert.equal(read(v,'K6').value,24));
  s.close();
});

test('C-041 deleting the last cell of an implicit row cannot shift the next row',()=>{
  const seed=blank(file), parts=unzipSync(seed.serialize());
  seed.close();
  const xml=strFromU8(parts[part]).replace('<dimension ref="A1"/>','<dimension ref="A1:B2"/>')
    .replace('<sheetData/>','<sheetData><row><c><v>1</v></c></row><row><c/><c><v>2</v></c></row></sheetData>');
  const s=open(file,zipSync({...parts,[part]:strToU8(xml)}),{preview:false});
  edit(s,'deleteColumns',{startColumn:1,count:1});
  verifyBoth(s,v=>{assert.equal(read(v,'A1').present,false);assert.equal(read(v,'A2').value,2)});
  s.close();
});

for(const axis of ['row','column']) for (const mode of ['earlier','later','overwrite']) {
  test('C-042 '+axis+' '+mode+' keeps references, identities, objects, formats and visibility synchronized',()=>{
    const row=axis==='row', s=blank(file,{preview:mode!=='later'});
    const cell=(n,c=1)=>row?asColumn(c)+n:asColumn(n)+c;
    const start=mode==='earlier'?4:2, destination=start===4?2:4;
    const overwrite=mode==='overwrite', displaced=overwrite?destination:3;
    const source=cell(start),target=cell(destination);
    s.apply({kind:'workbook.addSheet',name:'Other'});
    addData(s,'A1',row?[[1],[2],[3],[4],[5]]:[[1,2,3,4,5]]);
    set(s,cell(start,2),null,source+'+10');
    set(s,cell(5,2),null,source+'+'+target);
    style(s,source,{font:{bold:true},numberFormat:'0.0'});
    if (row) edit(s,'setRowProperties',{row:start,hidden:true,height:29});
    else edit(s,'setColumnProperties',{min:start,max:start,hidden:true,width:29});
    edit(s,'setComment',{cell:source,author:'Local',text:{kind:'plain',text:'follow'}});
    addShape(s,row?start:3,row?3:start);
    cross(s,'Sheet1!'+absolute(source)+'*10+Sheet1!'+target);
    s.apply({kind:'workbook.upsertDefinedName',name:'Moved',formula:'Sheet1!'+absolute(source)});
    const src=s.observeCell(sheetId,source),dst=s.observeCell(sheetId,target);
    const check=(v,location,oldDest,sequence)=>{
      const sh=model(v);
      assert.deepEqual([1,2,3,4,5].map(i=>read(v,cell(i)).value??null),sequence);
      assert.equal(read(v,cell(location,2)).formula.text,cell(location)+'+10');
      assert.equal(read(v,cell(location,2)).value,start+10);
      assert.equal(read(v,cell(5,2)).formula.text,cell(location)+'+'+cell(oldDest));
      assert.equal(read(v,cell(5,2)).value,start+sequence[oldDest-1]);
      assert.equal(otherCell(v).formula.text,'Sheet1!'+absolute(cell(location))+'*10+Sheet1!'+cell(oldDest));
      assert.equal(otherCell(v).value,start*10+sequence[oldDest-1]);
      assert.equal(v.ast().workbook.definedNames[0].formula,'Sheet1!'+absolute(cell(location)));
      assert.equal(agent(v,'details',{cell:cell(location)}).style.font.bold,true);
      assert.equal(read(v,cell(location)).formattedValue,start+'.0');
      assert.equal(sh.comments[0].reference,cell(location));
      assert.equal(sh.drawings[0].anchor.from[axis],location);
      const hidden=row?sh.rows.find(r=>r.hidden):sh.columnRanges.find(c=>c.hidden);
      assert.equal(row?hidden.index:hidden.min,location);
      assert.equal(row?hidden.height:hidden.width,29);
    };
    const sequence=overwrite?[1,null,3,2,5]:mode==='earlier'?[1,4,2,3,5]:[1,3,4,2,5];
    move(s,axis,start,1,mode==='later'?5:destination,overwrite?true:undefined);
    verifyBoth(s,v=>check(v,destination,displaced,sequence));
    assert.equal(s.resolveCell(src).cell,target);
    assert.equal(s.resolveCell(dst)?.cell,overwrite?undefined:cell(displaced));
    assert.ok(s.undo());
    check(s,start,destination,[1,2,3,4,5]);
    assert.equal(s.resolveCell(src).cell,source);
    assert.equal(s.resolveCell(dst).cell,target);
    assert.ok(s.redo());
    check(s,destination,displaced,sequence);
    s.close();
  });
}

for (const axis of ['row','column']) test('C-042 overlapping '+axis+' overwrite and rejected destinations are atomic',()=>{
  const s=blank(file,{preview:false}), row=axis==='row';
  const cell=n=>row?'A'+n:asColumn(n)+'1';
  addData(s,'A1',row?[[1],[2],[3],[4],[5]]:[[1,2,3,4,5]]);
  const src=s.observeCell(sheetId,cell(3)),dst=s.observeCell(sheetId,cell(4));
  move(s,axis,2,2,3,true);
  verifyBoth(s,v=>assert.deepEqual([1,2,3,4,5].map(i=>read(v,cell(i)).value??null),[1,null,2,3,5]));
  assert.equal(s.resolveCell(src).cell,cell(4));
  assert.equal(s.resolveCell(dst),undefined);
  assert.ok(s.undo());
  edit(s,'setComment',{cell:cell(4),author:'Local',text:{kind:'plain',text:'protected destination'}});
  const before=s.ast();
  assert.throws(()=>move(s,axis,2,1,4,true),{code:'XLSX_BOUND_OBJECT'});
  assert.throws(()=>move(s,axis,2,2,row?1048576:16384,true),RangeError);
  assert.throws(()=>move(s,axis,2,1,4,'yes'),TypeError);
  assert.equal(s.ast(),before);
  s.close();
});

for (const axis of ['row','column']) test('C-042 destination guard covers the entire overwritten strip on the '+axis+' axis',()=>{
  const s=blank(file,{preview:false}),row=axis==='row';
  addData(s,'A1',row?[[1],[2],[3],[4],[5],[6]]:[[1,2,3,4,5,6]]);
  edit(s,'mergeCells',{range:row?'B6:C6':'F2:F3'});
  const before=s.ast();
  assert.throws(()=>move(s,axis,1,2,5,true),/合并单元格/u);
  assert.equal(s.ast(),before);
  move(s,axis,1,2,7,true);
  verifyBoth(s,v=>{
    assert.equal(read(v,row?'A7':'G1').value,1);
    assert.equal(read(v,row?'A8':'H1').value,2);
    assert.equal(model(v).mergedRanges[0].reference,row?'B6:C6':'F2:F3');
  });
  s.close();
});
