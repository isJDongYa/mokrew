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
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { test } from 'node:test';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import { createXlsxDocumentSession as open } from '../xlsx-session.mjs';

const checkFiles = documentCheck('xlsx', 'sparkline-groups');

const fixtures = checkFiles.fixtures;
const { paintWorksheetSparkline: draw } = await installed('growth.document.xlsx/dist/ui/sheet-sparkline.js');
const filename = join(fixtures,'xlsx-131-excel-authored-sparklines.xlsx');
const input = readFileSync(filename);
const worksheet = 'xl/worksheets/sheet1.xml';
const sheetId = 'workbook:sheet:1', dataId = 'workbook:sheet:2';
const lines = book => book.readWorkbookView({view:'workbench'}).workbook.sheets[0].sparklines;
const read = (book,selector) => book.readWorkbookView({view:'xlsx-agent-ast',selector:{sheetId,...selector}}).xlsx;
const detail = (book,query,extra={}) => read(book,{scope:'object',query,...extra});
const edit = (book,kind,options) => book.apply({kind:'sheet.'+kind,sheetId,...options});
const cell = (book,address,value,sheet=dataId) => book.apply({kind:'sheet.setCell',sheet,cell:address,value});
const ours = book => lines(book).filter(s=>s.targetCell.startsWith('T'));
function checkCompiled(book,check) {
  for (const mode of ['incremental','full']) {
    const bytes = book.compile({mode}).bytes;
    const copy = open(filename,bytes);
    try {
      check(copy,strFromU8(unzipSync(bytes)[worksheet]),bytes,mode);
    } finally { copy.close(); }
  }
}
const options = {
  type:'line',displayEmptyCellsAs:'gap',dateAxis:true,dateAxisFormula:"'Sheet2'!R4:R8",
  minAxisType:'group',maxAxisType:'group',negative:true,displayXAxis:true,
  colors:{negative:{rgb:'FFAD2030'},series:{theme:4,tint:.2},axis:{indexed:8}},
  sparklines:[
    {targetCell:'T2',dataFormula:"'Sheet2'!P4:P8"},
    {targetCell:'T3',dataFormula:"'Sheet2'!Q4:Q8"},
  ],
};
function seed() {
  const book = open(filename,input);
  for (const [col,values] of [['P',[5,null,-70,-3,20]],['Q',[1,4,200,3,15]],['R',[45001,45003,45004,45006,45011]]]) {
    for (const [i,v] of values.entries()) if (v !== null) cell(book,col+(i+4),v);
  }
  edit(book,'setRowProperties',{sheetId:dataId,row:6,hidden:true});
  edit(book,'setSparklineGroup',options);
  const groupId=ours(book)[0].group.id;
  const update = changes => edit(book,'setSparklineGroup',{...options,groupId,...changes});
  return {book,groupId,update};
}

test('C-104.1 Imported Excel lines and columns honour hidden source columns, including Undo, Redo and reload',t=>{
  const book=open(filename,input);t.after(()=>book.close());
  const prior=lines(book);
  assert.deepEqual(prior.map(item=>[item.targetCell,item.group.type,item.groupMinimum]),[['A2','line',-5],['A3','column',-5]]);
  const expected=[4,2,7,-2,4,3,6,-2,0,-3,1];
  function check(active) {
    const current=lines(active);
    assert.deepEqual(current.map(item=>item.values),[expected,expected]);
    assert.deepEqual(current.map(item=>item.groupMinimum),[-3,-3]);
    assert.deepEqual(current.map(item=>item.group.uid),prior.map(item=>item.group.uid));
  }
  edit(book,'setColumnProperties',{min:6,max:6,hidden:true});
  check(book);assert.ok(book.undo());assert.deepEqual(lines(book),prior);
  assert.ok(book.redo());check(book);checkCompiled(book,check);
});

test('C-104.2 Cross-sheet row masks align dates and group scales, preserve negative values, and respond to unsaved edits',t=>{
  const {book,groupId,update}=seed();t.after(()=>book.close());
  function check(active) {
    const [left,right]=ours(active);
    assert.deepEqual(left.values,[5,null,-3,20]);
    assert.deepEqual(right.values,[1,4,3,15]);
    assert.deepEqual(left.dates,[45001,45003,45006,45011]);
    assert.deepEqual(right.dates,left.dates);
    assert.deepEqual([left.target,right.target],[{row:2,column:20},{row:3,column:20}]);
    for (const line of [left,right]) {
      assert.deepEqual([line.groupMinimum,line.groupMaximum],[-3,20]);
      assert.equal(line.group.id,groupId);
      assert.equal(line.group.resolvedColors.axis,'FF000000');
      assert.match(line.group.resolvedColors.series,/^FF[A-F\d]{6}$/iu);
    }
  }
  check(book);checkCompiled(book,check);
  update({displayHidden:true});
  assert.deepEqual(ours(book).map(s=>s.values),[[5,null,-70,-3,20],[1,4,200,3,15]]);
  assert.deepEqual(ours(book)[0].dates,[45001,45003,45004,45006,45011]);
  assert.deepEqual(ours(book).map(s=>[s.groupMinimum,s.groupMaximum]),[[-70,200],[-70,200]]);
  update({displayHidden:false});check(book);
  cell(book,'P7',-18);cell(book,'Q8',33);
  const changed=active=>{
    const [a,b]=ours(active);
    assert.deepEqual(a.values,[5,null,-18,20]);assert.deepEqual(b.values,[1,4,3,33]);
    assert.deepEqual([a.groupMinimum,a.groupMaximum,b.groupMinimum,b.groupMaximum],[-18,33,-18,33]);
  };
  changed(book);checkCompiled(book,changed);
  assert.ok(book.undo());assert.ok(book.undo());check(book);
  assert.ok(book.redo());assert.ok(book.redo());changed(book);
});

// Record the calls of the production painter without taking over a desktop.
function paint(line) {
  const prior=globalThis.document, calls=[];
  let path=[];
  const context={
    beginPath:()=>{path=[]},
    moveTo:(x,y)=>path.push(['M',x,y]),
    lineTo:(x,y)=>path.push(['L',x,y]),
    arc:(x,y)=>path.push(['dot',x,y]),
    stroke(){calls.push({kind:'line',ink:this.strokeStyle,path})},
    fill(){calls.push({kind:'dot',ink:this.fillStyle,path})},
    fillRect(x,y,w,h){calls.push({kind:'bar',ink:this.fillStyle,x,y,w,h})},
  };
  globalThis.document={createElement:tag=>{
    assert.equal(tag,'canvas');
    return {dataset:{},setAttribute(){},getContext:()=>context};
  }};
  try {
    const canvas=draw(line,112,48);
    if (canvas) assert.equal(canvas.dataset.sparklineType,line.group.type);
    return calls;
  } finally {
    if (prior===undefined) delete globalThis.document; else globalThis.document=prior;
  }
}
test('C-104.3 Canvas renders gaps, interpolated spans, explicit zeros, date positions, negative markers, axes and types',t=>{
  const {book,groupId,update}=seed();t.after(()=>book.close());
  const rendered=()=>paint(ours(book)[0]);
  const axis=rendered()[0], graph=rendered()[1];
  assert.equal(axis.ink,'#000000');
  assert.equal(graph.ink,'#'+ours(book)[0].group.resolvedColors.series.slice(2));
  assert.deepEqual(graph.path.map(([op,x])=>[op,x]),[['M',3],['M',53],['L',103]]);
  assert.deepEqual(rendered()[2],{kind:'dot',ink:'#AD2030',path:[['dot',53,42]]});
  update({displayEmptyCellsAs:'span'});
  assert.deepEqual(rendered()[1].path.map(([op])=>op),['M','L','L']);
  update({displayEmptyCellsAs:'zero',rightToLeft:true,minAxisType:'custom',manualMin:-20,maxAxisType:'custom',manualMax:20});
  assert.deepEqual(rendered()[1].path,[['M',103,17],['L',83,22],['L',53,25],['L',3,2]]);
  assert.deepEqual(rendered()[0].path,[['M',3,22],['L',103,22]]);
  update({displayEmptyCellsAs:'zero'});
  edit(book,'setSparklineType',{groupId,type:'column'});
  const bars=()=>rendered().filter(c=>c.kind==='bar');
  assert.equal(bars().length,3);assert.ok(bars().every(b=>b.x>=3&&b.x+b.w<=103));
  assert.equal(bars()[1].ink,'#AD2030');
  assert.ok(bars()[2].h>bars()[0].h);
  edit(book,'setSparklineType',{groupId,type:'stacked'});
  function check(active) {
    const [a,b]=ours(active);
    assert.deepEqual([a.groupMinimum,a.groupMaximum,b.groupMinimum,b.groupMaximum],[-1,1,-1,1]);
    const rects=paint(a).filter(c=>c.kind==='bar');
    assert.deepEqual(rects.map(c=>[c.y,c.h]),[[2,20],[22,20],[2,20]]);
    assert.equal(a.group.id,groupId);assert.equal(b.group.id,groupId);
    assert.deepEqual([a.targetCell,b.targetCell],['T2','T3']);
  }
  check(book);checkCompiled(book,check);
  edit(book,'setSparklineType',{groupId,type:'line'});
  assert.equal(ours(book)[0].group.type,'line');
});

test('C-104.4 Zero-filled empty vectors participate in shared minima, hidden positions never create false zero samples',t=>{
  const {book,update}=seed();t.after(()=>book.close());
  const positive=[options.sparklines[1],{targetCell:'T4',dataFormula:"'Sheet2'!V4:V8"}];
  update({sparklines:positive,displayEmptyCellsAs:'zero'});
  assert.deepEqual(ours(book).map(s=>s.groupMinimum),[0,0]);
  assert.deepEqual(ours(book)[1].values,[null,null,null,null]);
  assert.equal(paint(ours(book)[1])[1].path.length,4);
  update({sparklines:positive,displayEmptyCellsAs:'gap'});
  assert.deepEqual(ours(book).map(s=>s.groupMinimum),[1,1]);
  assert.deepEqual(paint(ours(book)[1]),[]);
  edit(book,'setColumnProperties',{sheetId:dataId,min:22,max:22,hidden:true});
  update({sparklines:positive,displayEmptyCellsAs:'zero'});
  assert.deepEqual(ours(book)[1].values,[]);
  assert.deepEqual(ours(book).map(s=>s.groupMinimum),[1,1]);
});

test('C-104.5 AST reads expose group policy and paged member IDs, targets and sources even with preview disabled',t=>{
  const {book,groupId,update}=seed();t.after(()=>book.close());
  update({minAxisType:'custom',manualMin:-20,maxAxisType:'custom',manualMax:30,rightToLeft:true});
  function check(active) {
    const first=detail(active,groupId,{limit:1});
    assert.deepEqual([first.kind,first.type,first.total,first.nextOffset],['sparklineGroup','line',2,1]);
    assert.deepEqual([first.manualMin,first.manualMax,first.minAxisType,first.maxAxisType],[-20,30,'custom','custom']);
    assert.deepEqual([first.displayHidden,first.displayEmptyCellsAs,first.negative,first.rightToLeft],[false,'gap',true,true]);
    assert.deepEqual(first.colors,options.colors);
    assert.equal(first.dateAxisFormula,options.dateAxisFormula);
    const next=detail(active,groupId,{offset:first.nextOffset,limit:1});
    for (const [index,id] of [...first.items,...next.items].entries()) {
      const member=detail(active,id);
      assert.deepEqual([member.kind,member.groupId,member.targetCell,member.dataFormula],
        ['sparkline',groupId,options.sparklines[index].targetCell,options.sparklines[index].dataFormula]);
    }
    const owners=read(active,{scope:'references',limit:100}).items;
    assert.deepEqual(owners.find(o=>o.id===first.items[0]).address,options.sparklines[0]);
    assert.deepEqual(owners.find(o=>o.id===groupId&&o.kind==='sparkline-axis').address,{dateAxisFormula:options.dateAxisFormula});
  }
  check(book);checkCompiled(book,check);
  const disabled=open(filename,book.save(),{preview:false});t.after(()=>disabled.close());
  check(disabled);assert.throws(()=>disabled.preview(),{code:'XLSX_PREVIEW_DISABLED'});
});

test('C-104.6 Moving, renaming and resizing a group preserves its identity and rewrites both date and data references',t=>{
  const {book,groupId,update}=seed();t.after(()=>book.close());
  const survivor=options.sparklines[1];
  update({sparklines:[{...survivor,targetCell:'T7'}],minAxisType:'individual',maxAxisType:'individual'});
  assert.deepEqual(ours(book).map(s=>[s.group.id,s.targetCell,s.values]),[[groupId,'T7',[1,4,3,15]]]);
  book.apply({kind:'workbook.renameSheet',sheetId:dataId,name:"Data '26"});
  edit(book,'insertRows',{sheetId:dataId,beforeRow:4,count:2});
  edit(book,'insertRows',{beforeRow:6,count:1});
  function check(active) {
    const [s]=ours(active);
    assert.equal(ours(active).length,1);
    assert.deepEqual([s.group.id,s.targetCell,s.dataFormula,s.group.dateAxisFormula],
      [groupId,'T8',"'Data ''26'!Q6:Q10","'Data ''26'!R6:R10"]);
    assert.deepEqual(s.values,[1,4,3,15]);
    assert.deepEqual(s.dates,[45001,45003,45006,45011]);
  }
  check(book);checkCompiled(book,check);
  edit(book,'deleteRows',{startRow:8,count:1});
  assert.deepEqual(ours(book),[]);assert.ok(book.undo());check(book);
});

test('C-104.7 Local defined names shadow workbook vectors, follow edits, and never overwrite the stored name',t=>{
  const {book,groupId,update}=seed();t.after(()=>book.close());
  const name='DailyVector';
  const set=(col,scopeSheetId)=>book.apply({kind:'workbook.upsertDefinedName',name,formula:"'Sheet2'!$"+col+"$4:$"+col+"$8",...(scopeSheetId&&{scopeSheetId})});
  set('P');
  update({sparklines:[{targetCell:'T4',dataFormula:name}]});
  assert.deepEqual(ours(book)[0].values,[5,null,-3,20]);
  set('Q',sheetId);
  const check=active=>{
    const [line]=ours(active);
    assert.deepEqual([line.group.id,line.dataFormula,line.values],[groupId,name,[1,4,3,15]]);
  };
  check(book);checkCompiled(book,check);
  book.apply({kind:'workbook.deleteDefinedName',name,scopeSheetId:sheetId});
  assert.deepEqual(ours(book)[0].values,[5,null,-3,20]);
});

test('C-104.8 Removing the last group only removes its own extension, including undo and redo',t=>{
  const ext='<ext uri="{283952B1-34D0-4108-B9E1-162143D883F4}"><keep:field xmlns:keep="urn:local:future" keep:tag="42">opaque</keep:field></ext>';
  for (const neighbor of [false,true]) {
    const parts=unzipSync(input);
    if (neighbor) parts[worksheet]=strToU8(strFromU8(parts[worksheet]).replace('</extLst>',ext+'</extLst>'));
    const book=open(filename,Buffer.from(zipSync(parts)));t.after(()=>book.close());
    const [a,b]=lines(book);
    const remove=groupId=>edit(book,'deleteSparklineGroup',{groupId});
    const verify=(active,xml,bytes,mode)=>{
      assert.deepEqual(lines(active),[]);
      assert.doesNotMatch(xml,/sparklineGroups|05C60535-1F16-4FD2-B633-F4F36F0B64E0/iu);
      if (neighbor) assert.ok(xml.includes(ext)); else assert.doesNotMatch(xml,/<extLst\b/u);
      const other=unzipSync(bytes);
      for (const key of ['xl/worksheets/sheet2.xml','xl/worksheets/sheet3.xml']) {
        const source=strFromU8(parts[key]);
        // Full compilation serializes the XML declaration with an LF.
        assert.equal(strFromU8(other[key]),mode==='full' ? source.replace('?>\r\n','?>\n') : source);
      }
    };
    remove(a.group.id);
    assert.deepEqual(lines(book),[b]);
    assert.throws(()=>detail(book,a.group.id),/Unknown worksheet object/u);
    const one=book.save();
    assert.throws(()=>remove(a.group.id),/not found/u);assert.deepEqual(book.save(),one);
    remove(b.group.id);checkCompiled(book,verify);
    assert.ok(book.undo());assert.deepEqual(lines(book),[b]);
    assert.ok(book.redo());checkCompiled(book,verify);
  }
});

test('C-104.9 Invalid edits reject before changing the AST, live series, revision or package bytes',t=>{
  const {book,update}=seed();t.after(()=>book.close());
  const saved=book.save(), prior=book.ast(), before=lines(book), revision=book.state().revision;
  for (const [change,why] of [
    [{minAxisType:'custom'},/manualMin/u],[{manualMax:100},/manualMax/u],
    [{minAxisType:'custom',maxAxisType:'custom',manualMin:6,manualMax:5},/must not exceed/u],
    [{lineWeight:1585},/line weight/u],[{type:'unsupported'},/type/u],
    [{displayHidden:1},/boolean/u],[{displayEmptyCellsAs:'blank'},/empty-cell/u],
    [{dateAxisFormula:"'Sheet2'!R4:S8"},/single row/u],
    [{sparklines:[{targetCell:'T2',dataFormula:"'Sheet2'!P4:Q8"}]},/single row/u],
    [{sparklines:[{targetCell:'T2',dataFormula:'SUM(B1:M1)'}]},/defined name/u],
    [{sparklines:[{targetCell:'A2'}]},/already used/u],
    [{sparklines:[{targetCell:'T2'},{targetCell:'T2'}]},/Duplicate/u],
    [{sparklines:[{targetCell:'T2:T3'}]},/single cell/u],
    [{sparklines:[]},/one or more/u],
  ]) {
    assert.throws(()=>update(change),why);
    assert.strictEqual(book.ast(),prior);assert.equal(book.state().revision,revision);
    assert.deepEqual(lines(book),before);assert.deepEqual(book.save(),saved);
  }
});

test('C-104.10 Inserting by column and removing an edited group preserves the destination cell values and every other group',t=>{
  const {book,groupId}=seed();t.after(()=>book.close());
  const prior=ours(book);
  cell(book,'W5',97,sheetId);cell(book,'X5',101,sheetId);
  const targets=active=>read(active,{scope:'range',range:'W5:X5'}).items.map(item=>item.value);
  assert.deepEqual(targets(book),[97,101]);
  edit(book,'insertSparkline',{source:"'Sheet2'!P4:Q8",destination:'W5:X5',type:'column'});
  const added=lines(book).slice(-2);
  assert.deepEqual(added.map(s=>[s.targetCell,s.dataFormula,s.values]),[
    ['W5',"'Sheet2'!P4:P8",[5,null,-3,20]],['X5',"'Sheet2'!Q4:Q8",[1,4,3,15]],
  ]);
  const key=added[0].group.id;
  assert.notEqual(key,groupId);assert.equal(key,added[1].group.id);
  edit(book,'setSparklineType',{groupId:key,type:'stacked'});
  assert.deepEqual(targets(book),[97,101]);
  assert.deepEqual(ours(book),prior);
  edit(book,'deleteSparklineGroup',{groupId:key});
  const check=active=>{
    assert.deepEqual(targets(active),[97,101]);
    assert.deepEqual(ours(active),prior);
    assert.equal(lines(active).length,4);
    assert.ok(!lines(active).some(s=>s.group.id===key));
  };
  check(book);checkCompiled(book,check);
});
