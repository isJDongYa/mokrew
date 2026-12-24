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
import { installed } from '../document-check.mjs';
import { createCanvas, GlobalFonts } from '@napi-rs/canvas';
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
const shared = (s, cell, text) => edit(s,'setSharedString',{cell,item:{kind:'plain',text}});
const column = (s,n) => agent(s,'sheet').columns.items.find(c=>c.min<=n && n<=c.max);
const row = (s,n) => agent(s,'sheet').items.find(r=>r.row===n);
const verifyBoth = (s, verify, opts={preview:false}) => {
  verify(s);
  for (const mode of ['incremental','full']) {
    const bytes = s.compile({mode}).bytes;
    const copy = open(file,bytes,opts);
    try { verify(copy,unzipSync(bytes)); } finally { copy.close(); }
  }
};

const {resolveSheetFont, sheetTextFont} =
  await installed('xlsx-shared/dist/text-layout.js');

const missingFont = 'Mokrew Absent Font 45099';
function measurements() {
  const seen = new Map(), words = [];
  const context = createCanvas(1,1).getContext('2d');
  return {
    words, substitutions:()=>[...seen.values()].filter(entry=>entry.substituted),
    measureText({font,text}) {
      const resolved = resolveSheetFont(font.family,name=>GlobalFonts.has(name));
      seen.set(font.family,resolved);
      context.font = sheetTextFont({fontFamily:resolved.family,fontSize:font.sizePoints,
        fontWeight:font.bold ? 700 : 400,fontStyle:font.italic ? 'italic' : 'normal'});
      words.push(text);
      return context.measureText(text).width;
    },
  };
}

const printArea = "'Sheet1'!$A$1:$F$12";
function makeSizes() {
  const s = blank(file);
  s.apply({kind:'workbook.upsertDefinedName',name:'_xlnm.Print_Area',scopeSheetId:sheetId,formula:printArea});
  edit(s,'setFormatProperties',{defaultRowHeight:19,defaultColumnWidth:13,customHeight:true});
  edit(s,'setColumnProperties',{min:1,max:2,width:8});
  edit(s,'setColumnProperties',{min:4,max:4,width:23,hidden:true});
  edit(s,'setRowProperties',{row:3,height:32,hidden:true});
  edit(s,'setRowProperties',{row:12,height:29});
  set(s,'A1','Long words must wrap onto several visible lines');
  style(s,'A1',{font:{name:missingFont,size:15},alignment:{wrapText:true}});
  set(s,'B1',99);
  set(s,'C1',false);
  set(s,'B2','merged'.repeat(24));
  edit(s,'mergeCells',{range:'B2:C2'});
  set(s,'D1','hiddenColumn'.repeat(20));
  set(s,'B3','hiddenRow'.repeat(20));
  shared(s,'B5','twelve');
  set(s,'F1',null,'B1*2');
  const bytes = s.serialize();
  s.close();
  return bytes;
}

test('C-043 visible cells, wrapped text and fallback fonts fit equally with and without preview',()=>{
  const bytes = makeSizes();
  const results = [];
  for (const preview of [true,false]) {
    const layoutMetrics = measurements();
    const s = open(file,bytes,{preview,layoutMetrics});
    set(s,'B1',123);
    style(s,'F1',{numberFormat:'000000000000'});
    const before = s.ast();
    const fitRows = action('autoFitRows',{min:1,max:5});
    const fitColumns = action('autoFitColumns',{min:2,max:6});
    const result = s.apply({kind:'document.batch',commands:[fitRows,fitColumns]});
    assert.ok(result.changed);
    assert.ok(s.undo());
    assert.equal(s.ast(),before);
    assert.ok(s.redo());
    assert.ok(agent(s,'diagnostics').fontSubstitutions.some(entry=>
      entry.requested===missingFont && entry.family!==missingFont));
    assert.ok(layoutMetrics.words.includes('FALSE'));
    assert.ok(layoutMetrics.words.includes('000000000246'));
    assert.ok(layoutMetrics.words.includes('twelve'));
    assert.ok(!layoutMetrics.words.some(word=>/hidden|merged/.test(word)));
    const height = row(s,1).height, width = column(s,2).width;
    assert.ok(height>row(s,5).height && height>19);
    assert.ok(width>0 && width<30);
    assert.ok(column(s,6).width>width);
    results.push([height,width,column(s,3).width,column(s,6).width]);
    verifyBoth(s,(book,parts)=>{
      const {format,columns} = agent(book,'sheet');
      assert.deepEqual([format.defaultColumnWidth,format.defaultRowHeight],[13,19]);
      assert.equal(columns.total,agent(book,'sheet',{limit:1}).columns.total);
      assert.equal(agent(book,'sheet',{limit:1}).columns.nextOffset,1);
      assert.deepEqual(agent(book,'sheet',{limit:1,offset:1}).columns.items,[columns.items[1]]);
      assert.equal(column(book,1).width,8);
      assert.equal(column(book,2).bestFit,true);
      assert.equal(column(book,2).width,width);
      assert.equal(column(book,4).hidden,true);
      assert.equal(column(book,4).width,23);
      assert.equal(column(book,5),undefined);
      assert.equal(row(book,1).height,height);
      assert.equal(row(book,1).customHeight,true);
      assert.equal(row(book,2).height,undefined);
      assert.equal(row(book,3).height,32);
      assert.equal(row(book,3).hidden,true);
      assert.equal(row(book,12).height,29);
      assert.equal(read(book,'A1').value,'Long words must wrap onto several visible lines');
      assert.equal(agent(book,'details',{cell:'A1'}).style.font.name,missingFont);
      assert.equal(read(book,'F1').value,246);
      assert.equal(read(book,'F1').formattedValue,'000000000246');
      assert.equal(read(book,'B2').value,'merged'.repeat(24));
      assert.equal(book.ast().workbook.definedNames.find(n=>n.name==='_xlnm.Print_Area').formula,printArea);
      if (parts) assert.match(strFromU8(parts[part]),/<mergeCell ref="B2:C2"/);
    });
    if (preview) {
      const sheet=s.readWorkbookView({view:'workbench'}).workbook.sheets[0];
      assert.equal(sheet.layout.rows.find(r=>r.row===1).height,height);
      assert.equal(sheet.layout.columns.find(c=>c.min===2).width,width);
    }
    s.close();
  }
  assert.deepEqual(results[0],results[1]);
});

test('C-043 bad dimensions, missing measurement and invalid second steps leave the revision untouched',()=>{
  const s = open(file,makeSizes(),{preview:false});
  const before=s.ast(), bytes=s.serialize();
  for (const bad of [
    action('setFormatProperties',{defaultRowHeight:410}),
    action('setRowProperties',{row:1,outlineLevel:8}),
    action('setRowProperties',{row:2,height:-1}),
    action('setColumnProperties',{min:1,max:1,width:256}),
    action('autoFitRows',{min:2,max:1}),
    action('autoFitColumns',{min:1,max:4}),
  ]) {
    assert.throws(()=>s.apply({kind:'document.batch',commands:[
      action('setRowProperties',{row:2,height:41}),bad]}));
    assert.equal(s.ast(),before);
    assert.deepEqual(s.serialize(),bytes);
  }
  s.close();
});

for (const axis of ['row','column']) test('C-043 '+axis+' outline levels preserve manual hiding over save and expansion',()=>{
  const s = blank(file,{preview:false});
  for (let n=1;n<=7;n++) set(s,String.fromCharCode(64+n)+n,n*10);
  const dimension = axis==='row' ? row : column;
  if (axis==='row') edit(s,'setRowProperties',{row:3,hidden:true,height:24});
  else edit(s,'setColumnProperties',{min:3,max:3,hidden:true,width:24});
  const outline = (book,action,fields) => edit(book,'setOutline',{axis,action,...fields});
  outline(s,'group',{first:2,last:6});
  outline(s,'group',{first:3,last:4});
  const visible=(book,n)=>!dimension(book,n)?.hidden;
  const flags=book=>[2,3,4,5,6].map(n=>visible(book,n));
  const all=[true,false,true,true,true], one=[false,false,false,false,false], two=[true,false,false,true,true];
  assert.deepEqual(flags(s),all);
  outline(s,'showLevel',{level:1});
  verifyBoth(s,(book)=>{
    const format=agent(book,'sheet').format;
    assert.equal(axis==='row'?format.outlineLevelRow:format.outlineLevelColumn,2);
    assert.deepEqual(flags(book),one);
    assert.equal(dimension(book,7).collapsed,true);
    assert.equal(dimension(book,5).collapsed,true);
    assert.equal(dimension(book,3).outlineLevel,2);
    assert.equal(read(book,'C3').value,30);
  });
  const book=open(file,s.compile({mode:'full'}).bytes,{preview:false});
  outline(book,'showLevel',{level:2});
  verifyBoth(book,v=>assert.deepEqual(flags(v),two));
  outline(book,'showLevel',{level:3});
  assert.deepEqual(flags(book),all);
  assert.ok(book.undo());
  assert.deepEqual(flags(book),two);
  assert.ok(book.redo());
  outline(book,'ungroup',{first:3,last:4});
  outline(book,'ungroup',{first:2,last:6});
  verifyBoth(book,v=>{
    assert.deepEqual(flags(v),all);
    assert.equal(dimension(v,3)[axis==='row'?'height':'width'],24);
    assert.equal(dimension(v,3).outlineLevel,0);
    assert.equal(read(v,'D4').value,40);
  });
  s.close();
  book.close();
});

test('U-G39 clears all row and column levels atomically, keeping data and manual hiding',()=>{
  const s=blank(file,{preview:false});
  set(s,'C4',40);
  set(s,'F6',null,'C4+2');
  edit(s,'setRowProperties',{row:4,hidden:true,height:22});
  edit(s,'setColumnProperties',{min:3,max:3,width:20,hidden:true});
  const clear=[];
  for (const axis of ['row','column']) {
    for (let n=0;n<2;n++) edit(s,'setOutline',{axis,action:'group',first:3,last:5});
    edit(s,'setOutline',{axis,action:'showLevel',level:1});
    clear.push(action('setOutline',{axis,action:'clear'}));
  }
  assert.equal(row(s,3).outlineLevel,2);
  assert.equal(column(s,4).outlineLevel,2);
  assert.equal(row(s,5).hidden,true);
  assert.equal(column(s,4).hidden,true);
  for (const axis of ['row','column']) {
    edit(s,'setOutline',{axis,action:'expand',first:3,last:5,level:1});
    assert.ok(!(axis==='row'?row(s,5):column(s,4)).hidden);
    edit(s,'setOutline',{axis,action:'collapse',first:3,last:5,level:2});
  }
  s.apply({kind:'document.batch',commands:clear});
  const cleared=(v,parts)=>{
    for (const getter of [row,column]) for (const index of [3,4,5,6]) {
      const entry=getter(v,index);
      assert.equal(entry?.outlineLevel??0,0);
      assert.ok(!entry?.collapsed);
      assert.equal(!!entry?.hidden,index===(getter===row?4:3));
    }
    assert.equal(row(v,4).height,22);
    assert.equal(column(v,3).width,20);
    assert.equal(read(v,'C4').value,40);
    assert.equal(read(v,'F6').value,42);
    if (parts) assert.doesNotMatch(strFromU8(parts[part]),/\b(?:outlineLevel(?:Row|Col)?|collapsed|manualHidden)=/u);
  };
  verifyBoth(s,cleared);
  assert.ok(s.undo());
  assert.equal(row(s,3).outlineLevel,2);
  assert.equal(column(s,4).outlineLevel,2);
  assert.ok(s.redo());
  cleared(s);
  s.close();
});

const merge = action('mergeCells',{range:'A1:D3'}), split = action('unmergeCells',{range:'A1:D3'});
function source() {
  const s = blank(file,{preview:false});
  set(s,'A1',10);
  set(s,'B1',5);
  set(s,'C1',null,'A1*3');
  shared(s,'A3','retained');
  shared(s,'A4','retained');
  set(s,'F1',null,'SUM(A1:C1)');
  style(s,'A1',{border:{left:{style:'medium'},top:{style:'thin'}}});
  style(s,'C1',{border:{right:{style:'dotted'}}});
  style(s,'D3',{border:{right:{style:'double'},bottom:{style:'thick'}}});
  const bytes = s.serialize();
  s.close();
  return bytes;
}

for (const preview of [true,false]) test('C-044 confirmation, borders and dependencies in '+(preview?'preview':'no-preview')+' sessions',()=>{
  const s = open(file,source(),{preview});
  const original=s.ast(), bytes=s.serialize();
  const before=book=>{
    assert.equal(read(book,'A1').value,10);
    assert.equal(read(book,'B1').value,5);
    assert.equal(read(book,'C1').formula.text,'A1*3');
    assert.equal(read(book,'C1').value,30);
    assert.equal(read(book,'A4').sharedString.referenceCount,2);
    assert.equal(read(book,'F1').value,45);
    assert.equal(agent(book,'sheet').counts.merges,0);
  };
  const combined=(book,parts,merged=true)=>{
    assert.equal(read(book,'A1').value,10);
    assert.equal(read(book,'B1').present,false);
    assert.equal(read(book,'C1').value,null);
    assert.equal(read(book,'C1').formula,undefined);
    assert.equal(read(book,'C1').resultSource,undefined);
    assert.equal(read(book,'A3').present,false);
    assert.equal(read(book,'A4').sharedString.referenceCount,1);
    assert.equal(read(book,'F1').value,10);
    assert.equal(read(book,'F1').formula.text,'SUM(A1:C1)');
    const info=cell=>agent(book,'details',{cell});
    assert.equal(info('A1').style.border.left.style,'medium');
    assert.equal(info('C1').style.border.right.style,'dotted');
    assert.equal(info('D3').style.border.bottom.style,'thick');
    assert.equal(info('D3').style.border.right.style,'double');
    assert.equal(agent(book,'sheet').counts.merges,merged?1:0);
    for (const cell of ['A1','B1','C1','D3']) {
      assert.deepEqual(info(cell).merge,merged?{range:'A1:D3',anchor:'A1',covered:cell!=='A1'}:undefined);
    }
    if (parts) {
      const xml=strFromU8(parts[part]);
      assert.equal(xml.includes('<mergeCell ref="A1:D3"'),merged);
      assert.match(strFromU8(parts['xl/sharedStrings.xml']),/\bcount="1"/);
      assert.doesNotMatch(xml,/<c r="B1"|A1\*3/);
    }
  };
  before(s);
  assert.throws(()=>s.apply(merge),{code:'XLSX_MERGE_CONFIRMATION'});
  const plan=s.prepare(merge);
  assert.equal(plan.status,'confirmation');
  assert.deepEqual(plan.issues[0].cells,['B1','C1','A3']);
  assert.equal(plan.issues[0].count,3);
  assert.equal(s.cancel(plan.token),true);
  assert.throws(()=>s.commit(plan.token,{approved:true}),{code:'XLSX_STALE_PLAN'});
  assert.equal(s.ast(),original);
  assert.deepEqual(s.serialize(),bytes);
  assert.ok(s.commit(s.prepare(merge).token,{approved:true}).changed);
  verifyBoth(s,combined,{preview});
  if (preview) {
    const grid=s.readWorkbookView({view:'grid',sheet:sheetId,rowStart:1,columnStart:1,rowCount:4,columnCount:6});
    const covered=grid.rows.flatMap(r=>r.cells).find(c=>c.ref==='C1');
    assert.equal(covered?.occupied??false,false);
    assert.equal(covered?.formula,undefined);
  }
  const merged=s.ast();
  assert.throws(()=>set(s,'B1',99),{code:'XLSX_MERGED_CELL'});
  assert.throws(()=>edit(s,'mergeCells',{range:'C2:E5'}),/overlaps/);
  assert.equal(s.ast(),merged);
  s.apply(split);
  verifyBoth(s,(v,parts)=>combined(v,parts,false),{preview});
  assert.ok(s.undo());
  combined(s);
  assert.ok(s.undo());
  before(s);
  assert.ok(s.redo());
  combined(s);
  assert.ok(s.redo());
  set(s,'B1',9);
  verifyBoth(s,v=>assert.equal(read(v,'F1').value,19));
  s.close();
});

test('C-044 empty merges contribute to the used range before and after save',()=>{
  const s=blank(file,{preview:false});
  set(s,'B3',1);
  const bounds=expected=>verifyBoth(s,v=>assert.equal(agent(v,'sheet').sheet.dimension,expected));
  bounds('B3');
  edit(s,'mergeCells',{range:'F8:G13'});
  bounds('B3:G13');
  edit(s,'unmergeCells',{range:'F8:G13'});
  bounds('B3');
  s.close();
});

test('C-044 clearing covered cells preserves subsequent implicit coordinates and explicit default borders',()=>{
  const seed=blank(file);
  const parts=unzipSync(seed.serialize());
  seed.close();
  const xml=strFromU8(parts[part]).replace('<dimension ref="A1"/>','<dimension ref="A1:D4"/>')
    .replace('<sheetData/>','<sheetData>'+
      '<row><c><v>1</v></c><c><v>2</v></c><c><v>3</v></c><c><v>4</v></c></row>'+
      '<row><c><v>5</v></c></row>'+
      '<row><c><v>6</v></c><c s="0"><v>7</v></c></row>'+
      '<row><c><v>8</v></c></row></sheetData>');
  const s=open(file,zipSync({...parts,[part]:strToU8(xml)}),{preview:false});
  edit(s,'mergeCells',{range:'A1:B3',discardCoveredContent:true});
  verifyBoth(s,v=>{
    assert.deepEqual(agent(v,'sheet').items.map(r=>r.row),[1,3,4]);
    assert.equal(read(v,'C1').value,3);
    assert.equal(read(v,'D1').value,4);
    assert.equal(read(v,'B1').present,false);
    assert.equal(read(v,'B3').styleIndex,0);
    assert.equal(read(v,'A4').value,8);
    assert.equal(read(v,'A3').present,false);
  });
  s.close();
});

const transfer=(operation,source,destinationCell,paste,destinationSheetId=sheetId)=>({
  kind:'sheet.'+operation, sourceSheetId:sheetId, destinationSheetId, destinationCell,
  ...(operation.endsWith('Cell')?{sourceCell:source}:{range:source}), ...(paste && {paste}),
});

const other='workbook:sheet:2';
const mixedFormula='A1+$A1+A$1+$A$1+SUM(A1:A3)+Other!A1';
function makeTransfer() {
  const s=blank(file,{preview:false});
  s.apply({kind:'workbook.addSheet',name:'Other'});
  set(s,'A1',7);
  set(s,'A2',3);
  set(s,'A3',2);
  set(s,'B1',null,mixedFormula);
  set(s,'B2',null,'B1*2');
  s.apply({kind:'sheet.setCell',sheet:other,cell:'A1',value:10});
  s.apply({kind:'sheet.setCell',sheet:other,cell:'C1',value:null,formula:{kind:'normal',text:'Sheet1!$B$1'}});
  s.apply({kind:'workbook.upsertDefinedName',name:'OutputTotal',formula:'Sheet1!$B$1'});
  return s;
}

for (const operation of ['copyCell','copyRange','moveCell','moveRange']) {
  test('C-045 '+operation+' mixed references, dependents and name ownership',()=>{
    const s=makeTransfer(), cut=operation.startsWith('move');
    const before=s.ast(), source=operation.endsWith('Cell')?'B1':'B1:B1';
    const otherCell=book=>agent(book,'cell',{sheetId:other,cell:'C1'}).cell;
    assert.equal(read(s,'B2').value,100);
    s.apply(transfer(operation,source,'D3',cut?undefined:'all'));
    const check=book=>{
      assert.equal(read(book,'D3').formula.text,cut?mixedFormula:'C3+$A3+C$1+$A$1+SUM(C3:C5)+Other!C3');
      assert.equal(read(book,'D3').value,cut?50:9);
      assert.equal(read(book,'B1').present,!cut);
      assert.equal(read(book,'B2').formula.text,cut?'D3*2':'B1*2');
      assert.equal(read(book,'B2').value,100);
      assert.equal(otherCell(book).formula.text,cut?'Sheet1!$D$3':'Sheet1!$B$1');
      assert.equal(otherCell(book).value,50);
      assert.equal(book.ast().workbook.definedNames.find(n=>n.name==='OutputTotal').formula,
        cut?'Sheet1!$D$3':'Sheet1!$B$1');
    };
    verifyBoth(s,check);
    assert.ok(s.undo());
    assert.equal(s.ast(),before);
    assert.equal(read(s,'B1').formula.text,mixedFormula);
    assert.equal(read(s,'D3').present,false);
    assert.ok(s.redo());
    check(s);
    set(s,'A1',8);
    verifyBoth(s,book=>{
      assert.equal(read(book,'B2').value,110);
      assert.equal(otherCell(book).value,55);
    });
    s.close();
  });
}

test('C-045 overlapping copies and cuts read the original rectangle in both directions',()=>{
  for (const cut of [true,false]) for (const forward of [true,false]) {
    const s=blank(file,{preview:false});
    s.apply({kind:'sheet.setRange',sheet:sheetId,startCell:'A1',values:[[10,20,30,40],[11,21,31,41]]});
    const source=forward?'A1:C2':'B1:D2',dest=forward?'B1':'A1';
    s.apply(transfer(cut?'moveRange':'copyRange',source,dest,cut?undefined:'all'));
    const values=book=>['A1','B1','C1','D1','A2','B2','C2','D2'].map(ref=>read(book,ref).value);
    const copy=forward?[cut?null:10,10,20,30,cut?null:11,11,21,31]:[20,30,40,cut?null:40,21,31,41,cut?null:41];
    verifyBoth(s,v=>assert.deepEqual(values(v),copy));
    s.undo();
    assert.deepEqual(values(s),[10,20,30,40,11,21,31,41]);
    s.redo();
    assert.deepEqual(values(s),copy);
    const before=s.ast();
    assert.throws(()=>s.apply(transfer('moveCell','A1:B2','D7')));
    assert.equal(s.ast(),before);
    s.close();
  }
});

const pasteSource=(s,range)=>s.readWorkbookView({view:'foreign-clipboard',sheet:sheetId,range}).content;
const pastePlan=(s,source,cell,mode,options)=>s.readWorkbookView({
  view:'foreign-paste',sheet:sheetId,source,cell,mode,...options,
}).commands;

for (const paste of ['values','formulas','formats','transpose']) test('C-046 '+paste+' preserves types, blanks and independent styles',()=>{
  const s=blank(file,{preview:false});
  set(s,'A1',7);
  set(s,'B1',null,'A1*3');
  set(s,'B2',null,'1/0');
  set(s,'A3',null,'"literal"');
  set(s,'B3',false);
  style(s,'B1',{font:{bold:true,italic:true}});
  set(s,'D1',8);
  set(s,'D2','old');
  set(s,'E1','x');
  set(s,'E2',9);
  set(s,'C2',4);
  const before=s.ast();
  if (paste==='transpose') {
    const commands=pastePlan(s,pasteSource(s,'A1:B3'),'D1','transpose');
    assert.equal(s.ast(),before);
    s.apply({kind:'document.batch',commands});
  } else s.apply(transfer('copyRange','A1:B3','D1',paste));
  verifyBoth(s,book=>{
    const first=read(book,'D1'), second=read(book,paste==='transpose'?'D2':'E1');
    const text=read(book,paste==='transpose'?'F1':'D3');
    const error=read(book,'E2');
    const bold=cell=>agent(book,'details',{cell}).style?.font?.bold??false;
    assert.equal(first.value,paste==='formats'?8:7);
    assert.equal(second.value,paste==='formats'?'x':paste==='transpose'?12:21);
    assert.equal(second.formula?.text,paste==='formulas'?'D1*3':paste==='transpose'?'C2*3':undefined);
    assert.equal(bold(paste==='transpose'?'D2':'E1'),paste==='formats'||paste==='transpose');
    assert.equal(read(book,paste==='transpose'?'E1':'D2').value,paste==='formats'?'old':null);
    assert.equal(error.value,paste==='formats'?9:'#DIV/0!');
    assert.equal(error.valueKind,paste==='formats'?'number':'error');
    assert.equal(text.value,paste==='formats'?null:'literal');
    assert.equal(read(book,paste==='transpose'?'F2':'E3').value,paste==='formats'?null:false);
    assert.equal(read(book,'B1').formula.text,'A1*3');
  });
  assert.ok(s.undo());
  assert.equal(s.ast(),before);
  assert.ok(s.redo());
  s.close();
});

test('C-046 stale imports and manual or missing results cannot silently become constants',()=>{
  const original=blank(file,{preview:false});
  set(original,'A1',7);
  set(original,'B1',null,'A1*3');
  const source=unzipSync(original.serialize());
  original.close();
  for (const [replacement,reason] of [['<v>999</v>','stale-cache'],['','missing-result'],['<v>21</v>','manual']]) {
    const xml=strFromU8(source[part]).replace('<v>21</v>',replacement);
    const s=open(file,zipSync({...source,[part]:strToU8(xml)}),{preview:false});
    if (reason==='manual') {
      s.apply({kind:'workbook.setCalculation',mode:'manual'});
      set(s,'A1',9);
    }
    const before=s.ast(), bytes=s.serialize();
    const expected={code:'XLSX_VALUE_UNAVAILABLE',cell:'B1',reason};
    const copy=transfer('copyCell','B1','C1','values');
    const block=transfer('copyRange','A1:B1','C1','values');
    for (const op of [copy,block]) assert.throws(()=>s.apply(op),expected);
    const clip=pasteSource(s,'B1');
    assert.equal(clip.cells[0].unavailable,reason);
    assert.throws(()=>pastePlan(s,clip,'C1','values'),expected);
    assert.equal(s.ast(),before);
    assert.deepEqual(s.serialize(),bytes);
    s.apply({kind:'workbook.recalculate'});
    s.apply(copy);
    verifyBoth(s,v=>{
      assert.equal(read(v,'C1').value,reason==='manual'?27:21);
      assert.equal(read(v,'C1').formula,undefined);
      assert.equal(read(v,'B1').formula.text,'A1*3');
    });
    s.close();
  }
});

function fill(s,fields) {
  const before=s.ast();
  const {commands,range}=s.readWorkbookView({view:'selection-fill',sheet:sheetId,...fields});
  assert.equal(s.ast(),before);
  if (commands.length) s.apply({kind:'document.batch',commands});
  return range;
}
const values=(s,...refs)=>refs.map(ref=>read(s,ref).value);

for (const preview of [true,false]) test('C-047 numeric and formula fills, hidden rows and columns, preview='+preview,()=>{
  const seed=blank(file);
  set(seed,'A1',1); set(seed,'A2',3); set(seed,'A3',999);
  set(seed,'B1',null,'$A1+A$1+$A$1');
  set(seed,'B2',1); set(seed,'C2',3); set(seed,'D2',888);
  edit(seed,'setRowProperties',{row:3,hidden:true});
  edit(seed,'setColumnProperties',{min:4,max:4,hidden:true});
  const s=open(file,seed.serialize(),{preview});
  seed.close();
  const down={source:'A1:A2',range:'A1:A6',visibleOnly:true};
  const right={source:'B2:C2',range:'B2:G2',visibleOnly:true};
  for (const mode of ['repeat','series']) {
    const before=s.ast();
    fill(s,{mode,...down});
    fill(s,{mode,...right});
    const expected = mode==='series'?[5,7,9]:[1,3,1];
    verifyBoth(s,v=>{
      assert.deepEqual(values(v,'A3','A4','A5','A6'),[999,...expected]);
      assert.deepEqual(values(v,'D2','E2','F2','G2'),[888,...expected]);
    });
    s.undo();
    s.undo();
    assert.equal(s.ast(),before);
    s.redo();
    s.redo();
    assert.deepEqual(values(s,'A4','A5','A6'),expected);
    if (mode==='repeat') {s.undo();s.undo();}
  }
  fill(s,{mode:'series',source:'B1',range:'B1:F1',visibleOnly:true});
  fill(s,{mode:'repeat',source:'B1',range:'B1:B6',visibleOnly:true});
  verifyBoth(s,v=>{
    assert.deepEqual(values(v,'B4','B5','B6'),[7,9,11]);
    assert.equal(read(v,'B4').formula.text,'$A4+A$1+$A$1');
    assert.equal(read(v,'E1').formula.text,'$A1+D$1+$A$1');
    assert.equal(read(v,'D1').present,false);
    assert.equal(read(v,'B3').present,false);
  });
  set(s,'H1',-100); set(s,'H2',5); set(s,'H3',7);
  fill(s,{source:'H2:H3',range:'H1:H3',mode:'series'});
  assert.equal(read(s,'H1').value,3);
  s.close();
});

test('C-047 dates preserve month ends, day sequence, number formats and hidden cells',()=>{
  const s=blank(file,{preview:false});
  set(s,'A1',45322.5); // 2024-01-31 noon
  style(s,'A1',{numberFormat:'yyyy/mm/dd hh:mm'});
  set(s,'C1',-100);
  edit(s,'setColumnProperties',{min:3,max:3,hidden:true});
  fill(s,{mode:'date',range:'A1:E1',step:1,unit:'month',visibleOnly:true});
  set(s,'A2',58);
  set(s,'A3',59);
  style(s,'A2:A3',{numberFormat:'yyyy/mm/dd'});
  fill(s,{mode:'series',source:'A2:A3',range:'A2:A5'});
  verifyBoth(s,v=>{
    assert.deepEqual(values(v,'A1','B1','C1','D1','E1'),[45322.5,45351.5,-100,45382.5,45412.5]);
    assert.deepEqual(['B1','D1','E1'].map(a=>read(v,a).formattedValue),
      ['2024/02/29 12:00','2024/03/31 12:00','2024/04/30 12:00']);
    assert.deepEqual(values(v,'A2','A3','A4','A5'),[58,59,60,61]);
    assert.equal(read(v,'A4').formattedValue,'1900/02/29');
    assert.equal(read(v,'A5').formattedValue,'1900/03/01');
  });
  s.close();
});

test('C-047 shared text series use text, adjacent data bounds stop before existing contents or worksheet edge',()=>{
  const seed=blank(file,{preview:false});
  shared(seed,'A1','P001');
  shared(seed,'A2','P003');
  set(seed,'B3',0);set(seed,'B4',false);set(seed,'B5',7);set(seed,'A5','limit');
  const s=open(file,seed.serialize(),{preview:false});
  seed.close();
  assert.equal(fill(s,{mode:'series',source:'A1:A2',doubleClick:true}),'A1:A4');
  assert.deepEqual(values(s,'A3','A4','A5'),['P005','P007','limit']);
  set(s,'XFC1048575',1);
  set(s,'XFD1048576',42);
  assert.equal(fill(s,{mode:'series',source:'XFC1048575',doubleClick:true}),'XFC1048575:XFC1048576');
  verifyBoth(s,v=>assert.deepEqual(values(v,'XFC1048576','XFD1048576'),[2,42]));
  const before=s.ast();
  assert.throws(()=>fill(s,{source:'A1:A2',mode:'series',range:'A1:A1001'}));
  assert.throws(()=>fill(s,{source:'A1',mode:'series',range:'A1:XFE1'}));
  assert.equal(s.ast(),before);
  s.close();
});

const details = (s,cell) => agent(s,'details',{cell});
for (const preview of [true,false]) test('C-048 live axis inheritance and local overrides, preview='+preview,()=>{
  const s=blank(file,{preview});
  for (const cell of ['A1','B1','A2','B2']) set(s,cell,7);
  style(s,'D1',{numberFormat:'0.000',font:{bold:true},border:{bottom:{style:'thick'}},
    alignment:{horizontal:'right',readingOrder:2},protection:{locked:false,hidden:true}});
  style(s,'D2',{numberFormat:'0.0000',font:{italic:true}});
  const colStyle=read(s,'D1').styleIndex,rowStyle=read(s,'D2').styleIndex;
  edit(s,'setColumnProperties',{min:1,max:1,styleIndex:colStyle});
  edit(s,'setRowProperties',{row:2,styleIndex:rowStyle});
  set(s,'A3',7);
  set(s,'C2',7);
  verifyBoth(s,v=>{
    assert.equal(details(v,'B1').styleSource,'default');
    assert.equal(details(v,'B1').style.namedStyle.name,'Normal');
    for(const cell of ['A1','A3','A99']){
      const d=details(v,cell);
      assert.equal(d.styleSource,'column');
      assert.equal(d.effectiveStyleIndex,colStyle);
      assert.equal(d.style.font.bold,true);
      assert.equal(d.style.border.bottom.style,'thick');
      assert.equal(d.style.alignment.readingOrder,2);
      assert.equal(d.style.protection.locked,false);
      assert.equal(d.style.protection.hidden,true);
      if(cell!=='A99') assert.equal(read(v,cell).formattedValue,'7.000');
    }
    for(const cell of ['A2','B2','C2']){
      assert.equal(details(v,cell).styleSource,'row');
      assert.equal(details(v,cell).style.font.italic,true);
      assert.equal(read(v,cell).formattedValue,'7.0000');
    }
  });
  if(preview){
    const view=s.readWorkbookView({view:'grid',sheet:sheetId,rowStart:1,columnStart:1,rowCount:4,columnCount:4});
    const gridCell=ref=>view.rows.flatMap(r=>r.cells).find(c=>c.ref===ref);
    assert.deepEqual(['A1','A2','A3','C2'].map(c=>gridCell(c).value),['7.000','7.0000','7.000','7.0000']);
    assert.equal(gridCell('A3').style.fontWeight,700);
    assert.equal(gridCell('A2').style.fontStyle,'italic');
  }
  style(s,'A1',{alignment:{horizontal:'center'}});
  verifyBoth(s,v=>{
    assert.equal(details(v,'A1').styleSource,'cell');
    assert.equal(details(v,'A1').style.alignment.horizontal,'center');
    assert.equal(details(v,'A1').style.font.bold,true);
    assert.equal(details(v,'A3').style.alignment.horizontal,'right');
    assert.equal(details(v,'D1').style.alignment.horizontal,'right');
  });
  style(s,'A1',{numberFormat:'0.00'});
  verifyBoth(s,v=>{
    assert.equal(details(v,'A1').style.numberFormat.code,'0.00');
    assert.equal(details(v,'A1').numberFormat,'0.00');
    assert.equal(read(v,'A1').formattedValue,'7.00');
    assert.equal(details(v,'A3').style.numberFormat.code,'0.000');
  });
  const before=s.ast();
  assert.throws(()=>edit(s,'setRowProperties',{row:3,styleIndex:5555}),RangeError);
  assert.throws(()=>edit(s,'setColumnProperties',{min:1,max:2,styleIndex:5555}),RangeError);
  assert.equal(s.ast(),before);
  edit(s,'setProtection',{protection:{sheet:true}});
  assert.throws(()=>set(s,'B1',8),{code:'XLSX_PROTECTED'});
  assert.equal(details(s,'A99').protectedCell,false);
  set(s,'A3',8);
  set(s,'A99',9);
  verifyBoth(s,v=>{
    assert.equal(read(v,'A3').formattedValue,'8.000');
    assert.equal(read(v,'A99').formattedValue,'9.000');
    assert.equal(details(v,'B1').protectedCell,true);
  });
  s.close();
});

test('C-048 gradient bounds, theme binding, shared styles and conditional effects',()=>{
  const s=blank(file,{preview:false});
  for(const cell of ['A1','B1']) set(s,cell,7);
  const gradient={kind:'gradient',type:'path',top:.1,left:.2,right:.3,bottom:.4,
    stops:[{position:0,color:{kind:'rgb',rgb:'FF112233'}},{position:1,color:{kind:'theme',index:4}}]};
  style(s,'A1:B1',{font:{color:{kind:'theme',index:4}},fill:gradient});
  s.apply({kind:'workbook.setThemeColors',colors:{accent1:'0066CC'}});
  const original=s.ast();
  for(const edge of ['top','bottom','left','right']) for(const bad of [-.01,1.01])
    assert.throws(()=>style(s,'A1',{fill:{...gradient,[edge]:bad}}),RangeError);
  assert.equal(s.ast(),original);
  style(s,'A1',{font:{bold:true}});
  edit(s,'setConditionalFormattingRule',{ranges:['A1'],type:'expression',priority:1,
    formulas:['A1>5'],format:{fill:'#fff29a'}});
  verifyBoth(s,v=>{
    assert.equal(details(v,'A1').style.fill.background.rgb,'FFFFF29A');
    assert.equal(details(v,'A1').style.font.bold,true);
    assert.equal(details(v,'B1').style.font.bold,false);
    assert.equal(details(v,'B1').style.font.color.rgb,'FF0066CC');
  });
  set(s,'A1',0);
  verifyBoth(s,v=>{
    for(const cell of ['A1','B1']){
      const {fill}=details(v,cell).style;
      assert.equal(fill.kind,'gradient');
      assert.equal(fill.type,'path');
      assert.deepEqual([fill.top,fill.left,fill.right,fill.bottom],[.1,.2,.3,.4]);
      assert.equal(fill.stops[0].color.rgb,'FF112233');
      assert.equal(fill.stops[1].color.rgb,'FF0066CC');
    }
  });
  s.close();
});

test('sheet copies update shared-string references without duplicating items',()=>{
  const check=(book, count)=>{
    assert.equal(read(book,'A4').sharedString.referenceCount,count);
    assert.ok(!book.ast().parseDiagnostics.some(d=>d.code==='XLSX_SHARED_STRING_COUNT'));
    for (const mode of ['incremental','full']) {
      const {bytes}=book.compile({mode});
      const xml=strFromU8(unzipSync(bytes)['xl/sharedStrings.xml']);
      assert.match(xml,new RegExp('\\bcount="'+count+'"'));
      assert.match(xml,/\buniqueCount="1"/);
      const cold=open(file,bytes);
      try {
        assert.equal(read(cold,'A4').sharedString.referenceCount,count);
        assert.ok(!cold.ast().parseDiagnostics.some(d=>d.code==='XLSX_SHARED_STRING_COUNT'));
        assert.equal(cold.ast().workbook.sheets.length,count/2);
      } finally {cold.close()}
    }
  };
  const s=open(file,source());
  try {
    check(s,2);
    s.apply({kind:'workbook.copySheet',sheetId,name:'Copy'});
    const copy=s.ast().workbook.sheets[1].id;
    assert.equal(agent(s,'cell',{sheetId:copy,cell:'A3'}).cell.value,'retained');
    check(s,4);
    assert.ok(s.undo());check(s,2);
    assert.ok(s.redo());check(s,4);
    s.apply({kind:'workbook.deleteSheet',sheetId:copy});
    check(s,2);
  } finally {s.close()}
});
