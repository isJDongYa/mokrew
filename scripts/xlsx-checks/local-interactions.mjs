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
import assert from 'node:assert/strict';
import { mkdirSync,readFileSync,writeFileSync } from 'node:fs';
import { join,resolve } from 'node:path';
import { test } from 'node:test';
import { unzipSync,strFromU8,strToU8,zipSync } from 'fflate';
import { xlsxPart, createXlsxDocumentSession } from '../xlsx-session.mjs';

const checkFiles = documentCheck('xlsx', 'local-interactions');
const artifact=(name,doc)=>{

  const folder=resolve(checkFiles.output);
  mkdirSync(folder,{recursive:true});
  writeFileSync(join(folder,name),doc.serialize());
};
const name='xlsx-117-shared-harbor-pivot.xlsx';
const source=readFileSync(join(checkFiles.fixtures,name));
const fresh=()=>createXlsxDocumentSession(name,source);
const sheet='workbook:sheet:1';
const sheetId=sheet;
const cells=(session,id=sheet)=>Object.fromEntries(session.readWorkbookView({view:'grid',sheet:id,
  rowStart:1,rowCount:18,columnStart:1,columnCount:6}).rows.flatMap(row=>row.cells.map(cell=>[cell.ref,cell.value])));
test('XLSX-L-154/156 comparison has no side effects, append aligns a single header and survives save',async()=>{
  const doc=fresh();
  try{
    const before=cells(doc);
    const a={sheet,range:'A1:E7'};
    const b={sheet:'workbook:sheet:4',range:'A1:E7'};
    doc.apply({kind:'workbook.addSheet',name:'Records'});
    doc.apply({kind:'sheet.copyRange',sourceSheetId:sheet,destinationSheetId:b.sheet,range:a.range,destinationCell:'A1',paste:'values'});
    doc.apply({kind:'sheet.setCell',sheet:b.sheet,cell:'D2',value:500});
    const original=doc.ast();
    const diff=doc.readWorkbookView({view:'selection-compare',sheet,sources:[a,b]});
    assert.deepEqual(diff.differences.map(item=>[item.a,item.b,item.kind]),[['D2','D2','different']]);
    const append=(right)=>doc.readWorkbookView({view:'selection-append',name:'Combined',sheet,sources:[a,right]});
    assert.throws(()=>append({...b,range:'A1:D7'}),/不匹配/u);
    const plan=append(b);
    assert.equal(doc.ast(),original);
    assert.equal(plan.rows,12);
    doc.apply({kind:'document.batch',commands:plan.commands});
    const result=cells(doc,plan.target);
    assert.deepEqual([result.A1,result.D2,result.D8,result.D13],['Port','10','500',before.D7]);
    assert.deepEqual(cells(doc),before);
    assert.equal(cells(doc,b.sheet).D2,'500');
    assert.ok(doc.undo());
    assert.equal(doc.ast().workbook.sheets.length,4);
    assert.ok(doc.redo());
    const reopened=createXlsxDocumentSession(name,doc.serialize());
    try {
      assert.deepEqual(cells(reopened,plan.target),result);
      assert.deepEqual(cells(reopened),before);
      assert.equal((await reopened.validateSchema({})).invalidParts,0);
    } finally {reopened.close()}
  } finally {doc.close()}
});
test('XLSX-L-134–139 page setup applies one undoable batch to just the named sheets',async()=>{
  const doc=fresh();
  try {
    const settings={pageSetup:{paperSize:9,orientation:'landscape',pageOrder:'overThenDown',errors:'dash',cellComments:'atEnd',
      scale:null,fitToWidth:1,fitToHeight:0},pageMargins:{top:.75,bottom:.75,left:.65,right:.65,header:.3,footer:.3},
      printOptions:{horizontalCentered:true,verticalCentered:false,headings:true,gridLines:false},
      headerFooter:{oddHeader:'&C&A',oddFooter:'&R&P',evenHeader:'',evenFooter:'',firstHeader:'',firstFooter:'',differentFirst:false,differentOddEven:false}};
    const before=cells(doc);
    const commands=[sheet,'workbook:sheet:2'].flatMap(id=>[
      {kind:'sheet.setProperties',sheetId:id,fitToPage:true},{kind:'sheet.setPrintSettings',sheetId:id,...settings}]);
    commands.push({kind:'workbook.upsertDefinedName',name:'_xlnm.Print_Titles',scopeSheetId:sheet,formula:"'Source data'!$1:$1"});
    doc.apply({kind:'document.batch',commands});
    assert.ok(doc.undo());
    assert.ok(doc.redo());
    const reopened=createXlsxDocumentSession(name,doc.serialize());
    try {
      const tabs=reopened.readWorkbookView({view:'workbench'}).workbook.sheets;
      for(const page of tabs.slice(0,2)) {
        assert.equal(page.printSettings.pageSetup.orientation,'landscape');
        assert.equal(page.printSettings.pageSetup.errors,'dash');
        assert.equal(page.printSettings.headerFooter.oddFooter.raw,'&R&P');
        assert.equal(page.printSettings.options.horizontalCentered,true);
        assert.equal(page.fitToPage,true);
      }
      assert.notEqual(tabs[2].printSettings?.options?.horizontalCentered,true);
      assert.equal(tabs[0].printTitles,"'Source data'!$1:$1");
      assert.deepEqual(cells(reopened),before);
      assert.equal((await reopened.validateSchema({})).invalidParts,0);
    }finally{reopened.close()}
  }finally{doc.close()}
});
test('XLSX-L-138 printing notes and errors changes only the requested print projection',()=>{
  const doc=fresh();
  try{
    doc.apply({kind:'sheet.setComment',sheetId,cell:'A1',author:'Editor',text:{kind:'plain',text:'Visible note'},visible:true});
    doc.apply({kind:'sheet.setComment',sheetId,cell:'C1',author:'Other',text:{kind:'plain',text:'Hidden note'},visible:false});
    doc.apply({kind:'sheet.setCell',sheet,cell:'B8',value:null,formula:{kind:'normal',text:'1/0'}});
    const paper=(page=1,range='A1:E8',image=false)=>doc.readWorkbookView({view:'print',sheet,page,range,image});
    const error=p=>p.cells.flatMap(r=>r.cells).find(c=>c.ref==='B8').value;
    const setup=(errors,cellComments)=>doc.apply({kind:'sheet.setPrintSettings',sheetId,pageSetup:{errors,cellComments}});
    const start=cells(doc);
    assert.equal(error(paper()),'#DIV/0!');
    setup('dash','atEnd');
    assert.equal(error(paper()),'--');
    assert.equal(paper().count,2);
    assert.match(paper(2).endNotes,/Visible note/u);
    assert.match(paper(2).endNotes,/Hidden note/u);
    assert.doesNotMatch(paper(2,'A1:B8').endNotes,/Hidden note/u);
    assert.equal(error(paper(1,'A1:E8',true)),'#DIV/0!');
    setup('blank','asDisplayed');
    assert.equal(paper().count,1);
    assert.equal(error(paper()),'');
    assert.deepEqual(paper().displayNotes.map(n=>n.ref),['A1']);
    setup('NA','none');
    assert.equal(error(paper()),'#N/A');
    assert.equal(paper().displayNotes,undefined);
    assert.equal(paper().count,1);
    assert.deepEqual(cells(doc),start);
    assert.ok(doc.undo());
    assert.equal(error(paper()),'');
  }finally{doc.close()}
});
test('XLSX-L-143 resetting note geometry keeps the note author, content and visibility',async()=>{
  const doc=fresh();
  try {
    const cell='A1';
    const author='Editor';
    doc.apply({kind:'sheet.setComment',sheetId,cell,author,text:{kind:'plain',text:'Local note'},visible:true});
    const notes=()=>doc.readWorkbookView({view:'workbench'}).workbook.sheets[0].review.classicComments;
    const initial=notes()[0];
    assert.equal(initial.author,author);
    doc.apply({kind:'sheet.setCommentLayout',sheetId,cell,anchor:{from:{column:4,row:5,columnOffset:1,rowOffset:2},to:{column:6,row:8,columnOffset:4,rowOffset:6}}});
    assert.notDeepEqual(notes()[0].anchor,initial.anchor);
    doc.apply({kind:'sheet.setCommentLayout',sheetId,cell,reset:true});
    assert.deepEqual(notes()[0],initial);
    assert.equal((await doc.validateSchema({})).invalidParts,0);
  } finally {doc.close()}
});

const fixtureDoc=prefix=>{
  const file=prefix==='46'?'xlsx-46-retention-grid-workbench.xlsx':'xlsx-04-tables-validation-review.xlsx';
  return createXlsxDocumentSession(file,readFileSync(join(checkFiles.fixtures,file)));
};
const view=doc=>doc.readWorkbookView({view:'workbench'}).workbook.sheets[0];
test('XLSX-L-149 shape text is separate from cell contents and retains paragraph styles',async()=>{
  const doc=fresh();
  try{
    const before=cells(doc);
    const create=(kind,name,row,text)=>doc.apply({kind:'sheet.'+kind,sheetId,name,...(text===undefined?{}:{text}),
      anchor:{kind:'oneCell',from:{row,column:4},width:160,height:96}});
    create('addShape','New shape',3,undefined);
    create('addTextBox','New text',6,'first\nsecond');
    const drawings=d=>d.readWorkbookView({view:'workbench'}).workbook.sheets[0].drawings;
    const target=(d,n)=>drawings(d).find(item=>item.name===n);
    const type=(name,text)=>doc.apply({kind:'sheet.setShapeText',sheetId,drawingId:target(doc,name).id,text});
    type('New shape','Rate');
    type('New text','first\nsecond value\n第三行');
    const verify=d=>{
      assert.equal(target(d,'New shape').tree.text,'Rate');
      const lines=target(d,'New text').tree.paragraphs;
      assert.deepEqual(lines.map(p=>p.text),['first','second value','第三行']);
      assert.ok(lines.every(p=>p.runs[0].fontFamily==='Arial'));
      assert.deepEqual(cells(d),before);
    };
    verify(doc);
    assert.ok(doc.undo());
    assert.equal(target(doc,'New text').tree.paragraphs.length,2);
    assert.ok(doc.redo());
    const saved=createXlsxDocumentSession('shapes.xlsx',doc.serialize());
    try{
      verify(saved);
      assert.equal((await saved.validateSchema({})).invalidParts,0);
    }finally{saved.close()}
  }finally{doc.close()}
});

test('XLSX-U-A19 calculated members preserve solve order and reject invalid writes atomically',async()=>{
  const doc=fixtureDoc('04');
  try{
    const sheetId=view(doc).id;
    doc.apply({kind:'sheet.setRange',sheet:sheetId,startCell:'H21',values:[['Port','Count'],['East',5],['West',9]]});
    doc.apply({kind:'sheet.createPivotTable',sheetId,sourceSheetId:sheetId,range:'H21:I23',destination:'K21',
      rowField:0,columnField:null,valueField:1,subtotal:'sum',name:'Ports'});
    const pivot=()=>view(doc).pivotReports.find(p=>p.name==='Ports');
    const run=change=>doc.apply({kind:'sheet.setPivotCalculation',sheetId,pivotId:pivot().id,...change});
    const reject=(edit,pattern)=>{
      const before=doc.ast();assert.throws(()=>run(edit),pattern);assert.equal(doc.ast(),before);
    };
    const field={mode:'field',name:'Twice',formula:'=Count*2'};
    reject({...field,formula:'=Count/0'},/除数/u);
    reject({...field,formula:'=Unknown+1'},/未知/u);
    run(field);
    const plus={mode:'item',name:'Together',formula:'East+West'};
    doc.apply({kind:'sheet.setRange',sheet:sheetId,startCell:'K25',values:[['Taken']]});
    reject(plus,/覆盖/u);
    assert(doc.undo());
    run(plus);
    run({mode:'item',name:'Share',formula:"ROUND('Together'/2,2)"});
    reject({mode:'order',order:[0,0]},/次序/u);
    reject({mode:'order',order:[1,0]},/前向引用/u);
    assert.equal(pivot().reference,'K21:L26');
    const get=d=>d.readWorkbookView({view:'grid',sheet:sheetId,rowStart:21,rowCount:6,columnStart:11,columnCount:2})
      .rows.map(r=>r.cells.at(-1).value);
    assert.deepEqual(get(doc).slice(1),['10','18','28','14','70']);
    run({...field,formula:'Count*3'});
    assert.deepEqual(get(doc).slice(1),['15','27','42','21','105']);
    const reopened=createXlsxDocumentSession('Members.xlsx',doc.serialize());
    try{
      assert.deepEqual(get(reopened),get(doc));
      assert.deepEqual(view(reopened).pivotReports[0].calculations.items.map(i=>i.name),['Together','Share']);
      assert.equal((await reopened.validateSchema({})).invalidParts,0);
    }finally{reopened.close()}
  }finally{doc.close()}
});

test('XLSX-L-073–078 filters project direct colors, column types and cross-filter counts',()=>{
  const doc=fixtureDoc('04');
  const sheetId=view(doc).id,table=view(doc).tables[0],tableId=table.id;
  const choices=columnId=>doc.readWorkbookView({view:'filter-values',sheet:sheetId,columnId,tableId});
  try{
    if(!table.filter)doc.apply({kind:'sheet.updateTable',sheetId,tableId,autoFilter:true});
    doc.apply({kind:'sheet.setRangeStyle',sheetId,range:'C5',style:{fill:{pattern:'solid',foreground:{kind:'rgb',rgb:'FFFEDCBA'}}}});
    assert.ok(choices(2).colors.fill.includes('#FEDCBA'));
    assert.equal(choices(2).columnType,'number');
    assert.equal(choices(3).columnType,'text');
    assert.deepEqual(choices(3).choices.map(c=>c.count),[12,6]);
    const apply=criteria=>doc.apply({kind:'sheet.setAutoFilterColumn',sheetId,tableId,columnId:3,reference:'A3:F21',criteria});
    apply({kind:'custom',and:true,conditions:[{operator:'equal',value:'Pen*'}]});
    assert.equal(choices(2).choices.length,12);
    assert.ok(choices(2).choices.every(c=>c.count===1));
    apply(null);
    assert.equal(choices(2).choices.length,18);
  }finally{doc.close()}
});
test('XLSX-L-108/109/147 quick chart keeps multiple series, title, point outline and shadow after reopening',async()=>{
  const doc=fixtureDoc('46');
  const host=view(doc).id;
  const chart=d=>view(d).drawings.find(item=>item.name==='Shifts');
  try {
    const ref=column=>"'Dispatch shifts'!"+column+"2:"+column+"4";
    const add={kind:'sheet.addChart',sheetId:host,name:'Shifts',title:'Flow by shift',chartType:'bar',
      categoriesFormula:ref('A'),valuesFormula:ref('B'),seriesName:'Water intake',legend:true,
      extraSeries:[{name:'Return flow',valuesFormula:ref('C')}],
      anchor:{kind:'oneCell',from:{row:7,column:7,rowOffset:0,columnOffset:0},width:360,height:220}};
    doc.apply(add);
    const target={sheetId:host,drawingId:chart(doc).id};
    const style={kind:'sheet.setChartAppearance',...target,seriesIndex:1,pointIndex:2};
    doc.apply({kind:'document.batch',commands:[
      {kind:'sheet.setChartTitle',...target,title:'Dispatch'},
      {kind:'sheet.setChartLegend',...target,position:'r'},
      {...style,color:'#010203',line:true},{...style,shadow:true}]});
    const verify=d=>{
      const current=chart(d).chart;
      assert.equal(current.title,'Dispatch');
      assert.equal(current.legend.position,'right');
      const data=current.plots[0].series;
      assert.deepEqual(data.map(s=>[s.name,s.values]),[['Water intake',[10,30]],['Return flow',[20,50]]]);
      assert.equal(data[1].pointColors[2].lineColor,'#010203');
      assert.equal(data[1].pointColors[2].shadow,true);
      assert.equal(data[1].pointColors[0],undefined);
    };
    verify(doc);
    assert.ok(doc.undo());
    assert.equal(chart(doc).chart.title,'Flow by shift');
    assert.ok(doc.redo());
    const saved=createXlsxDocumentSession('styles.xlsx',doc.serialize());
    try{
      verify(saved);
      assert.equal((await saved.validateSchema({})).invalidParts,0);
    }finally{saved.close()}
    doc.apply({kind:'sheet.setChartTitle',...target,title:''});
    assert.ok(!chart(doc).chart.title);
    const {categoriesFormula, ...automatic} = add;
    doc.apply({...automatic,name:'Automatic',extraSeries:[]});
    const data=view(doc).drawings.find(item=>item.name==='Automatic').chart.plots[0].series;
    assert.deepEqual(data[0].categories,[1,3]);
  } finally{doc.close()}
});
test('XLSX-L-101–110 chart visibility, source row, point style, orientation and save',async()=>{
  // An external editor can replace the category range with a union of visible worksheet
  // cells. Never override intentional disjoint selections or stale caches.
  const {resolveChartExclusions}=await xlsxPart('spreadsheet/chartFilter.js');
  const sample={A:['Morning','Correction','Evening'],B:[10,40,30]};
  const hints=[{full:'A',excluded:[1],points:['Morning']},{full:'B',excluded:[1],points:['10']}];
  const recover=(source=sample,indices=[0,2])=>resolveChartExclusions([1],hints,key=>source[key],indices);
  assert.deepEqual(recover(),[2]);
  assert.deepEqual(recover({...sample,B:[11,40,30]}),[1]);
  assert.deepEqual(recover({A:['Morning','Correction','Morning'],B:[10,40,10]}),[1]);
  assert.deepEqual(recover(sample,[0,1,2]),[1]);
  assert.deepEqual(recover(sample,[0,1]),[1]);
  const doc=fixtureDoc('46');
  try{
    const drawing=d=>view(d).drawings.find(item=>item.chart);
    const series=d=>drawing(d).chart.plots[0].series;
    const act=(kind,args)=>doc.apply({kind:'sheet.'+kind,sheetId,drawingId:drawing(doc).id,...args});
    const original=series(doc);
    assert.deepEqual(original.map(s=>s.values),[[10,30],[20,50]]);
    assert.deepEqual(original[1].sourceIndices,[0,2]);
    const seriesIndex=original[1].index;
    act('setChartAppearance',{seriesIndex,pointIndex:2,color:'#AA1213'});
    assert.equal(series(doc)[1].pointColors['2'].fillColor,'#AA1213');
    assert.equal(series(doc)[1].pointColors['0'],undefined);
    const chartXml=()=>strFromU8(unzipSync(doc.serialize())['xl/drawings/charts/chart1.xml']);
    assert.match(chartXml(),/<c:dPt><c:idx val="1"/u);
    assert.match(chartXml(),/sourcePoint val="2"/u);
    artifact('L109-Dispatch.xlsx',doc);
    act('setChartDisplay',{visibleOnly:false,blanks:'gap'});
    assert.deepEqual(series(doc)[1].categories,['Morning','Correction','Evening']);
    assert.equal(series(doc)[1].pointColors[2].fillColor,'#AA1213');
    assert.equal(series(doc)[1].pointColors[1],undefined);
    assert.match(chartXml(),/<c:dPt><c:idx val="2"/u);
    assert.ok(doc.undo());
    assert.match(chartXml(),/<c:dPt><c:idx val="1"/u);
    for(const seriesOrder of [[0],[0,0],[1,2],[0,1,2],null]){
      assert.throws(()=>act('setChartSelection',{series:[],categories:[],seriesOrder}),/系列/u);
      assert.deepEqual(series(doc).map(v=>v.index),[0,1]);
    }
    act('setChartSelection',{series:[0],categories:[0],seriesOrder:[1,0]});
    const sorted=series(doc);
    assert.deepEqual(sorted.map(s=>s.index),[1,0]);
    assert.deepEqual(sorted[0].values,[50]);
    assert.equal(sorted[0].pointColors[2].fillColor,'#AA1213');
    assert.equal(sorted[1].hidden,true);
    const afterSort=createXlsxDocumentSession('Sorted.xlsx',doc.serialize());
    try{assert.deepEqual(series(afterSort),sorted);assert.equal((await afterSort.validateSchema({})).invalidParts,0)}
    finally{afterSort.close()}
    assert(doc.undo());
    assert.deepEqual(series(doc).map(s=>s.index),[0,1]);
    act('setChartSelection',{series:[original[0].index],categories:[0]});
    const verify=d=>{
      assert.equal(series(d)[0].hidden,true);
      assert.deepEqual(series(d)[1].categories,['Evening']);
      assert.deepEqual(series(d)[1].values,[50]);
      assert.deepEqual(series(d)[1].sourceIndices,[2]);
      assert.equal(series(d)[1].pointColors[2].fillColor,'#AA1213');
      assert.deepEqual(series(d)[1].rawValues,[20,80,50]);
    };
    verify(doc);
    const plotted=chartXml().split('</c:barChart>')[0];
    assert.match(plotted,/<c15:filteredBarSeries><c15:ser><c:idx val="0"/u);
    assert.match(plotted,/<c15:fullRef><c15:sqref>'Dispatch shifts'!\$C\$2:\$C\$4/u);
    assert.equal((plotted.match(/<c:ser>/gu)??[]).length,1);
    artifact('L104-Selection.xlsx',doc);
    // Simulate the loss of application-specific chart metadata after a native save.
    const parts=unzipSync(doc.serialize());
    const chartPart='xl/drawings/charts/chart1.xml';
    parts[chartPart]=strToU8(chartXml().replace(/<c:ext uri="urn:mokrew:xlsx:chart-selection:1">.*?<\/\w+:hidden><\/c:ext>/su,''));
    assert.doesNotMatch(strFromU8(parts[chartPart]),/<\w+:hidden /u);
    const native=createXlsxDocumentSession('foreign.xlsx',zipSync(parts));
    try{
      assert.deepEqual(series(native)[1].sourceIndices,[2]);
      assert.deepEqual(series(native)[1].values,[50]);
      assert.equal(series(native)[0].hidden,true);
      native.apply({kind:'sheet.setChartTitle',sheetId,drawingId:drawing(native).id,title:'Dispatch'});
      const afterTitle=strFromU8(unzipSync(native.serialize())[chartPart]).split('</c:barChart>')[0];
      assert.match(afterTitle,/<c:v>Evening<\/c:v>/u);
      assert.match(afterTitle,/<c:v>50<\/c:v>/u);
      assert.ok(native.undo());
      native.apply({kind:'sheet.setChartSelection',sheetId,drawingId:drawing(native).id,series:[1],categories:[2]});
      assert.deepEqual(series(native)[0].values,[10]);
      assert.equal(series(native)[1].hidden,true);
      assert.ok(native.undo());
    }finally{native.close()}
    const saved=createXlsxDocumentSession('chart.xlsx',doc.serialize());
    try{
      verify(saved);
      assert.equal((await saved.validateSchema({})).invalidParts,0);
      saved.apply({kind:'sheet.setChartSelection',sheetId,drawingId:drawing(saved).id,series:[],categories:[]});
      assert.deepEqual(series(saved).map(s=>s.values),[[10,30],[20,50]]);
      assert.ok(saved.undo());verify(saved);
    }finally{saved.close()}
    assert.ok(doc.undo());
    assert.ok(doc.undo());
    act('setChartSource',{source:"='Dispatch shifts'!$A$2:$C$4",rows:true});
    assert.deepEqual(series(doc).map(s=>s.name),['Morning','Correction','Evening']);
    assert.deepEqual(series(doc)[0].categories,['Water intake','Return flow']);
    assert.deepEqual(series(doc)[2].values,[30,50]);
    assert.match(series(doc)[0].nameFormula,/\$A\$2$/u);
    act('setChartSource',{source:"='Dispatch shifts'!$A$2:$C$4",rows:false});
    assert.deepEqual(series(doc).map(s=>[s.name,s.categories,s.values]),original.map(s=>[s.name,s.categories,s.values]));
    assert.ok(doc.undo());
    assert.equal((await doc.validateSchema({})).invalidParts,0);
    assert.ok(doc.undo());
    assert.deepEqual(series(doc),original);
  }finally{doc.close()}
});
test('XLSX-L-082/087/089–092 color sort, visible totals, slicer dimensions, reverse filtering and reopen',async()=>{
  const doc=fixtureDoc('04');
  const sheetId=view(doc).id;
  const apply=(kind,settings)=>doc.apply({kind:'sheet.'+kind,sheetId,...settings});
  const read=(d,row)=>d.readWorkbookView({view:'grid',sheet:sheetId,rowStart:row,rowCount:1,columnStart:1,columnCount:6}).rows[0].cells;
  try{
    const t=view(doc).tables[0],tableId=t.id,reference='A3:F21';
    const before=read(doc,5)[0].value;
    apply('setRangeStyle',{range:'C5',style:{fill:{pattern:'solid',foreground:{kind:'rgb',rgb:'FFFEDCBA'}}}});
    apply('sortRange',{range:reference,hasHeader:true,keys:[{column:3,order:'ascending',sortBy:'cellColor',color:'#FEDCBA'}]});
    assert.equal(read(doc,4)[0].value,before);
    assert.equal(read(doc,21).length,6);
    assert.ok(doc.undo());
    assert.ok(doc.undo());
    if(!t.filter)apply('updateTable',{tableId,autoFilter:true});
    apply('manageStructuredTable',{tableId,action:'totals',show:true,label:'汇总'});
    const totals=d=>read(d,22).map(cell=>cell.value);
    assert.equal(totals(doc)[0],'汇总');
    assert.equal(totals(doc).at(-1),'18');
    apply('insertTableSlicer',{tableId,field:3,caption:'Status',cell:'H3'});
    const slicer=d=>view(d).drawings.find(item=>item.slicer);
    const {id:drawingId,anchor,slicer:source}=slicer(doc);
    assert.equal(source.rowHeight,226800);
    assert.equal((anchor.width*2.54/96).toFixed(2),'5.07');
    const select=value=>apply('setAutoFilterColumn',{tableId,reference,columnId:3,criteria:value?{kind:'values',values:[value],blank:false}:null});
    select('Pending');
    assert.equal(totals(doc).at(-1),'12');
    select('Reviewed');
    assert.equal(totals(doc).at(-1),'6');
    assert.deepEqual(slicer(doc).slicer.items.filter(i=>i.selected).map(i=>i.label),['Reviewed']);
    doc.apply({kind:'document.batch',commands:[
      {kind:'sheet.editSlicer',sheetId,name:source.name,cachePart:source.cachePart,caption:'Progress',style:'SlicerStyleDark2',
        missingMode:'hide',showCaption:false,columns:2,descending:true,height:0.7,buttonWidth:2.1},
      {kind:'sheet.setDrawingAnchor',sheetId,drawingId,anchor:{...anchor,width:218,height:214}},
    ]});
    const check=d=>{
      const {anchor,slicer:s}=slicer(d);
      assert.equal(s.caption,'Progress');
      assert.deepEqual([s.columnCount,s.showCaption,s.hideEmpty,s.descending,s.buttonWidth],[2,false,true,true,756000]);
      assert.equal(Math.round(anchor.width),218);
      assert.equal(totals(d).at(-1),'6');
    };
    check(doc);
    const parts=unzipSync(doc.serialize());
    assert.match(strFromU8(parts['xl/workbook.xml']),/<x15:slicerCaches[^>]*><x14:slicerCache /u);
    assert.match(strFromU8(parts['xl/worksheets/sheet1.xml']),/A8765BA9-456A-4dab-/u);
    const cacheXML=strFromU8(parts[source.cachePart]);
    assert.match(cacheXML,/<x:ext [^>]*><x15:tableSlicerCache /u);
    assert.match(cacheXML,/<x15:slicerCacheHideItemsWithNoData /u);
    artifact('L091-Review.xlsx',doc);
    assert.match(strFromU8(parts['xl/workbook.xml']),/comment="MokrewSlicerWidth=756000"/u);
    const viewName=Object.keys(parts).find(n=>/^xl\/slicers\/.+\.xml$/u.test(n));
    parts[viewName]=strToU8(strFromU8(parts[viewName]).replace(/ \w+:buttonWidth="756000"/u,''));
    assert.doesNotMatch(strFromU8(parts[viewName]),/buttonWidth/u);
    const foreign=createXlsxDocumentSession('Returned.xlsx',zipSync(parts));
    try{check(foreign)}finally{foreign.close()}
    parts['xl/workbook.xml']=strToU8(strFromU8(parts['xl/workbook.xml']).replace('MokrewSlicerWidth=756000','Local note'));
    const annotated=createXlsxDocumentSession('Note.xlsx',zipSync(parts));
    try{
      assert.equal(slicer(annotated).slicer.buttonWidth,undefined);
      annotated.apply({kind:'sheet.editSlicer',sheetId,name:source.name,cachePart:source.cachePart,caption:'Label',
        missingMode:'hide',columns:2,height:0.7,buttonWidth:2.9});
      assert.match(strFromU8(unzipSync(annotated.serialize())['xl/workbook.xml']),/comment="Local note"/u);
    }finally{annotated.close()}
    const saved=createXlsxDocumentSession('slicer.xlsx',doc.serialize());
    try{
      check(saved);
      assert.equal((await saved.validateSchema({})).invalidParts,0);
    }finally{saved.close()}
    select(null);
    assert.equal(totals(doc).at(-1),'18');
    apply('manageStructuredTable',{tableId,action:'totals',show:false});
    assert.equal(read(doc,21).length,6);
  }finally{doc.close()}
});

test('XLSX-L-029/030 next and previous cross a truncated list, skip hidden sheets, and wrap',async()=>{
  const {searchXlsxWorkbook:search}=await xlsxPart('ast/searchView.js');
  const rows=Array.from({length:300},(_,n)=>({index:n+1,cells:['A','B'].map((col,i)=>({
    row:n+1,column:i+1,ref:col+(n+1),value:'Match',
  }))}));
  const views=new Map([['a',{outline:{id:'a',name:'First'},rows}],['b',{outline:{id:'b',name:'Hidden',state:'hidden'},rows}]]);
  const run=(ref,direction=1,order='rows')=>search(views,new Map(),[],{query:'Match',order,seek:ref?{sheet:'a',ref,direction}:undefined});
  assert.equal(run().matches.length,250);
  assert.ok(run().truncated);
  assert.equal(run('A1').matches[0].ref,'B1');
  assert.equal(run('A1',1,'columns').matches[0].ref,'A2');
  assert.equal(run('B299').matches[0].ref,'A300');
  assert.equal(run('B300').matches[0].ref,'A1');
  assert.equal(run('A1',-1).matches[0].ref,'B300');
  assert.equal(run('A1',-1).wrapped,true);
});

test('XLSX-L-067–069 split a validation at its anchor, rebase the remaining list and preserve the source',async()=>{
  const doc=fixtureDoc('04');
  try{
    const before=cells(doc);
    const list=(session,cell,fields={})=>session.readWorkbookView({view:'validationOptions',sheet:sheetId,cell,...fields});
    const options=(session,cell)=>list(session,cell).options;
    const check=(session)=>{
      assert.deepEqual(options(session,'D4'),['Pending','Corrected']);
      assert.deepEqual(options(session,'D5'),['Outer Bay','Tide Beacon']);
      assert.deepEqual(options(session,'D6'),['Tide Beacon','North Pier']);
      assert.deepEqual(cells(session),before);
    };
    assert.equal(list(doc,'D4',{sourcePreview:'NotARealName'}).issue,'#NAME?');
    assert.deepEqual(list(doc,'D4',{sourcePreview:'$B$4:$B$5'}).options,['North Pier','Outer Bay']);
    const original=view(doc).dataValidations[0];
    const edit={kind:'sheet.setDataValidation',sheetId,source:'base',type:'list',ranges:original.ranges,
      validationId:original.id,formula1:'B4:B5',allowBlank:false,showDropDown:false,showInputMessage:false,showErrorMessage:false};
    doc.apply(edit);
    const plan=list(doc,'D4',{splitValidationId:original.id});
    assert.deepEqual(plan.remaining.ranges,['D5:D21']);
    assert.equal(plan.remaining.formula1,'B5:B6');
    const {validationId, ...freshRule} = edit;
    doc.apply({kind:'document.batch',commands:[plan.remaining,{...freshRule,ranges:['D4'],formula1:'"Pending,Corrected"'}]});
    check(doc);
    assert.ok(doc.undo());
    assert.deepEqual(view(doc).dataValidations[0].ranges,['D4:D21']);
    assert.deepEqual(options(doc,'D4'),['North Pier','Outer Bay']);
    assert.ok(doc.redo());
    const saved=createXlsxDocumentSession('rules.xlsx',doc.serialize());
    try {
      check(saved);
      assert.equal((await saved.validateSchema({})).invalidParts,0);
    }finally{saved.close()}
  }finally{doc.close()}
});

test('XLSX-L-034/036 Go To Special intersects data types and recomputes row/column differences from the active cell',()=>{
  const doc=fixtureDoc('04');
  try {
    const values={K1:1,L1:1,M1:2,K2:1,L2:2,M2:1,K3:1,L3:2,M3:2};
    doc.apply({kind:'document.batch',commands:[
      ...Object.entries(values).map(([cell,value])=>({kind:'sheet.setCell',sheet,cell,value})),
      {kind:'sheet.setCell',sheet,cell:'N1',value:null,formula:{kind:'normal',text:'1/0'}},
      {kind:'sheet.setCell',sheet,cell:'N2',value:'plain'},
    ]});
    const before=doc.ast();
    const locate=(mode,basis,valueType)=>doc.readWorkbookView({view:'selection-locate',sheet,
      ranges:[valueType?'K1:N3':'K1:M3'],mode,basis,valueType}).ranges;
    assert.deepEqual(locate('formulas','K1','error'),['N1']);
    assert.deepEqual(locate('formulas','K1','number'),[]);
    assert.deepEqual(locate('constants','K1','number'),['K1:M3']);
    assert.deepEqual(locate('constants','K1','text'),['N2']);
    assert.deepEqual(locate('different-row','K1'),['M1','L2','L3:M3']);
    assert.deepEqual(locate('different-row','L2'),['M1:M2','K2:K3']);
    assert.deepEqual(locate('different-column','K1'),['L2:M2','L3']);
    assert.deepEqual(locate('different-column','L2'),['L1:M1','M3']);
    assert.equal(doc.ast(),before);
  } finally {doc.close()}
});

test('XLSX-L-071 a list with notifications off accepts an out-of-list entry, Stop rejects it at D5 without changing Pending',()=>{
  const doc=fixtureDoc('04');
  try {
    const command={kind:'sheet.setCell',sheet,cell:'D5',value:'Rejected'};
    const check=()=>doc.readWorkbookView({view:'validateInput',command}).issues;
    assert.deepEqual(check(),[]);
    const rule=view(doc).dataValidations[0];
    doc.apply({kind:'sheet.setDataValidation',sheetId,source:'base',type:'list',validationId:rule.id,
      ranges:rule.ranges,formula1:rule.formula1,allowBlank:false,showDropDown:false,showErrorMessage:true,errorStyle:'stop'});
    assert.deepEqual(check().map(x=>[x.cell,x.severity,x.reason]),[['D5','stop','not-in-list']]);
    assert.equal(cells(doc).D5,'Pending');
    assert.ok(doc.undo());
    assert.deepEqual(check(),[]);
  } finally {doc.close()}
});

test('U-H23 explicit deletion preserves validation and never suppresses a subsequent invalid entry',()=>{
  const doc=fixtureDoc('04');
  try {
    const rule=view(doc).dataValidations[0];
    doc.apply({kind:'sheet.setDataValidation',sheetId,source:'base',type:'list',validationId:rule.id,
      ranges:rule.ranges,formula1:rule.formula1,allowBlank:false,showDropDown:false,showErrorMessage:true,errorStyle:'stop'});
    const clear={kind:'sheet.setRange',sheet,startCell:'D4',values:[[null]]};
    const invalid={...clear,values:[['Rejected']]};
    const before=view(doc).dataValidations;
    const read=d=>d.ast().worksheets.get(sheet).cells.find(c=>c.reference==='D4');
    const original=read(doc);
    doc.apply(clear);
    const saved=createXlsxDocumentSession('cleared.xlsx',doc.serialize());
    try {
      assert.deepEqual(view(saved).dataValidations,before);
      assert.equal(read(saved)?.styleIndex,original.styleIndex);
      assert(!cells(saved).D4);
      assert.throws(()=>saved.apply(invalid));
    } finally { saved.close() }
    doc.undo();
    assert.throws(()=>doc.apply({kind:'document.batch',commands:[clear,invalid]}));
    assert.deepEqual(read(doc),original);
  } finally { doc.close() }
});

test('XLSX-L-042/084/085/140 conditional visuals reopen without replacing values, manual fills or authored rules',async()=>{
  const doc=fixtureDoc('04');
  const grid=d=>d.readWorkbookView({view:'grid',sheet,rowStart:16,columnStart:3,rowCount:1,columnCount:1}).rows[0].cells.find(c=>c.ref==='C16');
  const rule=d=>grid(d).conditionalFormatting.style;
  const limits=[{type:'min'},{type:'max'}];
  try {
    const original=grid(doc),sourceStyle=rule(doc),table=view(doc).tables[0];
    assert.equal(sourceStyle.backgroundColor,'#F9D4BC');
    assert.equal(sourceStyle.fontWeight,700);
    const initial=doc.ast();
    for(const style of ['TableStyleLight3','TableStyleDark5']) {
      const sample=doc.readWorkbookView({view:'table-style-preview',sheet,tableId:table.id,style});
      assert.equal(sample.rows[0].cells[1].value,'Station');
      assert.equal(sample.rows[1].cells[1].value,'North Pier');
    }
    assert.equal(doc.ast(),initial);
    doc.apply({kind:'sheet.updateTable',sheetId,tableId:table.id,style:{name:'TableStyleDark5',
      showColumnStripes:true,showRowStripes:false,showFirstColumn:true,showLastColumn:true}});
    assert.equal(view(doc).tables[0].range,table.range);
    assert.deepEqual(view(doc).tables[0].columns,table.columns);
    assert.deepEqual(rule(doc),sourceStyle);
    assert.equal(grid(doc).value,original.value);
    assert.ok(doc.undo());
    const scale=doc.readWorkbookView({view:'conditional-scale',sheet,range:'C4:C21'});
    assert.equal(scale.low,17);
    assert.equal(scale.high,27.2);
    const rgb=hex=>({kind:'rgb',rgb:'FF'+hex});
    for(const visual of [
      {kind:'dataBar',thresholds:limits,color:rgb('4472C4')},
      {kind:'colorScale',thresholds:limits,colors:[rgb('FEE68C'),rgb('4BB389')]},
      {kind:'iconSet',thresholds:[0,33,67].map(percent=>({type:'percent',value:String(percent)})),iconSet:'3TrafficLights1'},
    ]) {
      doc.apply({kind:'sheet.setConditionalFormattingRule',sheetId,ranges:['C4:C21'],type:visual.kind,visual,
        priority:1,formulas:[],stopIfTrue:false});
      const saved=createXlsxDocumentSession('visual.xlsx',doc.serialize());
      try {
        const c=grid(saved);
        assert.equal(c.value,original.value);
        assert.equal(c.style.backgroundColor,original.style.backgroundColor);
        assert.equal(c.conditionalFormatting.visuals[0].kind,visual.kind);
        assert.equal(view(saved).conditionalFormattingRules.length,2);
        assert.equal((await saved.validateSchema({})).invalidParts,0);
      } finally {saved.close()}
      assert.ok(doc.undo());
      assert.deepEqual(rule(doc),sourceStyle);
    }
  } finally {doc.close()}
});

test('XLSX-L-153 split honours quoted commas and preserves a text column with leading zeroes',()=>{
  const doc=fixtureDoc('04');
  try {
    doc.apply({kind:'sheet.setCell',sheet,cell:'K1',value:'"Canal, 2",001'});
    const before=doc.ast();
    const args={sheetId,range:'K1',destination:'M2',delimiter:',',qualifier:'"',columns:['text','text']};
    const result=doc.readWorkbookView({view:'textToColumns',...args});
    assert.deepEqual(result.rows[0].fields.map(v=>[v.cell,v.value,v.type]),[['M2','Canal, 2','inlineString'],['N2','001','inlineString']]);
    assert.equal(doc.ast(),before);
    doc.apply({kind:'sheet.textToColumns',...args,allowOverwrite:false});
    const saved=createXlsxDocumentSession('split.xlsx',doc.serialize());
    try {
      const values=d=>Object.fromEntries(d.readWorkbookView({view:'grid',sheet,rowStart:1,rowCount:2,columnStart:11,columnCount:4})
        .rows.flatMap(row=>row.cells.map(c=>[c.ref,c.value])));
      assert.equal(values(saved).K1,'"Canal, 2",001');
      assert.equal(values(saved).M2,'Canal, 2');
      assert.equal(values(saved).N2,'001');
      assert.ok(doc.undo());
      assert.ok(!values(doc).N2);
    } finally {saved.close()}
  }finally{doc.close()}
});
