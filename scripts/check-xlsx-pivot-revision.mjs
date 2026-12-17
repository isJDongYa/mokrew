import assert from 'node:assert/strict';
import { copyFileSync,mkdirSync,mkdtempSync,readFileSync,realpathSync,rmSync,writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join,resolve } from 'node:path';
import { test } from 'node:test';
import { pathToFileURL } from 'node:url';
import { unzipSync } from 'fflate';
import { sharedPivotFixture, sharedPivotFixtureParts } from './xlsx-pivot-revision-cases.mjs';

const tree=resolve(process.env.MOKREW_DOCUMENT_TREE??'dist/tree');
const fixtures=resolve(process.argv[2]??'../../test_echo_code/test1/__echoink_document_fixtures__/xlsx');
const output=resolve(process.argv[3]??'dist/test-results/xlsx-pivot-revision');
const importURL=part=>pathToFileURL(join(tree,'node_modules/@mokrew',part)).href;
const {RunningTree}=await import(importURL('tree/dist/startup.js'));
const {createXlsxDocumentSession}=await import(importURL('growth.document.xlsx/dist/engine/xlsxRuntime/session.js'));
const workbook=sharedPivotFixture;
const source=readFileSync(join(fixtures,workbook));
const sourceId='workbook:sheet:1';
const portId='workbook:sheet:2';
const shiftId='workbook:sheet:3';
const working={view:'pivotRevision',sheetId:portId,cell:'A3'};
const grid=sheet=>({view:'grid',sheet,rowStart:3,columnStart:1,rowCount:10,columnCount:6});
const cells=data=>Object.fromEntries(data.rows.flatMap(row=>row.cells.map(({ref,value})=>[ref,value])));
const setValue={kind:'sheet.setCell',sheet:sourceId,cell:'D2',value:70};
const edit=({id})=>({kind:'sheet.revisePivotFields',sheetId:portId,pivotId:id,rowField:1,columnField:2,valueField:3,subtotal:'average'});
const refresh=({id})=>({kind:'sheet.refreshPivotCache',sheetId:portId,pivotId:id});

test('XLSX E210–E212/E214/E521 native PivotTable axes, measure aggregation and shared-cache refresh',async()=>{
  const direct=createXlsxDocumentSession(workbook,source);
  const parts=sharedPivotFixtureParts(direct.ast());
  try {
    const initial=direct.ast();
    const original=direct.readWorkbookView(working);
    assert.deepEqual(original.dependentReports,['PortTotals','ShiftTotals']);
    assert.deepEqual([original.cacheId,original.cachePart,original.records],[1,parts.cache,6]);
    assert.equal(cells(direct.readWorkbookView(grid(portId))).B6,'210');
    const {id}=original;
    direct.apply({kind:'sheet.setCell',sheet:portId,cell:'D4',value:'Human entry'});
    assert.throws(()=>direct.apply(edit(original)),/Occupied pivot destination D4/u);
    assert.equal(cells(direct.readWorkbookView(grid(portId))).D4,'Human entry');
    assert.ok(direct.undo());
    const revised=direct.apply(edit(original));
    assert.ok(revised.changed);
    assert.ok(revised.changedParts.includes(parts.port), 'the field operation edits the authored PivotTable definition');
    assert.equal(direct.ast().source.xmlParts.get(parts.port).modified,true);
    assert.notEqual(direct.ast().source.xmlParts.get(parts.port),initial.source.xmlParts.get(parts.port));
    assert.deepEqual(sharedPivotFixtureParts(direct.ast()),parts);
    const view=direct.readWorkbookView(working);
    assert.deepEqual(view,{...original,range:'A3:D7',rows:1,columns:2,subtotal:'average',
      fields:original.fields.map((field,index)=>({...field,items:view.fields[index].items}))});
    assert.deepEqual(view.fields[1].items,['Gate 1','Gate 2']);
    const introduced=cells(direct.readWorkbookView(grid(portId)));
    assert.deepEqual([introduced.A4,introduced.B4,introduced.C4,introduced.D7],['Zone','Dawn','Dusk','35']);
    assert.equal(cells(direct.readWorkbookView(grid(shiftId))).B6,'210');
    assert.ok(direct.apply(setValue).changed);
    assert.equal(cells(direct.readWorkbookView(grid(portId))).D7,'35','source edits do not silently refresh the shared cache');
    assert.ok(direct.apply(refresh({id})).changed);
    assert.equal(direct.state().legacyFallbackCount,0);
    assert.equal(cells(direct.readWorkbookView(grid(portId))).D7,'45');
    assert.equal(cells(direct.readWorkbookView(grid(shiftId))).B6,'270');
    assert.ok(direct.undo());
    assert.equal(cells(direct.readWorkbookView(grid(portId))).D7,'35');
    assert.equal(cells(direct.readWorkbookView(grid(shiftId))).B6,'210');
    assert.ok(direct.redo());
    assert.equal(cells(direct.readWorkbookView(grid(shiftId))).B6,'270');
    assert.equal((await direct.validateSchema({})).invalidParts,0);
  } finally {direct.close()}

  const root=realpathSync(mkdtempSync(join(tmpdir(),'mokrew-xlsx117-')));
  const prior=process.env.MOKREW_DEFAULT_WORKSPACE_DIR;
  process.env.MOKREW_DEFAULT_WORKSPACE_DIR=join(root,'home');
  const runtime=new RunningTree(join(root,'state'));
  const path=join(root,workbook);
  copyFileSync(join(fixtures,workbook),path);
  try{
    const workspace=await runtime.dispatch('workspace.add',{path:root,name:'Shared workbook source'});
    const dispatch=(action,args)=>runtime.dispatch(action,{workspace:workspace.id,homeWorkspace:workspace.id,...args});
    const open=async()=>(await dispatch('document.open',{path})).id;
    const preview=async(id,fields)=>(await dispatch('document.preview',{id,...fields})).content;
    const id=await open();
    await dispatch('document.mode',{id,edit:true});
    const info=await preview(id,working);
    for(const command of [edit(info),setValue,refresh(info)]) await dispatch('document.command',{id,command});
    await dispatch('document.save',{id});
    const original=unzipSync(source);
    const saved=unzipSync(readFileSync(path));
    const unchanged=['[Content_Types].xml','xl/styles.xml',...Object.keys(original).filter(name=>name.endsWith('.rels'))];
    for(const part of unchanged) assert.deepEqual(saved[part],original[part],part);
    const xml=part=>Buffer.from(saved[part]).toString();
    assert.match(xml(parts.cache),/recordCount="6"/u);
    assert.match(xml(parts.records),/count="6"/u);
    assert.match(xml(parts.port),/cacheId="1"/u);
    assert.match(xml(parts.shift),/cacheId="1"/u);
    assert.match(xml(parts.port),/<rowFields count="1"><field x="1"\/><\/rowFields>/u);
    assert.match(xml(parts.port),/<colFields count="1"><field x="2"\/><\/colFields>/u);
    assert.match(xml(parts.port),/subtotal="average"/u);
    assert.match(xml(parts.shift),/subtotal="sum"/u);
    await dispatch('document.discard',{id});
    const reopened=await open();
    const reloaded=await preview(reopened,working);
    assert.deepEqual([reloaded.cacheId,reloaded.rows,reloaded.columns,reloaded.subtotal,reloaded.dependentReports],
      [1,1,2,'average',['PortTotals','ShiftTotals']]);
    const port=cells(await preview(reopened,grid(portId)));
    const shift=cells(await preview(reopened,grid(shiftId)));
    assert.deepEqual([port.B5,port.D5,port.D7,shift.B4,shift.B6],['70','50','45','110','270']);
    for(const report of [port,shift])assert.equal(report.A12,'Retain this unrelated report note');
    mkdirSync(output,{recursive:true});
    copyFileSync(path,join(output,'xlsx-117-native-shared-pivot-reopened.xlsx'));
  }finally{
    await runtime.close();
    if(prior===undefined)delete process.env.MOKREW_DEFAULT_WORKSPACE_DIR;
    else process.env.MOKREW_DEFAULT_WORKSPACE_DIR=prior;
    rmSync(root,{recursive:true,force:true});
  }
});

test('K2-046 shared cache freshness is visible on both reports without a preview',()=>{
  const s=createXlsxDocumentSession(workbook,source,{preview:false});
  const details=(book,sheetId)=>{
    const read=selector=>book.readWorkbookView({view:'xlsx-agent-ast',selector:{...selector,sheetId}}).xlsx;
    const table=read({scope:'objects'}).items.find(item=>item.kind==='pivot');
    return read({scope:'object',query:table.id});
  };
  const check=(book,state)=>{
    for(const sheet of [portId,shiftId]){
      const view=details(book,sheet);
      assert.equal(view.freshness,state);
      assert.equal(view.cacheId,1);
      assert.equal(view.total,2);
      assert.equal(view.source.reference,'A1:E7');
      assert.ok(!('rows' in view));
    }
  };
  try{
    check(s,'current');
    s.apply(setValue);check(s,'stale');
    const before=createXlsxDocumentSession(workbook,s.serialize(),{preview:false});
    try{check(before,'stale')}finally{before.close()}
    s.apply(refresh(details(s,portId)));check(s,'current');
    const after=createXlsxDocumentSession(workbook,s.serialize(),{preview:false});
    try{check(after,'current')}finally{after.close()}
    s.undo();check(s,'stale');s.redo();check(s,'current');
  }finally{s.close()}
});

test('XLSX-L-114–120 page filters, value display, native layout, and local style stay on one report',async()=>{
  const direct=createXlsxDocumentSession(workbook,source);
  try {
    const initial=direct.readWorkbookView(working);
    const revise=(patch)=>direct.apply({...edit(initial),rowField:0,columnField:null,subtotal:'sum',
      presentation:{...initial.presentation,...patch}});
    const other=()=>cells(direct.readWorkbookView(grid(shiftId)));
    const current=()=>cells(direct.readWorkbookView(grid(portId)));
    const style={...initial.presentation.style,showRowStripes:true,name:'PivotStyleMedium4'};
    assert.throws(()=>revise({filter:0}),/筛选字段/u);
    assert.equal(current().B6,'210');
    revise({filter:2,selected:0,caption:'Harbor',style,layout:'outline'});
    const filtered=direct.readWorkbookView(working);
    assert.equal(filtered.presentation.style.showRowStripes,true);
    assert.equal(filtered.presentation.layout,'outline');
    assert.equal(filtered.presentation.filter,2);
    assert.equal(current().A3,'Harbor');
    assert.equal(current().B6,other().B4);
    assert.equal(other().B6,'210');
    assert.equal((await direct.validateSchema({})).invalidParts,0);
    revise({showDataAs:'percentOfTotal',numberFormatId:10});
    assert.equal(current().B6,'100.00%');
    assert.equal(other().B6,'210');
    if(process.argv[3]){
      mkdirSync(output,{recursive:true});
      writeFileSync(join(output,'L118-Harbor.xlsx'),direct.serialize());
    }
    const reopened=createXlsxDocumentSession(workbook,direct.serialize());
    try {
      assert.equal(reopened.readWorkbookView(working).presentation.showDataAs,'percentOfTotal');
      assert.equal(cells(reopened.readWorkbookView(grid(portId))).B6,'100.00%');
    } finally {reopened.close()}
    revise({filter:2,selected:null});
    assert.equal(current().B6,'210');
    assert.ok(direct.undo());
    assert.equal(current().B6,'100.00%');
    assert.ok(direct.redo());
    assert.equal(current().B6,'210');
  } finally {direct.close()}
});

test('XLSX-L-115/116 item spacing and print breaks survive native reopening without changing the other report',async()=>{
  const doc=createXlsxDocumentSession(workbook,source);
  const page=(session,n)=>session.readWorkbookView({view:'print',sheet:portId,page:n});
  const output=session=>cells(session.readWorkbookView(grid(portId)));
  try{
    const initial=doc.readWorkbookView(working);
    const before=output(doc);
    const peer=cells(doc.readWorkbookView(grid(shiftId)));
    const verify=async session=>{
      const data=output(session);
      assert.equal(data.A3,'Harbor');
      assert.equal(data.A4,before.A4);
      assert.ok(!data.A5&&!data.B5);
      assert.equal(data.A6,before.A5);
      assert.equal(data.B7,'210');
      assert.equal(page(session,1).count,2);
      assert.equal(page(session,2).gridStart.row,6);
      assert.equal(session.readWorkbookView(working).presentation.summary,'sum');
      assert.deepEqual(cells(session.readWorkbookView(grid(shiftId))),peer);
      assert.equal((await session.validateSchema({})).invalidParts,0);
    };
    doc.apply({...edit(initial),rowField:0,columnField:null,subtotal:'sum',presentation:{...initial.presentation,
      caption:'Harbor',summary:'sum',layout:'outline',insertBlankRow:true,insertPageBreak:true}});
    await verify(doc);
    assert.ok(doc.undo());
    assert.equal(page(doc,1).count,1);
    assert.deepEqual(output(doc),before);
    assert.ok(doc.redo());
    const saved=createXlsxDocumentSession(workbook,doc.serialize());
    try {await verify(saved)} finally {saved.close()}
  } finally{doc.close()}
});
