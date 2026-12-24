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
import {readFileSync} from 'node:fs';
import { join } from 'node:path';
import {test} from 'node:test';
import {strFromU8,unzipSync} from 'fflate';
import { createXlsxDocumentSession as open } from '../xlsx-session.mjs';

const checkFiles = documentCheck('xlsx', 'slicer-choices');
const folder=checkFiles.fixtures;
const source='workbook:sheet:1',port='workbook:sheet:2',shift='workbook:sheet:3';
const table=doc=>doc.ast().worksheets.get(source).tables[0];
const catalog=doc=>doc.ast().workbook.advancedData;
const links=doc=>catalog(doc)?.pivotLinks?.slicers??[];
const controls=(doc,sheet)=>doc.readWorkbookView({view:'workbench'}).workbook.sheets.find(s=>s.id===sheet).drawings
  .flatMap(d=>d.slicer?[d.slicer]:[]);
const batch=(doc,...commands)=>doc.apply({kind:'document.batch',commands});
function fixture(t,name){
  const doc=open(name,readFileSync(join(folder,name)));
  t.after(()=>doc.close());
  return doc;
}
function rejects(doc,operation,pattern){
  const original=doc.serialize(),revision=doc.state().revision;
  assert.throws(operation,pattern);
  assert.equal(doc.state().revision,revision);
  assert.deepEqual(doc.serialize(),original);
}
async function reopen(doc,check){
  check(doc);
  for(const mode of ['incremental','full']){
    const data=doc.compile({mode}).bytes;
    const next=open('checked.xlsx',data);
    try{
      check(next);
      assert.deepEqual((await next.validateSchema({})).issues,[]);
      const parts=unzipSync(data);
      const views=Object.keys(parts).filter(k=>/^xl\/slicers\/[^/]+\.xml$/u.test(k));
      assert.equal(views.length,1);
      assert.equal(strFromU8(parts[views[0]]).match(/<x14:slicer\s/gu).length,links(next).length);
      const sources=Object.keys(parts).filter(k=>/^xl\/worksheets\/sheet\d+\.xml$/u.test(k));
      const xml=sources.map(k=>strFromU8(parts[k])).join('');
      assert.equal(xml.match(/<x14:slicer\s/gu).length,1);
    }finally{next.close()}
  }
}

test('U-K11 ReviewRecords enables filtering and inserts two native slicers in one edit',async t=>{
  const doc=fixture(t,'xlsx-04-tables-validation-review.xlsx');
  const ref={sheetId:source,tableId:table(doc).id};
  const enable={kind:'sheet.updateTable',...ref,autoFilter:true};
  const insert=field=>({kind:'sheet.insertTableSlicer',...ref,field,cell:field===3?'H3':'L3'});
  const filter=criteria=>doc.apply({kind:'sheet.setAutoFilterColumn',...ref,reference:'A3:F21',columnId:3,criteria});
  assert.equal(table(doc).filter,undefined);
  rejects(doc,()=>batch(doc,enable,insert(3),insert(6)),/表格列/u);
  batch(doc,enable,insert(3),insert(1));
  assert.ok(doc.undo());
  assert.equal(table(doc).filter,undefined);
  assert.equal(links(doc).length,0);
  assert.ok(doc.redo());
  filter({kind:'values',values:['Reviewed'],blank:false});
  await reopen(doc,s=>{
    assert.deepEqual(links(s).map(c=>[c.kind,c.field,c.tableId,c.tableColumn]),
      [['table','Status',1,4],['table','Station',1,2]]);
    const selected=controls(s,source).find(c=>c.field==='Status').items.filter(i=>i.selected);
    assert.deepEqual(selected.map(i=>i.value),['Reviewed']);
  });
  filter(null);
  await reopen(doc,s=>{
    assert.equal(table(s).filter.columns.length,0);
    assert.ok(controls(s,source).every(c=>c.items.every(i=>i.selected)));
  });
});

for(const file of ['xlsx-117-shared-harbor-pivot.xlsx','xlsx-121-harbor-pivot-slicers.xlsx']){
  test('U-M07 gate selection propagates immediately on connect and detaches independently · '+file,async t=>{
    const doc=fixture(t,file);
    const [main,peer]=catalog(doc).pivotTables;
    const selected=doc.readWorkbookView({view:'pivotSlicerOptions',sheetId:port,cell:'B4'});
    assert.deepEqual(selected.fields.map(f=>f.name),['Port','Zone','Shift','Amount','Inspected']);
    const insert=field=>({kind:'sheet.insertPivotSlicer',sheetId:port,pivotId:main.id,field,cell:field?'H4':'D4'});
    rejects(doc,()=>batch(doc,insert(0),insert(0)),/available categorical field/u);
    batch(doc,insert(0),insert(1));
    assert.ok(doc.undo());assert.equal(links(doc).length,0);assert.ok(doc.redo());
    const zone=links(doc)[1];
    const connect=(connected,pivotId=peer.id,sheetId=shift,cachePart=zone.partPath)=>({
      kind:'sheet.setPivotConnections',pivotId,sheetId,connections:[{cachePart,connected}]});
    const filter=items=>doc.apply({kind:'sheet.filterPivotSlicer',sheetId:port,cachePart:zone.partPath,
      name:zone.views[0].name,items});
    const state=(s,joined,on=true)=>{
      const grid=sheetId=>[4,5,6].map(row=>s.readWorkbookView({view:'xlsx-agent-ast',
        selector:{scope:'cell',sheetId,cell:'B'+row}}).xlsx.cell.value);
      assert.deepEqual(grid(port),on?[60,30,90]:[80,130,210]);
      assert.deepEqual(grid(shift),joined&&on?[10,80,90]:[50,160,210]);
      assert.deepEqual(controls(s,port).map(c=>c.connectedReports),
        [['PortTotals'],joined?['PortTotals','ShiftTotals']:['PortTotals']]);
      assert.deepEqual(links(s)[1].items.map(i=>i.selected),[true,!on]);
    };
    filter([0]);
    await reopen(doc,s=>state(s,false));
    rejects(doc,()=>doc.apply(connect(false,main.id,port)),/至少保留/u);
    rejects(doc,()=>batch(doc,connect(true),connect(false,peer.id,shift,'xl/slicerCaches/missing.xml')),/切片器连接/u);
    doc.apply(connect(true));
    await reopen(doc,s=>state(s,true));
    assert.ok(doc.undo());state(doc,false);assert.ok(doc.redo());state(doc,true);
    doc.apply(connect(false));await reopen(doc,s=>state(s,false));
    const ports=links(doc)[0];
    const selectPorts=items=>doc.apply({kind:'sheet.filterPivotSlicer',sheetId:port,cachePart:ports.partPath,
      name:ports.views[0].name,items});
    selectPorts([0]);
    doc.apply(connect(true));
    filter([1]);
    await reopen(doc,s=>{
      const total=(sheetId,cell)=>s.readWorkbookView({view:'xlsx-agent-ast',selector:{scope:'cell',sheetId,cell}}).xlsx.cell.value;
      assert.equal(total(port,'B5'),20);
      assert.equal(total(shift,'B6'),120);
      assert.deepEqual(links(s).map(c=>c.items.map(i=>i.selected)),[[true,false],[false,true]]);
    });
    selectPorts([0,1]);filter([0,1]);
    await reopen(doc,s=>state(s,true,false));
  });
}

test('U-M07 all five fields share a single worksheet part and preserve every record',async t=>{
  const doc=fixture(t,'xlsx-117-shared-harbor-pivot.xlsx');
  const fields=doc.readWorkbookView({view:'pivotSlicerOptions',sheetId:port,cell:'B4'});
  const rows=catalog(doc).pivotCacheDefinitions[0].records.rows;
  batch(doc,...fields.fields.map(({index},i)=>({kind:'sheet.insertPivotSlicer',sheetId:port,pivotId:fields.pivotId,
    field:index,cell:'DHLPT'[i]+'4'})));
  await reopen(doc,s=>{
    assert.deepEqual(catalog(s).pivotCacheDefinitions[0].records.rows,rows);
    assert.deepEqual(links(s).map(c=>[c.field,c.items.length]),
      [['Port',2],['Zone',2],['Shift',2],['Amount',6],['Inspected',6]]);
    assert.equal(controls(s,port).length,5);
    assert.equal(s.readWorkbookView({view:'pivotSlicerOptions',sheetId:port,cell:'B4'}).fields.length,0);
  });
});
