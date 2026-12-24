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
const checkFiles = documentCheck('xlsx', 'pivot-revision');
import { withDocumentWorkspace } from '../document-agent-fixture.mjs';
import assert from 'node:assert/strict';
import { copyFileSync, mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { test } from 'node:test';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import { sharedPivotFixture, sharedPivotFixtureParts } from '../xlsx-pivot-revision-cases.mjs';

const fixtures = checkFiles.fixtures;
const output = checkFiles.output;
import { createXlsxDocumentSession } from '../xlsx-session.mjs';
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
    assert.equal(cells(direct.readWorkbookView(grid(portId))).D7,'45');
    assert.equal(cells(direct.readWorkbookView(grid(shiftId))).B6,'270');
    assert.ok(direct.undo());
    assert.equal(cells(direct.readWorkbookView(grid(portId))).D7,'35');
    assert.equal(cells(direct.readWorkbookView(grid(shiftId))).B6,'210');
    assert.ok(direct.redo());
    assert.equal(cells(direct.readWorkbookView(grid(shiftId))).B6,'270');
    assert.equal((await direct.validateSchema({})).invalidParts,0);
  } finally {direct.close()}

  await withDocumentWorkspace(checkFiles.output, 'Shared workbook source', async (root, dispatch) => {
    const path=join(root,workbook);
    copyFileSync(join(fixtures,workbook),path);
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
  });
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
    {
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

test('Refreshing two reports sharing a cache accounts for replaced shared labels and preserves other references',()=>{
  // Model imports which store the two report captions and one unrelated cell in one si.
  const seed=createXlsxDocumentSession(workbook,source);
  let parts;
  try {
    seed.apply({kind:'sheet.setSharedString',sheetId:sourceId,cell:'H9',item:{kind:'plain',text:'Sum of Amount'}});
    parts=unzipSync(seed.serialize());
    for (const id of [portId,shiftId]) {
      const part=seed.ast().worksheets.get(id).partPath;
      const label='<c r="B3" t="inlineStr"><is><t>Sum of Amount</t></is></c>';
      const xml=strFromU8(parts[part]);
      assert.ok(xml.includes(label));
      parts[part]=strToU8(xml.replace(label,'<c r="B3" t="s"><v>0</v></c>'));
    }
  } finally {seed.close()}
  const strings='xl/sharedStrings.xml';
  const original=strFromU8(parts[strings]);
  assert.match(original,/ count="1"/u);
  function check(book,count) {
    const ast=book.ast();
    assert.deepEqual(ast.parseDiagnostics,[]);
    assert.deepEqual(ast.sharedStrings.map(i=>i.referenceCount),[count]);
    const cell=ast.worksheets.get(sourceId).cells.find(c=>c.reference==='H9');
    assert.equal(cell.content.kind,'sharedString');
    assert.equal(cell.content.index,0);
  }
  for(const declared of [true,false]){
    parts[strings]=strToU8(original.replace(' count="1"',declared?' count="3"':'').replace(/ uniqueCount="1"/u,declared?' uniqueCount="1"':''));
    const book=createXlsxDocumentSession(workbook,zipSync(parts),{preview:true});
    try {
      check(book,3);
      const command=refresh(book.readWorkbookView(working));
      book.apply(setValue);
      const changed=book.apply(command);
      assert.equal(changed.changedParts.includes(strings),declared);
      check(book,1);
      assert.ok(book.undo());check(book,3);
      assert.ok(book.redo());check(book,1);
      assert.equal(cells(book.readWorkbookView(grid(portId))).B6,'270');
      assert.equal(cells(book.readWorkbookView(grid(shiftId))).B6,'270');
      for(const mode of ['incremental','full']){
        const {bytes}=book.compile({mode});
        assert.equal(strFromU8(unzipSync(bytes)[strings]),declared?original:strFromU8(parts[strings]));
        const again=createXlsxDocumentSession(workbook,bytes);
        try {
          check(again,1);
          again.apply({...setValue,value:80});
          const update=again.apply(command);
          assert.ok(!update.changedParts.includes(strings));
          check(again,1);
        } finally {again.close()}
      }
    } finally {book.close()}
  }
});
