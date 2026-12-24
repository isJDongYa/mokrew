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
import { xlsxReference, createXlsxDocumentSession as open } from '../xlsx-session.mjs';
import assert from 'node:assert/strict';
import {readFileSync} from 'node:fs';
import {join} from 'node:path';
import {test} from 'node:test';
import {strFromU8,strToU8,unzipSync,zipSync} from 'fflate';

const dir=xlsxReference('slicers');
const bytes=readFileSync(join(dir,'K11-W-source.xlsx'));
const part='xl/worksheets/sheet1.xml';
const sheetId='workbook:sheet:1';
const worksheet=s=>s.ast().worksheets.get(sheetId);
const table=s=>worksheet(s).tables[0];
const hidden=s=>worksheet(s).rows.filter(r=>r.hidden).map(r=>r.index);
const filter=(s,label,columnId=3)=>s.apply({kind:'sheet.setAutoFilterColumn',sheetId,
  tableId:table(s).id,reference:'A3:F21',columnId,
  criteria:label?{kind:'values',values:[label],blank:false}:null});
const items=(s,name)=>s.readWorkbookView({view:'workbench'}).workbook.sheets[0].drawings
  .find(d=>d.slicer?.field===name).slicer.items.map(i=>[i.value,i.selected,i.noData]);
const reviewed=[4,7,10,13,16,19];
const pending=[5,6,8,9,11,12,14,15,17,18,20,21];
function openFixture(t,alter){
  const pkg=unzipSync(bytes);
  if(alter)pkg[part]=strToU8(alter(strFromU8(pkg[part])));
  const s=open('table.xlsx',alter?zipSync(pkg):bytes);
  t.after(()=>s.close());
  return s;
}
async function viaDisk(s,check){
  const baseline=await s.validateSchema({});
  assert.equal(baseline.issues.length,1);
  assert.match(baseline.issues[0].detail,/filterBottomFollowUsedRange/u);
  for(const mode of ['incremental','full']){
    const pack=s.compile({mode}).bytes;
    const next=open('after.xlsx',pack);
    try{
      assert.deepEqual((await next.validateSchema({})).issues,baseline.issues);
      await check(next,unzipSync(pack));
    }finally{next.close()}
  }
}
for(const force of [false,true])test('U-K11 External Reviewed → Pending → clear, sheetPr.filterMode '+(force?'true':'absent'),async t=>{
  const s=openFixture(t,force?xml=>xml.replace(/<sheetPr\b/u,'<sheetPr filterMode="1"'):undefined);
  assert.equal(worksheet(s).properties?.filterMode,force||undefined);
  assert.deepEqual(hidden(s),pending);
  assert.equal(table(s).filter.columns[0].criteria.values[0],'Reviewed');
  assert.deepEqual(items(s,'Station'),[['North Pier',true,false],['Outer Bay',true,true],['Tide Beacon',true,true]]);
  filter(s,'Pending');
  const verify=doc=>{
    assert.deepEqual(hidden(doc),reviewed);
    assert.equal(worksheet(doc).properties.filterMode,true);
    assert.equal(table(doc).filter.columns[0].criteria.values[0],'Pending');
    assert.deepEqual(items(doc,'Station'),[['North Pier',true,true],['Outer Bay',true,false],['Tide Beacon',true,false]]);
    assert.deepEqual(items(doc,'Status'),[['Pending',true,false],['Reviewed',false,false]]);
  };
  verify(s);
  await viaDisk(s,async (doc,parts)=>{
    verify(doc);
    const raw=strFromU8(parts['xl/tables/table1.xml']);
    assert.match(raw,/filterBottomFollowUsedRange="0"/u);
    assert.match(raw,/filter val="Pending"/u);
    filter(doc,null);
    await viaDisk(doc,cleared=>{
      assert.deepEqual(hidden(cleared),[]);
      assert.equal(worksheet(cleared).properties.filterMode,false);
      assert.equal(table(cleared).filter.columns.length,0);
      assert.ok(items(cleared,'Station').every(([,selected,noData])=>selected&&!noData));
    });
  });
  assert.ok(s.undo());assert.deepEqual(hidden(s),pending);
  assert.ok(s.redo());verify(s);
});

test('U-K11 matching hidden rows and explicit overlapping hides survive two filter changes and reload',async t=>{
  const s=openFixture(t,xml=>xml.replace(/<row r="4"/u,'<row r="4" hidden="1"'));
  for(const row of [2,5])s.apply({kind:'sheet.setRowProperties',sheetId,row,hidden:true});
  assert.deepEqual(hidden(s),[2,4,...pending]);
  filter(s,'Pending');
  assert.deepEqual(hidden(s),[2,4,5,7,10,13,16,19]);
  await viaDisk(s,async doc=>{
    filter(doc,null);
    assert.deepEqual(hidden(doc),[2,4,5]);
    await viaDisk(doc,cleared=>assert.deepEqual(hidden(cleared),[2,4,5]));
  });
});

test('U-K11 two independent table slicers may legitimately have no matching row',async t=>{
  const s=openFixture(t);
  filter(s,'Pending');
  filter(s,'North Pier',1);
  await viaDisk(s,doc=>{
    assert.equal(hidden(doc).length,18);
    assert.deepEqual(items(doc,'Status'),[['Pending',true,true],['Reviewed',false,false]]);
    assert.deepEqual(items(doc,'Station'),[['North Pier',true,true],['Outer Bay',false,false],['Tide Beacon',false,false]]);
    filter(doc,null,1);
    assert.deepEqual(hidden(doc),reviewed);
    assert.equal(worksheet(doc).properties.filterMode,true);
  });
});

test('U-M07 External Gate 2 to Gate 1 recomputes both connected reports and keeps the other field local',async t=>{
  const doc=open('pivot.xlsx',readFileSync(join(dir,'M07-W-source.xlsx')));
  t.after(()=>doc.close());
  const slicers=s=>s.ast().workbook.advancedData.pivotLinks.slicers;
  const zone=slicers(doc).find(link=>link.field==='Zone');
  const port='workbook:sheet:2',shift='workbook:sheet:3';
  const check=(s,expected)=>{
    const grid=sheetId=>[4,5,6].map(row=>s.readWorkbookView({view:'xlsx-agent-ast',
      selector:{scope:'cell',sheetId,cell:'B'+row}}).xlsx.cell.value);
    const before=expected===120;
    assert.deepEqual(grid(port),before?[20,100,120]:[60,30,90]);
    assert.deepEqual(grid(shift),before?[40,80,120]:[10,80,90]);
    const links=slicers(s);
    assert.deepEqual(links.find(link=>link.field==='Zone').references.map(r=>r.name),['PortTotals','ShiftTotals']);
    assert.deepEqual(links.find(link=>link.field==='Port').references.map(r=>r.name),['PortTotals']);
    assert.deepEqual(links.find(link=>link.field==='Zone').items.map(i=>i.selected),[!before,before]);
  };
  check(doc,120);
  doc.apply({kind:'sheet.filterPivotSlicer',sheetId:port,cachePart:zone.partPath,name:zone.views[0].name,items:[0]});
  check(doc,90);
  for(const mode of ['incremental','full']){
    const reopened=open('after.xlsx',doc.compile({mode}).bytes);
    try{check(reopened,90);assert.deepEqual((await reopened.validateSchema({})).issues,[])}
    finally{reopened.close()}
  }
  assert.ok(doc.undo());check(doc,120);assert.ok(doc.redo());check(doc,90);
});
