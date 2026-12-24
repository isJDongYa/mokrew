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
import {test} from 'node:test';
import {readFileSync} from 'node:fs';
import { join } from 'node:path';
import {unzipSync} from 'fflate';
import { createXlsxDocumentSession as open } from '../xlsx-session.mjs';

const checkFiles = documentCheck('xlsx', 'pivot-refresh-links');

const fixtures=checkFiles.fixtures;
const source='workbook:sheet:1',port='workbook:sheet:2',shift='workbook:sheet:3';
const native='121-harbor-native-timeline',harbor='121-harbor-pivot-slicers',shipment='63-pivot-chart-slicers-and-timeline';
const fixture=(t,sample)=>{
  const file='xlsx-'+sample+'.xlsx';
  const s=open(file,readFileSync(join(fixtures,file)));
  t.after(()=>s.close());
  return s;
};
const catalog=s=>s.ast().workbook.advancedData;
const cache=s=>catalog(s).pivotCacheDefinitions[0];
const workbench=s=>s.readWorkbookView({view:'workbench'}).workbook;
const lookup=(s,selector)=>s.readWorkbookView({view:'xlsx-agent-ast',selector}).xlsx;
const put=(s,cell,value)=>s.apply({kind:'sheet.setCell',sheet:source,cell,value});
const report=s=>catalog(s).pivotTables[0].id;
const refresh=(s,options={})=>s.apply({kind:'sheet.refreshPivotCache',sheetId:port,pivotId:report(s),...options});
const insert=(s,beforeRow,sheetId=source)=>s.apply({kind:'sheet.insertRows',sheetId,beforeRow,count:1});
const remove=(s,startRow,sheetId=source,count=1)=>s.apply({kind:'sheet.deleteRows',sheetId,startRow,count});
const totals=(s,a,b)=>{
  const values=[port,shift].map(sheet=>s.readWorkbookView({view:'grid',sheet,rowStart:1,rowCount:20,columnStart:1,columnCount:2})
    .rows.filter(r=>r.cells[0].value==='Grand Total').map(r=>r.cells[1].value));
  assert.deepEqual(values,[[String(a)],[String(b)]]);
};
const verifyRollback=(s,action,pattern)=>{
  const bytes=Buffer.from(s.serialize()),before=s.state().revision;
  assert.throws(action,pattern);
  assert.equal(s.state().revision,before);
  assert.deepEqual(Buffer.from(s.serialize()),bytes);
};
async function reopen(s,check){
  check(s);
  for(const mode of ['incremental','full']){
    const bytes=s.compile({mode}).bytes;
    const next=open('verification.xlsx',bytes);
    try{
      check(next,unzipSync(bytes));
      assert.deepEqual((await next.validateSchema({})).issues,[]);
    }finally{next.close()}
  }
}
const slicer=s=>workbench(s).sheets.find(t=>t.id===port).drawings.find(d=>d.kind==='slicer').slicer;
const addSlicer=s=>s.apply({kind:'sheet.insertPivotSlicer',sheetId:port,pivotId:report(s),field:0,cell:'D3',caption:'Harbor location'});
const choose=(s,...labels)=>{
  const {cachePart,name,items}=slicer(s);
  s.apply({kind:'sheet.filterPivotSlicer',sheetId:port,cachePart,name,
    items:items.filter(i=>!labels.length||labels.includes(i.value)).map(i=>i.index)});
};
const timeline=s=>catalog(s).pivotLinks.timelines[0];
const period=(s,start='2025-12-02',end='2026-04-20')=>s.apply({kind:'sheet.filterPivotTimeline',
  sheetId:port,cachePart:timeline(s).partPath,name:'HarborInspectionTimeline',start,end});

test('C-091 native timeline filters only its report, retains dates on shared refresh, clears the native filter',async t=>{
  const s=fixture(t,native);
  put(s,'D4',24);
  refresh(s);
  await reopen(s,d=>totals(d,214,214));
  period(s,'2026-01-20','2026-02-28');
  const check=(d,left,right)=>{
    totals(d,left,right);
    assert.equal(timeline(d).selection.start.slice(0,10),'2026-01-20');
    assert.equal(timeline(d).selection.end.slice(0,10),'2026-02-28');
    assert.equal(catalog(d).pivotTables[0].fields[4].items.filter(i=>i.hidden).length,3);
  };
  await reopen(s,d=>check(d,94,214));
  put(s,'D5',36);
  refresh(s);
  await reopen(s,d=>check(d,100,220));
  period(s);
  await reopen(s,(d,parts)=>{
    totals(d,220,220);
    assert.equal(timeline(d).selection,undefined);
    assert.ok(catalog(d).pivotTables[0].fields[4].items.every(i=>!i.hidden));
    if(parts)assert.doesNotMatch(Buffer.from(parts[catalog(d).pivotTables[0].partPath]).toString(),/MokrewTimelineRange/);
  });
  assert.ok(s.undo());
  check(s,100,220);
  assert.ok(s.redo());
  remove(s,2);
  refresh(s);
  await reopen(s,d=>{
    totals(d,210,210);
    assert.equal(timeline(d).bounds.start.slice(0,10),'2026-01-20');
    assert.equal(cache(d).source.reference,'A1:E6');
  });
});

test('C-091 changing selection identity, invalid dates or isolating a report cannot partially overwrite a cache',t=>{
  const s=fixture(t,native);
  verifyRollback(s,()=>refresh(s,{sourceRange:'A1:E6',isolate:true}),/断开/);
  period(s,'2025-12-02','2026-02-28');
  remove(s,2);
  verifyRollback(s,()=>refresh(s),/时间线/);
  assert.ok(s.undo());
  insert(s,3);
  verifyRollback(s,()=>refresh(s),/日期|时间线/);
  assert.ok(s.undo());
  totals(s,100,210);
});

test('C-091 ordinal changes keep the selected typed slicer member, multiple and all choices survive reopening',async t=>{
  const s=fixture(t,harbor);
  addSlicer(s);
  choose(s,'South');
  totals(s,130,210);
  put(s,'A2','Airport');
  refresh(s);
  const check=(d,amount,selection)=>{
    totals(d,amount,210);
    assert.deepEqual(slicer(d).items.filter(i=>i.selected).map(i=>i.value).sort(),selection);
    assert.deepEqual(slicer(d).items.map(i=>i.value).sort(),['Airport','North','South']);
  };
  await reopen(s,d=>check(d,130,['South']));
  choose(s,'Airport','South');
  await reopen(s,d=>check(d,140,['Airport','South']));
  choose(s);
  await reopen(s,d=>check(d,210,['Airport','North','South']));
  choose(s,'Airport');
  put(s,'A2','North');
  verifyRollback(s,()=>refresh(s),/成员/);
  totals(s,10,210);
});

test('C-091 ReviewRecords table filter, visible totals and selected buttons agree through deselection',async t=>{
  const s=fixture(t,'04-tables-validation-review');
  const sheet=d=>workbench(d).sheets[0];
  const table=sheet(s).tables[0],tableId=table.id;
  const apply=(kind,params)=>s.apply({kind:'sheet.'+kind,sheetId:source,tableId,...params});
  if(!table.filter)apply('updateTable',{autoFilter:true});
  apply('manageStructuredTable',{action:'totals',show:true,label:'Count'});
  apply('insertTableSlicer',{field:3,caption:'Status',cell:'H3'});
  for(const [values,count] of [[['Reviewed'],6],[['Pending'],12],[['Pending','Reviewed'],18],[[],18]]){
    apply('setAutoFilterColumn',{reference:'A3:F21',columnId:3,
      criteria:values.length?{kind:'values',values,blank:false}:null});
    await reopen(s,d=>{
      const buttons=sheet(d).drawings.find(item=>item.slicer).slicer.items;
      assert.deepEqual(buttons.filter(i=>i.selected).map(i=>i.label).sort(),values.length?values:['Pending','Reviewed']);
      assert.equal(d.readWorkbookView({view:'grid',sheet:source,rowStart:22,rowCount:1,columnStart:6,columnCount:1})
        .rows[0].cells[0].value,String(count));
    });
  }
});

const objects=s=>catalog(s).pivotTables.map(p=>{
  const sheetId=s.ast().workbook.sheets.find(sheet=>sheet.partPath===p.sourcePart).id;
  return lookup(s,{scope:'object',sheetId,query:p.id});
});
const signature=s=>{
  const {pivotCacheDefinitions,pivotTables,pivotLinks}=catalog(s);
  return {
    definitions:pivotCacheDefinitions.map(c=>[c.cacheId,c.extensionCacheId,c.source.definedName,c.fields.map(f=>[f.name,f.group])]),
    reports:pivotTables.map(p=>[p.name,p.sourcePart,p.cacheId,p.cachePartPath,p.location.reference]),
    controls:pivotLinks,
  };
};
for(const sample of ['117-shared-harbor-pivot','119-harbor-inspection-months',native,harbor,shipment]){
  test('C-098 resizing both ends of a shared source leaves all reports and controls coherent · '+sample,async t=>{
    const s=fixture(t,sample);
    const named=sample===shipment;
    const sheetId=named?'workbook:sheet:31':source,limit=named?5:7;
    if(sample===harbor)addSlicer(s);
    if(sample.startsWith('119'))s.apply({kind:'sheet.revisePivotFields',sheetId:port,pivotId:report(s),rowField:4,
      columnField:null,valueField:3,subtotal:'sum',grouping:{field:4,unit:'months'}});
    const before=signature(s);
    const check=(d,end)=>{
      assert.deepEqual(signature(d),before);
      if(named)assert.equal(d.ast().worksheets.get(sheetId).tables[0].range,'A1:D'+end);
      else assert.equal(cache(d).source.reference,'A1:E'+end);
      assert.ok(catalog(d).pivotCacheDefinitions.every(c=>c.invalid));
      const reports=objects(d);
      assert.equal(reports.length,named?3:2);
      assert.ok(reports.every(r=>r.freshness==='stale'));
    };
    for(const row of [2,limit]){
      insert(s,row,sheetId);
      await reopen(s,d=>check(d,limit+1));
      remove(s,row,sheetId);
      await reopen(s,d=>check(d,limit));
      assert.ok(s.undo());
      assert.ok(s.undo());
      assert.deepEqual(signature(s),before);
    }
    verifyRollback(s,()=>remove(s,1,sheetId),e=>e.code==='XLSX_BOUND_OBJECT');
    verifyRollback(s,()=>remove(s,2,sheetId,limit-1),e=>e.code==='XLSX_BOUND_OBJECT');
    remove(s,limit,sheetId);
    await reopen(s,d=>check(d,limit-1));
    remove(s,2,sheetId);
    await reopen(s,d=>check(d,limit-2));
    if(!named){
      refresh(s);
      await reopen(s,d=>{
        totals(d,140,140);
        assert.equal(cache(d).source.reference,'A1:E5');
        assert.ok(!cache(d).invalid);
        assert.equal(cache(d).records.rows.length,4);
        if(sample.startsWith('119'))assert.equal(cache(d).fields[4].group.range.kind,'months');
        if(sample===native)assert.equal(timeline(d).bounds.end.slice(0,10),'2026-03-02');
        if(sample===harbor)assert.ok(slicer(d).items.every(i=>i.selected));
      });
    }
  });
}

test('B11/B12 compatibility report identifies timeline cache peers, not unrelated ordinary slicers',async t=>{
  for(const [sample,location,connected,side] of [[native,'Port summary!A3',[true,false],0],
    [shipment,'Outline report!B4',[true,true],1]]){
    const s=fixture(t,sample);
    const before=s.compile().bytes;
    const {report,bytes}=s.compile({inspectCompatibility:true});
    assert.deepEqual(bytes,before);
    const request=report.compatibility;
    assert.deepEqual(request.examples.map(e=>s.ast().worksheets.get(e.sheetId).name+'!'+e.cell),[location]);
    assert.equal(request.pivotLoss.timelineCaches,1);
    assert.equal(request.pivotLoss.reports,2);
    assert.equal(request.pivotLoss.slicers,side);
    assert.equal(request.pivotLoss.charts,side);
    const pages=[];
    let offset=0;
    do{
      const page=lookup(s,{scope:'compatibility',limit:1,offset,scanLimit:11});
      pages.push(...page.items);
      assert.ok(page.scanned<=11);
      if(!page.truncated)break;
      assert.ok(page.nextOffset>offset);
      offset=page.nextOffset;
    }while(true);
    assert.equal(pages.length,1);
    assert.equal(pages[0].kind,'pivotTimeline');
    assert.deepEqual(pages[0].reports.map(p=>p.connected),connected);
    assert.equal(lookup(s,{scope:'compatibility',sheetId:s.ast().workbook.sheets[0].id}).items.length,0);
    assert.equal(lookup(s,{scope:'compatibility',sheetId:pages[0].sheetId}).items[0].field,pages[0].field);
    const reopened=open(sample+'.xlsx',bytes);
    try{
      assert.deepEqual(reopened.compile({inspectCompatibility:true}).report.compatibility.pivotLoss,request.pivotLoss);
      assert.deepEqual(signature(reopened),signature(s));
    }finally{reopened.close()}
    await reopen(s,d=>assert.deepEqual(signature(d),signature(s)));
  }
  const s=fixture(t,harbor);
  addSlicer(s);
  const out=s.compile({inspectCompatibility:true});
  assert.equal(out.report.compatibility.pivotLoss,undefined);
  const copy=open('single-slicer.xlsx',out.bytes);
  t.after(()=>copy.close());
  choose(copy,'South');
  totals(copy,130,210);
});
