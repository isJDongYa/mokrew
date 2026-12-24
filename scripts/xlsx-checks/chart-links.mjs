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
import {readFileSync,readdirSync} from 'node:fs';
import {join} from 'node:path';
import {unzipSync,zipSync,strFromU8,strToU8} from 'fflate';
import { createXlsxDocumentSession as open } from '../xlsx-session.mjs';

const checkFiles = documentCheck('xlsx', 'chart-links');

const directory=checkFiles.fixtures;
const sample=n=>readdirSync(directory).find(f=>f.startsWith('xlsx-'+n+'-'));
const bytes=n=>readFileSync(join(directory,sample(n)));
function start(t,n,source=bytes(n)){
  const b=open(sample(n),source);
  t.after(()=>b.close());
  return b;
}
function roundtrip(b,n,check){
  check(b,unzipSync(b.serialize()),'live');
  for(const mode of ['incremental','full']){
    const data=b.compile({mode}).bytes;
    const saved=open(sample(n),data);
    try{check(saved,unzipSync(data),mode)}finally{saved.close()}
  }
}
// Full compilation may normalize serialization. Compare untouched dependencies
// to the same compiler's output from the original workbook.
const baselines=b=>({live:unzipSync(b.serialize()),incremental:unzipSync(b.compile({mode:'incremental'}).bytes),full:unzipSync(b.compile({mode:'full'}).bytes)});
const sheets=b=>b.ast().workbook.sheets;
const named=(b,name)=>sheets(b).find(s=>s.name===name);
const page=b=>sheets(b).find(s=>s.kind==='chartSheet');
const agent=(b,scope,sheetId,extra={})=>b.readWorkbookView({view:'xlsx-agent-ast',
  selector:{scope,sheetId,...(scope==='cell'?{}:{limit:100}),...extra}}).xlsx;
const drawing=(b,id)=>agent(b,'objects',id).items.find(d=>d.drawingKind==='chart');
const series=(b,id)=>agent(b,'object',id,{query:drawing(b,id).id}).items[0];
const views=b=>b.readWorkbookView({view:'workbench'}).workbook.sheets;
const workChart=(b,id)=>views(b).find(s=>s.id===id).drawings.find(d=>d.chart).chart;
const anchor={kind:'oneCell',from:{row:5,column:11},width:350,height:205};
const rename=(b,sheetId,name)=>b.apply({kind:'workbook.renameSheet',sheetId,name});
const move=(b,sheetId,name)=>b.apply({kind:'sheet.moveChartToSheet',sheetId,name,drawingId:drawing(b,sheetId).id});
const copy=(b,sourceSheetId,sheetId)=>b.apply({kind:'sheet.copyChart',sourceSheetId,sheetId,
  drawingId:drawing(b,sourceSheetId).id,anchor});
const pivot=(b,sheet)=>b.readWorkbookView({view:'pivotDetails',sheet,cell:'B4'});
const qualified=name=>"'"+name.replaceAll("'","''")+"'!";
const strictMode=(b,strict)=>strict&&b.apply({kind:'document.setConformance',conformance:'strict'});

for(const strict of [false,true])test('C-103 '+(strict?'Strict':'Transitional')+' links a PivotChart through report and source renames',t=>{
  const b=start(t,74);
  strictMode(b,strict);
  const original=baselines(b);
  const report=named(b,'Pivot case').id;
  const source=named(b,'Shipment source').id;
  const create={kind:'sheet.createPivotChart',sheetId:report,cell:'B4',name:'Shipment totals',title:'Totals',chartType:'bar',anchor};
  assert.throws(()=>b.apply({...create,cell:'A1'}),/PivotChart/u);
  assert.equal(pivot(b,report).charts.length,0);
  b.apply(create);
  const pivotTable=pivot(b,report);
  const chartPart=pivotTable.charts[0].chartPart;
  const cachePart=pivotTable.cache.partPath;
  const check=(name,data)=>roundtrip(b,74,(doc,parts,mode)=>{
    const {cache,charts}=pivot(doc,report);
    assert.equal(charts.length,1);
    const chart=charts[0];
    assert.equal(chart.name,'ShipmentTotals');
    assert.equal(chart.sheet,name);
    assert.equal(chart.sheetName,name);
    assert.equal(chart.source,'['+sample(74)+']'+name+'!ShipmentTotals');
    assert.equal(chart.chartPart,chartPart);
    assert.deepEqual(chart.formats,[{chart:0,format:0,series:true}]);
    assert.ok(strFromU8(parts[chartPart]).includes(chart.source));
    assert.equal(cache.source.sheetName,data);
    assert.equal(cache.source.reference,'A3:C11');
    assert.equal(cache.partPath,cachePart);
    assert.ok(strFromU8(parts[cachePart]).includes('sheet="'+data+'"'));
    const values=series(doc,report);
    assert.equal(values.valueFormula,qualified(name)+'$C$5:$C$8');
    assert.equal(values.categoryFormula,qualified(name)+'$B$5:$B$8');
    const column=col=>[5,6,7,8].map(row=>agent(doc,'cell',report,{cell:col+row}).cell.value);
    assert.deepEqual(values.values,column('C'));
    assert.deepEqual(values.categories,column('B'));
    assert.deepEqual(Object.fromEntries(values.categories.map((name,i)=>[name,values.values[i]])),
      {Harbor:17,Delta:17,Ridge:14,Meadow:17});
    assert.deepEqual(workChart(doc,report).plots[0].series[0].values,values.values);
    for(const p in original[mode])if(p.startsWith('xl/pivotCache/')&&p!==cachePart)assert.deepEqual(parts[p],original[mode][p]);
  });
  check('Pivot case','Shipment source');
  rename(b,report,"Pier's summary");
  check("Pier's summary",'Shipment source');
  rename(b,source,"Pier's data");
  check("Pier's summary","Pier's data");
  assert.ok(b.undo());
  assert.ok(b.undo());
  check('Pivot case','Shipment source');
  assert.ok(b.redo());
  assert.ok(b.redo());
  check("Pier's summary","Pier's data");
});

test('C-103 renaming an existing local pivot report respects quoted names, external books and shared caches',t=>{
  const file=sample(63),chart='xl/charts/chart1.xml';
  for(const foreign of [false,true]){
    const parts=unzipSync(bytes(63));
    const old="'"+"["+(foreign?'outside.xlsx':file)+"]Outline report'!ShipmentOutline";
    parts[chart]=strToU8(strFromU8(parts[chart]).replace('['+file+']Outline report!ShipmentOutline',old));
    const b=start(t,63,zipSync(parts));
    const before=baselines(b);
    const report=named(b,'Outline report').id;
    rename(b,report,"O'Brien");
    roundtrip(b,63,(doc,saved,mode)=>{
      const links=pivot(doc,report).charts;
      assert.equal(links.length,foreign?0:1);
      if(!foreign){
        assert.equal(links[0].sheet,"O'Brien");
        assert.deepEqual(links[0].formats,[{chart:7,format:0,series:true}]);
      }
      const expected=foreign?old:old.replace('Outline report',"O''Brien");
      assert.equal(doc.ast().workbook.advancedData.pivotLinks.charts[0].source,expected);
      for(const p in parts)if(/^xl\/(pivotCache|slicers|slicerCaches|timelines|timelineCaches)\//u.test(p))
        assert.deepEqual(before[mode][p],saved[p],p);
    });
  }
});

function dashboard(b){
  const source=sheets(b)[0].id;
  b.apply({kind:'workbook.createChartDashboard',sheetId:source,range:'C4:F8',name:'Dashboard'});
  return {source,dash:sheets(b).at(-1).id};
}

for(const strict of [false,true])test('C-103 '+(strict?'Strict':'Transitional')+' dashboard, independent copy and chart sheet sync both displayed and serialized sources',async t=>{
  const b=start(t,122);
  strictMode(b,strict);
  const {source,dash}=dashboard(b);
  const target=named(b,'Archive').id;
  const original=drawing(b,dash).chartPartPath;
  copy(b,dash,target);
  const owned=drawing(b,target).chartPartPath;
  assert.notEqual(owned,original);
  move(b,dash,'Flow');
  const id=page(b).id;
  const originalPage=page(b).partPath;
  const changed="Station's readings";
  const verify=(name,title,first)=>roundtrip(b,122,(doc,pkg)=>{
    const prefix=qualified(name);
    const refs=agent(doc,'references',id).items;
    assert.equal(refs.find(o=>o.kind==='chart-title').address.titleFormula,prefix+'$D$4');
    assert.equal(refs.find(o=>o.kind==='chart-series').address.valueFormula,prefix+'$D$5:$D$8');
    assert.equal(drawing(doc,id).chartPartPath,original);
    assert.equal(drawing(doc,target).chartPartPath,owned);
    assert.equal(drawing(doc,id).anchor.kind,'absolute');
    assert.equal(page(doc).partPath,originalPage);
    assert.equal(doc.ast().worksheets.has(id),false);
    assert.equal(agent(doc,'cell',dash,{cell:'B3'}).cell.value,prefix+'$C$4:$F$8');
    const link=agent(doc,'objects',dash).items.find(o=>o.kind==='hyperlink');
    assert.equal(link.location,prefix+'$C$4');
    assert.equal(link.display,prefix+'$C$4:$F$8');
    assert.equal(workChart(doc,dash).plots[0].series[0].values[0],first*2);
    for(const owner of [id,target]){
      const values=[first,12,9,15],row=series(doc,owner),chart=workChart(doc,owner);
      assert.deepEqual(row.values,values);
      assert.deepEqual(chart.plots[0].series[0].values,values);
      assert.equal(row.categoryFormula,prefix+'$C$5:$C$8');
      assert.equal(row.valueFormula,prefix+'$D$5:$D$8');
      assert.equal(chart.title,title);
      const xml=strFromU8(pkg[drawing(doc,owner).chartPartPath]);
      assert.ok(xml.includes('<c:v>'+title+'</c:v>'));
      const cache=xml.match(/<c:numCache>[\s\S]*?<\/c:numCache>/u)[0];
      assert.deepEqual([...cache.matchAll(/<c:v>([^<]+)<\/c:v>/gu)].map(m=>Number(m[1])),values);
    }
  });
  verify("Pier's data",'Flow rate',6);
  rename(b,source,changed);
  verify(changed,'Flow rate',6);
  const set=(cell,value)=>b.apply({kind:'sheet.setCell',sheet:source,cell,value});
  for(const change of [set('D5',130),set('D4','Level')]){
    assert.ok(change.changedParts.includes(original));
    assert.ok(change.changedParts.includes(owned));
  }
  verify(changed,'Level',130);
  for(const part of [originalPage,original,owned,drawing(b,id).drawingPartPath]){
    const validation=await b.validateSchema({part});
    assert.equal(validation.checkedParts,1,part);
    assert.equal(validation.invalidParts,0,JSON.stringify(validation.issues));
  }
  assert.ok(b.undo());
  assert.ok(b.undo());
  verify(changed,'Flow rate',6);
  assert.ok(b.redo());
  assert.ok(b.redo());
  verify(changed,'Level',130);
  copy(b,id,dash);
  roundtrip(b,122,doc=>{
    const clone=agent(doc,'objects',dash).items.find(o=>o.drawingKind==='chart'&&o.name==='Flow rate');
    assert.ok(clone);
    assert.ok(![original,owned].includes(clone.chartPartPath));
    const source=agent(doc,'object',dash,{query:clone.id}).items[0];
    assert.deepEqual(source.values,[130,12,9,15]);
    assert.equal(source.valueFormula,qualified(changed)+'$D$5:$D$8');
  });
});

test('C-103 renaming a dashboard source leaves user-written caption and unrelated literal alone',t=>{
  const b=start(t,122);
  const {source,dash}=dashboard(b);
  b.apply({kind:'sheet.setCell',sheet:dash,cell:'B3',value:'Retain survey note'});
  const literal=qualified("Pier's data")+'$C$4:$F$8';
  b.apply({kind:'sheet.setCell',sheet:dash,cell:'R3',value:literal});
  rename(b,source,'New data');
  roundtrip(b,122,doc=>{
    assert.equal(agent(doc,'cell',dash,{cell:'B3'}).cell.value,'Retain survey note');
    assert.equal(agent(doc,'cell',dash,{cell:'R3'}).cell.value,literal);
    assert.equal(agent(doc,'objects',dash).items.find(o=>o.kind==='hyperlink').location,"'New data'!$C$4");
  });
});

test('C-103 copying then relocating a chart clones nested chartUserShapes, deleting the page releases only its dependencies',t=>{
  const b=start(t,94);
  const source=sheets(b)[1].id;
  const destination=sheets(b)[0].id;
  const sourceDrawing=drawing(b,source);
  const original=agent(b,'object',source,{query:sourceDrawing.id}).chart.userShapes;
  assert.equal(original.part,'xl/drawings/charts/chart-callouts.xml');
  const before=unzipSync(b.serialize());
  copy(b,source,destination);
  const cloned=drawing(b,destination);
  const annotation=agent(b,'object',destination,{query:cloned.id}).chart.userShapes;
  assert.notEqual(cloned.chartPartPath,sourceDrawing.chartPartPath);
  assert.notEqual(annotation.part,original.part);
  assert.deepEqual(annotation.items,original.items);
  move(b,destination,'Callouts');
  const own=page(b);
  const dependency=drawing(b,own.id);
  const verify=present=>roundtrip(b,94,(doc,pkg)=>{
    assert.equal(Boolean(page(doc)),present);
    for(const p of [own.partPath,annotation.part,cloned.chartPartPath,dependency.drawingPartPath])assert.equal(Boolean(pkg[p]),present,p);
    assert.deepEqual(pkg[original.part],before[original.part]);
    assert.deepEqual(agent(doc,'object',source,{query:sourceDrawing.id}).chart.userShapes,original);
    if(!present)return;
    assert.equal(drawing(doc,own.id).chartPartPath,cloned.chartPartPath);
    assert.deepEqual(agent(doc,'object',own.id,{query:dependency.id}).chart.userShapes,annotation);
    assert.deepEqual(pkg[annotation.part],pkg[original.part]);
  });
  verify(true);
  b.apply({kind:'workbook.deleteSheet',sheetId:own.id});
  verify(false);
  assert.ok(b.undo());
  verify(true);
  assert.ok(b.redo());
  verify(false);
});

test('C-103 chart sheets and copies retain the source sheet scoped name after its owner is renamed',t=>{
  const b=start(t,120);
  const source=named(b,'Local readings').id;
  const dest=named(b,'Field notes').id;
  b.apply({kind:'workbook.upsertDefinedName',scopeSheetId:source,name:'Pressure',formula:"'Local readings'!$B$4:$B$6"});
  b.apply({kind:'workbook.upsertDefinedName',scopeSheetId:dest,name:'Pressure',formula:"'Local readings'!$A$4:$A$6"});
  b.apply({kind:'sheet.updateChartSeries',sheetId:source,drawingId:drawing(b,source).id,seriesIndex:0,valuesFormula:'Pressure'});
  copy(b,source,dest);
  move(b,source,'Pressure');
  const standalone=page(b).id;
  const next="Oak's quay";
  rename(b,source,next);
  const change=b.apply({kind:'sheet.setCell',sheet:source,cell:'B5',value:133});
  for(const owner of [standalone,dest])assert.ok(change.changedParts.includes(drawing(b,owner).chartPartPath),owner);
  roundtrip(b,120,doc=>{
    for(const owner of [standalone,dest]){
      assert.equal(series(doc,owner).valueFormula,qualified(next)+'Pressure');
      assert.deepEqual(series(doc,owner).values,[12,133,18]);
      assert.deepEqual(workChart(doc,owner).plots[0].series[0].values,[12,133,18]);
    }
  });
});

test('C-103 dashboard caption without display metadata upgrades only on a complete generated layout',t=>{
  const b=start(t,122);
  const {source,dash}=dashboard(b);
  const parts=unzipSync(b.serialize());
  const dashboardPart=named(b,'Dashboard').partPath;
  const legacy=strFromU8(parts[dashboardPart]).replace(/ display="[^"]+"/u,'');
  assert.ok(!legacy.includes(' display='));
  for(const intact of [true,false]){
    parts[dashboardPart]=strToU8(intact?legacy:legacy.replace('B1:M2','B1:M1'));
    const book=start(t,122,zipSync(parts));
    rename(book,source,'Estuary');
    roundtrip(book,122,doc=>{
      const caption=agent(doc,'cell',dash,{cell:'B3'}).cell.value;
      assert.equal(caption,qualified(intact?'Estuary':"Pier's data")+'$C$4:$F$8');
    });
  }
});
