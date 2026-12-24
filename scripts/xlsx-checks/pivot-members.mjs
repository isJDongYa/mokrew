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
import { test } from 'node:test';
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync,zipSync,strFromU8,strToU8 } from 'fflate';
import { createXlsxDocumentSession as open, createEmptyXlsxDocumentSession as blank } from '../xlsx-session.mjs';

const checkFiles = documentCheck('xlsx', 'pivot-members');

const fixtures=checkFiles.fixtures;
const source='workbook:sheet:1',port='workbook:sheet:2',shift='workbook:sheet:3';
const harbor='xlsx-117-shared-harbor-pivot.xlsx';
const fixture=(t,file=harbor)=>{
  const s=open(file,readFileSync(join(fixtures,file)),{preview:false});
  t.after(()=>s.close());
  return s;
};
const catalog=s=>s.ast().workbook.advancedData;
const cache=s=>catalog(s).pivotCacheDefinitions[0];
const report=(s,sheetId=port,cell='A3')=>s.readWorkbookView({view:'pivotRevision',sheetId,cell});
const status=s=>report(s,source,'H3');
const grid=(s,cell,value)=>s.apply({kind:'sheet.setCell',sheet:source,cell,value});
const pivot=(s,sheetId)=>catalog(s).pivotTables.find(item=>item.sourcePart===s.ast().worksheets.get(sheetId).partPath);
const details=(s,sheetId)=>s.readWorkbookView({view:'xlsx-agent-ast',
  selector:{scope:'object',sheetId,query:pivot(s,sheetId).id}}).xlsx;
const labels=(s,sheetId)=>s.readWorkbookView({view:'pivotFieldFilter',sheetId,pivotId:pivot(s,sheetId).id}).fields;
const apply=(s,sheetId,name,fields={})=>s.apply({kind:'sheet.'+name,sheetId,pivotId:pivot(s,sheetId).id,...fields});
const patch=(s,fields)=>apply(s,port,'revisePivotFields',{rowField:0,columnField:null,valueField:3,subtotal:'sum',presentation:fields});
const refresh=(s,sheetId=port)=>apply(s,sheetId,'refreshPivotCache');
const update=(s,fields={},subtotal='sum')=>apply(s,source,'revisePivotFields',
  {rowField:0,columnField:1,valueField:2,subtotal,presentation:fields});
const values=(s,sheetId,...refs)=>refs.map(cell=>s.readWorkbookView({view:'xlsx-agent-ast',selector:{scope:'cell',sheetId,cell}}).xlsx.cell.value);
const assertSafe=(s,operation,error)=>{
  const before=Buffer.from(s.serialize()),revision=s.state().revision;
  assert.throws(operation,error);
  assert.equal(s.state().revision,revision);
  assert.deepEqual(Buffer.from(s.serialize()),before);
};
async function round(s,assertions,baseline=[]){
  assertions(s);
  for(const mode of ['incremental','full']){
    const bytes=s.compile({mode}).bytes;
    const next=open('independent.xlsx',bytes,{preview:false});
    try{
      assertions(next,unzipSync(bytes),mode);
      const schema=await next.validateSchema({});
      assert.deepEqual(schema.issues,baseline);
      assert.equal(schema.invalidParts,new Set(baseline.map(issue=>issue.part)).size);
    }finally{next.close()}
  }
}
function sample(t,strict=false) {
  const s=blank('Mixed.xlsx',{preview:false});
  t.after(()=>s.close());
  if(strict)s.apply({kind:'document.setConformance',conformance:'strict'});
  s.apply({kind:'sheet.setRange',sheet:source,startCell:'A1',values:[
    ['Zone','Stop','Amount','Shift','Day'],
    ['North','Gate 1',10,'AM',null],['North','Gate 1',30,'AM',null],['North','Gate 2',5,'PM',null],
    ['South','Gate 1',20,'AM',null],['South','Gate 2',null,'AM',null],[null,'Gate 2',7,'AM',null],
    ['North',null,9,'AM',null],['South','Gate 1',3,null,null],
  ]});
  for(let i=2;i<=9;i++)s.apply({kind:'sheet.setTypedCell',sheetId:source,cell:'E'+i,
    content:{kind:'date',iso:'2024-0'+(1+i%2)+'-0'+i+'T00:00:00'}});
  const input={sheetId:source,sourceSheetId:source,range:'A1:E9',rowField:0,columnField:1,valueField:2,
    destination:'H3',name:'Mixed',subtotal:'sum'};
  const preview=s.readWorkbookView({view:'pivotPlan',...input});
  assert.deepEqual(preview.rows.at(-1).map(v=>v.value),['Grand Total',9,63,12,84]);
  s.apply({kind:'sheet.createPivotTable',...input});
  return s;
}

for(const strict of [false,true])test('C-088 mixed source, row/column margins, page field, dates and zeros · '+(strict?'Strict':'Transitional'),async t=>{
  const s=sample(t,strict);
  const identity=doc=>{
    const record=cache(doc);
    assert.equal(record.source.reference,'A1:E9');
    assert.equal(record.source.sheetName,doc.ast().worksheets.get(source).name);
    assert.equal(record.records.rows.length,8);
    assert.deepEqual(record.records.rows[0],['North','Gate 1',10,'AM','2024-01-02T00:00:00']);
    assert.deepEqual(record.records.rows[4],['South','Gate 2',null,'AM','2024-01-06T00:00:00']);
    assert.deepEqual(record.fields[4].sharedItemTypes,Array(8).fill('d'));
    assert.equal(details(doc,source).freshness,'current');
    assert.deepEqual(status(doc).dateFields,[4]);
    assert.deepEqual([status(doc).rows,status(doc).columns,status(doc).values],[0,1,2]);
  };
  await round(s,doc=>{
    identity(doc);
    assert.deepEqual(values(doc,source,'J6','K7','L5','L6','L7','I8','J8','K8','L8'),[40,0,7,54,23,9,63,12,84]);
    assert.deepEqual(values(doc,source,'I4','H5'),['(blank)','(blank)']);
  });
  update(s,{rowSort:'descending',columnSort:'ascending',filter:3,selected:1});
  await round(s,(doc,parts)=>{
    identity(doc);
    assert.deepEqual(values(doc,source,'H2','I2','H5','H6','H7'),['Shift','AM','South','North','(blank)']);
    assert.deepEqual(values(doc,source,'J5','J6','L5','L6','L7','I8','J8','K8','L8'),[20,40,20,49,7,9,60,7,76]);
    assert.deepEqual(pivot(doc,source).pageFields.map(p=>[p.field,p.selected]),[[3,1]]);
    assert.equal(status(doc).presentation.rowSort,'descending');
    assert.equal(status(doc).presentation.columnSort,'ascending');
    if(parts){
      const xml=strFromU8(parts[pivot(doc,source).partPath]);
      assert.match(xml,/sortType="descending"/u);
      assert.match(xml,/sortType="ascending"/u);
    }
  });
  update(s,{filter:3,selected:0});
  assert.deepEqual(values(s,source,'I2','H5','J6'),['(空白)','South',3]);
  assert.ok(s.undo());assert.equal(values(s,source,'L8')[0],76);
  assert.ok(s.redo());assert.equal(values(s,source,'J6')[0],3);
  update(s,{filter:3,selected:null},'average');
  assert.deepEqual(values(s,source,'J5','J6','L8'),[11.5,20,12]);
  update(s,{},'countNums');
  assert.deepEqual(values(s,source,'J5','J6','L8'),[2,2,7]);
  assertSafe(s,()=>update(s,{rowSort:'invalid'}),/排序/u);
});

test('C-089 shared page and axis members keep their identities through refresh; detach both before removing the cache',async t=>{
  const s=fixture(t);
  const freshness=(doc,state)=>assert.deepEqual([details(doc,port).freshness,details(doc,shift).freshness],[state,state]);
  const detach=sheetId=>apply(s,sheetId,'setPivotOptions',{remove:true});
  const remove=()=>s.apply({kind:'workbook.removePivotCache',cacheId:1});
  const reject=()=>assertSafe(s,remove,/still referenced/u);
  const parts=[cache(s).partPath,cache(s).records.partPath,...catalog(s).pivotTables.map(x=>x.partPath)];
  assert.deepEqual(catalog(s).pivotTables.map(x=>x.cacheId),[1,1]);
  freshness(s,'current');
  patch(s,{filter:2,selected:1});
  assert.deepEqual(values(s,port,'B2','B6'),['Dusk',160]);
  grid(s,'C2','Afternoon');
  await round(s,doc=>freshness(doc,'stale'));
  refresh(s,shift);
  await round(s,doc=>{
    freshness(doc,'current');
    assert.deepEqual(cache(doc).fields[2].sharedItems,['Afternoon','Dawn','Dusk']);
    assert.equal(report(doc).presentation.selected,2);
    assert.deepEqual(values(doc,port,'B2','B6'),['Dusk',160]);
    assert.deepEqual(values(doc,shift,'B4','B5','B6','B7'),[10,40,160,210]);
  });
  assert.ok(s.undo());freshness(s,'stale');assert.ok(s.redo());freshness(s,'current');
  apply(s,port,'filterPivotField',{filters:[{field:0,items:[0]}]});
  grid(s,'A4','East');
  grid(s,'D6',55);
  refresh(s);
  await round(s,doc=>{
    freshness(doc,'current');
    assert.deepEqual(labels(doc,port)[0].items.map(i=>[i.label,i.selected]),[['East',false],['North',true],['South',false]]);
    assert.deepEqual(values(doc,port,'B2','A4','B4','B5'),['Dusk','North',55,55]);
    assert.deepEqual(values(doc,shift,'B4','B5','B6','B7'),[10,40,165,215]);
    assert.equal(cache(doc).records.rows[4][3],55);
  });
  reject();
  detach(port);
  reject();
  await round(s,doc=>{
    assert.equal(catalog(doc).pivotTables.length,1);
    assert.equal(details(doc,shift).freshness,'current');
    assert.equal(values(doc,shift,'B7')[0],215);
    assert.equal(values(doc,port,'A12')[0],'Retain this unrelated report note');
  });
  detach(shift);
  assert.equal(catalog(s).pivotCacheDefinitions.length,1);
  remove();
  await round(s,(doc,pkg)=>{
    assert.equal(catalog(doc).pivotTables.length,0);
    assert.equal(catalog(doc).pivotCacheDefinitions.length,0);
    assert.equal(values(doc,source,'D6')[0],55);
    if(pkg){
      for(const part of parts)assert.ok(!(part in pkg));
      assert.ok(!Object.keys(pkg).some(name=>/^xl\/pivot(Cache|Tables)\//u.test(name)));
      assert.doesNotMatch(strFromU8(pkg['xl/workbook.xml']),/<pivotCaches?\b/u);
      assert.doesNotMatch(strFromU8(pkg['[Content_Types].xml']),/pivotCache|pivotTable/u);
    }
  });
  assert.ok(s.undo());assert.equal(cache(s).cacheId,1);
  assert.ok(s.undo());assert.equal(values(s,shift,'B7')[0],215);
  reject();
});

test('C-089 page field points into its own item list even when the cache is in another order',async t=>{
  const s=fixture(t);
  patch(s,{filter:2,selected:1});
  const pkg=unzipSync(s.compile({mode:'full'}).bytes),part=pivot(s,port).partPath;
  // This fixture puts Dusk first in the pivot field while keeping Dawn first in the cache.
  const page=strFromU8(pkg[part]).replace(/(<pivotField [^>]*axis="axisPage"[^>]*><items count="2">)<item x="0"\/><item x="1"\/>/u,
    '$1<item x="1"/><item x="0"/>').replace(/(<pageField [^>]*item=")1"/u,'$10"');
  pkg[part]=strToU8(page);
  const doc=open('page-items.xlsx',zipSync(pkg),{preview:false});
  t.after(()=>doc.close());
  assert.equal(pivot(doc,port).pageFields[0].selected,0);
  assert.equal(pivot(doc,port).fields[2].items[0].cacheIndex,1);
  assert.equal(report(doc).presentation.selected,1);
  refresh(doc,shift);
  await round(doc,after=>{
    assert.deepEqual(values(after,port,'B2','B6'),['Dusk',160]);
    const table=pivot(after,port),ordinal=table.pageFields[0].selected;
    assert.equal(cache(after).fields[2].sharedItems[table.fields[2].items[ordinal].cacheIndex],'Dusk');
  });
});

test('C-089 disappearing selection stops the entire refresh and allows an explicit reset',async t=>{
  const s=fixture(t);
  patch(s,{filter:2,selected:1});
  for(const row of [4,5,6,7])grid(s,'C'+row,'Dawn');
  assertSafe(s,()=>refresh(s,shift),/报表筛选项已不存在/u);
  assert.deepEqual(values(s,port,'B2','B6'),['Dusk',160]);
  assert.equal(details(s,shift).freshness,'stale');
  patch(s,{selected:null});
  refresh(s,shift);
  await round(s,doc=>{
    assert.equal(details(doc,shift).freshness,'current');
    assert.deepEqual(values(doc,port,'B2','B6'),['(全部)',210]);
    assert.deepEqual(cache(doc).fields[2].sharedItems,['Dawn']);
  });
});

test('C-090 value display uses the selected cache member after sorting, filtering and a dictionary reorder',async t=>{
  const s=fixture(t);
  const modes={normal:[130,80,210],percentOfTotal:[130/210,80/210,1],percentOfRow:[1,1,1],
    percentOfCol:[130/210,80/210,1],index:[1,1,1],difference:[0,-50,null],
    percent:[1,80/130,null],percentDiff:[0,-50/130,null],runTotal:[130,210,null]};
  for(const [showDataAs,expected] of Object.entries(modes)){
    patch(s,{rowSort:'descending',showDataAs,baseField:0,baseItem:1});
    await round(s,doc=>{
      assert.equal(report(doc).presentation.showDataAs,showDataAs);
      assert.deepEqual(values(doc,port,'A4','A5'),['South','North']);
      const results=values(doc,port,'B4','B5','B6');
      for(const [i,n] of expected.entries()){
        if(n===null)assert.equal(results[i],null);
        else assert.ok(Math.abs(results[i]-n)<1e-12,showDataAs+' '+i);
      }
    });
  }
  for(const [baseItem,expected] of [[1048828,[null,-50,null]],[1048829,[50,null,null]]]){
    patch(s,{showDataAs:'difference',baseField:0,baseItem});
    await round(s,doc=>{
      assert.equal(pivot(doc,port).dataFields[0].baseItem,baseItem);
      assert.deepEqual(values(doc,port,'B4','B5','B6'),expected);
    });
  }
  patch(s,{showDataAs:'difference',baseField:0,baseItem:1});
  grid(s,'A2','East');
  refresh(s,shift);
  await round(s,doc=>{
    const table=pivot(doc,port);
    assert.equal(table.dataFields[0].baseItem,0);
    assert.equal(table.fields[0].items[0].cacheIndex,2);
    assert.equal(report(doc).presentation.baseItem,2);
    assert.deepEqual(values(doc,port,'A4','A5','A6','B4','B5','B6'),['South','North','East',0,-60,-120]);
  });
  assertSafe(s,()=>apply(s,port,'filterPivotField',{filters:[{field:0,items:[0,1]}]}),/基准项/u);
  apply(s,port,'filterPivotField',{filters:[{field:0,items:[1,2]}]});
  await round(s,doc=>assert.deepEqual(values(doc,port,'A4','A5','B4','B5'),['South','North',0,-60]));
});

for(const strict of [false,true])test('C-090 hierarchy, child rows, group and grand totals · '+(strict?'Strict':'original'),async t=>{
  const s=fixture(t,'xlsx-61-pivot-layout-groups-and-shared-cache.xlsx');
  const dates=new Map(['incremental','full'].map(mode=>[mode,unzipSync(s.compile({mode}).bytes)['xl/worksheets/sheet2.xml']]));
  if(strict)s.apply({kind:'document.setConformance',conformance:'strict'});
  const baseline=(await s.validateSchema({})).issues;
  // The unmodified Transitional source already has four t="d" dates.
  assert.equal(baseline.length,strict?0:4);
  for(const issue of baseline){
    assert.equal(issue.part,'xl/worksheets/sheet2.xml');
    assert.match(issue.detail,/attribute 't'.*value 'd'/u);
  }
  const check=verify=>round(s,(doc,parts,mode)=>{
    if(!strict&&parts)assert.deepEqual(parts['xl/worksheets/sheet2.xml'],dates.get(mode));
    verify(doc);
  },baseline);
  const fold=collapsed=>apply(s,shift,'setPivotGroupCollapsed',{rowIndex:0,collapsed});
  const read=doc=>values(doc,shift,'B5','C5','B6','C6','B7','C7','B8','C8','B9','C9');
  const original=['East',300,'Core',300,'North',450,'Special',450,'Grand Total',750];
  assert.deepEqual(read(s),original);
  fold(true);
  await check(doc=>{
    assert.equal(pivot(doc,shift).fields[0].items[0].detailsHidden,true);
    assert.deepEqual(read(doc),['East',300,'North',450,'Special',450,'Grand Total',750,null,null]);
  });
  fold(false);
  await check(doc=>assert.deepEqual(read(doc),original));
  apply(s,shift,'filterPivotField',{filters:[{field:0,items:[1]}]});
  await check(doc=>assert.deepEqual(read(doc).slice(0,6),['North',450,'Special',450,'Grand Total',450]));
});

test('C-090 calculated field with empty categories on both axes retains independent totals',async t=>{
  const s=sample(t);
  update(s,{rowSort:'descending'});
  const calculate=formula=>apply(s,source,'setPivotCalculation',{mode:'field',name:'Doubled',formula});
  assertSafe(s,()=>calculate('UnknownField*2'),/未知/u);
  calculate('Amount*2');
  await round(s,doc=>{
    assert.equal(details(doc,source).freshness,'current');
    assert.equal(cache(doc).fields.at(-1).formula,'Amount*2');
    assert.deepEqual(values(doc,source,'H3','I4','H7'),['Doubled','(blank)','(blank)']);
    assert.deepEqual(values(doc,source,'J5','I6','J6','K6','K7','L5','L6','L7','I8','J8','K8','L8'),
      [46,18,80,10,14,46,108,14,18,126,24,168]);
  });
  calculate('Amount*3');
  assert.equal(values(s,source,'L8')[0],252);
  assert.ok(s.undo());assert.equal(values(s,source,'L8')[0],168);
  assert.ok(s.redo());assert.equal(values(s,source,'L8')[0],252);
  grid(s,'C2',21);assert.equal(details(s,source).freshness,'stale');
});

test('rebuilt report completes implicit subtotal items without moving selected or hidden members',t=>{
  const s=fixture(t,'xlsx-58-pivot-report-formulas.xlsx');
  const before=pivot(s,shift);
  const priorCache=cache(s);
  const fields=before.fields.filter(f=>f.axis);
  assert.equal(fields.length,4);
  assert.ok(fields.every(f=>f.defaultSubtotal&&f.items.length===2&&f.items.every(i=>i.kind==='data')));
  const verify=doc=>{
    const report=pivot(doc,shift);
    assert.deepEqual(report.pageFields,before.pageFields);
    assert.deepEqual(report.dataFields,before.dataFields);
    assert.deepEqual(cache(doc),priorCache);
    for(const field of fields){
      const current=report.fields[field.index].items;
      assert.deepEqual(current.map(i=>i.kind),['data','data','default']);
      const identity=items=>items.slice(0,2).map(({cacheIndex,hidden})=>[cacheIndex,hidden]);
      assert.deepEqual(identity(current),identity(field.items));
    }
    assert.equal(values(doc,shift,'B2')[0],'North');
  };
  const originals=new Map(['incremental','full'].map(mode=>[mode,unzipSync(s.compile({mode}).bytes)]));
  const fold=collapsed=>apply(s,shift,'setPivotGroupCollapsed',{rowIndex:1,collapsed});
  fold(true);
  verify(s);
  assert.ok(s.undo());
  assert.deepEqual(pivot(s,shift),before);
  assert.ok(s.redo());
  verify(s);
  fold(false);
  verify(s);
  for(const mode of ['incremental','full']){
    const {bytes}=s.compile({mode});
    const original=originals.get(mode),saved=unzipSync(bytes);
    for(const name of Object.keys(original).filter(n=>n.startsWith('xl/pivotCache/')||n.includes('echoInkPivot502')))
      assert.deepEqual(saved[name],original[name],name);
    const again=open('saved.xlsx',bytes);
    try {
      verify(again);
      apply(again,shift,'setPivotGroupCollapsed',{rowIndex:1,collapsed:true});
      verify(again);
    } finally {again.close();}
  }
});
