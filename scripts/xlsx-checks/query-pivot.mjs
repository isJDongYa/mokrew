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
import {test} from 'node:test';
import assert from 'node:assert/strict';
import {strFromU8,strToU8,unzipSync,zipSync} from 'fflate';
import { createEmptyXlsxDocumentSession as blank, createXlsxDocumentSession as open } from '../xlsx-session.mjs';

const file='query-pivot.xlsx',first='workbook:sheet:1';
const values=[['Valve','Flow','Stage'],['Oak',10,'Morning'],['Cedar',330,'Afternoon'],
  ['Pine',30,'Morning'],['Maple',40,'Evening'],['Spare',55,'Afternoon']];
const spec=JSON.stringify({version:1,kind:'workbook',name:'bxgrp16out.xlsx',sheet:'Station values',
  columns:[0,1,2],header:2,encoding:'auto',delimiter:'auto',steps:[]});
const connect=(name='Station values',recipe=spec)=>({kind:'workbook.importDelimitedSheet',name,values,
  localQuery:{name,spec:recipe,onlyConnection:true}});
const pivot=(fields={})=>({kind:'sheet.createPivotTable',sheetId:first,range:'A1:C6',
  name:'',rowField:2,columnField:null,valueField:1,subtotal:'sum',destination:'A1',querySource:{spec,values},...fields});
const batch=(...commands)=>({kind:'document.batch',commands});
const added={kind:'workbook.addSheet',name:'Report',position:0};
const names=doc=>doc.ast().workbook.sheets.map(s=>s.name);
const read=(doc,sheetId,cell)=>doc.readWorkbookView({view:'xlsx-agent-ast',selector:{scope:'cell',sheetId,cell}}).xlsx.cell.value;
const summary=(doc,sheetId)=>[1,2,3,4,5].map(row=>['A','B'].map(column=>read(doc,sheetId,column+row)));
function refused(doc,command,message){
  const before=doc.ast(),bytes=doc.serialize();
  assert.throws(()=>doc.apply(command),message);
  assert.equal(doc.ast(),before);
  assert.deepEqual(doc.serialize(),bytes);
}
function check(doc){
  const book=doc.ast().workbook;
  assert.deepEqual(names(doc),['Report','Sheet1']);
  assert.equal(book.connections.length,1);
  const connection=book.connections[0];
  assert.equal(connection.localSpec,spec);
  const {pivotTables,pivotCacheDefinitions}=book.advancedData;
  assert.equal(pivotTables.length,1);assert.equal(pivotCacheDefinitions.length,1);
  const [report]=pivotTables,[cache]=pivotCacheDefinitions;
  assert.equal(report.cacheId,cache.cacheId);
  assert.equal(report.cachePartPath,cache.partPath);
  assert.equal(report.location.reference,'A1:B5');
  assert.equal(report.layout.mode,'outline');
  assert.equal(report.name,'数据透视表1');
  assert.equal(report.dataCaption,'值');
  assert.equal(report.dataFields[0].name,'求和项:Flow');
  assert.deepEqual(cache.source,{kind:'external',connectionId:connection.connectionId});
  assert.deepEqual(cache.fields.map(f=>f.name),values[0]);
  assert.equal(cache.recordCount,5);assert.equal(cache.records.count,5);
  assert.deepEqual(summary(doc,book.sheets[0].id),[['Stage','求和项:Flow'],['Afternoon',385],['Evening',40],['Morning',40],['总计',465]]);
}

test('U-G42 a native query PivotTable keeps an external cache and no worksheet copy of the input',async()=>{
  const doc=blank(file,{preview:false});
  try{
    doc.apply(batch(connect(),added,pivot({sheetId:'@new:Report'})));
    check(doc);
    assert.ok(doc.undo());assert.deepEqual(names(doc),['Sheet1']);
    assert.equal(doc.ast().workbook.connections?.length??0,0);
    assert.ok(doc.redo());check(doc);
    for(const mode of ['full','incremental']){
      const bytes=doc.compile({mode}).bytes;
      const zip=unzipSync(bytes);
      assert.ok(!Object.keys(zip).some(p=>/\/(?:tables|queryTables)\//u.test(p)));
      const {pivotTables:[report],pivotCacheDefinitions:[cache]}=doc.ast().workbook.advancedData;
      const xml=part=>strFromU8(zip[part]);
      assert.match(xml(cache.partPath),/<cacheSource type="external" connectionId="1"\/>/u);
      assert.doesNotMatch(xml(cache.partPath),/worksheetSource/u);
      assert.equal((xml(cache.records.partPath).match(/<x v="/gu)??[]).length,15);
      assert.match(xml(report.partPath),/grandTotalCaption="总计"/u);
      assert.match(xml(report.partPath),/PivotStylePreset2_Accent1/u);
      const after=open(file,bytes,{preview:false});
      try{
        check(after);
        const validation=await after.validateSchema({});
        assert.equal(validation.invalidParts,0,JSON.stringify(validation.issues));
        refused(after,{kind:'workbook.removeConnection',connectionId:1},/still referenced/u);
      }finally{after.close()}
    }
  }finally{doc.close()}
});

test('a profiled query pivot uses one connection and no worksheet source', () => {
  const argumentProfile='columnField=null,destination=string,name=string,querySource=object,range=area,rowField=number,sheetId=string,subtotal=string,valueField=number';
  const recipe = pivot({commandVersion:1, requires:['argumentProfiles'], argumentProfile});
  const doc = blank(file,{preview:false});
  try {
    refused(doc,batch(connect(),{...recipe,sourceSheetId:first}),/sourceSheetId/u);
    refused(doc,batch(connect(),{...recipe,querySource:undefined}),/querySource/u);
    doc.apply(batch(connect(), recipe));
    const [cache]=doc.ast().workbook.advancedData.pivotCacheDefinitions;
    assert.equal(cache.source.connectionId,1);
  } finally { doc.close() }
});

test('U-G42 rejects invalid query projections, collisions and ambiguous ownership atomically',()=>{
  const doc=blank(file,{preview:false});
  try{
    refused(doc,pivot(),/本地查询连接/u);
    refused(doc,batch(connect(),connect('Another copy'),pivot()),/多个连接/u);
    refused(doc,batch(connect(),pivot({sheetId:'@new:Sheet1'})),/新建/u);
    refused(doc,batch(connect(),added,pivot({sheetId:'@new:Report',valueField:2})),/different fields/u);
    refused(doc,batch(connect(),pivot({range:'A1:B6'})),/字段数/u);
    refused(doc,batch(connect(),pivot({range:'A2:C7'})),/范围/u);
    refused(doc,batch(connect(),pivot({sourceSheetId:first})),/来源无效/u);
    refused(doc,batch(connect(),pivot({sourceSheetId:''})),/sourceSheetId/u);
    refused(doc,batch(connect(),pivot({sourceTableId:'table:1'})),/同时指定/u);
    for(const [at,invalid] of [[0,['Flow','flow','Stage']],[1,[true,1]],[1,['text','\u0000',false]]]){
      const broken=structuredClone(values);broken[at]=invalid;
      refused(doc,batch(connect(),pivot({querySource:{spec,values:broken}})),/字段|单元格/u);
    }
    doc.apply({kind:'sheet.setCell',sheet:first,cell:'B3',value:'keep'});
    refused(doc,batch(connect(),pivot()),/occupied/u);
    assert.equal(read(doc,first,'B3'),'keep');
    assert.equal(doc.ast().workbook.connections?.length??0,0);
  }finally{doc.close()}
});

test('U-G42 a matching table already owns its connection and a second pivot gets its own cache',()=>{
  const doc=blank(file,{preview:false});
  try{
    const source=connect('Data');
    source.localQuery.onlyConnection=false;
    doc.apply(source);
    refused(doc,pivot(),/本地查询连接/u);
    doc.apply(batch(connect('Pivot 1'),pivot()));
    doc.apply(batch(connect('Pivot 2'),pivot({destination:'E1',columnField:0,subtotal:'count'})));
    const {advancedData}=doc.ast().workbook;
    assert.deepEqual(advancedData.pivotCacheDefinitions.map(c=>c.source.connectionId),[2,3]);
    assert.equal(new Set(advancedData.pivotTables.map(t=>t.cacheId)).size,2);
    assert.equal(read(doc,first,'E1'),'计数项:Flow');
    assert.equal(read(doc,first,'K6'),5);
    const after=open(file,doc.serialize(),{preview:false});
    try{
      assert.deepEqual(after.ast().workbook.advancedData.pivotCacheDefinitions.map(c=>c.source.connectionId),[2,3]);
      assert.equal(read(after,first,'K6'),5);
    }finally{after.close()}
  }finally{doc.close()}
});

test('A worksheet-backed pivot still reads its cells and retains native captions and overlap protection',()=>{
  const doc=blank(file,{preview:false});
  try{
    doc.apply({kind:'sheet.setRange',sheet:first,startCell:'A1',values});
    const command=pivot({sourceSheetId:first});
    delete command.querySource;
    refused(doc,command,/overlaps its source range/u);
    doc.apply({...command,destination:'E1'});
    const after=open(file,doc.serialize(),{preview:false});
    try{
      const {pivotCacheDefinitions:[cache],pivotTables:[report]}=after.ast().workbook.advancedData;
      assert.equal(cache.source.kind,'worksheet');assert.equal(cache.source.reference,'A1:C6');
      assert.equal(report.layout.mode,'tabular');
      assert.equal(read(after,first,'F1'),'Sum of Flow');
      assert.equal(read(after,first,'E5'),'Grand Total');
      assert.equal(read(after,first,'F5'),465);
    }finally{after.close()}
  }finally{doc.close()}
});

function originalQuery(doc){
  const source=connect();
  source.localQuery.onlyConnection=false;
  source.values=values.map((row,i)=>i===2?['Cedar',20,'Afternoon']:row);
  doc.apply(source);
  return currentQuery(doc);
}
function currentQuery(doc){
  const row=doc.inspectPackage({view:'workbook-package',section:'data-sources'}).rows.find(item=>item.kind==='query');
  const sheetId=doc.ast().workbook.sheets.find(s=>s.name===row.sheet).id;
  const queryRelease={confirmed:true,spec:row.localSpec,part:row.part,range:row.reference,connectionId:Number(row.connection)};
  return {kind:'sheet.deleteTable',sheetId,queryRelease,commandVersion:1,requires:['argumentProfiles'],
    argumentProfile:'queryRelease=object,sheetId=string'};
}
const newName='Station values (2)';
const convert=(release,changes={})=>batch(release,{...added,name:newName},pivot({
  sheetId:'@new:'+newName,querySource:{spec:release.queryRelease.spec,values,connectionId:release.queryRelease.connectionId},
  ...changes,
}));
const columns=(doc,id)=>doc.ast().worksheets.get(id).columnRanges.map(c=>c.width);
const cell=(doc,id,ref)=>doc.ast().worksheets.get(id).cells.find(c=>c.reference===ref);
test('U-G44 output conversion shares the approved connection, clears only the old query, and keeps a single undo step',async()=>{
  const doc=blank(file,{preview:false});
  try{
    const release=originalQuery(doc),source=release.sheetId;
    const connectionId=release.queryRelease.connectionId;
    doc.apply(batch({kind:'sheet.setCell',sheet:source,cell:'D2',value:'unrelated'},
      {kind:'sheet.setCell',sheet:first,cell:'A1',value:'unchanged'}));
    const initial=doc.serialize();
    const verify=copy=>{
      assert.deepEqual(names(copy),[newName,'Station values','Sheet1']);
      const {workbook,worksheets}=copy.ast(),target=workbook.sheets[0].id;
      assert.equal(workbook.connections.length,1);
      assert.equal(workbook.connections[0].connectionId,connectionId);
      assert.equal(workbook.connections[0].localSpec,spec);
      assert.equal(workbook.advancedData.queryTables.length,0);
      assert.equal(worksheets.get(source).tables.length,0);
      assert.equal(workbook.definedNames.find(n=>n.scope.sheetId===source)?.name,'ExternalData_1');
      for(const col of 'ABC')for(let row=1;row<=6;row++)assert.ok(!cell(copy,source,col+row)?.content);
      assert.equal(read(copy,source,'D2'),'unrelated');assert.equal(read(copy,first,'A1'),'unchanged');
      assert.deepEqual(columns(copy,target),[10.7692307692308,13.3076923076923]);
      assert.deepEqual(summary(copy,target),[['Stage','求和项:Flow'],['Afternoon',385],['Evening',40],['Morning',40],['总计',465]]);
      assert.deepEqual(workbook.advancedData.pivotCacheDefinitions[0].source,{kind:'external',connectionId});
      assert.equal(workbook.advancedData.pivotCacheDefinitions[0].recordCount,5);
    };
    doc.apply(convert(release));verify(doc);
    assert.ok(doc.undo());
    // Undo deliberately reserves the newly allocated worksheet ID. All
    // other parts, including the query, dependencies and cells, are restored.
    const prior=unzipSync(initial),restored=unzipSync(doc.serialize());
    assert.match(strFromU8(restored['xl/workbook.xml']),/sheetIdentity[^>]*maximumId="3"/u);
    delete prior['xl/workbook.xml'];delete restored['xl/workbook.xml'];
    assert.deepEqual(restored,prior);
    assert.equal(read(doc,source,'B3'),20);
    assert.deepEqual(currentQuery(doc),release);
    assert.ok(doc.redo());verify(doc);
    for(const mode of ['incremental','full']){
      const bytes=doc.compile({mode}).bytes,copy=open(file,bytes,{preview:false});
      try{
        verify(copy);
        const parts=unzipSync(bytes),xml=part=>strFromU8(parts[part]);
        assert.ok(!Object.keys(parts).some(p=>/\/(?:tables|queryTables)\//u.test(p)));
        assert.doesNotMatch(xml('[Content_Types].xml'),/\.queryTable\+xml|\.table\+xml/u);
        assert.match(xml('xl/styles.xml'),/name="PivotStylePreset2_Accent1" table="0" count="10"/u);
        const definition=copy.ast().workbook.advancedData.pivotTables[0];
        assert.match(xml(definition.partPath),/pivotTableStyleInfo name="PivotStylePreset2_Accent1" showRowHeaders="1" showColHeaders="1"\/>/u);
        const schema=await copy.validateSchema({});
        assert.equal(schema.invalidParts,0,JSON.stringify(schema.issues));
      }finally{copy.close()}
    }
  }finally{doc.close()}
});

test('U-G44 refuses missing confirmation, stale bindings, occupied pivot output, dependent queries and structured references',()=>{
  const doc=blank(file,{preview:false});
  try{
    const release=originalQuery(doc);
    const changed=fields=>({...release,queryRelease:{...release.queryRelease,...fields}});
    for(const change of [{confirmed:false},{confirmed:'true'},{range:'A1:C5'},{part:'xl/unrelated.xml'},
      {connectionId:2},{spec:spec.replace('bxgrp16out','other')}]){
      refused(doc,convert(changed(change)),/确认|查询|来源/u);
    }
    refused(doc,convert(release,{querySource:{spec,values,connectionId:9}}),/查询连接/u);
    doc.apply({kind:'sheet.setCell',sheet:first,cell:'B3',value:13});
    refused(doc,batch(release,pivot({querySource:{spec,values,connectionId:1}})),/occupied/u);
    doc.apply({kind:'sheet.setCell',sheet:first,cell:'C4',value:null,formula:{kind:'normal',text:'SUM(Station_values[Flow])'}});
    refused(doc,convert(release),/公式/u);
    assert.ok(doc.undo());
    const range=JSON.stringify({...JSON.parse(spec),kind:'range',name:'Station_values',range:'A1:C6'});
    doc.apply(connect('Another query',range));
    refused(doc,convert(release),/其他本地查询/u);
    assert.ok(doc.undo());
    doc.apply({kind:'sheet.setProtection',sheetId:release.sheetId,protection:{sheet:true}});
    refused(doc,convert(release),/保护|protect/iu);
  }finally{doc.close()}
});

test('U-G44 switching to connection-only and relocating a table preserve its identity, updated steps and the unrelated cells',()=>{
  const doc=blank(file,{preview:false});
  try{
    const request=originalQuery(doc),connectionId=request.queryRelease.connectionId;
    const next=JSON.stringify({...JSON.parse(spec),steps:[{kind:'sort',column:'Flow',descending:false}]});
    const release={...request,queryRelease:{...request.queryRelease,spec:next}};
    const localQuery={name:'Station values',spec:next,connectionId};
    doc.apply(release);
    const empty=open(file,doc.compile({mode:'full'}).bytes,{preview:false});
    try{
      const records=empty.inspectPackage({view:'workbook-package',section:'data-sources'}).rows;
      assert.equal(records.length,1);assert.equal(records[0].kind,'connection');
      assert.equal(records[0].localSpec,next);assert.equal(Number(records[0].connection),connectionId);
      assert.ok(!cell(empty,request.sheetId,'A1')?.content);
    }finally{empty.close()}
    assert.ok(doc.undo());
    const sorted=[values[0],...values.slice(1).sort((a,b)=>a[1]-b[1])];
    doc.apply(batch(release,{kind:'workbook.importDelimitedSheet',name:newName,values:sorted,localQuery}));
    assert.equal(currentQuery(doc).queryRelease.connectionId,connectionId);
    assert.equal(doc.ast().workbook.connections.length,1);
    assert.equal(read(doc,currentQuery(doc).sheetId,'B3'),30);
    assert.ok(doc.undo());
    const set={kind:'sheet.setRange',sheet:first,startCell:'F2',values:sorted};
    const add={kind:'sheet.addTable',sheetId:first,range:'F2:H7',columns:values[0],localQuery};
    refused(doc,batch(release,set,{...add,localQuery:{...localQuery,connectionId:22}}),/连接/u);
    doc.apply(batch(release,set,add));
    const copy=open(file,doc.compile({mode:'incremental'}).bytes,{preview:false});
    try{
      assert.equal(currentQuery(copy).sheetId,first);
      assert.equal(currentQuery(copy).queryRelease.range,'F2:H7');
      assert.equal(currentQuery(copy).queryRelease.connectionId,connectionId);
      assert.equal(currentQuery(copy).queryRelease.spec,next);
      assert.equal(copy.ast().workbook.connections.length,1);
      assert.equal(read(copy,first,'G4'),30);
      assert.ok(!cell(copy,request.sheetId,'A1')?.content);
    }finally{copy.close()}
  }finally{doc.close()}
});

test('U-G44 a query PivotTable may be saved empty and configured from its native cache after reopen',async()=>{
  let doc=blank(file,{preview:false});
  try{
    doc.apply(batch(connect(),added,pivot({sheetId:'@new:Report',querySource:{spec,values,blank:true}})));
    const sheetId=doc.ast().workbook.sheets[0].id;
    const report=()=>doc.ast().workbook.advancedData.pivotTables[0];
    const revise=(row,value,column=null,subtotal='sum')=>({kind:'sheet.revisePivotFields',sheetId,pivotId:report().id,
      queryFields:{row,column,value,subtotal,digest:readPivot().digest}});
    const checkpoint=async(range,axes,measures)=>{
      const before=report().id;
      const bytes=doc.compile({mode:'incremental'}).bytes;
      const next=open(file,bytes,{preview:false});
      doc.close();doc=next;
      assert.equal(report().id,before);
      assert.equal(report().location.reference,range);
      assert.deepEqual(report().rowAxis.fields,axes);
      assert.deepEqual(report().dataFields.map(f=>f.field),measures);
      assert.equal(doc.ast().workbook.advancedData.pivotCacheDefinitions.length,1);
      const validation=await doc.validateSchema({});
      assert.equal(validation.invalidParts,0,JSON.stringify(validation.issues));
    };
    await checkpoint('A1:C18',[],[]);
    const readPivot=()=>doc.readWorkbookView({view:'pivotRevision',sheetId,cell:report().location.reference.split(':')[0]});
    assert.deepEqual(readPivot().fields.map(f=>[f.name,f.numeric]),[['Valve',false],['Flow',true],['Stage',false]]);
    refused(doc,revise(2,2),/different fields/u);
    refused(doc,revise(2,8),/字段/u);
    const old=revise(2,1);
    const missing=structuredClone(old);delete missing.queryFields.digest;
    refused(doc,missing,/缓存或布局/u);
    const cachePart=doc.ast().workbook.advancedData.pivotCacheDefinitions[0].partPath;
    for(const [path,what,replacement,reason] of [
      [cachePart,'saveData="1"','saveData="1" invalid="1"',/重新选择本地/u],
      [cachePart,'saveData="1"','saveData="1" refreshOnLoad="1"',/重新选择本地/u],
      [cachePart,'name="Stage"','name="Other"',/缓存或布局/u],
      ['xl/connections.xml',/<extLst>[\s\S]*<\/extLst>/u,'<dbPr connection="external-only" command="sample"/>',/重新选择本地/u],
    ]){
      const zip=unzipSync(doc.serialize()),xml=strFromU8(zip[path]);
      const updated=xml.replace(what,replacement);assert.notEqual(updated,xml);
      zip[path]=strToU8(updated);
      const other=open(file,zipSync(zip),{preview:false});
      try{
        const view=other.readWorkbookView({view:'pivotRevision',sheetId,cell:'A1'});
        if(path==='xl/connections.xml'||replacement.includes('="1"'))assert.ok(view.error);
        refused(other,old,reason);
      }finally{other.close()}
    }
    doc.apply(revise(null,1));assert.equal(read(doc,sheetId,'A2'),465);
    refused(doc,old,/缓存或布局/u);
    await checkpoint('A1:A2',[],[1]);
    doc.apply(revise(2,null));assert.equal(read(doc,sheetId,'A5'),'总计');
    await checkpoint('A1:A5',[2],[]);
    doc.apply(revise(2,1));check(doc);
    assert.ok(doc.undo());assert.equal(report().location.reference,'A1:A5');
    assert.ok(doc.redo());check(doc);
    await checkpoint('A1:B5',[2],[1]);check(doc);
    const page=selected=>{
      const command=revise(2,1);
      return {...command,queryFields:{...command.queryFields,filter:0,selected}};
    };
    for(const invalid of [[],[-1],[5],[1,1],'1'])refused(doc,page(invalid),/筛选项/u);
    doc.apply(page(null));await checkpoint('A3:B7',[2],[1]);
    assert.equal(read(doc,sheetId,'A1'),'Valve');
    assert.equal(read(doc,sheetId,'B1'),'(全部)');
    assert.equal(read(doc,sheetId,'B7'),465);
    assert.equal(doc.readWorkbookView({view:'pivotRevision',sheetId,cell:'B1'}).filter,0);
    refused(doc,{kind:'sheet.setCell',sheet:sheetId,cell:'B1',value:'bad'},/透视表/u);
    const items=readPivot().filterItems;
    const cedar=items.indexOf('Cedar'),pine=items.indexOf('Pine');
    assert.ok(cedar>=0&&pine>=0&&cedar!==pine);
    const stale=page([pine]);
    doc.apply(page([cedar]));await checkpoint('A3:B5',[2],[1]);
    assert.equal(read(doc,sheetId,'B1'),'Cedar');
    assert.equal(read(doc,sheetId,'B5'),330);
    assert.deepEqual(readPivot().selected,[cedar]);
    refused(doc,stale,/缓存或布局/u);
    doc.apply(page([cedar,pine]));await checkpoint('A3:B6',[2],[1]);
    assert.equal(read(doc,sheetId,'B1'),'(多项)');
    assert.equal(read(doc,sheetId,'B6'),360);
    assert.deepEqual(readPivot().selected,[cedar,pine]);
    assert.equal(doc.ast().workbook.advancedData.pivotCacheDefinitions[0].records.rows.length,5);
    doc.apply(revise(2,1));await checkpoint('A3:B7',[2],[1]);
    assert.equal(read(doc,sheetId,'B7'),465);
    assert.equal(readPivot().filter,null);
    assert.deepEqual(report().fields[0].items.filter(i=>i.hidden).map(i=>items[i.cacheIndex]),['Maple','Oak','Spare']);
    doc.apply({kind:'sheet.setCell',sheet:sheetId,cell:'B1',value:'retain'});
    refused(doc,page(null),/原透视表区域/u);
    assert.equal(read(doc,sheetId,'B1'),'retain');
    doc.apply(revise(2,1,0,'count'));assert.equal(read(doc,sheetId,'G8'),5);
    doc.apply(revise(null,null));await checkpoint('A3:C20',[],[]);
    doc.apply(revise(2,null));doc.apply({kind:'sheet.setCell',sheet:sheetId,cell:'B7',value:'retain'});
    refused(doc,revise(2,1),/已有数据/u);
    assert.equal(read(doc,sheetId,'B7'),'retain');
  }finally{doc.close()}
});
