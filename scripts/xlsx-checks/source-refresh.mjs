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
import {createHash} from 'node:crypto';
import {readFileSync,readdirSync} from 'node:fs';
import { join } from 'node:path';
import {test} from 'node:test';
import {pathToFileURL} from 'node:url';
import {strFromU8,strToU8,unzipSync,zipSync} from 'fflate';
import { createXlsxDocumentSession as open } from '../xlsx-session.mjs';

const checkFiles = documentCheck('xlsx', 'source-refresh');

const folder=checkFiles.fixtures;
const disk=join(folder,'xlsx-87-harbor-linked-workbooks.xlsx');
const workbook=readFileSync(disk);
const upstream=readFileSync(join(folder,'xlsx-87-authorized-metrology.xlsx'));
const query='xl/cached-query.xml',table='xl/tables/soundings.xml',connections='xl/station-connections.xml';
const part='xl/externalLinks/upstream.xml',rel='xl/externalLinks/_rels/upstream.xml.rels';
const pending='xl/externalLinks/forecast.xml',sheet='workbook:sheet:1';
const local=join(folder,'never-opened','授权 #2.xlsx');
const digest=bytes=>createHash('sha256').update(bytes).digest('hex');
const inspect=(doc,scope,extra={})=>doc.readWorkbookView({view:'xlsx-agent-ast',selector:{scope,...extra}}).xlsx;
const cell=(doc,address)=>inspect(doc,'cell',{sheetId:sheet,cell:address}).cell;
const records=doc=>inspect(doc,'extensions',{limit:100}).items;
const values=doc=>doc.inspectPackage({view:'workbook-package',section:'data-sources'}).rows
  .filter(row=>row.kind==='external-cell'&&row.part===part).map(row=>[row.reference,row.dataType,row.value]);
const replace={kind:'workbook.replaceLinkedWorkbook',part,path:local,base64:upstream.toString('base64')};
const refresh={...replace,kind:'workbook.refreshLinkedWorkbook'};
function modified(bytes,...edits){
  const parts=unzipSync(bytes);
  for(const [key,before,after] of edits){
    const old=strFromU8(parts[key]);
    const next=old.replace(before,after);
    assert.notEqual(next,old,key);
    parts[key]=strToU8(next);
  }
  return zipSync(parts);
}
function both(doc,verify){
  for(const mode of ['incremental','full']){
    const bytes=doc.compile({mode}).bytes;
    const copy=open(disk,bytes,{preview:false});
    try{verify(copy,unzipSync(bytes),mode)}finally{copy.close()}
  }
}
function refused(doc,command,expected){
  const before=doc.state(),original=doc.serialize(),history=doc.historyInfo();
  assert.throws(()=>doc.apply(command),expected);
  assert.deepEqual(doc.state(),before);
  assert.deepEqual(doc.historyInfo(),history);
  assert.deepEqual(doc.serialize(),original);
}
const active=modified(workbook,[query,'disableRefresh="1"','disableRefresh="0"']);
const request={kind:'sheet.setRange',sheet,startCell:'A5',
  queryRefresh:{fields:['North gate','Station'],path:join(folder,'never-opened','first.csv'),range:'A4:B8',part:query,connectionId:19},
  values:[[21,'0007'],[22,'=1+1'],[23,'East'],[24,'West']]};
const bind=(fields={},edits={})=>({...request,queryRefresh:{...request.queryRefresh,...fields},...edits});
const range={kind:'sheet.setQueryTableRange',sheetId:sheet,part:query,range:'A4:B7'};
const prior=unzipSync(active);
test('C-094 selected local snapshots map by declared fields, preserve headers and metadata, support replacement and replay',()=>{
  const doc=open(disk,active);
  try{
    const before=records(doc);
    assert.deepEqual(before.filter(r=>r.kind==='query-field').map(f=>[f.id,f.name,f.tableColumnId]),[[1,'Station',1],[2,'North gate',2]]);
    assert.ok(!/registry:ssoref|ReadonlyArchivedHarbor|\.odc|file:\/\//iu.test(JSON.stringify(before)));
    const cmd={...request,commandVersion:1,requires:['argumentProfiles'],
      argumentProfile:'queryRefresh=object,sheet=string,startCell=string,values=arrayN'};
    const ret=doc.apply(cmd);
    assert.deepEqual(ret.imports,[{kind:'sheet.setRange',part:query,connectionId:19,rows:4,columns:2,
      types:['number','string'],version:digest(JSON.stringify([request.queryRefresh.fields,...request.values]))}]);
    assert.equal(cell(doc,'A5').value,'0007');
    assert.equal(cell(doc,'A6').value,'=1+1');
    assert.equal(cell(doc,'A6').formula,undefined);
    assert.equal(cell(doc,'B5').value,21);
    assert.ok(doc.undo());
    assert.equal(cell(doc,'B5').value,14);
    assert.ok(doc.redo());
    const next=bind({path:join(folder,'never-opened','other.tsv'),fields:['Station','North gate']},
      {values:[['N',10],['S',20],['E',30],['W',40]]});
    const result=doc.apply(next);
    assert.notEqual(ret.imports[0].version,result.imports[0].version);
    both(doc,(copy,parts)=>{
      assert.deepEqual(records(copy),before);
      for(const key of [query,table,connections,part,pending])assert.deepEqual(parts[key],prior[key],key);
      assert.deepEqual(['A4','B4','A5','B5','A8','B8'].map(r=>cell(copy,r).value),['Station','North gate','N',10,'W',40]);
    });
    const replay=open(disk,active);
    try{replay.replay(cmd);replay.replay(next);assert.equal(cell(replay,'B8').value,40)}finally{replay.close()}
  }finally{doc.close()}
});

test('C-094 rejects missing authorization, stale layouts, ragged rows, formulas and accidental schema changes atomically',()=>{
  const disabled=open(disk,workbook);
  try{refused(disabled,request,/禁用刷新/u)}finally{disabled.close()}
  const doc=open(disk,active);
  try{
    for(const path of ['', 'https://example.invalid/source.csv','./unchecked.csv','/not-a-table.xlsx'])
      refused(doc,bind({path}),/已授权/u);
    for(const fields of [['Station','Other'],['Station','Station'],['Station'],['Station','North gate','extra'],['','North gate']])
      refused(doc,bind({fields}),/字段/u);
    for(const fields of [{part:'xl/other.xml'},{connectionId:3}])refused(doc,bind(fields),/连接已变更/u);
    refused(doc,bind({range:'A4:B7'}),/范围/u);
    refused(doc,bind({sourceSha256:'0'.repeat(64)}),error=>error.code==='XLSX_SOURCE_CHANGED');
    refused(doc,bind({},{startCell:'A4'}),/范围/u);
    refused(doc,bind({},{values:[[1,'a'],[2]]}),/values|范围/u);
    refused(doc,bind({},{values:[[1,'a']]}),/范围/u);
    refused(doc,{kind:'document.batch',commands:[request,bind({fields:['Missing','North gate']})]},/缺少查询字段/u);
    assert.equal(cell(doc,'B5').value,14);
    doc.apply({kind:'sheet.setCell',sheet,cell:'B7',formula:{kind:'normal',text:'2+3'},value:null});
    refused(doc,request,/公式/u);
    assert.equal(cell(doc,'B7').formula.text,'2+3');
  }finally{doc.close()}
  for(const attr of ['dataBound="0"','rowNumbers="1"','fillFormulas="1"','clipped="1"']){
    const variant=open(disk,modified(active,[query,'tableColumnId="2"','tableColumnId="2" '+attr]));
    try{refused(variant,request,/无法安全覆盖/u)}finally{variant.close()}
  }
});

test('C-094 refresh flags, changed output range, referenced and unused connection deletion',()=>{
  const withUnused=modified(active,[connections,'</connections>','<connection id="71" name="Unattached" refreshedVersion="6"/></connections>']);
  const doc=open(disk,withUnused);
  try{
    refused(doc,{kind:'workbook.removeConnection',connectionId:19},e=>e.message.includes(table)&&e.message.includes(query));
    assert.deepEqual(doc.apply({kind:'workbook.removeConnection',connectionId:71}).changedParts,[connections]);
    assert.ok(doc.undo());
    assert.equal(doc.ast().workbook.connections.length,2);
    assert.ok(doc.redo());
    doc.apply({kind:'workbook.setConnection',connectionId:19,background:false,refreshOnLoad:true,keepAlive:true,saveData:true});
    assert.equal(doc.ast().workbook.connections[0].keepAlive,true);
    doc.apply({kind:'workbook.disableExternalRefresh'});
    assert.deepEqual(doc.apply(range).changedParts,[table]);
    refused(doc,request,/范围/u);
    doc.apply(bind({range:'A4:B7'},{values:request.values.slice(0,-1)}));
    both(doc,(copy,after)=>{
      const [c]=copy.ast().workbook.connections;
      const [q]=copy.ast().workbook.advancedData.queryTables;
      assert.deepEqual([copy.ast().workbook.connections.length,c.connectionId,c.background,c.refreshOnLoad,c.keepAlive,c.saveData],[1,19,false,false,false,true]);
      assert.deepEqual([q.connectionId,q.refreshOnLoad,q.backgroundRefresh,q.disableRefresh],[19,false,false,false]);
      assert.equal(copy.ast().worksheets.get(sheet).tables[0].range,'A4:B7');
      assert.deepEqual([cell(copy,'B7').value,cell(copy,'B8').value],[23,8]);
      assert.deepEqual(after[part],prior[part]);
      assert.match(strFromU8(after[connections]),/sourceFile="ArchivedTideSurvey.odc"/u);
    });
  }finally{doc.close()}
});

test('C-094 and C-095 cancelling staged batches cannot publish values, target changes or history',()=>{
  for(const commands of [[range,bind({range:'A4:B7'},{values:request.values.slice(0,-1)})],[replace,refresh]]){
    const controller=new AbortController();
    const doc=open(disk,active,{signal:controller.signal,authorize:kind=>{
      if(kind===commands[0].kind)controller.abort();
      return true;
    }});
    try{
      const before=doc.state(),ast=doc.ast();
      assert.throws(()=>doc.apply({kind:'document.batch',commands}),e=>e.name==='AbortError');
      assert.deepEqual(doc.state(),before);
      assert.equal(doc.historyInfo().undo,0);
      assert.equal(doc.ast(),ast);
      assert.equal(doc.ast().workbook.externalReferences[0].externalTarget,'file:///fixture/absent/North%20Station%20Readings.xlsx');
    }finally{doc.close()}
  }
});
const originalLinks=unzipSync(workbook);

const expected=[['A5','n','31.875'],['B5','str','Rebuilt pressure gate'],['C5','b','0'],['D5','e','#DIV/0!'],
  ['A2','str','2026 Historical archive']];
const badSheet=modified(upstream,['xl/workbook.xml','name="Harbor History"','name="Unregistered"']);
test('C-095 offline target, blocked acquisition, stale source and wrong worksheets never change the destination',()=>{
  const doc=open(disk,workbook);
  try{
    assert.equal(values(doc)[0][2],'27.625');
    assert.deepEqual(records(doc).filter(item=>item.kind==='external-reference').map(row=>[row.linkIndex,row.sourceType,row.cachedValues]),[
      [1,'externalBook',5],[2,'ddeLink',undefined],[3,'oleLink',undefined],[4,'externalBook',0]]);
    assert.ok(records(doc).some(row=>row.kind==='external-name'&&row.name==='ObservedDepth'&&row.sheetId===0));
    refused(doc,refresh,/current local link target/u);
    for(const path of ['','../local.xlsx','https://example.invalid/test.xlsx','/unchecked.xls','file:///tmp/source.xlsx'])
      refused(doc,{...replace,path},/authorized local/u);
    refused(doc,{...replace,path:disk},/cannot link to itself/u);
    for(const base64 of ['',undefined,'eA','%not-base64%'])refused(doc,{...replace,base64},/authorized/u);
    for(const source of ['xl/externalLinks/ole.xml','xl/externalLinks/dde.xml'])
      refused(doc,{...replace,part:source},/does not point to an external workbook/u);
    refused(doc,{...replace,part:'xl/unregistered.xml'},/not registered/u);
    refused(doc,{...replace,sourceSha256:'0'.repeat(64)},e=>e.code==='XLSX_SOURCE_CHANGED');
    refused(doc,{...replace,base64:Buffer.from(badSheet).toString('base64')},/Missing linked worksheet/u);
    refused(doc,{kind:'document.batch',commands:[replace,{...refresh,base64:Buffer.from(badSheet).toString('base64')}]},/Missing or unreadable/u);
    assert.deepEqual(doc.apply(replace).changedParts,[rel]);
    const previous=values(doc);
    refused(doc,{...refresh,path:local+'2.xlsx'},/current local link target/u);
    refused(doc,{...refresh,base64:Buffer.from(badSheet).toString('base64')},/Missing or unreadable/u);
    assert.deepEqual(values(doc),previous);
  }finally{doc.close()}
});

test('C-095 explicit relinking and refresh preserve sparse cached cells, report error values and reopen with no source on disk',()=>{
  const doc=open(disk,workbook);
  try{
    assert.deepEqual(doc.apply(replace).changedParts,[rel]);
    assert.equal(values(doc)[0][2],'27.625');
    const result=doc.apply({...refresh,sourceSha256:digest(upstream)});
    assert.deepEqual(result.changedParts,[part]);
    assert.equal(result.imports[0].version,digest(upstream));
    assert.deepEqual(values(doc),expected);
    assert.equal(doc.apply(refresh).changed,false);
    assert.ok(doc.undo());
    assert.equal(values(doc)[0][2],'27.625');
    assert.ok(doc.redo());
    both(doc,(copy,after)=>{
      const link=copy.ast().workbook.externalReferences[0];
      assert.equal(link.externalTarget,pathToFileURL(local).href);
      assert.deepEqual(link.cache.definedNames,[{name:'ObservedDepth',refersTo:"'North Station'!$A$5",sheetId:0}]);
      assert.deepEqual(values(copy),expected);
      for(const key of [query,table,connections,pending,'xl/externalLinks/dde.xml','xl/externalLinks/ole.xml'])
        assert.deepEqual(after[key],originalLinks[key],key);
    });
  }finally{doc.close()}
});

test('C-095 refresh matches scoped names and sparse cells, clears stale error markers and avoids duplicate row placeholders',()=>{
  const withNames=modified(upstream,['xl/workbook.xml',/<definedNames\s*\/>/u,
    '<definedNames><definedName name="ObservedDepth">\'North Station\'!$D$5</definedName>'+
    '<definedName name="ObservedDepth" localSheetId="0">\'North Station\'!$B$5</definedName></definedNames>']);
  const custom=modified(workbook,[part,'sheetId="0"><row','sheetId="0" refreshError="1"><row'],
    [part,'r="A5"','r="a5"'],[part,'</definedNames>','<definedName name="ObservedDepth" refersTo="=A1"/></definedNames>'],
    [pending,'</externalBook>','<sheetDataSet><sheetData sheetId="0"><row r="2"/></sheetData></sheetDataSet></externalBook>']);
  const doc=open(disk,custom);
  try{
    const base64=Buffer.from(withNames).toString('base64');
    for(const key of [part,pending]){
      doc.apply({...replace,part:key,base64});
      assert.deepEqual(doc.apply({...refresh,part:key,base64}).changedParts,[key]);
    }
    both(doc,(copy,after)=>{
      const link=copy.ast().workbook.externalReferences[0];
      assert.deepEqual(link.cache.definedNames.map(n=>[n.sheetId,n.refersTo]),[[0,"'North Station'!$B$5"],[undefined,"='North Station'!$D$5"]]);
      assert.deepEqual(values(copy)[0],['a5','n','31.875']);
      assert.match(strFromU8(after[part]),/refreshError="0"/u);
      assert.equal([...strFromU8(after[pending]).matchAll(/<row r="2"/gu)].length,1);
    });
  }finally{doc.close()}
});

test('C-095 unlink reindexes subsequent formula and name consumers without changing literals or unrelated targets',()=>{
  const doc=open(disk,workbook);
  try{
    for(const [address,text] of [['H1',"'[1]North Station'!A5"],['H2',"'[4]Projected weather'!B2"],['H3','"[1]Sheet!A1"'],['H4','[1]!ObservedDepth']]){
      doc.apply({kind:'sheet.setCell',sheet,cell:address,value:null,formula:{kind:'normal',text}});
    }
    doc.apply({kind:'workbook.upsertDefinedName',name:'FromOld',formula:"'[1]North Station'!$A$5"});
    const selected=records(doc).find(row=>row.kind==='external-reference'&&row.partPath===part);
    const remove={kind:'workbook.removeExternalReference',externalReferenceId:selected.externalReferenceId};
    refused(doc,{...remove,externalReferenceId:'workbook:external-reference:99'},/not found/u);
    const result=doc.apply(remove);
    assert.deepEqual([...result.changedParts].sort(),[part,rel,'xl/worksheets/sheet1.xml','xl/workbook.xml','xl/_rels/workbook.xml.rels','[Content_Types].xml'].sort());
    assert.ok(doc.undo());
    assert.equal(cell(doc,'H1').formula.text,"'[1]North Station'!A5");
    assert.ok(doc.redo());
    both(doc,(copy,after)=>{
      assert.equal(after[part],undefined);
      assert.equal(after[rel],undefined);
      assert.doesNotMatch(strFromU8(after['[Content_Types].xml']),/externalLinks\/upstream\.xml/u);
      assert.doesNotMatch(strFromU8(after['xl/_rels/workbook.xml.rels']),/rArchivedReadings/u);
      assert.deepEqual([1,2,3,4].map(i=>cell(copy,'H'+i).formula.text),['#REF!A5',"'[3]Projected weather'!B2",'"[1]Sheet!A1"','#REF!ObservedDepth']);
      assert.equal(copy.ast().workbook.definedNames.find(item=>item.name==='FromOld').formula,'#REF!$A$5');
      assert.deepEqual(records(copy).filter(item=>item.kind==='external-reference').map(row=>row.sourceType),['ddeLink','oleLink','externalBook']);
      for(const key of [query,table,connections,pending,'xl/externalLinks/dde.xml','xl/externalLinks/ole.xml'])
        assert.deepEqual(after[key],originalLinks[key],key);
    });
  }finally{doc.close()}
});

test('C-094 all nine local query fixtures prohibit refresh until explicitly enabled',()=>{
  for(const id of [62,67,70,73,77,81,87,94,101]){
    const file=readdirSync(folder).find(name=>name.startsWith('xlsx-'+id+'-')&&name.endsWith('.xlsx')&&(![87,101].includes(id)||name.includes('harbor')));
    assert.ok(file,String(id));
    const doc=open(file,readFileSync(join(folder,file)),{preview:false});
    try{
      const [q]=doc.ast().workbook.advancedData.queryTables;
      assert.equal(q.disableRefresh,true,file);
      const owner=[...doc.ast().worksheets.values()].find(ws=>ws.tables?.some(t=>t.partPath===q.sourcePart));
      assert.ok(owner,file);
      refused(doc,{...request,sheet:owner.id},/禁用刷新/u);
      refused(doc,{kind:'workbook.removeConnection',connectionId:q.connectionId},e=>e.message.includes(q.partPath)&&e.message.includes(q.sourcePart));
    }finally{doc.close()}
  }
});

test('C-094 last unused connection removes the part, relationship and content type in both file classes',()=>{
  for(const family of ['strict','transitional']){
    const file='xlsx-90-'+family+'-calendar-lexicals.xlsx';
    const doc=open(file,readFileSync(join(folder,file)),{preview:false});
    try{
      assert.equal(doc.ast().workbook.connections.length,1);
      const ret=doc.apply({kind:'workbook.removeConnection',connectionId:11});
      const resource=ret.changedParts.find(path=>path.endsWith('connections.xml'));
      assert.ok(resource);
      both(doc,(copy,parts)=>{
        assert.equal(copy.ast().workbook.connections.length,0);
        assert.equal(parts[resource],undefined);
        assert.doesNotMatch(strFromU8(parts['[Content_Types].xml']),/spreadsheetml\.connections\+xml/u);
        assert.doesNotMatch(strFromU8(parts['xl/_rels/workbook.xml.rels']),/relationships\/connections"/u);
      });
    }finally{doc.close()}
  }
});
