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
import { createXlsxDocumentSession as open, xlsxPart, xlsxSchemaCheck, xlsxFixtureBaseline } from '../xlsx-session.mjs';
import { installed } from '../document-check.mjs';
import assert from 'node:assert/strict';
import {assembleWorkbookReport,reportParts,source as olapSource} from '../xlsx-workbook-report-fixture.mjs';
import {createHash} from 'node:crypto';
import {readFileSync,readdirSync,writeFileSync,existsSync} from 'node:fs';
import {join,resolve} from 'node:path';
import {test,after} from 'node:test';
import {Socket} from 'node:net';
import childProcess from 'node:child_process';
import {strFromU8,strToU8,unzipSync,zipSync} from 'fflate';

const runFiles=xlsxSchemaCheck('source-extensions');
const {validateXlsxPackageForSave}=await xlsxPart('spreadsheet/validation.js');
const fixtures=runFiles.fixtures;
const read=file=>readFileSync(join(fixtures,file));
const output=runFiles.reportFile,report={packages:{},nonZip:[],hosts:{},directHits:{},roundTrips:[],cases:[]};
const sha=bytes=>createHash('sha256').update(bytes).digest('hex');
const types='[Content_Types].xml',wb='xl/workbook.xml',rels='xl/_rels/workbook.xml.rels';
const connections='xl/station-connections.xml',query='xl/cached-query.xml',link='xl/externalLinks/upstream.xml',
  pathLinks='xl/externalLinks/_rels/upstream.xml.rels',ole='xl/externalLinks/ole.xml';
const pivot='xl/pivotCache/shipment-cache.xml',cache='xl/slicerCaches/shipping-categories.xml',view='xl/slicers/shipping-views.xml';
const source='xlsx-70-harbor-external-data-cache.xlsx',authored='xlsx-131-excel-authored-sparklines.xlsx';
const sml='http://schemas.openxmlformats.org/spreadsheetml/2006/main',relationships='http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const mc='http://schemas.openxmlformats.org/markup-compatibility/2006';
const ms='http://schemas.microsoft.com/office/spreadsheetml/';
const x14=ms+'2009/9/main',x15=ms+'2010/11/main',urlNs=ms+'2021/extlinks2021',propNs=ms+'2019/extlinksprops';
const x14Uri='{D79990A0-CA42-45E3-83F4-45C500A0EAA5}',x15Uri='{DE250136-89BD-433C-8126-D09CA5730AF9}';
const queryUri='{883FBD77-0823-4A55-B5E3-86C4891E6966}',pivotUri='{F057638F-6D5F-4E77-A914-E7F072B9BCA8}';
const pathUri='{FCE6A71B-6B00-49CD-AB44-F6B1AE7CDE65}',pr14='{79F54976-1DA5-4618-B147-4CDE4B953A38}',pr15='{140A7094-0E35-4892-8432-C4D2E57EDEB5}';
const {parseOoxmlXml,decodeOoxmlXmlSource,visitOoxmlElements}=await installed('document/dist/opc/ooxml/xmlAst.js');
const {readXlsxPackageGraph}=await xlsxPart('opc/partTrees.js');
const agent=(s,scope)=>s.readWorkbookView({view:'xlsx-agent-ast',selector:{scope,limit:100}}).xlsx.items;
const errors=s=>agent(s,'diagnostics').filter(item=>item.code==='XLSX_SOURCE_EXTENSION');
const rows=(s,kind)=>agent(s,'extensions').filter(item=>item.kind===kind);
const get=(s,kind)=>{const list=rows(s,kind);assert.equal(list.length,1,kind);return list[0]};
const check=z=>validateXlsxPackageForSave(new Map(Object.entries(z)));
function touch(b){
  const grid=[...b.ast().worksheets.values()].find(g=>!g.opaqueSource);
  assert.ok(grid&&!grid.cells.some(c=>c.reference==='AA222'));
  b.apply({kind:'sheet.setTypedCell',sheetId:grid.id,cell:'AA222',content:{kind:'number',value:17}});
}
const assertRedacted=(s)=>assert.doesNotMatch(JSON.stringify(agent(s,'extensions')),/SECRET_|private\.invalid|LOCAL_CREDENTIAL/u);
const raw=(z,file)=>strFromU8(z[file]);
const base=file=>unzipSync(read(file));
let total=0;
function verify(name,fn){
  total++;
  test(name,t=>{
    const stop=()=>{throw new Error('offline-only')};
    const hooks=[t.mock.method(Socket.prototype,'connect',stop),t.mock.method(globalThis,'fetch',stop)];
    for(const key of ['spawn','spawnSync','exec','execSync','execFile','execFileSync','fork'])hooks.push(t.mock.method(childProcess,key,stop));
    fn();
    for(const hook of hooks)assert.equal(hook.mock.callCount(),0);
    report.cases.push(name);
  });
}
function change(z,path,from,to){
  const old=strFromU8(z[path]),next=old.replace(from,to);
  assert.notEqual(next,old,path);
  z[path]=strToU8(next);
}
function round(s,z,label,preserve,confirm,filename='verified.xlsx'){
  const summary={label,parts:{},outputs:{}};
  for(const path of preserve)summary.parts[path]=sha(z[path]);
  for(const mode of ['incremental','full']){
    const {bytes,report}=s.compile({mode});
    if(mode==='incremental')assert.deepEqual(report.unplanned,[]);
    const copy=open(filename,bytes),parts=unzipSync(bytes);
    try{
      const sheetId=[...copy.ast().worksheets.values()].find(g=>!g.opaqueSource).id;
      assert.equal(copy.readWorkbookView({view:'xlsx-agent-ast',selector:{scope:'cell',cell:'AA222',sheetId}}).xlsx.cell.value,17);
      confirm(copy,parts,mode);
      assert.deepEqual(errors(copy),[]);
      for(const p of preserve){
        if(mode==='full'&&p==='xl/revisions/_rels/header.xml.rels')
          assert.deepEqual(parseOoxmlXml(raw(parts,p),p),parseOoxmlXml(raw(z,p),p),p);
        else assert.deepEqual(parts[p],z[p],p);
      }
      summary.outputs[mode]={sha256:sha(bytes),preservedParts:Object.fromEntries(preserve.map(k=>[k,sha(parts[k])]))};
    }finally{copy.close()}
  }
  report.roundTrips.push(summary);
}
const wrap=(uri,body)=>'<ext uri="'+uri+'">'+body+'</ext>';
const x14c=attrs=>wrap(x14Uri,'<q:connection xmlns:q="'+x14+'" '+attrs+'/>');
const x15c=(attrs,body='')=>wrap(x15Uri,'<q:connection xmlns:q="'+x15+'" '+attrs+'>'+body+'</q:connection>');
const queryBlock=wrap(queryUri,'<q:queryTable xmlns:q="'+x15+'" clipped="true" sourceDataName="Archived tide survey" drillThrough="1"/>');
function modifyServer(z,body){
  change(z,connections,'</connection>','<extLst>'+body+'</extLst></connection>');
}
function addServer(z,id,type,body){
  const c='<connection id="'+id+'" type="'+type+'" name="C'+id+'" refreshedVersion="6"><extLst>'+body+'</extLst></connection>';
  change(z,connections,'</connections>',c+'</connections>');
}
function server(){
  const z=base(source);
  modifyServer(z,x14c('culture="zh-CN" embeddedDataId=""')+x15c('model="true" id="" excludeFromRefreshAll="1" autoDelete="1" usedByAddin="true"'));
  change(z,query,'</queryTable>','<extLst>'+queryBlock+'</extLst></queryTable>');
  return z;
}
function model(){
  const z=server();
  addServer(z,20,100,x15c('id="DB"','<q:oledbPr connection="LOCAL_CREDENTIAL"><q:dbCommand text="SECRET_SQL"/></q:oledbPr>'));
  addServer(z,21,101,x15c('id="Feed"','<q:dataFeedPr connection="LOCAL_CREDENTIAL"><q:dbTables><q:dbTable name="Station"/></q:dbTables></q:dataFeedPr>'));
  addServer(z,22,102,x15c('id="Range"','<q:rangePr sourceName="Survey_x0020_Ledger"/>'));
  addServer(z,23,103,x15c('id="Text"','<q:textPr codePage="65001" sourceFile="SECRET_PATH"><textFields count="2"><textField type="text"/><textField position="4"/></textFields></q:textPr><q:modelTextPr headers="true"/>'));
  return z;
}
const urls='<q:alternateUrls xmlns:q="'+urlNs+'" driveId="SECRET_DRIVE" itemId="SECRET_ITEM"><q:absoluteUrl r:id="rAltA"/><q:relativeUrl r:id="rAltR"/></q:alternateUrls>';
const props=(key,attrs)=>'<x:ext uri="'+pathUri+'"><q:'+key+' xmlns:q="'+propNs+'" '+attrs+'/></x:ext>';
const pathLink=(id,target)=>'<Relationship Id="'+id+'" Type="'+relationships+'/externalLinkPath" TargetMode="External" Target="'+target+'"/>';
function alternate(){
  const z=base(source);
  change(z,link,'<externalBook r:id="rNorthBook">','<externalBook r:id="rNorthBook" xmlns:mc="'+mc+'" xmlns:q="'+urlNs+'" mc:Ignorable="q">'+urls);
  change(z,pathLinks,'</Relationships>',pathLink('rAltA','https://private.invalid/SECRET_PATH.xlsx')+pathLink('rAltR','../archived-input.xlsx')+'</Relationships>');
  change(z,wb,'</x:workbook>','<x:extLst>'+props('externalLinksPr','autoRefresh="true"')+'</x:extLst></x:workbook>');
  return z;
}
const fallback='<oleItem name="Calibration gate preview" icon="1"/>';
const choice='<q:oleItem name="North_x0020_Gate" icon="1" advise="true" preferPic="0">'+
  '<q:values rows="2" cols="2"><value><val>27.625</val></value><value t="str"><val>North_x0020_gate</val></value>'+
  '<value t="e"><val>#N/A</val></value><value t="b"><val>1</val></value></q:values></q:oleItem>';
function linkedObject(){
  const z=base(source);
  change(z,ole,fallback,'<mc:AlternateContent xmlns:mc="'+mc+'" xmlns:q="'+x14+'"><mc:Choice Requires="q">'+choice+
    '</mc:Choice><mc:Fallback>'+fallback+'</mc:Fallback></mc:AlternateContent>');
  return z;
}
function cacheInput(){
  const z=base(olapSource);
  const hierarchy='[Shipment].[Region]';
  const hierarchyXml='<cacheHierarchies count="1"><cacheHierarchy uniqueName="'+hierarchy+'" count="2" allUniqueName="[Region].[All]"/></cacheHierarchies>';
  const olap='<x14:olap pivotCacheId="9101"><x14:levels count="2"><x14:level uniqueName="[Region].[All]" count="1"/>'+
    '<x14:level uniqueName="[Region].[Area]" sourceCaption="Area" count="1"><x14:ranges><x14:range startItem="0"><x14:i n="[Area].[East]" c="East"><x14:p n="[Region].[All]"/></x14:i></x14:range></x14:ranges></x14:level></x14:levels>'+
    '<x14:selections count="1"><x14:selection n="[Area].[East]"><x14:p n="[Region].[All]"/></x14:selection></x14:selections></x14:olap>';
  change(z,cache,'sourceName="Department"','sourceName="'+hierarchy+'"');
  change(z,cache,/<x14:tabular .*?<\/x14:tabular>/u,olap);
  change(z,pivot,'</cacheFields>','</cacheFields>'+hierarchyXml);
  change(z,pivot,'pivotCacheId="9101"','pivotCacheId="9101" slicerData="1"');
  change(z,view,'rowHeight=','level="1" lockedPosition="1" rowHeight=');
  change(z,types,'</Types>','<Override PartName="/'+connections+'" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.connections+xml"/></Types>');
  change(z,rels,'</Relationships>','<Relationship Id="rOffline" Type="'+relationships+'/connections" Target="station-connections.xml"/></Relationships>');
  z[connections]=strToU8('<connections xmlns="'+sml+'"><connection id="19" name="Offline" type="5" refreshedVersion="6"><dbPr connection="LOCAL_CREDENTIAL"/><olapPr/></connection></connections>');
  change(z,'xl/pivotCache/calendar-cache.xml',/<cacheSource[\s\S]*?<\/cacheSource>/u,'<cacheSource type="external" connectionId="19"/>');
  change(z,pivot,/<cacheSource[\s\S]*?<\/cacheSource>/u,'<cacheSource type="external" connectionId="19"><extLst>'+wrap(pivotUri,'<q:sourceConnection xmlns:q="'+x14+'" name="Offline"/>')+'</extLst></cacheSource>');
  return z;
}
verify('inspect original workbooks, connection, query, external and cache hosts by package graph',()=>{
  const target=new Map([[x14+'#connection','021'],[x14+'#sourceConnection','033'],[x15+'#connection','043'],[x15+'#queryTable','041'],
    [urlNs+'#alternateUrls','097'],[propNs+'#externalLinksPr','089'],[x14+'#oleItem','025'],[x14+'#workbookPr','014'],
    [x15+'#workbookPr','059'],[ms+'2014/revision#revisionPtr','072'],[ms+'2010/11/ac#absPath','067']]);
  for(const id of target.values())report.directHits[id]=[];
  for(const file of readdirSync(fixtures).filter(f=>/\.(?:xlsx|xlsm|xltx|xltm)$/iu.test(f)).sort()){
    const bytes=read(file);
    if(bytes.readUInt32LE(0)!==0x04034b50){report.nonZip.push(file);continue}
    const suffix=file.split('.').at(-1);
    report.packages[suffix]=(report.packages[suffix]??0)+1;
    const z=unzipSync(bytes);
    const graph=readXlsxPackageGraph(new Map(Object.entries(z)));
    const seen=new Set();
    for(const set of graph.relationshipSets)for(const link of set.relationships){
      const role=link.type.split('/').at(-1),path=link.resolvedTarget;
      if(!['officeDocument','connections','queryTable','externalLink','pivotCacheDefinition'].includes(role)||
        link.targetMode!=='Internal'||seen.has(path)||!z[path])continue;
      seen.add(path);
      (report.hosts[role]??=[]).push({file,path,sha256:sha(z[path])});
      visitOoxmlElements(parseOoxmlXml(decodeOoxmlXmlSource(z[path]),path),node=>{
        const key=target.get(node.name.namespaceUri+'#'+node.name.localName);
        if(key)report.directHits[key].push({file,path});
      });
    }
  }
  const baseline=xlsxFixtureBaseline(fixtures);
  for (const [role,total] of Object.entries({connections:15,queryTable:9,externalLink:16}))
    assert.equal(report.hosts[role].filter(row=>baseline.has(row.file)).length,total,role);
  for(const [key,hits] of Object.entries(report.directHits))
    assert.deepEqual(hits.filter(row=>baseline.has(row.file)),['059','067','072'].includes(key)?[{file:authored,path:wb}]:[]);
});
function positive(name,generate,paths,confirm){
  verify(name,()=>{
    const z=generate(),s=open('host.xlsx',zipSync(z));
    try{
      assert.deepEqual(errors(s),[]);confirm(s,z,false,'original');assertRedacted(s);
      touch(s);assert.deepEqual(errors(s),[]);confirm(s,z,false,'edited');
      round(s,z,name,paths,(copy,parts,mode)=>{confirm(copy,parts,true,mode);assertRedacted(copy)});
    }finally{s.close()}
  });
}
positive('original xlsx-70 connections, queries and three external cache types',()=>base(source),[connections,query,ole,link,pathLinks],copy=>{
  assert.equal(get(copy,'connection').name,'Archived tide survey');
  assert.equal(get(copy,'query-table').connectionId,19);
  assert.equal(rows(copy,'external-reference').length,3);
  assert.equal(rows(copy,'connection-extension-2010').length,0);
  assert.equal(rows(copy,'ole-item').length,0);
});
positive('S-G059/067/072 and S-A001/002/013 original Excel workbook metadata',()=>base(authored),[],(s,z,out)=>{
  assert.equal(get(s,'workbook-chart-properties').chartTrackingRefBase,true);
  assert.equal(get(s,'workbook-absolute-path').hasUrl,true);
  if(out){assert.equal(rows(s,'revision-pointer').length,0);assert.doesNotMatch(raw(z,wb),/<xr:revisionPtr\b/u)}
  else assert.deepEqual(get(s,'revision-pointer').ignored,['revIDLastSave','documentId','coauthVersionLast','coauthVersionMax','uidLastSave']);
  const original=raw(base(authored),wb),current=raw(z,wb);
  for(const match of original.matchAll(/<(?:x15ac:absPath|x15:workbookPr) .*?\/>/gu))
    assert.ok(current.includes(match[0]),'source extension changed');
});
positive('S-G021/041/043 properties of the same connection and bound query',server,[connections,query],s=>{
  const a=get(s,'connection-extension-2010'),b=get(s,'connection-extension-2013'),q=get(s,'query-table-extension');
  assert.deepEqual([a.connectionId,a.culture,a.embeddedData],[19,'zh-CN',false]);
  assert.deepEqual([b.model,b.autoDelete,b.excludeFromRefreshAll,b.usedByAddin],[true,true,true,true]);
  assert.deepEqual([q.clipped,q.sourceDataName,q.drillThrough,q.connectionId],[true,'Archived tide survey',true,19]);
  assert.equal(q.execution,'blocked');
});
positive('S-G043 data model connections of type 100 through 103',model,[connections,query],s=>{
  const [,db,feed,range,text]=rows(s,'connection-extension-2013');
  assert.equal(db.database.hasCommand,true);
  assert.deepEqual(feed.database.tableNames,['Station']);
  assert.equal(range.sourceName,'Survey Ledger');
  assert.deepEqual([text.headers,text.text.codePage,text.text.fieldCount],[true,65001,2]);
});
positive('S-G089/097 auto refresh stays passive and both alternate paths bind by relationship id',alternate,[link,pathLinks],s=>{
  const info=get(s,'external-links-properties'),extra=get(s,'alternate-urls');
  assert.equal(info.autoRefresh,true);
  assert.equal(info.network,false);
  assert.deepEqual(extra.references,[{kind:'absoluteUrl',relationshipId:'rAltA'},{kind:'relativeUrl',relationshipId:'rAltR'}]);
  assert.equal(extra.hasDriveId,true);
  assert.equal(extra.execution,'blocked');
});
positive('S-G025 selected OLE AlternateContent branch, four cached values, no activation',linkedObject,[ole],s=>{
  const item=get(s,'ole-item');
  assert.deepEqual([item.rows,item.columns,item.name,item.advise,item.icon,item.preferPic],[2,2,'North Gate',true,true,false]);
  assert.deepEqual(item.values.map(v=>v.value),['27.625','North gate','#N/A','1']);
  assert.equal(item.execution,'blocked');
});
positive('S-G033 connection name linked to cache 901 and OLAP slicer 9101',cacheInput,[cache,connections,pivot],s=>{
  const item=get(s,'pivot-source-connection');
  assert.deepEqual([item.name,item.connectionId,item.cacheId,item.extensionCacheId,item.olapSlicer],['Offline',19,901,9101,true]);
});

// MS-XLSX §2.6.62 binds to the actual consumer of the cache. Here the
// workbook reports and the OLAP slicer share a connection but not a cache.
const {cube,olap,conn:cubeConn,report:chart,second}=reportParts;
const cubeSource='<cacheSource type="external" connectionId="24">';
const namedSource=cubeSource+'<extLst>'+wrap(pivotUri,'<q:sourceConnection xmlns:q="'+x14+
  '" name="Offline cube"/>')+'</extLst></cacheSource>';
function workbookReports(){
  const z=assembleWorkbookReport(base(olapSource));
  change(z,cube,'<cacheSource type="external" connectionId="24"/>',namedSource);
  return z;
}
const binding=item=>[item.partPath,item.relationshipId,item.name,item.connectionId,item.cacheId,item.extensionCacheId,item.olapSlicer,item.workbookReport];
const chartBinding=[cube,'CubeReport','Offline cube',24,904,9104,false,true];
const slicerBinding=[olap,'SlicerOnly','Offline cube',24,903,9103,true,false];
const reportFiles=[cube,chart,second,olap,cache,cubeConn];
report.workbookReports={basis:olapSource,sha256:sha(read(olapSource)),chartOnly:{},both:{},rejected:[]};
function recordBindings(s,phase,key){
  report.workbookReports[key][phase]=rows(s,'pivot-source-connection').map(item=>({
    partPath:item.partPath,relationshipId:item.relationshipId,name:item.name,connectionId:item.connectionId,
    cacheId:item.cacheId,extensionCacheId:item.extensionCacheId,olapSlicer:item.olapSlicer,workbookReport:item.workbookReport
  }));
}
positive('S-G033 two non-worksheet reports bind to 904 independently of OLAP slicer 903',workbookReports,reportFiles,(s,_parts,_out,phase)=>{
  assert.deepEqual(binding(get(s,'pivot-source-connection')),chartBinding);
  const {pivotTables,pivotLinks}=s.ast().workbook.advancedData;
  assert.deepEqual(pivotTables.filter(t=>t.nonWorksheet).map(t=>[t.sourcePart,t.name,t.cacheId,t.pivotData.cacheId]),
    [[wb,'ChartTotals',904,9104],[wb,'ChartDetail',904,9104]]);
  assert.deepEqual(pivotLinks.slicers.map(link=>[link.kind,link.extensionCacheId]),[['olap',9103]]);
  recordBindings(s,phase,'chartOnly');
});
positive('S-G033 slicer and report sourceConnection with equal names keep distinct consumers',()=>{
  const z=workbookReports();
  change(z,olap,'<cacheSource type="external" connectionId="24"/>',namedSource);
  return z;
},reportFiles,(s,_parts,_out,phase)=>{
  assert.deepEqual(rows(s,'pivot-source-connection').map(binding).sort((a,b)=>a[4]-b[4]),[slicerBinding,chartBinding]);
  recordBindings(s,phase,'both');
});
function bothProperties(){
  const z=base(authored);
  change(z,wb,'<extLst>','<extLst>'+wrap(pr14,'<q:workbookPr xmlns:q="'+x14+'" defaultImageDpi="150" discardImageEditData="true" accuracyVersion="0"/>'));
  return z;
}
positive('S-G014 and S-G059 independent workbook properties with identical local names',bothProperties,[],s=>{
  assert.equal(get(s,'workbook-chart-properties').chartTrackingRefBase,true);
  const item=get(s,'workbook-image-properties');
  assert.deepEqual([item.defaultImageDpi,item.discardImageEditData,item.accuracyVersion],[150,true,0]);
});
positive('S-G067/072 unselected absolute path, full unsignedLong save id and inert optional metadata',()=>{
  const z=base(authored);
  change(z,wb,'Requires="x15"','Requires="other" xmlns:other="urn:unsupported"');
  change(z,wb,'revIDLastSave="0"','revIDLastSave="18446744073709551615"');
  change(z,wb,/ xr6:coauthVersionLast="[^"]+" xr6:coauthVersionMax="[^"]+" xr10:uidLastSave="[^"]+"/u,'');
  return z;
},[],(s,z,out)=>{
  assert.equal(rows(s,'workbook-absolute-path').length,0);
  if(out){assert.equal(rows(s,'revision-pointer').length,0);return}
  assert.deepEqual(get(s,'revision-pointer').ignored,['revIDLastSave','documentId']);
});
positive('S-G089 integration table singular alias is inert and defaults to false',()=>{
  const z=alternate();change(z,wb,props('externalLinksPr','autoRefresh="true"'),props('externalLinkPr',''));return z;
},[link,pathLinks],s=>{
  const feature=get(s,'external-links-properties');
  assert.deepEqual([feature.element,feature.autoRefresh,feature.network],['externalLinkPr',false,false]);
});
positive('S-G025 unsupported AlternateContent branch does not expose OLE caches',()=>{
  const z=linkedObject();change(z,ole,'Requires="q"','Requires="other" xmlns:other="urn:unsupported"');return z;
},[ole],s=>assert.equal(rows(s,'ole-item').length,0));
const members='<q:calculatedMembers count="1"><calculatedMember name="Cached volume" mdx="SECRET_MDX" solveOrder="3"/></q:calculatedMembers>';
function calculated(){
  const z=base(source);
  modifyServer(z,wrap(x14Uri,'<q:connection xmlns:q="'+x14+'">'+members+'</q:connection>'));
  change(z,connections,'<extLst>','<olapPr/><extLst>');
  return z;
}
positive('S-G021 calculated members of an OLAP connection without a pivot cache',calculated,[connections],s=>{
  const info=get(s,'connection-extension-2010');
  assert.deepEqual(info.calculatedMembers,[{name:'Cached volume',solveOrder:3,set:false}]);
  assert.equal(info.execution,'blocked');
});
positive('S-G021/043/041 Unicode limits, default options and source id are independent',()=>{
  const z=server();
  change(z,connections,'culture="zh-CN"','culture="'+'林'.repeat(83)+'🗂"');
  change(z,connections,'model="true" id="" excludeFromRefreshAll="1" autoDelete="1" usedByAddin="true"','id="'+'K'.repeat(65534)+'🗂"');
  change(z,query,'clipped="true" sourceDataName="Archived tide survey" drillThrough="1"','');
  return z;
},[connections,query],s=>{
  assert.equal([...get(s,'connection-extension-2010').culture].length,84);
  const b=get(s,'connection-extension-2013'),q=get(s,'query-table-extension');
  assert.ok(b.modelSourceId.length<65535);
  const full=s.ast().workbook.extensions.sources.items.find(e=>e.kind==='connection-extension-2013');
  assert.equal([...full.modelSourceId].length,65535);
  assert.deepEqual([b.model,b.autoDelete,b.excludeFromRefreshAll,b.usedByAddin,q.clipped,q.drillThrough],[false,false,false,false,false,false]);
});
positive('S-G041 wrong namespace cannot bind under the right extension URI',()=>{
  const z=server();change(z,query,x15,'urn:other');return z;
},[query],s=>assert.equal(rows(s,'query-table-extension').length,0));
positive('S-G021 opaque vendor child cannot supply a connection extension',()=>{
  const z=base(source);modifyServer(z,wrap('urn:vendor','<q:wrap xmlns:q="urn:test">'+x14c('culture="bad"')+'</q:wrap>'));return z;
},[connections],s=>assert.equal(rows(s,'connection-extension-2010').length,0));
verify('S-G041 broken binding is diagnosed before editing and blocks both compiler modes',()=>{
  const z=server();change(z,query,'sourceDataName="Archived tide survey"','sourceDataName="Unknown"');
  const s=open('unbound.xlsx',zipSync(z));
  try{
    assert.deepEqual(errors(s).map(i=>[i.code,i.partPath,i.severity]),[['XLSX_SOURCE_EXTENSION',query,'error']]);
    touch(s);
    for(const mode of ['incremental','full'])assert.throws(()=>s.compile({mode}),/sourceDataName/u);
  }finally{s.close()}
});
function reject(label,generate,path,from,to,pattern){
  verify(label,()=>{
    const z=generate();
    change(z,path,from,to);
    assert.throws(()=>check(z),pattern);
  });
}
const book=(label,from,to,pattern)=>{
  if(!/^S-(?:G072|A001|A002|A013)/u.test(label))return reject(label,bothProperties,wb,from,to,pattern);
  verify(label+' is reported and omitted without blocking edits',()=>{
    const z=bothProperties();change(z,wb,from,to);
    const s=open('ignored.xlsx',zipSync(z));
    try{
      assert.ok(errors(s).some(issue=>issue.severity==='ignored'&&pattern.test(issue.reason)));
      touch(s);
      assert.doesNotMatch(raw(unzipSync(s.save()),wb),/<xr:revisionPtr\b/u);
    }finally{s.close()}
  });
};
book('S-G014 invalid DPI','defaultImageDpi="150"','defaultImageDpi="144"',/defaultImageDpi/u);
book('S-G014 invalid accuracy version','accuracyVersion="0"','accuracyVersion="-1"',/accuracyVersion/u);
book('S-G014 invalid discard flag','discardImageEditData="true"','discardImageEditData="yes"',/discardImageEditData/u);
book('S-G059 wrong workbook extension URI',pr15,pr14,/invalid extension URI/u);
book('S-G059 invalid reference tracking flag','chartTrackingRefBase="1"','chartTrackingRefBase="2"',/chartTrackingRefBase/u);
book('S-G059 duplicate chart properties','</extLst>',wrap(pr15,'<a:workbookPr xmlns:a="'+x15+'"/>')+'</extLst>',/duplicate workbookPr/u);
book('S-G067 missing url',/<x15ac:absPath url="[^"]+"/u,'<x15ac:absPath',/missing url/u);
book('S-G072 invalid save id','revIDLastSave="0"','revIDLastSave="18446744073709551616"',/invalid revIDLastSave/u);
book('S-G072 missing document id',/ documentId="[^"]*"/u,'',/missing documentId/u);
book('S-G072 duplicate pointer','</workbook>','<xr:revisionPtr revIDLastSave="3" documentId="a"/></workbook>',/duplicate revisionPtr/u);
book('S-A001 negative version','xr6:coauthVersionLast="47"','xr6:coauthVersionLast="-1"',/coauthVersionLast/u);
book('S-A002 overflow','xr6:coauthVersionMax="47"','xr6:coauthVersionMax="4294967296"',/coauthVersionMax/u);
book('S-A013 malformed last save GUID',/xr10:uidLastSave="[^"]*"/u,'xr10:uidLastSave="D3"',/uidLastSave/u);
const conn=(label,from,to,pattern)=>reject(label,server,connections,from,to,pattern);
conn('S-G021 wrong host type','type="5"','type="4"',/type 5/u);
conn('S-G021 wrong namespace pairing',x14Uri,x15Uri,/invalid extension URI/u);
conn('S-G021 invalid culture length','culture="zh-CN"','culture="'+'a'.repeat(85)+'"',/culture is too long/u);
conn('S-G021 duplicate extension','</extLst>',x14c('culture="en"')+'</extLst>',/duplicate connection/u);
reject('S-G021 no olapPr',calculated,connections,'<olapPr/>','',/requires an OLAP/u);
reject('S-G021 missing MDX',calculated,connections,'mdx="SECRET_MDX"','',/missing mdx/u);
reject('S-G021 member count',calculated,connections,'count="1"','count="2"',/calculated member count/u);
reject('S-G021 calculated list on pivot connection',cacheInput,connections,'</connection>','<extLst>'+wrap(x14Uri,'<q:connection xmlns:q="'+x14+'">'+members+'</q:connection>')+'</extLst></connection>',/without a pivot cache/u);
conn('S-G043 missing id','model="true" id=""','model="true"',/missing id/u);
conn('S-G043 model id must be empty','model="true" id=""','model="true" id="1"',/empty id/u);
conn('S-G043 invalid id length','model="true" id=""','id="'+'k'.repeat(65536)+'"',/id is too long/u);
conn('S-G043 invalid addin flag','usedByAddin="true"','usedByAddin="yes"',/usedByAddin/u);
const data=(label,from,to,pattern)=>reject('S-G043 '+label,model,connections,from,to,pattern);
for(const type of [100,101,102,103])data('wrong host type '+type,'type="'+type+'"','type="5"',/disagree with connection type/u);
data('missing range name','sourceName="Survey_x0020_Ledger"','',/missing sourceName/u);
data('range name overflow','sourceName="Survey_x0020_Ledger"','sourceName="'+'k'.repeat(65536)+'"',/sourceName is too long/u);
data('missing textPr',/<q:textPr .*?<\/q:textPr>/u,'',/requires textPr/u);
data('invalid text field cardinality','textFields count="2"','textFields count="1"',/textFields count/u);
data('invalid code page','codePage="65001"','codePage="-1"',/codePage/u);
data('empty OLE DB choice','<q:dbCommand text="SECRET_SQL"/>','',/exactly one/u);
data('two OLE DB choices','<q:dbCommand','<q:dbTables><q:dbTable name="A"/></q:dbTables><q:dbCommand',/exactly one/u);
data('feed connection required','<q:dataFeedPr connection="LOCAL_CREDENTIAL">','<q:dataFeedPr>',/missing connection/u);
data('empty feed table list','<q:dbTable name="Station"/>','',/empty dbTables/u);
data('empty feed table entry','name="Station"','',/missing name/u);
const qry=(label,from,to,pattern)=>reject('S-G041 '+label,server,query,from,to,pattern);
qry('invalid clipped','clipped="true"','clipped="2"',/invalid clipped/u);
qry('invalid drill-through','drillThrough="1"','drillThrough="yes"',/invalid drillThrough/u);
qry('duplicate queryTable',queryBlock,queryBlock+queryBlock,/duplicate queryTable/u);
qry('wrong extension URI',queryUri,'urn:wrong',/invalid extension URI/u);
const sc=(label,from,to,pattern)=>reject('S-G033 '+label,cacheInput,pivot,from,to,pattern);
sc('wrong URI',pivotUri,'urn:other',/invalid extension URI/u);
sc('missing source name',' name="Offline"','',/missing name/u);
sc('incorrect source name','name="Offline"','name="Other"',/does not identify/u);
sc('name length','name="Offline"','name="'+'a'.repeat(65536)+'"',/name is too long/u);
reject('S-G033 no OLAP slicer or non-worksheet table',cacheInput,cache,/<x14:olap[\s\S]*?<\/x14:olap>/u,
  raw(base(olapSource),cache).match(/<x14:tabular .*?<\/x14:tabular>/u)[0],/requires an OLAP slicer/u);

function rejectReport(label,target,modify,reason){
  verify('S-G033 '+label,()=>{
    const z=workbookReports();
    modify(z);
    assert.throws(()=>check(z),reason);
    const s=open('unbound-report.xlsx',zipSync(z));
    try{
      assert.deepEqual(errors(s).map(i=>[i.partPath,i.severity]),[[target,'error']]);
      assert.match(errors(s)[0].reason,reason);
      touch(s);
      for(const mode of ['incremental','full'])assert.throws(()=>s.compile({mode}),reason);
      report.workbookReports.rejected.push({label,target,reason:errors(s)[0].reason});
    }finally{s.close()}
  });
}
rejectReport('a real connection name from another id does not bind workbook cache 904',cube,z=>{
  change(z,cubeConn,'</connections>','<connection id="25" name="Another" type="5" refreshedVersion="6">'+
    '<dbPr connection="LOCAL_CREDENTIAL"/><olapPr/></connection></connections>');
  change(z,cube,'name="Offline cube"','name="Another"');
},/sourceConnection does not identify/u);
rejectReport('worksheet reports on 901 cannot claim workbook reports 904 or slicer 903 via connection 24',pivot,z=>{
  change(z,'xl/pivotCache/calendar-cache.xml',/<cacheSource[\s\S]*?<\/cacheSource>/u,cubeSource+'</cacheSource>');
  change(z,pivot,/<cacheSource[\s\S]*?<\/cacheSource>/u,cubeSource+'</cacheSource>');
  check(z);
  change(z,pivot,cubeSource+'</cacheSource>',namedSource);
},/sourceConnection requires an OLAP slicer or non-worksheet report/u);
const ext=(label,from,to,pattern)=>reject('S-G025 '+label,linkedObject,ole,from,to,pattern);
ext('missing fallback','<mc:Fallback>'+fallback+'</mc:Fallback>','',/missing OLE/u);
ext('direct extended item',/<mc:AlternateContent.*?<\/mc:AlternateContent>/u,choice.replace('q:oleItem ','q:oleItem xmlns:q="'+x14+'" '),/requires an x14/u);
ext('missing name','name="North_x0020_Gate"','',/missing name/u);
ext('invalid advise','advise="true"','advise="y"',/advise/u);
ext('cache dimensions','rows="2"','rows="1"',/cache dimensions/u);
ext('cache type','t="str"','t="raw"',/cached value/u);
ext('cache lexical element','<val>27.625</val>','',/cached value/u);
const alt=(label,from,to,pattern)=>reject('S-G097 '+label,alternate,link,from,to,pattern);
alt('missing r:id','r:id="rAltA"','',/alternate URL relationship id/u);
alt('unknown r:id','r:id="rAltA"','r:id="rUnknown"',/alternate externalLinkPath/u);
alt('wrong id namespace','r:id="rAltA"','q:id="rAltA"',/alternate URL relationship id/u);
alt('duplicate path','<q:absoluteUrl','<q:absoluteUrl r:id="rAltA"/><q:absoluteUrl',/unexpected child/u);
alt('duplicate alternate collections',urls,urls+urls,/duplicate alternateUrls/u);
alt('unbound path',urls,'',/unbound external link path/u);
reject('S-G097 absolute target bound as relative',alternate,pathLinks,'../archived-input.xlsx','https://offline.invalid/archived-input.xlsx',/alternate URL form/u);
reject('S-G097 wrong relationship role',alternate,pathLinks,'Id="rAltA" Type="'+relationships+'/externalLinkPath"','Id="rAltA" Type="'+relationships+'/hyperlink"',/alternate externalLinkPath/u);
reject('S-G089 conflicting spellings',alternate,wb,'</x:extLst>',props('externalLinkPr','')+'</x:extLst>',/conflicting externalLinksPr/u);
reject('S-G089 invalid flag',alternate,wb,'autoRefresh="true"','autoRefresh="yes"',/invalid autoRefresh/u);
reject('S-G089 wrong URI',alternate,wb,pathUri,'urn:other',/invalid extension URI/u);
function hosts(z){
  const graph=readXlsxPackageGraph(new Map(Object.entries(z)));
  return graph.relationshipSets.flatMap(set=>set.relationships.filter(rel=>/\/(?:connections|queryTable|externalLink)$/u.test(rel.type)&&rel.targetMode==='Internal').map(rel=>rel.resolvedTarget));
}
for(const file of readdirSync(fixtures).filter(name=>/^xlsx-(?:10|59|62|67|73|77|81|87|90|94|101|110|125|133)-.*\.xls[mx]$/u.test(name)).sort()){
  const z=base(file),paths=hosts(z);
  if(!paths.length)continue;
  verify('original source parts after unrelated edit '+file,()=>{
    const s=open(file,read(file));
    try{
      const select=book=>agent(book,'extensions').filter(i=>['connection','query-table','query-field','external-reference','external-sheet','external-name'].includes(i.kind));
      const before=select(s);
      assert.deepEqual(errors(s),[]);
      touch(s);assert.deepEqual(select(s),before);
      round(s,z,file,paths,copy=>assert.deepEqual(select(copy),before),file);
    }finally{s.close()}
  });
}
positive('S-G021/041/043 Strict host with Microsoft extension namespaces',()=>{
  const s=open(source,read(source));
  try{
    s.apply({kind:'document.setConformance',conformance:'strict'});
    const z=unzipSync(s.save());
    modifyServer(z,x14c('culture="en-US"')+x15c('id="Local"'));
    change(z,query,'</queryTable>','<extLst>'+queryBlock+'</extLst></queryTable>');
    return z;
  }finally{s.close()}
},[query,connections],copy=>{
  assert.equal(copy.ast().workbook.conformance,'strict');
  assert.equal(get(copy,'connection-extension-2010').culture,'en-US');
  assert.equal(get(copy,'connection-extension-2013').modelSourceId,'Local');
  assert.equal(get(copy,'query-table-extension').drillThrough,true);
});
const pointerRe=/<(?:\w+:)?revisionPtr\b[^>]*\/>/u;
verify('S-G072 exact unmodified byte return, isolated edited projection and undo',()=>{
  const bytes=read(authored),s=open(authored,bytes);
  try{
    assert.deepEqual(Buffer.from(s.compile({mode:'incremental'}).bytes),bytes);
    touch(s);
    const original=s.ast();
    for(const mode of ['incremental','full']){
      const {bytes:out,report}=s.compile({mode});
      assert.doesNotMatch(raw(unzipSync(out),wb),pointerRe);
      assert.ok(report.parts.some(item=>item.path===wb&&item.expected));
      if(mode==='incremental')assert.deepEqual(report.unplanned,[]);
      assert.equal(rows(s,'revision-pointer').length,1);
      assert.equal(original.workbook.extensions.sources.items.filter(f=>f.kind==='revision-pointer').length,1);
    }
    s.undo();
    assert.deepEqual(Buffer.from(s.compile({mode:'incremental'}).bytes),bytes);
    s.redo();
    assert.doesNotMatch(raw(unzipSync(s.save()),wb),pointerRe);
  }finally{s.close()}
});
const historyFile='xlsx-55-shared-workbook-revision-history.xlsx';
positive('S-G072 genuine revision logs and private extension payloads remain intact',()=>{
  const z=base(historyFile);
  const pointer='<r0:revisionPtr xmlns:r0="'+ms+'2014/revision" revIDLastSave="1" documentId="LOCAL_TOKEN"/>';
  change(z,wb,'</x:workbook>',pointer+'<x:extLst><x:ext uri="urn:vendor"><v:private xmlns:v="urn:private">'+pointer+
    '</v:private></x:ext></x:extLst></x:workbook>');
  return z;
},Object.keys(base(historyFile)).filter(p=>p.startsWith('xl/revisions/')),(copy,z,out)=>{
  const count=[...raw(z,wb).matchAll(/<r0:revisionPtr\b/gu)].length;
  assert.equal(count,out?1:2);
  assert.match(raw(z,wb),/<v:private [^>]*><r0:revisionPtr/u);
  assert.equal(rows(copy,'revision-pointer').length,out?0:1);
});
verify('S-G072 signed original still requires signature removal before modification',()=>{
  const file='xlsx-37-signed-intake-custody.xlsx',bytes=read(file),s=open(file,bytes);
  try{
    assert.deepEqual(Buffer.from(s.compile({mode:'incremental'}).bytes),bytes);
    assert.throws(()=>touch(s),/签名|signature|signed/iu);
    assert.deepEqual(Buffer.from(s.compile({mode:'incremental'}).bytes),bytes);
  }finally{s.close()}
});
const schemaRoot=runFiles.schema;
if(schemaRoot&&existsSync(join(schemaRoot,'ms-xlsx.txt'))){
  total++;
  test('MS §5.3/4/9/15/27/34 local XSD checks for eleven extension elements',()=>{
    const cases=[
      [x14,'workbookPr','defaultImageDpi="150"','defaultImageDpi="x"'],
      [x14,'connection','culture="de"','model="1"'],
      [x14,'oleItem','name="Sheet1"','icon="true"'],
      [x14,'sourceConnection','name="A"',''],
      [x15,'connection','id="" model="1"','model="true"'],
      [x15,'queryTable','clipped="1"','clipped="yes"'],
      [x15,'workbookPr','chartTrackingRefBase="0"','chartTrackingRefBase="2"'],
      [ms+'2010/11/ac','absPath','url="file:///test/"',''],
      [ms+'2014/revision','revisionPtr','revIDLastSave="18446744073709551615" documentId="A"','revIDLastSave="18446744073709551616" documentId="A"'],
      [propNs,'externalLinksPr','autoRefresh="1"','autoRefresh="on"'],
      [urlNs,'alternateUrls','driveId="A"','drive="A"'],
    ];
    const validation=String.raw`
import sys,json,copy,hashlib,pathlib,re
from lxml import etree as et
folder=pathlib.Path(sys.argv[1])
ms=(folder/'ms-xlsx.txt').read_text()
assert '[MS-XLSX] - v20261118' in ms
ms=re.sub(r'\f[^\n]*\n(?:[^\n]*\n){4}','',ms)
xs='http://www.w3.org/2001/XMLSchema'
main='http://schemas.openxmlformats.org/spreadsheetml/2006/main'
rel='http://schemas.openxmlformats.org/officeDocument/2006/relationships'
base='http://schemas.microsoft.com/office/spreadsheetml/'
def schema(uri):
 return et.Element('{'+xs+'}schema',nsmap={'xsd':xs,None:uri,'x':main},targetNamespace=uri,elementFormDefault='qualified')
legacy=schema(main)
for file,types in [('sml.xsd',{'CT_CalculatedMembers','CT_CalculatedMember','CT_Extension','CT_ExtensionList','EG_ExtensionList','CT_DdeValues','CT_DdeValue','ST_DdeValueType','CT_TextPr','CT_TextFields','CT_TextField','ST_FileType','ST_Qualifier','ST_ExternalConnectionType'}),('shared-commonSimpleTypes.xsd',{'ST_Xstring','ST_Guid'})]:
 for node in et.parse(str(folder/'schema4'/file)).getroot():
  if node.get('name') in types:legacy.append(copy.deepcopy(node))
local={'urn:main':et.tostring(legacy).replace(b's:ST_Xstring',b'ST_Xstring'),'urn:rel':(folder/'schema4/shared-relationshipReference.xsd').read_bytes()}
def block(uri):
 return re.search(r'<xsd:schema [^>]*targetNamespace="'+re.escape(uri)+r'"[^>]*>.*?</xsd:schema>',ms,re.S).group()
for prefix,rev,keys in [('xr6',6,['coauthVersionLast','coauthVersionMax']),('xr10',10,['uidLastSave'])]:
 uri=base+'2016/revision'+str(rev)
 sub=schema(uri)
 et.SubElement(sub,'{'+xs+'}import',namespace=main,schemaLocation='urn:main')
 for node in et.fromstring(block(uri).encode()):
  if node.get('name') in keys:sub.append(copy.deepcopy(node))
 local['urn:'+prefix]=et.tostring(sub)
class Local(et.Resolver):
 def resolve(self,url,pubid,context):return self.resolve_string(local[url],context)
parser=et.XMLParser(no_network=True,resolve_entities=False)
parser.resolvers.add(Local())
validated=[]
for uri,tag,ok,bad in json.load(sys.stdin):
 doc=et.fromstring(block(uri).encode(),parser)
 keep={'CT_Connection','CT_WorkbookPr','CT_OleItem','CT_SourceConnection','CT_QueryTable','CT_ModelTextPr','CT_RangePr','CT_DbTable','CT_DbTables','CT_DbCommand','CT_OledbPr','CT_DataFeedPr','CT_AbsolutePath','CT_RevisionPtr','ST_Xrevid','CT_ExternalLinksPr','CT_AlternateUrl','CT_ExternalBookAlternateUrls',tag}
 for item in list(doc):
  if item.get('name') not in keep:doc.remove(item)
 for key,ns in [('main',main),('rel',rel),('xr6',base+'2016/revision6'),('xr10',base+'2016/revision10')]:
  doc.insert(0,et.Element('{'+xs+'}import',namespace=ns,schemaLocation='urn:'+key))
 raw=et.tostring(doc)
 validator=et.XMLSchema(et.fromstring(raw,parser))
 actual=[validator.validate(et.fromstring(('<'+tag+' xmlns="'+uri+'" '+attrs+'/>').encode(),parser)) for attrs in [ok,bad]]
 assert actual==[True,False],(tag,actual)
 validated.append({'namespace':uri,'element':tag,'valid':actual,'schemaSha256':hashlib.sha256(raw).hexdigest()})
print(json.dumps(validated))`;
    const res=childProcess.spawnSync(process.env.MOKREW_XMLSCHEMA_PYTHON??'python3',['-c',validation,schemaRoot],
      {input:JSON.stringify(cases),encoding:'utf8'});
    assert.equal(res.status,0,res.stderr);
    report.xsd=JSON.parse(res.stdout);
    assert.equal(report.xsd.length,cases.length);
    report.cases.push('MS §5.3/4/9/15/27/34 local XSD checks for eleven extension elements');
  });
}
after(()=>{
  if(output&&report.cases.length===total)writeFileSync(output,JSON.stringify(report,null,2)+'\n');
});
