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
import { createXlsxDocumentSession as open, xlsxPart, xlsxSchemaCheck, xlsxReference } from '../xlsx-session.mjs';
// Workbook-only reports and slicer extensions. All package changes are in memory.
import assert from 'node:assert/strict';
import {test,after} from 'node:test';
import {createHash} from 'node:crypto';
import {spawnSync} from 'node:child_process';
import {readFileSync,readdirSync,writeFileSync} from 'node:fs';
import {resolve} from 'node:path';
import {zipSync,unzipSync,strFromU8 as text} from 'fflate';
import {source,assembleWorkbookReport,replaceReportXml as change,reportParts,reportExtensions} from '../xlsx-workbook-report-fixture.mjs';

const runFiles=xlsxSchemaCheck('pivot-workbook-extensions');
const {validateXlsxPackageForSave:validate}=await xlsxPart('spreadsheet/validation.js');
const fx=runFiles.fixtures,output=runFiles.reportFile,external=xlsxReference('slicers');
const root=runFiles.schema;
const hash=value=>createHash('sha256').update(value).digest('hex');
const pack=z=>zipSync(z,{mtime:new Date(2026,11,16)});
const check=z=>validate(new Map(Object.entries(z)));
const {wb,links,olap,cube,conn,sheetPivot,cache,report,second}=reportParts;
const {x15,versions,marker,server,reportValues}=reportExtensions;
const basis=readFileSync(resolve(fx,source)),original=unzipSync(basis);
const result={standard:'MS-XLSX v20261118',basis:{source,sha256:hash(basis)},rejected:[],saves:[]};
const sample=assembleWorkbookReport(original);
const advanced=s=>s.ast().workbook.advancedData;

const toSchema=[];
function addSchema(label,z){
  const xml=Object.fromEntries(Object.entries(z)
    .filter(([name])=>name===wb||name===cube||name===olap||name===report||name===second||
      name.startsWith('xl/slicerCaches/')&&name.endsWith('.xml'))
    .map(([name,data])=>[name,text(data)]));
  toSchema.push({label,xml});
}
const profile=(s,name)=>s.readWorkbookView({view:'workbench'}).workbook.sheets.flatMap(sheet=>sheet.drawings)
  .find(item=>item.slicer?.name===name)?.slicer;
const edit=(s,l,sheetId,missingMode,extra={})=>s.apply({kind:'sheet.editSlicer',sheetId,
  name:l.views[0].name,cachePart:l.partPath,caption:'Region',columns:2,height:0.8,missingMode,...extra});
function touch(s,sheetId) {
  s.apply({kind:'sheet.setTypedCell',sheetId,cell:'Z99',content:{kind:'number',value:46317}});
}
function verifyCube(s,hidden=true) {
  const data=advanced(s), [link]=data.pivotLinks.slicers;
  const caches=data.pivotCacheDefinitions.filter(c=>c.cacheGroup);
  assert.deepEqual(caches.map(c=>[c.cacheGroup,c.cacheId,c.extensionCacheId,c.slicerData,c.source.connectionId]),
    [['olapSlicer',903,9103,true,24],['workbookReport',904,9104,false,24]]);
  assert.deepEqual(caches[1].cacheIdVersion,{supported:5,created:6});
  const tables=data.pivotTables.filter(t=>t.nonWorksheet);
  assert.deepEqual(tables.map(t=>[t.name,t.sourcePart,t.relationshipId,t.cacheId]),
    [['ChartTotals',wb,'ChartTable',904],['ChartDetail',wb,'Another',904]]);
  for(const t of tables){
    assert.equal(t.pivotData.cacheId,9104);
    assert.deepEqual([t.pivotData.rowCount,t.pivotData.columnCount],[2,3]);
    assert.deepEqual(t.serverFormats,[{culture:'en-US',format:'0.00'}]);
    const cells=t.pivotData.rows.flatMap(row=>row.cells);
    assert.deepEqual(cells.map(item=>item.type),['n','str','b','e','bl','d']);
    assert.deepEqual(cells.map(item=>item.value),[42.5,'North East',true,{error:'#N/A'},null,'2026-02-28T13:05:07Z']);
    assert.deepEqual(cells[0].style,{formatIndex:0,bold:true,italic:false,strike:false,underline:false,background:'FFEEFF00',foreground:'FF111111'});
  }
  assert.deepEqual(link.workbookReports,[{name:'ChartTotals',ignoredTabId:4294967295},{name:'ChartDetail',ignoredTabId:0}]);
  assert.deepEqual(link.references,[]);
  assert.deepEqual(link.hiddenLevels,hidden?[{uniqueName:'[Region].[Area]',count:1}]:undefined);
  assert.equal(link.views[0].hideEmpty,hidden);
  const model=profile(s,link.views[0].name);
  assert.equal(model.selectable,false);
  assert.deepEqual(model.connectedReports,['ChartTotals','ChartDetail']);
  assert.deepEqual(model.items.filter(i=>!model.hideEmpty||!i.noData).map(i=>i.value).sort(),
    hidden?['[Area].[North]']:['[Area].[East]','[Area].[North]']);
  return {caches:caches.map(c=>({group:c.cacheGroup,id:c.cacheId,extended:c.extensionCacheId,version:c.cacheIdVersion})),
    reports:tables.map(t=>({name:t.name,owner:t.sourcePart,id:t.relationshipId,cacheId:t.cacheId})),
    pivotData:tables[0].pivotData,serverFormats:tables[0].serverFormats,
    consumers:link.workbookReports,level:link.views[0].level,hidden:link.hiddenLevels};
}
function round(s,label,verify,unaltered={}) {
  for(const mode of ['incremental','full']){
    const data=s.compile({mode}).bytes,z=unzipSync(data); check(z);
    const reopened=open('saved.xlsx',data);
    try{
      const snapshot=verify(reopened);
      const unmodified={};
      for(const [path,value] of Object.entries(unaltered)){
        assert.equal(hash(z[path]),hash(value),label+' '+mode+' '+path);
        unmodified[path]=hash(value);
      }
      addSchema(label+' '+mode,z);
      result.saves.push({label,mode,unmodified,snapshot});
    } finally {reopened.close()}
  }
}
test('workbook-only reports use distinct OLAP caches and survive edits and both compilers',()=>{
  check(sample);addSchema('assembled',sample);
  const s=open('cube.xlsx',pack(sample));
  try{
    const sid='workbook:sheet:80';
    result.assembled=verifyCube(s);
    touch(s,sid);
    const stable=Object.fromEntries([report,second,cube,olap].map(path=>[path,sample[path]]));
    const verify=(b,hidden)=>{
      assert.equal(b.ast().worksheets.get(sid).cells.find(c=>c.reference==='Z99').content.value,46317);
      verifyCube(b,hidden);return {Z99:46317,hidden};
    };
    round(s,'cube unrelated',b=>verify(b,true),{...stable,[cache]:sample[cache]});
    for(const hide of [false,true]){
      edit(s,advanced(s).pivotLinks.slicers[0],sid,hide?'hide':'showItemsWithNoData');
      verifyCube(s,hide);
      assert.ok(s.undo());verifyCube(s,!hide);
      assert.ok(s.redo());verifyCube(s,hide);
      round(s,hide?'cube hide':'cube show',b=>verify(b,hide),stable);
    }
  }finally{s.close()}
});
const status=s=>advanced(s).pivotLinks.slicers.find(l=>l.field==='Status');
function verifyTable(s,hidden,sortOrder,crossFilter){
  const list=advanced(s).pivotLinks.slicers;
  assert.equal(list.length,2);
  const l=status(s),station=list.find(item=>item.field==='Station');
  assert.equal(l.declaration.namespace,x15);assert.ok(l.declaration.relationshipId);
  assert.deepEqual([l.tableId,l.tableColumn,station.tableId,station.tableColumn],[1,4,1,2]);
  assert.deepEqual(l.tableOptions,{sortOrder,customListSort:true,crossFilter});
  assert.equal(l.views[0].hideEmpty,hidden);
  assert.equal(station.views[0].hideEmpty,false);
  assert.equal(profile(s,l.views[0].name).hideEmpty,hidden);
  return {id:l.declaration.relationshipId,cache:l.partPath,column:l.tableColumn,options:l.tableOptions,hidden};
}
const prior=unzipSync(readFileSync(resolve(external,'K11-W-source.xlsx')));
test('x15 table memberships, defaults, sort order and no-data visibility from both exchange directions',()=>{
  result.exchanges=[];
  for(const name of ['K11-table.xlsx','K11-W-source.xlsx']){
    const raw=readFileSync(resolve(external,name)),z=unzipSync(raw),s=open(name,raw);
    const sid='workbook:sheet:1';
    try{
      check(z);addSchema(name,z);
      const originalTable=verifyTable(s,false,'ascending','showItemsWithDataAtTop');
      result.exchanges.push({name,sha256:hash(raw),original:originalTable});
      const unchanged=Object.fromEntries(advanced(s).pivotLinks.slicers.map(l=>[l.partPath,z[l.partPath]]));
      touch(s,sid);
      function verify(b,hidden,order,cross){
        assert.equal(b.ast().worksheets.get(sid).cells.find(c=>c.reference==='Z99').content.value,46317);
        return verifyTable(b,hidden,order,cross);
      }
      round(s,name+' unchanged',b=>verify(b,false,'ascending','showItemsWithDataAtTop'),unchanged);
      edit(s,status(s),sid,'hide',{descending:true,buttonWidth:2.1});
      round(s,name+' hide',b=>verify(b,true,'descending','showItemsWithDataAtTop'));
      edit(s,status(s),sid,'showItemsWithNoData',{descending:false});
      round(s,name+' show',b=>verify(b,false,'ascending','showItemsWithNoData'));
    }finally{s.close()}
  }
});

test('no-data visibility applies to the named level only, with no fabricated sparse counts',()=>{
  const extra=change(sample,cache,'slicerCacheHideItemsWithNoData count="1">',
    'slicerCacheHideItemsWithNoData count="2"><x15:slicerCacheOlapLevelName uniqueName="[Region].[All]" count="0"/>');
  const sid='workbook:sheet:80';
  const book=open('levels.xlsx',pack(extra));
  try{
    const link=advanced(book).pivotLinks.slicers[0];
    edit(book,link,sid,'showItemsWithNoData');
    for(const mode of ['incremental','full']){
      const out=book.compile({mode}).bytes;
      check(unzipSync(out));
      const saved=open('retained.xlsx',out);
      try{
        const kept=advanced(saved).pivotLinks.slicers[0];
        assert.deepEqual(kept.hiddenLevels,[{uniqueName:'[Region].[All]',count:0}]);
        assert.equal(kept.views[0].hideEmpty,false);
      }finally{saved.close()}
    }
  }finally{book.close()}
  let sparse=change(sample,cache,'uniqueName="[Region].[Area]" count="2"','uniqueName="[Region].[Area]" count="1002"');
  sparse=change(sparse,cache,'startItem="0"','startItem="1000"');
  const doc=open('sparse.xlsx',pack(sparse));
  try{
    const current=()=>advanced(doc).pivotLinks.slicers[0];
    edit(doc,current(),sid,'showItemsWithNoData');
    const before=hash(doc.serialize());
    assert.throws(()=>edit(doc,current(),sid,'hide'),/缓存不完整/u);
    assert.equal(hash(doc.serialize()),before);
    assert.equal(current().views[0].hideEmpty,false);
    result.sparse='known 2/1002 members, unavailable count rejected, state unchanged';
  }finally{doc.close()}
});
test('table column identifiers are independent of column offsets',()=>{
  const data=change(change(prior,'xl/tables/table1.xml','id="4" name="Status"','id="47" name="Status"'),
    'xl/slicerCaches/slicerCache2.xml','column="4"','column="47" customListSort="0"');
  check(data);
  const s=open('columns.xlsx',pack(data));
  try{
    const link=status(s);
    assert.equal(link.tableColumn,47);
    assert.equal(link.tableOptions.customListSort,false);
    assert.equal(profile(s,link.views[0].name).columnId,3);
  }finally{s.close()}
});

test('broken extension ownership, versions, references, typed values and fields block publication',()=>{
  const alter=(id,path,from,to,pattern,base=sample)=>{
    const z=change(base,path,from,to);
    assert.throws(()=>check(z),err=>{
      assert.match(err.message,pattern,id+' '+from+' '+err.message);
      result.rejected.push({id,path,from:String(from).slice(0,70),reason:err.message});
      return true;
    },id+' '+from);
  };
  for(const [id,path,key] of [
    ['012',wb,'876F7934'],['039',wb,'841E416B'],['040',wb,'983426D0'],['002',report,'C510F80B'],
    ['053',cache,'470722E0'],['060',cache,'03082B11'],['063',report,'44433962'],['064',cube,'ABF5C744'],
  ])alter(id,path,key,'DEADBEEF',/misplaced|repeated/u);
  alter('001',wb,'r:id="ChartTable"','r:id="missing"',/pivotTableReference/u);
  alter('001',wb,'r:id="ChartTable"','r:id="Another"',/duplicate pivotTableReference/u);
  alter('001',report,'A1:C2','A11:C12',/begin at A1/u);
  alter('001',report,'enableEdit="0"','enableEdit="1"',/editing/u);
  for(const item of ['pivotEdits','pivotChanges','conditionalFormats'])
    alter('001',report,'enableEdit="0"/>','enableEdit="0"><x14:'+item+'/></x14:pivotTableDefinition>',/editing/u);
  alter('001',report,'ChartTotals','shipmentcompact',/duplicate non-worksheet/u);
  alter('001',report,'cacheId="904"','cacheId="903"',/must use an x15 cache/u);
  alter('001',links,'Id="ChartTable" Target="pivotTables/chart-only.xml"','Id="ChartTable" Target="pivotTables/outline-layout.xml"',/must use an x15 cache|duplicate|worksheet|multiple/u);
  alter('001',wb,'</x15:pivotTableReferences>','$&<x15:pivotTableReference r:id="Another"/>',/misplaced/u);
  alter('040',wb,/<x15:pivotTableReference r:id="[^"]+"\/>/gu,'',/reference list/u);
  alter('040',wb,'</x15:pivotTableReferences>','<x15:pivotTableReference r:id="rIdCalendarPivotCache"/>$&',/unresolved pivotTableReference/u);
  alter('012',olap,'slicerData="1"','slicerData="0"',/slicerData/u);
  alter('012',olap,'pivotCacheId="9103"','pivotCacheId="0"',/extension cache ID/u);
  alter('012',cache,'pivotCacheId="9103"','pivotCacheId="9104"',/non-worksheet|OLAP slicer cache/u);
  alter('039',cube,'type="external"','type="worksheet"',/OLAP connection/u);
  alter('039',conn,'<olapPr/>','',/OLAP connection/u);
  alter('039',cube,versions,'',/missing pivotCacheIdVersion/u);
  alter('039',wb,'cacheId="904"','cacheId="903"',/duplicate cacheId/u);
  alter('064',cube,marker+versions,versions+marker,/must follow/u);
  alter('064',cube,'cacheIdCreatedVersion="6"','cacheIdCreatedVersion="256"',/cacheIdCreatedVersion/u);
  alter('064',cube,'cacheIdSupportedVersion="5"','',/cacheIdSupportedVersion/u);
  alter('064',cube,'pivotCacheId="9104"','pivotCacheId="9103"',/extension cache ID/u);
  alter('002',report,'pivotTableServerFormats count="1"','pivotTableServerFormats count="2"',/serverFormat count/u);
  alter('002',report,'in="0"','in="1"',/server format index/u);
  alter('002',report,'bc="FFEEFF00"','bc="blue"',/server color/u);
  alter('002',sheetPivot,'</pivotTableDefinition>','<extLst>'+server+'</extLst>$&',/workbook-only/u);
  alter('063',sheetPivot,'</pivotTableDefinition>','<extLst>'+reportValues+'</extLst>$&',/workbook-only/u);
  alter('063',report,'cacheId="9104"','cacheId="904"',/pivotTableData.cacheId/u);
  alter('063',report,'rowCount="2"','rowCount="3"',/dimensions/u);
  alter('063',report,'columnCount="3"','columnCount="4"',/dimensions/u);
  alter('063',report,'pivotRow count="3"','pivotRow count="2"',/invalid c count/u);
  alter('063',report,'r="0"','r="1"',/row index/u);
  alter('063',report,'i="0"','i="3"',/column index/u);
  for(const [from,to] of [['42.5','NaN'],['>true<','>yes<'],['#N/A','#DIV!'],['2026-02-28','2026-02-29'],['<x15:v/>','<x15:v>1</x15:v>']])
    alter('063',report,from,to,/literal/u);
  alter('053',cache,'slicerCacheHideItemsWithNoData count="1"','slicerCacheHideItemsWithNoData count="2"',/level count/u);
  alter('053',cache,'uniqueName="[Region].[Area]" count="1"','uniqueName="[Other]" count="1"',/invalid hidden level/u);
  alter('053',cache,'uniqueName="[Region].[Area]" count="1"','uniqueName="[Region].[Area]" count="0"',/hidden count/u);
  alter('060',cache,'name="ChartTotals"','name="ShipmentOutline"',/non-worksheet/u);
  alter('060',cache,'name="ChartTotals"','name="ChartDetail"',/non-worksheet/u);
  alter('060',cache,'tabId="0"','',/invalid tabId/u);
  alter('060',second,'createdVersion="6"','createdVersion="2"',/non-worksheet/u);
  alter('060',second,'createdVersion="6"','createdVersion="6" showCalcMbrs="0"',/calculated members/u);
  alter('060',second,'enableEdit="0"','enableEdit="0" calculatedMembersInFilters="1"',/calculated members/u);
  if(prior){
    const p='xl/slicerCaches/slicerCache2.xml';
    alter('047',wb,'<x14:slicerCache r:id="rId3"','<x15:slicerCache r:id="rId3"',/reference list/u,prior);
    alter('047',wb,'r:id="rId3"','r:id="rId2"',/repeated reference/u,prior);
    alter('048',p,'2F2917AC','00000000',/misplaced tableSlicerCache/u,prior);
    alter('048',p,'tableId="1"','tableId="2"',/source table or column/u,prior);
    alter('048',p,'column="4"','column="2"',/source table or column/u,prior);
    alter('048',p,'column="4"','column="4" customListSort="bad"',/customListSort/u,prior);
    alter('048',p,'column="4"','column="4" sortOrder="random"',/sortOrder/u,prior);
    alter('048',p,'column="4"','column="4" crossFilter="hide"',/crossFilter/u,prior);
  }
});

test('independent MS-XLSX §§5.3–4, transitional SML, and original package inventory',()=>{
  const py=String.raw`
import sys,re,json,hashlib,collections,copy,zipfile
from pathlib import Path
from lxml import etree as E
root=Path(sys.argv[1]);fx=Path(sys.argv[2])
parser=E.XMLParser(resolve_entities=False,no_network=True)
source=(root/'ms-xlsx.txt').read_bytes()
assert b'[MS-XLSX] - v20261118' in source
ms=re.sub(r'\f\d+ / 437\s+\[MS-XLSX\] - v20261118\s+Excel .*?Release: November 18, 2026\s+', '',source.decode(),flags=re.S)
x14='http://schemas.microsoft.com/office/spreadsheetml/2009/9/main'
x15='http://schemas.microsoft.com/office/spreadsheetml/2010/11/main'
x='http://schemas.openxmlformats.org/spreadsheetml/2006/main'
r='http://schemas.openxmlformats.org/officeDocument/2006/relationships'
s='http://schemas.openxmlformats.org/officeDocument/2006/sharedTypes'
def q(ns,name):return '{'+ns+'}'+name
wanted={
 q(x15,'pivotTableReference'):'001',q(x15,'pivotTableServerFormats'):'002',q(x14,'pivotCaches'):'012',
 q(x15,'pivotCaches'):'039',q(x15,'pivotTableReferences'):'040',q(x15,'slicerCaches'):'047',
 q(x15,'tableSlicerCache'):'048',q(x15,'slicerCacheHideItemsWithNoData'):'053',q(x15,'slicerCachePivotTables'):'060',
 q(x15,'pivotTableData'):'063',q(x15,'pivotCacheIdVersion'):'064'}
def sha(blob):return hashlib.sha256(blob).hexdigest()
report={'sourceSHA256':sha(source),'inventory':{'packages':0,'nonZip':0,'hits':[]},'definitions':{},'positive':{},'negative':[],'compiledParts':0}
for file in sorted(fx.iterdir()):
    if file.suffix.lower() not in ('.xlsx','.xlsm'):continue
    if not zipfile.is_zipfile(file):
        report['inventory']['nonZip']+=1
        continue
    report['inventory']['packages']+=1
    with zipfile.ZipFile(file) as z:
        for part in z.namelist():
            if not part.endswith('.xml'):continue
            xml=z.read(part)
            if x14.encode() not in xml and x15.encode() not in xml:continue
            for node in E.fromstring(xml,parser).iter():
                if node.tag in wanted:report['inventory']['hits'].append([file.name,part,wanted[node.tag]])
def include(uri,filename):return '<xsd:import namespace="'+uri+'" schemaLocation="'+(root/'schema4'/filename).as_uri()+'"/>'
def schema(ns,names):
    src=re.search(r'<xsd:schema\b[^>]*targetNamespace="'+re.escape(ns)+r'"[^>]*>.*?</xsd:schema>',ms,re.S).group()
    blocks=[]
    for name in names:
        if name.startswith(('CT_','ST_')):
            kind='complexType' if name.startswith('CT_') else 'simpleType'
            value=re.search(r'<xsd:'+kind+' name="'+name+r'">.*?</xsd:'+kind+'>',src,re.S).group()
        else:
            value=re.search(r'<xsd:element name="'+name+r'" type="[^"]+"\s*/>',src).group()
        blocks.append(value)
    report['definitions'][ns]=sha(''.join(blocks).encode())
    # Two named types without a top-level element declaration in §5.3.
    # Bind their exact §2.4.1/2 names to enable isolated XML validation.
    if ns==x15:
        blocks.extend(['<xsd:element name="pivotTableReference" type="CT_PivotTableReference"/>',
                       '<xsd:element name="pivotTableServerFormats" type="CT_PivotTableServerFormats"/>'])
    header=src[:src.index('>')]+' xmlns:s="'+s+'">'
    extra=('<xsd:import namespace="'+x14+'" schemaLocation="urn:x14"/>') if ns==x15 else ''
    return (header+include(x,'sml.xsd')+include(r,'shared-relationshipReference.xsd')+include(s,'shared-commonSimpleTypes.xsd')+
            extra+''.join(blocks).replace('x:ST_Xstring','s:ST_Xstring')+'</xsd:schema>').encode()
schema14=schema(x14,['pivotCaches','CT_SlicerCaches','CT_SlicerCache','CT_SlicerCachePivotTables','CT_SlicerCachePivotTable',
   'ST_TabularSlicerCacheSortOrder','ST_SlicerCacheCrossFilter'])
schema15=schema(x15,['pivotCaches','pivotTableReferences','slicerCaches','tableSlicerCache','slicerCacheHideItemsWithNoData',
   'slicerCachePivotTables','pivotTableData','pivotCacheIdVersion','CT_TableSlicerCache','CT_SlicerCacheHideNoData',
   'CT_SlicerCacheOlapLevelName','CT_PivotTableReferences','CT_PivotTableReference','CT_PivotTableData','CT_PivotRow',
   'CT_PivotValueCell','CT_PivotValueCellExtra','ST_SXVCellType','CT_PivotTableServerFormats','CT_PivotCacheIdVersion'])
class Resolve(E.Resolver):
    def resolve(self,url,pubid,context):
        if url=='urn:x14':return self.resolve_string(schema14,context)
parser.resolvers.add(Resolve())
validators={ns:E.XMLSchema(E.fromstring(blob,parser)) for ns,blob in [(x14,schema14),(x15,schema15)]}
sml=E.XMLSchema(E.parse(str(root/'schema4/sml.xsd'),parser))
invalid=set();counts=collections.Counter()
for case in json.load(sys.stdin):
    for path,xml in case['xml'].items():
        element=E.fromstring(xml.encode(),parser)
        if path.startswith(('xl/pivotTables/','xl/pivotCache/')):
            sml.assertValid(element)
            report['compiledParts']+=1
        for node in element.iter():
            if node.tag not in wanted:continue
            id=wanted[node.tag]
            v=validators[E.QName(node).namespace]
            v.assertValid(node);counts[id]+=1
            if id in invalid:continue
            bad=copy.deepcopy(node)
            if id=='001':del bad.attrib[q(r,'id')]
            if id=='002':del bad.attrib['count']
            if id in ['012','039','040','047']:del bad[0].attrib[q(r,'id')]
            if id=='048':bad.set('crossFilter','hide')
            if id=='053':bad.set('count','-1')
            if id=='060':del bad[0].attrib['tabId']
            if id=='063':bad[0][0].set('t','unknown')
            if id=='064':bad.set('cacheIdCreatedVersion','256')
            assert not v.validate(bad),id
            invalid.add(id)
assert len(invalid)>0
report['positive']=dict(sorted(counts.items()));report['negative']=sorted(invalid)
print(json.dumps(report))
`;
  const checked=spawnSync(process.env.MOKREW_XMLSCHEMA_PYTHON??'python3',['-c',py,root,fx],
    {input:JSON.stringify(toSchema),encoding:'utf8',maxBuffer:16*1024*1024});
  assert.equal(checked.status,0,checked.stderr);
  result.xsd=JSON.parse(checked.stdout);
  {
    assert.equal(result.xsd.negative.length,11);
    assert.equal(result.xsd.compiledParts,28);
  }
});

after(() => {
  assert.ok(result.xsd?.negative.length===11 && result.rejected.length && result.saves.length===18 && result.sparse, 'Incomplete exchange report');
  writeFileSync(output, JSON.stringify(result, null, 2)+'\n');
});
