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
import { createXlsxDocumentSession as open, xlsxPart, xlsxSchemaCheck, xlsxFixtureBaseline, xlsxReference } from '../xlsx-session.mjs';
// MS-XLSX §§2.1.4–5. Derive the manifests from the relationships in the
// package. No host Office installation or external data source is required.
import assert from 'node:assert/strict';
import { after, test } from 'node:test';
import { spawnSync } from 'node:child_process';
import { createHash } from 'node:crypto';
import { readFileSync, readdirSync, writeFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { unzipSync, zipSync, strFromU8 as text, strToU8 as bytes } from 'fflate';

const runFiles=xlsxSchemaCheck('slicer-bindings');
const {validateXlsxPackageForSave:validate}=await xlsxPart('spreadsheet/validation.js');
const {readXlsxPackageGraph}=await xlsxPart('opc/partTrees.js');
const fx=runFiles.fixtures;
const external=xlsxReference('slicers');
const root=runFiles.schema;
const schemaInput=[];
const results={version:'MS-XLSX v20261118',corpus:[],exchange:[],rejected:[]};
const hash=x=>createHash('sha256').update(x).digest('hex');
const mapping=parts=>new Map(Object.entries(parts));
const role='http://schemas.microsoft.com/office/2007/relationships/';
const bindings=parts=>readXlsxPackageGraph(mapping(parts)).relationshipSets.flatMap(({sourcePart,relationships})=>
  relationships.filter(r=>r.type===role+'slicer'||r.type===role+'slicerCache').map(r=>
    ({owner:sourcePart,id:r.id,kind:r.type.slice(role.length),target:r.resolvedTarget,sha256:hash(parts[r.resolvedTarget])})));
const change=(pkg,path,before,after)=>{
  const original=text(pkg[path]),revised=original.replace(before,after);
  assert.notEqual(revised,original,path+' '+before);
  return {...pkg,[path]:bytes(revised)};
};
const modes=['incremental','full'];
const cache='xl/slicerCaches/shipping-categories.xml',view='xl/slicers/shipping-views.xml';
const definition='xl/pivotCache/shipment-cache.xml';
const drawing='xl/drawings/drawing1.xml';
const sheet='xl/worksheets/sheet4.xml';
const source=unzipSync(readFileSync(resolve(fx,'xlsx-63-pivot-chart-slicers-and-timeline.xlsx')));
const catalog=s=>s.ast().workbook.advancedData.pivotLinks.slicers;
const read=(s,id)=>s.readWorkbookView({view:'pivotDetails',sheet:'workbook:sheet:'+id,cell:'B4'}).slicers;

function manifest(s) {
  return catalog(s).map(link=>({
    name:link.name,field:link.field,partPath:link.partPath,kind:link.kind,pivotCacheId:link.extensionCacheId,
    tableId:link.tableId,column:link.tableColumn,items:link.items,reports:link.references,olap:link.olap,
    views:link.views.map(v=>{
      const grid=[...s.ast().worksheets.values()].find(g=>g.partPath===v.sheetPart);
      assert.ok(grid,'missing sheet '+v.sheetPart);
      const shapes=grid.drawings.filter(d=>d.kind==='slicer'&&d.slicerName===v.name);
      assert.equal(shapes.length,1,v.name);
      const d=shapes[0];
      assert.equal(v.cache,link.name);
      return {name:v.name,sheet:grid.name,sheetId:grid.id,part:v.partPath,caption:v.caption,height:v.rowHeight,
        columns:v.columnCount,locked:v.lockedPosition,level:v.level,shape:d.name,drawing:d.drawingPartPath,objectId:d.numericId,anchor:d.anchorSource};
    })
  })).sort((a,b)=>a.name.localeCompare(b.name));
}

function roundTrip(file,input,check) {
  const original=unzipSync(input),links=bindings(original);
  const paths=[...new Set(links.map(l=>l.target))];
  const s=open(file,input);
  try {
    validate(mapping(original));
    const controls=manifest(s);
    check(s,controls);
    const result={file,sha256:hash(input),links,controls};
    const grid=[...s.ast().worksheets.values()].find(g=>!g.opaqueSource);
    assert.ok(grid&&!grid.cells.some(c=>c.reference==='Z99'));
    s.apply({kind:'sheet.setTypedCell',sheetId:grid.id,cell:'Z99',content:{kind:'number',value:46317}});
    for(const mode of modes) {
      const out=s.compile({mode}).bytes,parts=unzipSync(out);
      validate(mapping(parts));
      const b=open(file,out);
      try {
        assert.equal(b.ast().worksheets.get(grid.id).cells.find(c=>c.reference==='Z99').content.value,46317);
        assert.deepEqual(manifest(b),controls);
        check(b,controls);
        for (const path of paths) {
          assert.deepEqual(parts[path],original[path],mode+' '+path);
          schemaInput.push([file+' '+mode+' '+path,text(parts[path]),true]);
        }
        result[mode]={sha256:hash(out),unchanged:paths.length};
      } finally {b.close()}
    }
    return result;
  } finally {s.close()}
}

test('S-M04/S-M05 all original slicer parts, anchors and two connected reports survive both compilers',()=>{
  const files=readdirSync(fx).filter(n=>n.endsWith('.xlsx')).sort();
  const original=xlsxFixtureBaseline(fx);
  assert.ok(files.length >= original.size);
  results.samples=files.length;
  for (const file of files) {
    const input=readFileSync(resolve(fx,file));
    if(input[0]!==80) continue;
    const rels=unzipSync(input,{filter:f=>f.name.endsWith('.rels')});
    if(!Object.values(rels).some(buf=>text(buf).includes(role+'slicer'))) continue;
    if (!original.has(file)) {
      results.additional ??= [];
      results.additional.push(roundTrip(file,input,(s,entries)=>assert.ok(entries.length > 0)));
      continue;
    }
    const item=roundTrip(file,input,(s,entries)=>{
      assert.equal(entries.length,1);
      const [link]=entries;
      assert.deepEqual([link.kind,link.name,link.field,link.pivotCacheId],['tabular','ShippingDepartment','Department',9101]);
      assert.deepEqual(link.views.map(v=>[v.sheetId,v.name,v.height,v.columns,v.locked]),
        [['workbook:sheet:80','DepartmentSelector',200025,1,false]]);
      const [c]=read(s,34);
      assert.deepEqual(read(s,80),[c]);
      assert.equal(c.cacheId,901);
      assert.deepEqual(c.references.map(r=>[r.sheetId,r.name]),[[34,'ShipmentCompact'],[80,'ShipmentOutline']]);
      assert.deepEqual(c.items.map(i=>[i.index,i.value,i.selected,i.noData]),[[1,'North',false,false],[0,'East',true,false]]);
    });
    assert.deepEqual(item.links.map(l=>l.kind).sort(),['slicer','slicerCache']);
    results.corpus.push(item);
  }
  assert.deepEqual(results.corpus.map(c=>c.file.split('-')[1]),['63','71','80']);
});

test('S-M04/S-M05 External exchange files with two views per part, table and pivot sources',()=>{
  for(const id of ['M07','K11']) {
    const file=id+'-W-source.xlsx';
    const item=roundTrip(file,readFileSync(resolve(external,file)),(s,links)=>{
      assert.equal(links.length,2);
      assert.equal(new Set(links.flatMap(l=>l.views.map(v=>v.part))).size,1);
      if (id==='M07') {
        const zone=links.find(l=>l.field==='Zone');
        assert.deepEqual(zone.items.map(i=>[i.index,i.selected]),[[0,false],[1,true]]);
        assert.deepEqual(zone.reports.map(r=>r.name),['PortTotals','ShiftTotals']);
        assert.deepEqual(links.map(l=>l.kind),['tabular','tabular']);
      } else {
        assert.deepEqual(links.map(l=>[l.kind,l.field,l.tableId,l.column]),[['table','Station',1,2],['table','Status',1,4]]);
      }
    });
    assert.equal(item.links.length,3);
    results.exchange.push(item);
  }
});

const hierarchy='[Shipment].[Region]';
const hierarchyXml='<cacheHierarchies count="1"><cacheHierarchy uniqueName="'+hierarchy+'" count="2" allUniqueName="[Region].[All]"/></cacheHierarchies>';
const olap='<x14:olap pivotCacheId="9101"><x14:levels count="2"><x14:level uniqueName="[Region].[All]" count="1"/>'+
  '<x14:level uniqueName="[Region].[Area]" sourceCaption="Area" count="1002"><x14:ranges>'+
  '<x14:range startItem="1000"><x14:i n="[Area].[East]" c="East" nd="1"><x14:p n="[Region].[All]"/></x14:i>'+
  '<x14:i n="[Area].[North]" c="North"/></x14:range></x14:ranges></x14:level></x14:levels>'+
  '<x14:selections count="1"><x14:selection n="[Area].[South]"><x14:p n="[Region].[All]"/></x14:selection></x14:selections></x14:olap>';
let levelFixture=change(source,cache,'sourceName="Department"','sourceName="'+hierarchy+'"');
levelFixture=change(levelFixture,cache,/<x14:tabular .*?<\/x14:tabular>/u,olap);
levelFixture=change(levelFixture,definition,'</cacheFields>','</cacheFields>'+hierarchyXml);
levelFixture=change(levelFixture,view,'rowHeight=','level="1" lockedPosition="1" rowHeight=');
test('S-M04 assembled OLAP metadata preserves sparse levels and selections outside cached ranges',()=>{
  results.olap=roundTrip('assembled-levels.xlsx',zipSync(levelFixture,{mtime:new Date(2020,0,2)}),(s,[link])=>{
    const {levels,selections}=link.olap;
    assert.equal(link.field,hierarchy);
    assert.equal(levels.length,2);
    const level=levels[1];
    assert.deepEqual([level.uniqueName,level.caption,level.count,level.sortOrder,level.crossFilter],
      ['[Region].[Area]','Area',1002,'natural','showItemsWithDataAtTop']);
    const [page]=level.ranges;
    assert.equal(page.startItem,1000);
    assert.deepEqual(page.items[0],{name:'[Area].[East]',caption:'East',parents:['[Region].[All]'],noData:true});
    assert.deepEqual(selections,[{name:'[Area].[South]',parents:['[Region].[All]']}]);
    assert.deepEqual([link.views[0].level,link.views[0].locked],[1,true]);
    assert.deepEqual(read(s,80)[0].olap,link.olap);
  });
});

test('S-M04/S-M05 reject broken part ownership, link semantics, source fields, locations and invalid selections',()=>{
  function reject(pkg,label,pattern) {
    assert.throws(()=>validate(mapping(pkg)),err=>{
      assert.match(err.message,pattern,label+': '+err.message);
      results.rejected.push({label,reason:err.message});
      return true;
    },label);
  }
  const alter=(label,path,from,to,pattern,pkg=source)=>reject(change(pkg,path,from,to),label,pattern);
  const owner='xl/_rels/workbook.xml.rels';
  const rels='xl/worksheets/_rels/sheet4.xml.rels';
  alter('wrong cache type','[Content_Types].xml','application/vnd.ms-excel.slicerCache+xml','application/xml',/wrong or shared target/u);
  alter('wrong view type','[Content_Types].xml','application/vnd.ms-excel.slicer+xml','application/xml',/wrong or shared target/u);
  alter('cache attached to sheet',rels,role+'slicer"',role+'slicerCache"',/wrong owner/u);
  alter('view attached to workbook',owner,role+'slicerCache"',role+'slicer"',/wrong owner/u);
  alter('external target',owner,'Target="slicerCaches/shipping-categories.xml"','TargetMode="External" Target="https://example.invalid/remote.xml"',/wrong or shared target/u);
  alter('undeclared cache','xl/workbook.xml','rIdShippingSlicerCache','unused',/missing or repeated reference/u);
  alter('undeclared view',sheet,'rIdShippingSlicer','absent',/missing or repeated reference/u);
  alter('duplicate view reference',sheet,'<ns0:slicer r:id="rIdShippingSlicer"/>','$&$&',/repeated view part/u);
  alter('unreferenced cache',owner,/<Relationship [^>]*Id="rIdShippingSlicerCache"[^>]*\/>/u,'',/unreferenced part/u);
  alter('wrong view root',view,/x14:slicers/gu,'x14:other',/invalid root/u);
  alter('wrong cache namespace',cache,'spreadsheetml/2009/9/main','spreadsheetml/2009/9/other',/invalid root/u);
  const outgoing=bytes('<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'+
    '<Relationship Id="extra" Type="'+role+'slicer" Target="../slicers/shipping-views.xml"/></Relationships>');
  reject({...source,'xl/slicerCaches/_rels/shipping-categories.xml.rels':outgoing},'cache to view',/forbidden outgoing/u);
  reject({...source,'xl/slicers/_rels/shipping-views.xml.rels':outgoing},'view to view',/forbidden outgoing/u);
  alter('empty views',view,/<x14:slicer [^>]*\/>/u,'',/empty slicer view part/u);
  alter('duplicate case-insensitive name',view,'</x14:slicers>','<x14:slicer name="departmentselector" cache="ShippingDepartment" rowHeight="1"/>$&',/duplicate or invalid view name/u);
  alter('wrong drawing name',drawing,'control:slicer name="DepartmentSelector"','control:slicer name="NotAView"',/no matching drawing/u);
  alter('wrong linked cache',view,'cache="ShippingDepartment"','cache="Missing"',/missing view cache/u);
  alter('missing rowHeight',view,'rowHeight="200025"','',/invalid rowHeight/u);
  for (const count of [0,20001]) alter('invalid columns '+count,view,'rowHeight=', 'columnCount="'+count+'" rowHeight=',/invalid view columns/u);
  alter('non OLAP level',view,'rowHeight=','level="0" rowHeight=',/invalid view level/u);
  alter('wrong source ID',cache,'pivotCacheId="9101"','pivotCacheId="901"',/invalid pivotCacheId/u);
  alter('timeline ID substituted',cache,'pivotCacheId="9101"','pivotCacheId="9102"',/invalid pivotCacheId/u);
  alter('wrong field',cache,'sourceName="Department"','sourceName="DoesNotExist"',/invalid sourceName/u);
  alter('server-only field',definition,'name="Department"','name="Department" serverField="true"',/invalid sourceName/u);
  alter('wrong report sheet',cache,'tabId="34"','tabId="80"',/invalid connected PivotTable/u);
  alter('empty reports',cache,/<x14:pivotTables>.+?<\/x14:pivotTables>/u,'<x14:pivotTables/>',/empty pivotTables/u);
  alter('count mismatch',cache,'items count="2"','items count="3"',/invalid i count/u);
  alter('repeated member',cache,'x="1" s="0"','x="0" s="0"',/invalid member index/u);
  alter('outside dictionary',cache,'x="1" s="0"','x="2" s="0"',/invalid member index/u);
  alter('malformed selection',cache,'s="0"','s="yes"',/invalid s/u);
  alter('malformed no-data bit',cache,'s="0"','s="0" nd="2"',/invalid nd/u);
  alter('OLAP wrong hierarchy',definition,'uniqueName="'+hierarchy+'"','uniqueName="[Other]"',/invalid OLAP source/u,levelFixture);
  alter('OLAP illegal measure',definition,'allUniqueName=','measure="true" allUniqueName=',/invalid OLAP source/u,levelFixture);
  alter('OLAP All level',view,'level="1"','level="0"',/invalid view level/u,levelFixture);
  alter('OLAP index overflow',view,'level="1"','level="2"',/invalid view level/u,levelFixture);
  alter('OLAP misaligned page',cache,'startItem="1000"','startItem="1"',/invalid OLAP page/u,levelFixture);
  alter('OLAP level end',cache,'count="1002"','count="1001"',/invalid OLAP page/u,levelFixture);
  alter('OLAP wrong selection count',cache,'selections count="1"','selections count="2"',/invalid selection count/u,levelFixture);
  alter('OLAP member name',cache,'n="[Area].[North]"','',/missing i@n/u,levelFixture);
  {
    const parts=unzipSync(readFileSync(resolve(external,'K11-W-source.xlsx')));
    const path=bindings(parts).find(record=>record.kind==='slicerCache').target;
    for (const key of ['tableId','column']) {
      alter('table '+key,path,new RegExp(key+'="[0-9]+"','u'),key+'="407"',/invalid source table or column/u,parts);
    }
  }
});

test('broken cross-part names remain inspectable but cannot be published by either compiler',()=>{
  const broken=change(source,view,'cache="ShippingDepartment"','cache="NoSuchCache"');
  const input=zipSync(broken);
  const s=open('missing-binding.xlsx',input);
  try {
    const sheetId=s.ast().workbook.sheets[0].id;
    s.apply({kind:'sheet.setTypedCell',sheetId,cell:'Z99',content:{kind:'number',value:9}});
    const revision=s.state().revision;
    for(const mode of modes) {
      assert.throws(()=>s.compile({mode}),/XLSX slicer .*missing view cache/u);
      assert.equal(s.state().revision,revision);
      assert.deepEqual(unzipSync(input)[view],broken[view]);
    }
    results.blockedModes=modes;
  } finally {s.close()}
});

test('MS-XLSX §5.4 independent cache and view schema checks against locally published definitions',()=>{
  for (const [part,match,replacement] of [
    [view,'rowHeight="200025"',''],[view,'cache="ShippingDepartment"',''],[view,'rowHeight=','columnCount="-1" rowHeight='],
    [view,/<x14:slicer [^>]*\/>/u,''],[cache,'sourceName="Department"',''],[cache,'s="0"','s="yes"'],
    [cache,'tabId="34"','tabId="-1"'],[cache,'x="1" s="0"','s="0"'],[cache,'pivotCacheId="9101"','']
  ]) schemaInput.push([part+' '+match,text(change(source,part,match,replacement)[part]),false]);
  const code=String.raw`
import re,json,sys,hashlib
from pathlib import Path
from lxml import etree as et
base=Path(sys.argv[1])
raw=(base/'ms-xlsx.txt').read_bytes()
ms=raw.decode('utf-8')
assert '[MS-XLSX] - v20261118' in ms
# Strip only the page headers interspersed within §5.4.
ms=re.sub(r'\f\d+ / 437\s+\[MS-XLSX\] - v20261118\s+Excel .*?Release: November 18, 2026\s+', '', ms,flags=re.S)
ns='http://www.w3.org/2001/XMLSchema'
x='http://schemas.openxmlformats.org/spreadsheetml/2006/main'
x14='http://schemas.microsoft.com/office/spreadsheetml/2009/9/main'
xr='http://schemas.microsoft.com/office/spreadsheetml/2016/revision10'
def fragment(name):
 return re.search(r'<xsd:schema\b[^>]*targetNamespace="'+re.escape(name)+r'"[^>]*>.*?</xsd:schema>',ms,re.S).group()
legacy=et.Element('{'+ns+'}schema',nsmap={'xsd':ns,None:x},targetNamespace=x,elementFormDefault='qualified')
for file,names in [('sml.xsd',['CT_Extension','CT_ExtensionList','EG_ExtensionList']),('shared-commonSimpleTypes.xsd',['ST_Xstring','ST_Guid'])]:
 for el in et.parse(str(base/'schema4'/file)).getroot():
  if el.get('name') in names:legacy.append(el)
revision=fragment(xr).replace('xlbasictypes.xsd','urn:sml')
schemas={'urn:sml':et.tostring(legacy),'urn:xr':revision.encode()}
class Resolver(et.Resolver):
 def resolve(self,url,public,ctx):
  if url not in schemas:raise ValueError(url)
  return self.resolve_string(schemas[url],ctx)
parser=et.XMLParser(resolve_entities=False,no_network=True)
parser.resolvers.add(Resolver())
section=fragment(x14)
cache=section[section.index('<xsd:element name="slicerCacheDefinition"'):section.index('<xsd:element name="conditionalFormattings"')]
views=section[section.index('<xsd:element name="slicers"'):]
xml=section[:section.index('>')+1]+'<xsd:import namespace="'+x+'" schemaLocation="urn:sml"/><xsd:import namespace="'+xr+'" schemaLocation="urn:xr"/>'+cache+views
validator=et.XMLSchema(et.fromstring(xml.encode(),parser))
summary={'sourceSha256':hashlib.sha256(raw).hexdigest(),'schemaSha256':hashlib.sha256(xml.encode()+b''.join(schemas.values())).hexdigest(),'passed':0,'rejected':0}
summary['rawPassed']=0
summary['mcIgnorable']=[]
for name,payload,expected in json.load(sys.stdin):
 doc=et.fromstring(payload.encode(),parser)
 raw=validator.validate(doc)
 if raw:summary['rawPassed']+=1
 # External writes an MC directive on the root. Verify that this alone caused
 # raw validation to fail and that the declared x namespace is understood.
 # No application content, including x:ext and x15:tableSlicerCache, is removed.
 mc='{http://schemas.openxmlformats.org/markup-compatibility/2006}Ignorable'
 if mc in doc.attrib:
  assert not raw and len(validator.error_log)==1 and mc in validator.error_log[0].message
  assert doc.attrib[mc]=='x' and doc.nsmap['x']==x
  summary['mcIgnorable'].append(name)
  del doc.attrib[mc]
 ok=validator.validate(doc)
 assert ok==expected,(name,validator.error_log)
 summary['passed' if ok else 'rejected']+=1
print(json.dumps(summary))
`;
  const res=spawnSync(process.env.MOKREW_XMLSCHEMA_PYTHON??'python3',['-c',code,root],
    {input:JSON.stringify(schemaInput),encoding:'utf8'});
  assert.equal(res.status,0,res.stderr);
  results.xsd=JSON.parse(res.stdout);
  assert.equal(results.xsd.passed,28);
  assert.equal(results.xsd.rawPassed,16);
  assert.equal(results.xsd.mcIgnorable.length,12);
  assert.equal(results.xsd.rejected,9);
});

after(() => {
  assert.ok(results.xsd, 'Incomplete exchange report');
  writeFileSync(runFiles.reportFile, JSON.stringify(results, null, 2)+'\n');
});
