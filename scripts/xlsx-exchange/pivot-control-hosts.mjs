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
// MS-XLSX §§2.4.9,13,37,49–51,56,65. Host elements are different from the
// standalone view/cache documents covered by the two binding suites.
import assert from 'node:assert/strict';
import {after,test} from 'node:test';
import {spawnSync} from 'node:child_process';
import {createHash} from 'node:crypto';
import {readFileSync,writeFileSync} from 'node:fs';
import {resolve} from 'node:path';
import {unzipSync,zipSync,strFromU8 as text,strToU8 as bytes} from 'fflate';

const runFiles=xlsxSchemaCheck('pivot-control-hosts');
const {validateXlsxPackageForSave:validate}=await xlsxPart('spreadsheet/validation.js');
const fixtures=runFiles.fixtures,output=runFiles.reportFile,external=xlsxReference('slicers');
const schemaRoot=runFiles.schema;
const files=['xlsx-63-pivot-chart-slicers-and-timeline.xlsx','xlsx-71-pivot-display-state.xlsx',
  'xlsx-80-viewport-chart-rendering.xlsx','xlsx-121-harbor-native-timeline.xlsx'];
const sha=b=>createHash('sha256').update(b).digest('hex');
const wb='xl/workbook.xml',ws='xl/worksheets/sheet4.xml',dr='xl/drawings/drawing1.xml',pc='xl/pivotCache/shipment-cache.xml';
const original=unzipSync(readFileSync(resolve(fixtures,files[0])));
const report={standard:'MS-XLSX v20261118',sources:[],rejected:[]};
const schemaCases=[];
function change(z,path,from,to){
  const xml=text(z[path]),changed=xml.replace(from,to);
  assert.notEqual(xml,changed,from);
  return {...z,[path]:bytes(changed)};
}
function inspect(book) {
  const hosts=[...book.ast().worksheets.values()].flatMap(sheet=>sheet.drawings
    .filter(d=>d.kind==='timeline'||d.kind==='slicer')
    .map(d=>({sheet:sheet.partPath,drawing:d.drawingPartPath,kind:d.kind,name:d.timelineName??d.slicerName})));
  const pivot=book.ast().workbook.advancedData.pivotCacheDefinitions.map(d=>({
    part:d.partPath,cacheId:d.cacheId,extensionId:d.extensionCacheId,timelineData:d.timelineData,
  }));
  return {hosts,pivot};
}
function schemaCase(file,phase,z) {
  const xml=Object.fromEntries(Object.entries(z).filter(([path])=>path.endsWith('.xml')||path.endsWith('.rels'))
    .map(([path,b])=>[path,text(b)]));
  schemaCases.push({file,phase,xml});
}
function replay(file,input,source){
  const z=unzipSync(input);
  validate(new Map(Object.entries(z)));
  const book=open(file,input);
  try{
    const manifest=inspect(book);
    const standard=source==='fixture', multiple=standard&&file!==files[3];
    if(standard){
      assert.deepEqual(manifest.hosts.map(d=>d.name),multiple?['DepartmentSelector','ShipDateSelector']:['HarborInspectionTimeline']);
      assert.deepEqual(manifest.pivot.map(p=>[p.cacheId,p.extensionId,p.timelineData]),
        multiple?[[901,9101,false],[902,9102,true]]:[[1,77,true]]);
      schemaCase(file,'source',z);
    }else assert.ok(manifest.hosts.some(d=>d.kind==='slicer'));
    const host=manifest.hosts[0].sheet;
    const grid=[...book.ast().worksheets.values()].find(w=>w.partPath===host);
    assert.ok(!grid.cells.some(c=>c.reference==='Z99'));
    book.apply({kind:'sheet.setTypedCell',sheetId:grid.id,cell:'Z99',content:{kind:'number',value:46317}});
    assert.deepEqual(inspect(book),manifest);
    const record={source,file,sha256:sha(input),...manifest,modes:[]};
    for (const mode of ['incremental','full']){
      const data=book.compile({mode}).bytes,parts=unzipSync(data);
      validate(new Map(Object.entries(parts)));
      const saved=open(file,data);
      try{
        assert.equal(saved.ast().worksheets.get(grid.id).cells.find(c=>c.reference==='Z99').content.value,46317);
        assert.deepEqual(inspect(saved),manifest);
        assert.equal(sha(parts[dr]),sha(z[dr]));
        if(standard)schemaCase(file,mode,parts);
        record.modes.push({mode,drawingSHA256:sha(parts[dr]),Z99:46317});
      } finally {saved.close()}
    }
    report.sources.push(record);
  }finally{book.close()}
}
test('four original documents retain control hosts on the actual edited worksheet',()=>{
  for(const file of files)replay(file,readFileSync(resolve(fixtures,file)),'fixture');
});
test('External graphicFrame alternatives and x15 table caches remain supported',()=>{
  for(const file of ['M07-W-source.xlsx','K11-W-source.xlsx'])replay(file,readFileSync(resolve(external,file)),'External');
});
test('MCE ignores the unsupported first Choice and binds the selected one',()=>{
  const source=change(original,dr,'<mc:Choice Requires="control"><control:slicer',
    '<mc:Choice xmlns:future="urn:other" Requires="future"><control:slicer name="Inactive"/></mc:Choice>$&');
  replay('mce.xlsx',zipSync(source,{mtime:new Date(2026,11,16)}),'MCE');
  assert.equal(report.sources.at(-1).hosts[0].name,'DepartmentSelector');
});

test('alternate capability spelling and the default false report marker',()=>{
  const alt=change(original,dr,'<mc:Choice Requires="control"><control:slicer',
    '<mc:Choice xmlns:slcap="http://schemas.microsoft.com/office/drawingml/2010/slicer" Requires="slcap"><control:slicer');
  const parts=change(alt,pc,' timelineData="0"','');
  validate(new Map(Object.entries(parts)));
  const b=open('capability.xlsx',zipSync(parts));
  try{
    const manifest=inspect(b);
    assert.equal(manifest.hosts[0].name,'DepartmentSelector');
    assert.equal(manifest.pivot[0].timelineData,false);
    report.alternative={capability:'drawingml/2010/slicer',element:'drawing/2010/slicer',...manifest};
  }finally{b.close()}
});

test('reject wrong URI, element shape, drawing path and relationship owner',()=>{
  const uri=/wrong extension URI/u, list=/reference list/u;
  const invalid=(id,path,from,to,pattern,z=original)=>{
    const broken=change(z,path,from,to);
    assert.throws(()=>validate(new Map(Object.entries(broken))),err=>{
      assert.match(err.message,pattern,id+' '+err.message);
      report.rejected.push({id,path,change:String(from),reason:err.message});
      return true;
    },id);
  };
  for(const [id,path,key] of [
    ['009',ws,'A8765BA9'],['013',wb,'BBE1A952'],['049',wb,'D0CA8CA8'],
    ['050',ws,'7E03D99C'],['051',wb,'A2CB5862'],['056',pc,'5DA0FC9A'],
  ])invalid(id,path,key,'11112222',uri);
  for(const [id,path,tag] of [
    ['009',ws,'ns0:slicerList'],['013',wb,'x14:slicerCaches'],['049',wb,'x15:timelineCacheRefs'],
    ['050',ws,'ns0:timelineRefs'],['051',wb,'x15:timelineCachePivotCaches'],
  ])invalid(id,path,'</'+tag+'>','<bad xmlns="urn:test"/>$&',list);
  invalid('051',wb,'cacheId="902"','cacheId="902.0"',/reference list|cacheId|cache id|invalid .*cache/iu);
  invalid('056',pc,'timelineData="0"','timelineData="2"',/invalid timelineData/u);
  invalid('056',pc,'timelineData="0"','timelineData="0" foo="1"',/invalid timelinePivotCacheDefinition/u);
  for(const [id,name,view] of [['037','slicer','DepartmentSelector'],['065','timeslicer','ShipDateSelector']]){
    const tag='<control:'+name+' name="'+view+'"/>';
    invalid(id,dr,tag,'<xdr:clientData>$&</xdr:clientData>',/invalid control drawing host/u);
    invalid(id,dr,tag,'<control:'+name+' name="'+view+'"><xdr:clientData/></control:'+name+'>',/invalid control drawing content/u);
    invalid(id,dr,tag,'<control:'+name+' name="Other"/>',/matching drawing|timeline shape/u);
    invalid(id,dr,'<mc:Choice Requires="control">'+tag,'<mc:Choice xmlns:new="urn:foreign" Requires="new">'+tag,
      /matching drawing|timeline shape/u);
  }
  {
    const z=unzipSync(readFileSync(resolve(external,'M07-W-source.xlsx')));
    invalid('037',dr,'uri="http://schemas.microsoft.com/office/drawing/2010/slicer"','uri="urn:wrong"',/invalid control drawing host/u,z);
  }
});

test('XSD and actual XML owners agree before and after both compilers',()=>{
  const python=String.raw`
from pathlib import Path
from lxml import etree as E
import re,json,sys,hashlib,posixpath as path,copy,collections
base=Path(sys.argv[1])
raw=(base/'ms-xlsx.txt').read_bytes()
assert b'[MS-XLSX] - v20261118' in raw
ms=re.sub(r'\f\d+ / 437\s+\[MS-XLSX\] - v20261118\s+Excel .*?Release: November 18, 2026\s+', '',raw.decode(),flags=re.S)
parser=E.XMLParser(no_network=True,resolve_entities=False)
prefix='http://schemas.microsoft.com/office/'
x='http://schemas.openxmlformats.org/spreadsheetml/2006/main'
a='http://schemas.openxmlformats.org/drawingml/2006/main'
xdr='http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing'
mc='http://schemas.openxmlformats.org/markup-compatibility/2006'
r='http://schemas.openxmlformats.org/officeDocument/2006/relationships'
x14=prefix+'spreadsheetml/2009/9/main'
x15=prefix+'spreadsheetml/2010/11/main'
sl=prefix+'drawing/2010/slicer'
ts=prefix+'drawing/2012/timeslicer'
xsd='http://www.w3.org/2001/XMLSchema'
def q(uri,key):return '{'+uri+'}'+key
def H(raw):return hashlib.sha256(raw).hexdigest()
types={x14:['slicerList','slicerCaches','CT_SlicerRefs','CT_SlicerRef','CT_SlicerCaches','CT_SlicerCache'],
 x15:['timelineCacheRefs','timelineRefs','timelineCachePivotCaches','timelinePivotCacheDefinition',
      'CT_TimelineCacheRefs','CT_TimelineCacheRef','CT_TimelineRefs','CT_TimelineRef','CT_TimelinePivotCacheDefinition'],
 sl:['slicer','CT_Slicer'],ts:['timeslicer','CT_Timeline']}
schemas={};result={'sourceSHA256':H(raw),'types':{},'fragments':{},'cases':[]}
for uri,names in types.items():
    section=re.search(r'<xsd:schema\b[^>]*targetNamespace="'+re.escape(uri)+r'"[^>]*>.*?</xsd:schema>',ms,re.S).group()
    blocks=[]
    for name in names:
        if name.startswith('CT_'): block=re.search(r'<xsd:complexType name="'+name+r'">.*?</xsd:complexType>',section,re.S).group()
        else:
            block=re.search(r'<xsd:element name="'+name+r'" type="[^"]+"\s*/>',section).group()
            result['types'][name]=re.search(r'type="([^"]+)"',block).group(1)
        blocks.append(block)
    result['fragments'][uri]=H(''.join(blocks).encode())
    imports=[(r,'shared-relationshipReference.xsd'),(x,'sml.xsd')] if uri in (x14,x15) else [(a,'dml-main.xsd')]
    inc=''.join('<xsd:import namespace="'+ns+'" schemaLocation="'+(base/'schema4'/f).as_uri()+'"/>' for ns,f in imports)
    source=section[:section.index('>')+1]+inc+''.join(blocks)+'</xsd:schema>'
    schemas[uri]=E.XMLSchema(E.fromstring(source.encode(),parser))
items={
 q(x14,'slicerList'):('009','worksheet','A8765BA9-456A-4DAB-B4F3-ACF838C121DE','slicer','slicers'),
 q(x14,'slicerCaches'):('013','workbook','BBE1A952-AA13-448E-AADC-164F8A28A991','slicerCache','slicerCacheDefinition'),
 q(sl,'slicer'):('037','wsDr',None,None,None),
 q(x15,'timelineCacheRefs'):('049','workbook','D0CA8CA8-9F24-4464-BF8E-62219DCF47F9','TimelineCache','timelineCacheDefinition'),
 q(x15,'timelineRefs'):('050','worksheet','7E03D99C-DC04-49D9-9315-930204A7B6E9','Timeline','timelines'),
 q(x15,'timelineCachePivotCaches'):('051','workbook','A2CB5862-8E78-49C6-8D9D-AF26E26ADB89','pivotCacheDefinition','pivotCacheDefinition'),
 q(x15,'timelinePivotCacheDefinition'):('056','pivotCacheDefinition','5DA0FC9A-693D-419C-AD59-312A39285967',None,None),
 q(ts,'timeslicer'):('065','wsDr',None,None,None)}
positive=collections.Counter()
negative=set()
before={}
for case in json.load(sys.stdin):
    file=case['file'];phase=case['phase']
    parts={p:E.fromstring(xml.encode(),parser) for p,xml in case['xml'].items()}
    def target(part,id,role):
        links=parts[path.join(path.dirname(part),'_rels',path.basename(part)+'.rels')]
        rel,=[s for s in links if s.get('Id')==id]
        baseuri=(prefix+'2007/relationships/' if role.startswith('slicer') else
                 prefix+'2010/relationships/' if role.startswith('Timeline') else r+'/')
        assert rel.get('Type')==baseuri+role and rel.get('TargetMode','Internal')=='Internal'
        return path.normpath(path.join(path.dirname(part),rel.get('Target'))).lstrip('/')
    snapshot=[]; matched={}; drawn={}; extensionCaches={};refs={}
    for p,root in parts.items():
        for node in root.iter():
            if node.tag not in items:continue
            code,owner,uri,role,partRoot=items[node.tag]
            schema=schemas[E.QName(node).namespace]
            schema.assertValid(node)
            positive[code]+=1
            if code not in negative:
                bad=copy.deepcopy(node)
                if code=='056':bad.set('timelineData','2')
                elif code in ['037','065']:del bad.attrib['name']
                else:del bad[0].attrib[q(r,'id')]
                assert not schema.validate(bad)
                negative.add(code)
            row={'id':code,'part':p,'value':{}}
            v=row['value']
            if uri:
                assert root.tag==q(x,owner)
                parent=node.getparent()
                assert parent.tag==q(x,'ext') and parent.getparent().tag==q(x,'extLst') and parent.getparent().getparent()==root
                assert parent.get('uri').upper()=='{'+uri+'}'
                v['extensionURI']=parent.get('uri')
                if code=='056':
                    v['timelineData']=node.get('timelineData','false')
                    v['extensionId']=root.find('.//'+q(x14,'pivotCacheDefinition')).get('pivotCacheId')
                    extensionCaches[p]=v
                else:
                    element,=list(node)
                    id=element.get(q(r,'id')); dest=target(p,id,role)
                    assert parts[dest].tag==q(x if code=='051' else E.QName(node).namespace,partRoot)
                    refs[code]=dest
                    v.update({'relationship':id,'target':dest})
                    if code=='051':v['cacheId']=element.get('cacheId')
                    if code in ['009','050']:
                        drawing=target(p,root.find(q(x,'drawing')).get(q(r,'id')),'drawing')
                        view,=parts[dest].findall(q(E.QName(node).namespace,'slicer' if code=='009' else 'timeline'))
                        matched[code]=(drawing,view.get('name'),view.get('cache'))
            else:
                choice,alt,anchor,parent=list(node.iterancestors())
                assert parent==root and root.tag==q(xdr,'wsDr') and anchor.tag==q(xdr,'oneCellAnchor')
                assert choice.tag==q(mc,'Choice') and alt.tag==q(mc,'AlternateContent')
                assert choice.nsmap[choice.get('Requires')]==E.QName(node).namespace
                sp=alt.find(q(mc,'Fallback')+'/'+q(xdr,'sp'));assert sp is not None
                fallback=sp.find('.//'+q(xdr,'cNvPr'))
                v.update(name=node.get('name'),requires=choice.nsmap[choice.get('Requires')],fallback=fallback.get('name'),objectId=fallback.get('id'))
                drawn[code]=(p,node.get('name'))
            snapshot.append(row)
    for drawing,group,cache in [('037','009','013'),('065','050','049')]:
        if drawing not in drawn:continue
        assert drawn[drawing]==matched[group][:2] and matched[group][2]==parts[refs[cache]].get('name')
    date=extensionCaches[refs['051']]
    assert date['timelineData']=='1' and date['extensionId']==parts[refs['049']].find(q(x15,'state')).get('pivotCacheId')
    rows=sorted(snapshot,key=lambda item:(item['id'],item['part']))
    if phase=='source':before[file]=rows
    assert rows==before[file],(file,phase)
    result['cases'].append({'file':file,'phase':phase,'elements':rows})
assert len(before)==4 and len(result['cases'])==12
assert positive=={'009':9,'013':9,'037':9,'049':12,'050':12,'051':12,'056':21,'065':12},positive
result['counts']=dict(positive);result['negative']=sorted(negative)
print(json.dumps(result))
`;
  const checked=spawnSync(process.env.MOKREW_XMLSCHEMA_PYTHON??'python3',['-c',python,schemaRoot],
    {input:JSON.stringify(schemaCases),encoding:'utf8',maxBuffer:16*1024*1024});
  assert.equal(checked.status,0,checked.stderr);
  report.schema=JSON.parse(checked.stdout);
});
after(() => {
  assert.ok(report.schema && report.rejected.length && report.sources.length===7, 'Incomplete exchange report');
  writeFileSync(output, JSON.stringify(report, null, 2)+'\n');
});
