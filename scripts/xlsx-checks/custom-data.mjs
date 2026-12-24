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
import { createEmptyXlsxDocumentSession as blank, createXlsxDocumentSession as open, xlsxPart, xlsxSchemaCheck, xlsxFixtureBaseline } from '../xlsx-session.mjs';
import assert from 'node:assert/strict';
import {createHash} from 'node:crypto';
import {spawnSync} from 'node:child_process';
import {readFileSync,readdirSync,writeFileSync,existsSync} from 'node:fs';
import { join } from 'node:path';
import {test,after} from 'node:test';
import {strFromU8,strToU8,unzipSync,zipSync} from 'fflate';

const runFiles=xlsxSchemaCheck('custom-data');
const baseline = xlsxFixtureBaseline(runFiles.fixtures);
const {validateXlsxPackageForSave}=await xlsxPart('spreadsheet/validation.js');
const fixtures=runFiles.fixtures;
const read=file=>readFileSync(join(fixtures,file));
const output=runFiles.reportFile,report={packages:{},nonZip:[],connections:[],links:0,declarations:0,extended:[],cases:[]};
const sha=data=>createHash('sha256').update(data).digest('hex');
const rel='http://schemas.openxmlformats.org/package/2006/relationships';
const tr='http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const sr='http://purl.oclc.org/ooxml/officeDocument/relationships';
const x14='http://schemas.microsoft.com/office/spreadsheetml/2009/9/main';
const x='http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const storeType='application/vnd.openxmlformats-officedocument.customDataProperties+xml';
const book='xl/_rels/workbook.xml.rels',types='[Content_Types].xml',sheet='xl/worksheets/_rels/sheet1.xml.rels';
const properties='records/catalogue.props',binary='payloads/part-X.bin',xml='records/_rels/catalogue.props.rels';
const conn='xl/links.xml',uri='{D79990A0-CA42-45E3-83F4-45C500A0EAA5}';
const check=z=>validateXlsxPackageForSave(new Map(Object.entries(z)));
const agent=(s,scope)=>s.readWorkbookView({view:'xlsx-agent-ast',selector:{scope,limit:100}}).xlsx.items;
const custom=s=>agent(s,'extensions').filter(e=>e.kind==='customData');
const diagnostics=s=>agent(s,'diagnostics').filter(e=>e.code==='XLSX_CUSTOM_DATA');
const touch=s=>s.apply({kind:'sheet.setTypedCell',sheetId:'workbook:sheet:1',cell:'AA2',content:{kind:'number',value:17}});
const payload=Buffer.from([0,255,128,0,38,60,...strToU8('opaque-addin-bytes'),0,255]);
let count=0;
function verify(name,run){
  count++;
  test('MS-XLSX '+name,()=>{
    run();
    report.cases.push(name);
  });
}
function change(z,path,from,to){
  const before=strFromU8(z[path]),after=before.replace(from,to);
  assert.notEqual(before,after,path);
  z[path]=strToU8(after);
}
function link(z,owner,id,type,path,external=false){
  if(!z[owner])z[owner]=strToU8('<Relationships xmlns="'+rel+'"></Relationships>');
  change(z,owner,'</Relationships>','<Relationship Id="'+id+'" Type="'+type+'" Target="'+path+'"'+
    (external?' TargetMode="External"':'')+'/></Relationships>');
}
function part(z,path,mime,bytes){
  z[path]=typeof bytes==='string'?strToU8(bytes):Uint8Array.from(bytes);
  change(z,types,'</Types>','<Override PartName="/'+path+'" ContentType="'+mime+'"/></Types>');
}
function store(z,id='tide_x0020_A',ext=''){
  link(z,book,'store',tr+'/customDataProps','../'+properties);
  part(z,properties,storeType,'<a:datastoreItem xmlns:a="'+x14+'" id="'+id+'">'+ext+'</a:datastoreItem>');
  link(z,xml,'block',tr+'/customData','../'+binary);
  part(z,binary,'application/binary',payload);
}
function reference(z,path,id='tide A'){
  change(z,path,'</connection>','<extLst><ext uri="'+uri+'"><m:connection xmlns:m="'+x14+'" embeddedDataId="'+id+
    '"/></ext></extLst></connection>');
}
function make(family='transitional'){
  const s=blank('example.xlsx');
  let z;
  try{
    if(family==='strict')s.apply({kind:'document.setConformance',conformance:family});
    z=unzipSync(s.serialize());
  }finally{s.close()}
  store(z,undefined,'<a:extLst><x:ext xmlns:x="'+x+'" uri="urn:foreign"><foreign xmlns="urn:foreign">'+
    '<dummy embeddedDataId="unrelated"/></foreign></x:ext></a:extLst>');
  link(z,book,'db',(family==='strict'?sr:tr)+'/connections','links.xml');
  const sml=family==='strict'?'http://purl.oclc.org/ooxml/spreadsheetml/main':x;
  part(z,conn,'application/vnd.openxmlformats-officedocument.spreadsheetml.connections+xml',
    '<connections xmlns="'+sml+'"><connection id="19" name="Offline" type="5" refreshedVersion="6">'+
    '<dbPr connection="Provider=local-only"/></connection></connections>');
  reference(z,conn);
  return z;
}
function round(s,filename,check){
  const hashes={};
  for(const mode of ['incremental','full']){
    const {bytes,report}=s.compile({mode});
    if(mode==='incremental')assert.deepEqual(report.unplanned,[]);
    const next=open(filename,bytes);
    try{
      check(next,unzipSync(bytes));
      hashes[mode]=sha(bytes);
    }finally{next.close()}
  }
  return hashes;
}
function inspect(s,extensionCount){
  assert.deepEqual(diagnostics(s),[]);
  const groups=custom(s);
  assert.deepEqual(groups,[{kind:'customData',storageId:'tide A',propertiesPart:properties,relationshipId:'store',
    dataPart:binary,dataRelationshipId:'block',extensionCount,connectionIds:[19],readOnly:true,policy:'preserve-payload'}]);
  assert.ok(!JSON.stringify(groups).includes('opaque-addin-bytes'));
  assert.ok(!s.ast().workbook.advancedData.artifacts.some(a=>[properties,binary].includes(a.partPath)));
  assert.throws(()=>s.readPreviewResource(binary));
}
verify('scan original workbooks and templates for storage and connections',()=>{
  for(const file of readdirSync(fixtures).filter(f=>/\.(?:xlsx|xlsm|xltx|xltm)$/iu.test(f)).sort()){
    const bytes=read(file);
    if(bytes.readUInt32LE(0)!==0x04034b50){report.nonZip.push(file);continue}
    const ext=file.split('.').at(-1);
    report.packages[ext]=(report.packages[ext]??0)+1;
    const z=unzipSync(bytes,{filter:e=>e.name.endsWith('.rels')||e.name===types});
    const relations=Object.entries(z).filter(([key])=>key.endsWith('.rels')).map(([,data])=>strFromU8(data)).join('\n');
    report.links+=(relations.match(/\/customData(?:Props)?["']/gu)??[]).length;
    report.declarations+=(strFromU8(z[types]).match(/application\/(?:binary|vnd\.openxmlformats-officedocument\.customDataProperties\+xml)["']/giu)??[]).length;
    if(!/\/connections["']/u.test(relations))continue;
    const s=open(file,bytes);
    try{
      assert.equal(s.ast().workbook.extensions.customData,undefined,file);
      report.connections.push({file,sha256:sha(bytes)});
    }finally{s.close()}
  }
  assert.equal(report.links,0);
  assert.equal(report.declarations,0);
  assert.equal(report.connections.filter(item => baseline.has(item.file)).length,15);
  assert.equal(new Set(report.connections.map(item => item.file)).size,report.connections.length);
});
for(const file of ['xlsx-59-harbor-archive-objects.xlsm','xlsx-70-harbor-external-data-cache.xlsx','xlsx-73-harbor-analysis-and-model.xlsx']){
  verify('controlled storage on existing connection 19 of '+file,()=>{
    const source=read(file),z=unzipSync(source);
    const path=file.endsWith('.xlsm')?'xl/connections.xml':'xl/station-connections.xml';
    store(z);
    reference(z,path);
    const bytes=zipSync(z),s=open(file,bytes);
    try{
      inspect(s,0);
      const record={file,originalSha256:sha(source),modifiedInputSha256:sha(bytes),path,customData:custom(s),
        protectedParts:Object.fromEntries([path,properties,binary,xml].map(p=>[p,sha(z[p])]))};
      touch(s);
      inspect(s,0);
      record.outputs=round(s,file,(copy,out)=>{
        inspect(copy,0);
        for(const name of [path,properties,binary,xml])assert.deepEqual(out[name],z[name],name);
      });
      report.extended.push(record);
    }finally{s.close()}
  });
}
for(const family of ['strict','transitional']){
  verify(family+' UID, embeddedDataId and x14:extLst remain bound through edit, undo and both serializers',()=>{
    const z=make(family);
    check(z);
    const s=open('data.xlsx',zipSync(z));
    try{
      inspect(s,1);
      touch(s);
      s.undo();
      inspect(s,1);
      s.redo();
      round(s,'data.xlsx',(copy,out)=>{
        inspect(copy,1);
        assert.equal(copy.ast().workbook.conformance,family);
        for(const name of [binary,properties,xml,conn])assert.deepEqual(out[name],z[name]);
      });
    }finally{s.close()}
  });
  verify(family+' migration does not invent a Strict extension relationship type',()=>{
    const z=make(family);
    const s=open('data.xlsx',zipSync(z));
    try{
      const conformance=family==='strict'?'transitional':'strict';
      s.apply({kind:'document.setConformance',conformance});
      round(s,'data.xlsx',(copy,out)=>{
        inspect(copy,1);
        assert.equal(copy.ast().workbook.conformance,conformance);
        assert.ok(strFromU8(out[book]).includes('"'+tr+'/customDataProps"'));
        assert.ok(strFromU8(out[xml]).includes('"'+tr+'/customData"'));
        assert.deepEqual(out[properties],z[properties]);
        assert.deepEqual(out[binary],z[binary]);
      });
    }finally{s.close()}
  });
}
verify('multiple independent stores, shared payload and optional absent payload',()=>{
  const z=make();
  for(const key of ['extra','empty']){
    link(z,book,key,tr+'/customDataProps','../records/'+key+'.xml');
    part(z,'records/'+key+'.xml',storeType,'<datastoreItem xmlns="'+x14+'" id="'+key+'"/>');
  }
  link(z,'records/_rels/extra.xml.rels','block',tr+'/customData','../'+binary);
  const s=open('multi.xlsx',zipSync(z));
  try{
    touch(s);
    round(s,'multi.xlsx',(copy,out)=>{
      assert.deepEqual(diagnostics(copy),[]);
      const stores=custom(copy);
      assert.equal(stores.length,3);
      assert.equal(stores.find(item=>item.storageId==='empty').dataPart,undefined);
      assert.equal(stores.find(item=>item.storageId==='extra').dataPart,binary);
      assert.deepEqual(out[binary],z[binary]);
    });
  }finally{s.close()}
});
verify('large opaque data remains compressed on AST inspection and unrelated grid edit',()=>{
  const z=make();
  z[binary]=new Uint8Array(150000).fill(0xa5);
  const b=open('lazy.xlsx',zipSync(z,{level:0}),{deferredResources:true,preview:false});
  try{
    assert.equal(b.resourceStatus(binary).state,'unloaded');
    assert.equal(custom(b)[0].dataPart,binary);
    touch(b);
    assert.equal(b.resourceStatus(binary).state,'unloaded');
    assert.deepEqual(unzipSync(b.serialize())[binary],z[binary]);
  }finally{b.close()}
});
verify('empty embeddedDataId, empty payload, 65535-character id and escaped literals',()=>{
  const z=make();
  z[binary]=new Uint8Array();
  change(z,conn,'embeddedDataId="tide A"','embeddedDataId=""');
  change(z,properties,'tide_x0020_A','x'.repeat(65534)+'_x0009_');
  check(z);
  change(z,properties,'x'.repeat(65534)+'_x0009_','_x005F_x0041_');
  const b=open('escaped.xlsx',zipSync(z));
  try{
    const [item]=custom(b);
    assert.equal(item.storageId,'_x0041_');
    assert.deepEqual(item.connectionIds,[]);
  }finally{b.close()}
});
verify('content types, not file extensions, identify the binary payload',()=>{
  const z=make();
  const target='payloads/part-X.xml';
  change(z,types,binary,target);
  change(z,xml,binary,target);
  z[target]=z[binary];
  delete z[binary];
  const b=open('nonstandard.xlsx',zipSync(z));
  try{
    touch(b);
    round(b,'nonstandard.xlsx',(copy,out)=>{
      assert.deepEqual(diagnostics(copy),[]);
      assert.equal(custom(copy)[0].dataPart,target);
      assert.deepEqual(out[target],z[target]);
    });
  }finally{b.close()}
});
verify('a matching suffix in an unknown vocabulary cannot claim unrelated binary content',()=>{
  const z=make();
  link(z,book,'unknown','urn:foreign/customData','../unrelated.bin');
  part(z,'unrelated.bin','application/binary',payload);
  check(z);
  const b=open('unknown.xlsx',zipSync(z));
  try{inspect(b,1)}finally{b.close()}
});
for(const [label,reason,mutate] of [
  ['invalid properties owner',/originate at the workbook/u,z=>link(z,sheet,'copy',tr+'/customDataProps','../../'+properties)],
  ['invalid binary owner',/originate at custom data properties/u,z=>link(z,book,'copy',tr+'/customData','../'+binary)],
  ['incorrect properties content type',/customdataproperties/u,z=>change(z,types,storeType,'application/xml')],
  ['incorrect binary content type',/application\/binary/u,z=>change(z,types,'application/binary','application/octet-stream')],
  ['external properties target',/internal custom data/u,z=>change(z,book,'Target="../'+properties+'"','TargetMode="External" Target="https://example.invalid/props"')],
  ['external binary target',/internal custom data/u,z=>change(z,xml,'Target="../'+binary+'"','TargetMode="External" Target="https://example.invalid/blob"')],
  ['unclaimed properties',/missing workbook customDataProps/u,z=>change(z,book,tr+'/customDataProps','urn:foreign/customDataProps')],
  ['missing binary',/missing custom data target/u,z=>{delete z[binary]}],
  ['invalid relationship namespace',/requires the MS-XLSX/u,z=>change(z,xml,tr+'/customData',sr+'/customData')],
  ['more than one payload',/multiple customData/u,z=>{
    link(z,xml,'another',tr+'/customData','../other.bin');
    part(z,'other.bin','application/binary',payload);
  }],
  ['outgoing binary relationship',/binary custom data cannot/u,z=>{
    link(z,'payloads/_rels/part-X.bin.rels','invalid','http://schemas.microsoft.com/office/2010/relationships/Survey','extra.xml');
    part(z,'payloads/extra.xml','application/vnd.ms-excel.Survey+xml','<survey/>');
  }],
  ['custom XML namespace',/expected x14:datastoreItem/u,z=>change(z,properties,x14,'http://schemas.openxmlformats.org/officeDocument/2006/customXml')],
  ['custom XML root',/expected x14:datastoreItem/u,z=>change(z,properties,/datastoreItem/gu,'item')],
  ['missing storage id',/missing id/u,z=>change(z,properties,' id="tide_x0020_A"','')],
  ['qualified id',/missing id/u,z=>change(z,properties,' id="tide_x0020_A"',' a:id="tide_x0020_A"')],
  ['duplicate decoded UID',/duplicate storage/u,z=>{
    link(z,book,'second',tr+'/customDataProps','../records/second.xml');
    part(z,'records/second.xml',storeType,'<datastoreItem xmlns="'+x14+'" id="tide A"/>');
  }],
  ['identifier too long',/shorter than 65536/u,z=>change(z,properties,'tide_x0020_A','A'.repeat(65536))],
  ['duplicate extension list',/at most one x14:extLst/u,z=>change(z,properties,'</a:extLst>','</a:extLst><a:extLst/>')],
  ['wrong extension namespace',/invalid datastoreItem extension/u,z=>change(z,properties,x+'" uri','urn:foreign" uri')],
  ['unexpected property text',/at most one x14:extLst/u,z=>change(z,properties,'</a:datastoreItem>','abc</a:datastoreItem>')],
  ['connection type',/type 5/u,z=>change(z,conn,'type="5"','type="4"')],
  ['extension URI',/connection extension/u,z=>change(z,conn,uri,'urn:wrong')],
  ['unknown storage reference',/unresolved embeddedDataId/u,z=>change(z,conn,'tide A','other')],
  ['reference too long',/invalid embeddedDataId/u,z=>change(z,conn,'tide A','X'.repeat(65536))],
]){
  verify('reject '+label,()=>{
    const z=make();
    mutate(z);
    assert.throws(()=>check(z),reason);
    const b=open('invalid.xlsx',zipSync(z));
    try{
      assert.ok(diagnostics(b).some(record=>reason.test(record.reason)),label);
      if(label==='duplicate decoded UID')assert.ok(custom(b).every(item=>item.connectionIds.length===0));
      if(label==='more than one payload')assert.equal(custom(b)[0].dataPart,undefined);
      assert.deepEqual(unzipSync(b.serialize())[properties],z[properties]);
    }finally{b.close()}
  });
}
const schemaRoot=runFiles.schema;
if(schemaRoot&&existsSync(join(schemaRoot,'ms-xlsx.txt')))verify('independent x14:datastoreItem schema checks from local §5.4',()=>{
  const valid=strFromU8(make()[properties]);
  const examples=[
    [true,valid],
    [true,'<datastoreItem xmlns="'+x14+'" id="plain identifier"/>'],
    [true,valid.replace(/<a:extLst>.*<\/a:extLst>/u,'<a:extLst/>')],
    [false,valid.replace(' id="tide_x0020_A"','')],
    [false,valid.replace(' id=',' a:id=')],
    [false,valid.replace(' id=',' other="1" id=')],
    [false,valid.replace('<a:extLst>','<a:extLst n="1">')],
    [false,valid.replace('<x:ext ','<x:ext n="1" ')],
    [false,valid.replace('</a:extLst>','</a:extLst><a:extLst/>')],
    [false,valid.replace(x+'" uri','urn:unknown" uri')],
    [false,valid.replace(x14,x)],
    [false,valid.replace(/<foreign .*<\/foreign>/u,'')],
  ];
  // Compile only the local CT_DatastoreItem fragment and imported types.
  // The legacy x:ST_Xstring definition lives in shared-commonSimpleTypes
  // in ECMA-376 P4. No schema import or XML resolution leaves memory.
  const source=String.raw`
import sys,re,pathlib,json,hashlib,copy
from lxml import etree as et
folder=pathlib.Path(sys.argv[1])
ns='http://www.w3.org/2001/XMLSchema'
x='http://schemas.openxmlformats.org/spreadsheetml/2006/main'
ms=(folder/'ms-xlsx.txt').read_text()
assert '[MS-XLSX] - v20261118' in ms
header=re.search(r'<xsd:schema xmlns:xsd="http://www.w3.org/2001/XMLSchema"\s+xmlns:r="[^"]+"\s+xmlns="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"[^>]*>',ms).group()
part=re.search(r'<xsd:element name="datastoreItem" type="CT_DatastoreItem"/>\s+<xsd:complexType name="CT_DatastoreItem">.*?</xsd:complexType>',ms,re.S).group()
legacy=et.Element('{'+ns+'}schema',nsmap={'xsd':ns,None:x},targetNamespace=x,elementFormDefault='qualified')
for file,keys in [('sml.xsd',{'CT_Extension','CT_ExtensionList','EG_ExtensionList'}),('shared-commonSimpleTypes.xsd',{'ST_Xstring'})]:
 for node in et.parse(str(folder/'schema4'/file)).getroot():
  if node.get('name') in keys:legacy.append(copy.deepcopy(node))
class Local(et.Resolver):
 def resolve(self,url,pubid,context):
  if url!='urn:local-sml':raise ValueError(url)
  return self.resolve_string(et.tostring(legacy),context)
parser=et.XMLParser(no_network=True,resolve_entities=False)
parser.resolvers.add(Local())
xml=header+'<xsd:import namespace="'+x+'" schemaLocation="urn:local-sml"/>'+part+'</xsd:schema>'
schema=et.XMLSchema(et.fromstring(xml.encode(),parser))
print(json.dumps({'schemaSha256':hashlib.sha256(et.tostring(legacy)+xml.encode()).hexdigest(),'valid':[schema.validate(et.fromstring(v.encode(),parser)) for v in json.load(sys.stdin)]}))`;
  const res=spawnSync(process.env.MOKREW_XMLSCHEMA_PYTHON??'python3',['-c',source,schemaRoot],
    {input:JSON.stringify(examples.map(([,xml])=>xml)),encoding:'utf8'});
  assert.equal(res.status,0,res.stderr);
  report.xsd=JSON.parse(res.stdout);
  assert.deepEqual(report.xsd.valid,examples.map(([ok])=>ok));
  for(const [ok,xml] of examples){
    const z=make();
    z[properties]=strToU8(xml);
    if(ok){
      change(z,conn,'embeddedDataId="tide A"','embeddedDataId=""');
      check(z);
    }else assert.throws(()=>check(z));
  }
});
after(()=>{if(output&&report.cases.length===count)writeFileSync(output,JSON.stringify(report,null,2)+'\n')});
