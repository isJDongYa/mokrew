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
import assert from 'node:assert/strict';
import {createHash} from 'node:crypto';
import {spawnSync} from 'node:child_process';
import {readFileSync,writeFileSync} from 'node:fs';
import {join,resolve} from 'node:path';
import {test,after} from 'node:test';
import {pathToFileURL} from 'node:url';
import {strFromU8,strToU8,unzipSync,zipSync} from 'fflate';

const runtime=resolve(process.env.MOKREW_DOCUMENT_TREE??'dist/tree','node_modules/@mokrew/growth.document.xlsx/dist/engine/xlsxRuntime');
const {createXlsxDocumentSession:open}=await import(pathToFileURL(join(runtime,'session.js')));
const {validateXlsxPackageForSave}=await import(pathToFileURL(join(runtime,'spreadsheet/validation.js')));

const [fixtures=process.env.MOKREW_XLSX_FIXTURES,output]=process.argv.slice(2);
const r='http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const rich='http://schemas.microsoft.com/office/spreadsheetml/2022/pivotRichData';
const guid='{01234567-89AB-CDEF-0123-456789ABCDEF}';
const source='workbook:sheet:1',port='workbook:sheet:2';
const file='xlsx-121-harbor-native-timeline.xlsx',part='xl/pivotCache/echoInkCache1.xml';
const original=readFileSync(join(fixtures,file)),seed=unzipSync(original);
const rels='xl/pivotCache/_rels/echoInkCache1.xml.rels',records='xl/pivotCache/provider-data.bin';
const info='<pr:richInfo xmlns:pr="'+rich+'" xmlns:r="'+r+'" pivotCacheGuid="'+guid+'"/>';
const ext=node=>'<ext uri="urn:fixture:rich-info">'+node+'</ext>';
const sample=strFromU8(seed[part]);
const sha=b=>createHash('sha256').update(b).digest('hex');
const report={inventory:{packages:0,caches:[],hits:[]},file,sha256:sha(original),edits:[],rejections:[]};
const probes=[];
const pack=z=>Buffer.from(zipSync(z,{mtime:new Date(2026,11,16)}));
const validate=z=>validateXlsxPackageForSave(new Map(Object.entries(z)));
const change=(xml,a,b)=>{const source=xml.replace(a,b);assert.notEqual(source,xml,a);return source};
const add=(xml,node)=>change(xml,'</extLst>',ext(node)+'</extLst>');
const withInfo=(node,xml=sample)=>({...seed,[part]:strToU8(add(xml,node))});
const read=(s,scope,extra={})=>s.readWorkbookView({view:'xlsx-agent-ast',selector:{scope,...extra}}).xlsx;
const ast=s=>s.ast().workbook;
const refresh=s=>s.apply({kind:'sheet.refreshPivotCache',sheetId:port,pivotId:ast(s).advancedData.pivotTables[0].id});
const set=(s,cell,value)=>s.apply({kind:'sheet.setCell',sheet:source,cell,value});
function verify(s,flag,linked,idPresent=true){
  const catalog=ast(s).extensions.pivotRich;
  assert.equal(catalog.items.length,1);
  const item=catalog.items[0];
  const cache=ast(s).advancedData.pivotCacheDefinitions[0];
  assert.equal(item.partPath,part);
  assert.equal(item.relationshipId,cache.relationshipId);
  assert.equal(item.cacheId,cache.cacheId);
  assert.equal(item.extensionCacheId,idPresent?77:undefined);
  assert.equal(item.pivotCacheGuid,guid);
  assert.equal(item.pivotIgnoreInvalidCache,flag);
  assert.equal(item.binding,idPresent?'unresolved-id-types':'missing-cache-id');
  assert.equal(item.recordsId,linked?'rRich':undefined);
  assert.equal(item.recordsPart,linked?records:undefined);
  const all=read(s,'extensions',{limit:100}).items;
  const offset=all.findIndex(row=>row.kind==='pivot-rich-info');
  assert.ok(offset>=0);
  assert.deepEqual(read(s,'extensions',{limit:1,offset}).items,[all[offset]]);
  const row=all[offset];
  assert.equal(row.binding,item.binding);
  assert.equal(row.readOnly,true);assert.equal(row.network,false);
  assert.equal(row.policy,'preserve-payload');
  assert.equal(row.pivotCacheGuid,guid);
  assert.ok(read(s,'diagnostics',{limit:100}).items.some(v=>v.code==='XLSX_PIVOT_RICH_INFO'&&v.severity==='ignored'));
}
function round(s,label,z,check){
  const record={label,source:sha(z[part]),outputs:[]};
  check(s,z);
  probes.push({label,xml:strFromU8(z[part])});
  for(const mode of ['incremental','full']){
    const {bytes,report:build}=s.compile({mode});
    if(mode==='incremental')assert.deepEqual(build.unplanned,[]);
    const out=unzipSync(bytes);validate(out);
    const t=open('reopened.xlsx',bytes,{preview:false});
    try{
      check(t,out);
      record.outputs.push({mode,cacheSha256:sha(out[part]),outputSha256:sha(bytes)});
      probes.push({label:label+' '+mode,xml:strFromU8(out[part])});
    }finally{t.close()}
  }
  report.edits.push(record);
}
test('S-G115 find pivot caches and rich information in source packages',()=>{
  const inv=report.inventory;
  // Keep the reference cohort stable when the fixture directory grows.
  const cases=[
    'comparison-35-native-range-pivot','xlsx-110-strict-element-catalog',
    'xlsx-117-shared-harbor-pivot','xlsx-119-harbor-inspection-months',
    'xlsx-121-harbor-native-timeline','xlsx-121-harbor-pivot-linked-filter',
    'xlsx-121-harbor-pivot-slicers','xlsx-51-intake-supplies-preset-styles',
    'xlsx-58-pivot-report-formulas','xlsx-61-pivot-layout-groups-and-shared-cache',
    'xlsx-63-pivot-chart-slicers-and-timeline','xlsx-71-pivot-display-state',
    'xlsx-74-native-chart-authoring','xlsx-80-viewport-chart-rendering',
    'xlsx-90-strict-calendar-lexicals','xlsx-90-transitional-calendar-lexicals'
  ];
  for(const stem of cases){
    const name=stem+'.xlsx';
    const bytes=readFileSync(join(fixtures,name));
    assert.equal(bytes.subarray(0,2).toString(),'PK',name);
    inv.packages++;
    const before=inv.caches.length;
    const z=unzipSync(bytes);
    const types=strFromU8(z['[Content_Types].xml']);
    for(const item of types.matchAll(/<Override\b[^>]*>/g)){
      if(!/ContentType="application\/vnd\.openxmlformats-officedocument\.spreadsheetml\.pivotCacheDefinition\+xml"/i.test(item[0]))continue;
      const path=/PartName="\/([^"]+)"/.exec(item[0])[1];
      inv.caches.push({name,path});
      if(strFromU8(z[path]).includes(rich))inv.hits.push({name,path});
    }
    const twoCaches=['xlsx-58-','xlsx-63-','xlsx-71-','xlsx-80-'].some(prefix=>name.startsWith(prefix));
    assert.equal(inv.caches.length-before,twoCaches?2:1,name);
  }
  assert.equal(inv.caches.length,20);assert.deepEqual(inv.hits,[]);
});
test('S-G115 identifiers remain distinct when the ordinary timeline cache is refreshed',()=>{
  const z=withInfo(info),bytes=pack(z),s=open(file,bytes);
  try{
    assert.deepEqual(Buffer.from(s.serialize()),bytes);
    verify(s,false,false);
    set(s,'D4',24);
    refresh(s);
    assert.ok(s.undo());verify(s,false,false);
    assert.ok(s.redo());verify(s,false,false);
    round(s,'numeric ID and GUID',z,(t,out)=>{
      verify(t,false,false);
      assert.equal(read(t,'cell',{sheetId:source,cell:'D4'}).cell.value,24);
      assert.ok(strFromU8(out[part]).includes(guid));
    });
  }finally{s.close()}
});
test('S-G115 compare revision UIDs without reinterpreting the numeric cache id',()=>{
  const namespace='http://schemas.microsoft.com/office/spreadsheetml/2014/revision';
  const other='{00000000-000A-0000-FFFF-FFFF01000000}';
  report.revisionChecks=[];
  for(const [uid,comparison] of [[guid,'same'],[other,'different'],['77','invalid']]){
    const cache=change(sample,'<pivotCacheDefinition ','<pivotCacheDefinition xmlns:revision="'+namespace+'" revision:uid="'+uid+'" ');
    const z=withInfo(info,cache),bytes=pack(z),s=open(file,bytes);
    const check=doc=>{
      verify(doc,false,false);
      const name=ast(doc).extensions.pivotRich.items[0];
      const row=read(doc,'extensions',{limit:100}).items.find(item=>item.kind==='pivot-rich-info');
      assert.equal(row.revisionUidComparison,comparison);
      assert.equal(name.revisionUidComparison,comparison);
      assert.equal(name.binding,'unresolved-id-types');
    };
    try{
      check(s);
      assert.equal(sha(s.serialize()),sha(bytes));
      set(s,'AZ99',41);check(s);
      assert.ok(s.undo());check(s);assert.ok(s.redo());check(s);
      const outputs=[];
      for(const mode of ['incremental','full']){
        const compiled=s.compile({mode}),out=unzipSync(compiled.bytes);
        validate(out);
        assert.deepEqual(out[part],z[part]);
        const reopened=open(file,compiled.bytes);
        try{
          check(reopened);
          assert.equal(read(reopened,'cell',{sheetId:source,cell:'AZ99'}).cell.value,41);
          outputs.push({mode,sha256:sha(compiled.bytes)});
        }finally{reopened.close()}
      }
      report.revisionChecks.push({uid,comparison,outputs});
    }finally{s.close()}
  }
});
test('S-G115 opaque secondary records survive unrelated writes and are protected from a row rewrite',()=>{
  const tagged=change(info,'/>',' r:id="rRich" pivotIgnoreInvalidCache="1"/>');
  // The spec names richPivotRecords but does not publish a role URI, media type
  // or payload grammar. This relationship is private test data, never executed.
  const z=withInfo(tagged);
  z[records]=strToU8('private provider records');
  z[rels]=strToU8(change(strFromU8(z[rels]),'</Relationships>',
    '<Relationship Id="rRich" Type="urn:fixture:richPivotRecords" Target="provider-data.bin"/></Relationships>'));
  z['[Content_Types].xml']=strToU8(change(strFromU8(z['[Content_Types].xml']),'</Types>',
    '<Override PartName="/'+records+'" ContentType="application/octet-stream"/></Types>'));
  const s=open(file,pack(z));
  try{
    verify(s,true,true);
    set(s,'AZ99',53);
    const before=s.ast();
    assert.throws(()=>refresh(s),/独立的富值记录/);
    assert.equal(s.ast(),before);
    round(s,'private records',z,(t,out)=>{
      verify(t,true,true);
      assert.equal(read(t,'cell',{sheetId:source,cell:'AZ99'}).cell.value,53);
      for(const path of [part,rels,records])assert.deepEqual(out[path],z[path]);
    });
  }finally{s.close()}
});
test('S-G115 type identity is not taken from a later x14 extension',()=>{
  const z={...seed,[part]:strToU8(change(sample,'<extLst>','<extLst>'+ext(info)))};
  const s=open(file,pack(z));
  try{
    verify(s,false,false,false);
    set(s,'AZ99',31);
    round(s,'no preceding ID',z,(t,out)=>{
      verify(t,false,false,false);assert.deepEqual(out[part],z[part]);
    });
  }finally{s.close()}
});
test('S-G115 vendor wrappers are opaque',()=>{
  const z=withInfo('<wrap xmlns="urn:fixture">'+info+'</wrap>');
  const s=open(file,pack(z));
  try{
    set(s,'AZ99',7);
    round(s,'vendor wrapper',z,(t,out)=>{
      assert.equal(ast(t).extensions.pivotRich,undefined);assert.deepEqual(out[part],z[part]);
    });
  }finally{s.close()}
});


test('S-G115 malformed declarations, unrelated relationship roles and missing targets',()=>{
  const cases=[
    ['missing GUID',info.replace(' pivotCacheGuid="'+guid+'"',''),/pivotCacheGuid/,false],
    ['lowercase',info.replace(guid,guid.toLowerCase()),/pivotCacheGuid/,false],
    ['numeric GUID',info.replace(guid,'77'),/pivotCacheGuid/,false],
    ['unknown attribute',info.replace('/>',' key="A"/>'),/richInfo content/,false],
    ['wrong namespace',info.replace('/>',' id="rId1"/>'),/richInfo content/,false],
    ['bad boolean',info.replace('/>',' pivotIgnoreInvalidCache="Y"/>'),/pivotIgnoreInvalidCache/,false],
    ['unexpected child',info.replace('/>','><pr:value/></pr:richInfo>'),/richInfo content/,false],
    ['dangling r:id',info.replace('/>',' r:id="rMissing"/>'),/missing or external/,true],
    ['link to ordinary records',info.replace('/>',' r:id="rId1"/>'),/ordinary pivotCacheRecords/,true],
    ['multiple records',info+info,/unexpected richInfo host/,true],
  ];
  for(const [label,node,reason,valid] of cases){
    const z=withInfo(node);
    assert.throws(()=>validate(z),err=>{
      assert.match(err.message,reason);
      report.rejections.push({label,reason:err.message});return true;
    });
    probes.push({label,xml:strFromU8(z[part]),valid,hostValid:node!==info+info});
    const s=open('bad.xlsx',pack(z));
    try{
      assert.ok(read(s,'diagnostics',{limit:100}).items.some(row=>
        row.code==='XLSX_PIVOT_RICH_INFO'&&row.severity==='error'));
    }finally{s.close()}
  }
  const external=withInfo(info.replace('/>',' r:id="rOutside"/>'));
  external[rels]=strToU8(change(strFromU8(external[rels]),'</Relationships>',
    '<Relationship Id="rOutside" Type="urn:fixture:richPivotRecords" TargetMode="External" Target="https://example.invalid/"/></Relationships>'));
  const misplaced={...seed,[part]:strToU8(change(sample,'</cacheField>','<extLst>'+ext(info)+'</extLst></cacheField>'))};
  const dup=unzipSync(readFileSync(join(fixtures,'xlsx-63-pivot-chart-slicers-and-timeline.xlsx')));
  for(const file of ['shipment','calendar']){
    const path='xl/pivotCache/'+file+'-cache.xml';
    dup[path]=strToU8(add(strFromU8(dup[path]),info));
  }
  for(const [label,z,reason] of [
    ['external records',external,/missing or external/],
    ['wrong parent',misplaced,/unexpected richInfo host/],
    ['duplicate across caches',dup,/duplicate pivotCacheGuid/],
  ])assert.throws(()=>validate(z),e=>{
    assert.match(e.message,reason);
    report.rejections.push({label,reason:e.message});return true;
  });
});
if(process.env.MOKREW_XLSX_SCHEMA_ROOT)test('S-G115 §§5.33 and 5.4 check lexical spaces independently',()=>{
  const code=String.raw`
import hashlib,json,re,sys
from pathlib import Path
from lxml import etree as et
base=Path(sys.argv[1]).resolve()
source=(base/'ms-xlsx.txt').read_bytes()
assert b'[MS-XLSX] - v20261118' in source
ms=re.sub(r'\f\d+ / 437\s+\[MS-XLSX\] - v20261118\s+Excel .*?Release: November 18, 2026\s+', '',source.decode(),flags=re.S)
xsd='http://www.w3.org/2001/XMLSchema'
sml='http://schemas.openxmlformats.org/spreadsheetml/2006/main'
x14='http://schemas.microsoft.com/office/spreadsheetml/2009/9/main'
rich='http://schemas.microsoft.com/office/spreadsheetml/2022/pivotRichData'
schemas=base/'schema4'
main=schemas/'sml.xsd'
ref=schemas/'shared-relationshipReference.xsd'
common=schemas/'shared-commonSimpleTypes.xsd'
parser=et.XMLParser(resolve_entities=False,no_network=True)
def schema(uri):
 return re.search(r'<xsd:schema\b[^>]*targetNamespace="'+re.escape(uri)+r'"[^>]*>.*?</xsd:schema>',ms,re.S).group()
host=et.XMLSchema(et.parse(str(main),parser))
# MS-XLSX invokes x:ST_Guid via xlbasictypes.xsd. The public ECMA archive
# locates it in shared-commonSimpleTypes, so import the same token pattern.
legacy=et.Element('{'+xsd+'}schema',nsmap={'xsd':xsd,None:sml},targetNamespace=sml,elementFormDefault='qualified')
sourceType=et.parse(str(common),parser).find('{'+xsd+'}simpleType[@name="ST_Guid"]')
legacy.append(sourceType)
class Resolver(et.Resolver):
 def resolve(self,url,pub,ctx):
  if url=='xlbasictypes.xsd':return self.resolve_string(et.tostring(legacy),ctx)
  if url=='orel.xsd':return self.resolve_filename(str(ref),ctx)
  raise ValueError(url)
parser.resolvers.add(Resolver())
declaration=et.XMLSchema(et.fromstring(schema(rich).encode(),parser))
raw=schema(x14)
fragment=raw[:raw.index('>')+1]+re.search(r'<xsd:element name="pivotCacheDefinition"[^>]*?/>',raw).group()
fragment+=re.search(r'<xsd:complexType name="CT_PivotCacheDefinition">.*?</xsd:complexType>',raw,re.S).group()+'</xsd:schema>'
identifier=et.XMLSchema(et.fromstring(fragment.encode(),parser))
report={'sourceSha256':hashlib.sha256(source).hexdigest(),
 'imports':{p.name:hashlib.sha256(p.read_bytes()).hexdigest() for p in (main,ref,common)},
 'host':{'valid':0,'invalid':0},'richInfo':{'valid':0,'invalid':0},'x14Valid':0,'swaps':[]}
for item in json.load(sys.stdin):
 root=et.fromstring(item['xml'].encode(),parser)
 valid=host.validate(root)
 assert valid==item.get('hostValid',True),(item['label'],host.error_log)
 report['host']['valid' if valid else 'invalid']+=1
 path='{'+sml+'}extLst/{'+sml+'}ext/'
 previous=root.find(path+'{'+x14+'}pivotCacheDefinition')
 identifier.assertValid(previous)
 report['x14Valid']+=1
 nodes=root.findall(path+'{'+rich+'}richInfo')
 checks=[declaration.validate(node) for node in nodes]
 assert all(checks)==item.get('valid',True),(item['label'],declaration.error_log)
 report['richInfo']['valid']+=checks.count(True)
 report['richInfo']['invalid']+=checks.count(False)
 if item['label']=='numeric ID and GUID':
  node=nodes[0]
  key=previous.get('pivotCacheId')
  guid=node.get('pivotCacheGuid')
  node.set('pivotCacheGuid',key)
  previous.set('pivotCacheId',guid)
  assert not declaration.validate(node)
  assert not identifier.validate(previous)
  report['swaps']=[dict(pivotCacheGuid=key,valid=False),dict(pivotCacheId=guid,valid=False)]
assert len(report['swaps'])==2
print(json.dumps(report))
`;
  const proc=spawnSync(process.env.MOKREW_XMLSCHEMA_PYTHON??'python3',['-c',code,process.env.MOKREW_XLSX_SCHEMA_ROOT],
    {input:JSON.stringify(probes),encoding:'utf8'});
  assert.equal(proc.status,0,proc.stderr);
  report.schema=JSON.parse(proc.stdout);
});
after(()=>{if(output)writeFileSync(output,JSON.stringify(report,null,2)+'\n')});
