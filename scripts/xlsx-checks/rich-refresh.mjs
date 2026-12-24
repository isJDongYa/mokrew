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
import { createEmptyXlsxDocumentSession as blank, createXlsxDocumentSession as open, xlsxPart, xlsxSchemaCheck } from '../xlsx-session.mjs';
import assert from 'node:assert/strict';
import {createHash} from 'node:crypto';
import {spawnSync} from 'node:child_process';
import {readFileSync,readdirSync,writeFileSync} from 'node:fs';
import { join } from 'node:path';
import {test,after} from 'node:test';
import {strFromU8,strToU8,unzipSync,zipSync} from 'fflate';

const runFiles=xlsxSchemaCheck('rich-refresh');
const {validateXlsxPackageForSave}=await xlsxPart('spreadsheet/validation.js');

const {fixtures,reportFile:output}=runFiles;
const main='http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const rd='http://schemas.microsoft.com/office/spreadsheetml/2017/richdata2';
const ns='http://schemas.microsoft.com/office/spreadsheetml/2020/richvaluerefresh';
const partPath='xl/richData/source-flags.xml', contentTypes='[Content_Types].xml';
const sha=b=>createHash('sha256').update(b).digest('hex');
const pack=z=>Buffer.from(zipSync(z,{mtime:new Date(2026,11,16)}));
const validate=z=>validateXlsxPackageForSave(new Map(Object.entries(z)));
const report={inventory:{packages:0,encrypted:0,types:[],refresh:[]},runs:[],rejections:[]};
const probes=[];
const read=(s,scope,extra={})=>s.readWorkbookView({view:'xlsx-agent-ast',selector:{scope,...extra}}).xlsx;
const parse=s=>s.ast().workbook.extensions.richRefresh;
const rows=(s,scope)=>{
  const values=[];
  let offset=0;
  for(;;){
    const page=read(s,scope,{limit:2,offset});
    values.push(...page.items);
    if(page.nextOffset===undefined)break;
    assert.equal(page.nextOffset,offset+2);
    offset=page.nextOffset;
  }
  assert.deepEqual(values,read(s,scope,{limit:100}).items);
  return values;
};
const replace=(s,a,b)=>{const next=s.replace(a,b);assert.notEqual(s,next,a);return next};
const withTypes=(z,source)=>({...z,[partPath]:strToU8(source)});
const sample=readFileSync(join(fixtures,'xlsx-67-soundings-extension-register.xlsx'));
const original=unzipSync(sample),initial=strFromU8(original[partPath]);
const group='<r:refreshIntervals>'+
  '<r:refreshInterval interval="-1" resourceIdInt="0"/>'+
  '<r:refreshInterval interval="0" resourceIdStr=" A &amp; B "/>'+
  '<r:refreshInterval interval=" +060 " resourceIdInt="+2147483647" resourceIdStr="0007"/>'+
  '<r:refreshInterval interval="-2" resourceIdStr=""/>'+
  '<r:refreshInterval interval="-2147483648" resourceIdInt="-2147483648"/>'+
  '<r:refreshInterval interval="2147483647" resourceIdInt="-0"/>'+
  '</r:refreshIntervals>';
const list=body=>'<extLst xmlns:x="'+main+'" xmlns:r="'+ns+'">'+body+'</extLst>';
// The fixture's URI is deliberately arbitrary. §2.4.92 supplies no GUID.
const ext=payload=>'<x:ext uri="urn:fixture:refresh">'+payload+'</x:ext>';
const hidden='<x:ext uri="urn:fixture:vendor"><v:wrap xmlns:v="urn:vendor"><r:refreshIntervals/></v:wrap></x:ext>';
const extra='<type name="Site">'+list('<x:ext><r:refreshIntervals><r:refreshInterval resourceIdInt="0" interval="17"/></r:refreshIntervals></x:ext>')+'</type>';
const mixed=replace(initial,'</type>',list(hidden+ext(group))+'</type>'+extra);
const expected=[
  {interval:-1,mode:'on-load',resourceIdInt:0},
  {interval:0,mode:'disabled',resourceIdStr:' A & B '},
  {interval:60,mode:'seconds',resourceIdInt:2147483647,resourceIdStr:'0007'},
  {interval:-2,mode:'seconds',resourceIdStr:''},
  {interval:-2147483648,mode:'seconds',resourceIdInt:-2147483648},
  {interval:2147483647,mode:'seconds',resourceIdInt:0},
].map((r,ordinal)=>({partPath,type:'_sourceattribution',extensionIndex:1,ordinal,...r}));
expected.push({partPath,type:'Site',extensionIndex:0,ordinal:0,interval:17,mode:'seconds',resourceIdInt:0});
function check(s,records){
  const catalog=parse(s);
  assert.deepEqual(catalog?.items??[],records);
  assert.equal(catalog?.issues.length??0,0);
  const agent=rows(s,'extensions');
  const items=agent.filter(item=>item.kind==='rich-value-refresh');
  assert.deepEqual(items,records.map(item=>({kind:'rich-value-refresh',...item,readOnly:true,execution:'blocked',network:false})));
  if(records.length){
    assert.ok(agent.some(v=>v.kind==='namespace'&&v.namespaceUri===ns));
    assert.ok(!agent.some(v=>v.kind==='unknown-namespace'&&v.namespaceUri===ns));
  }
}
function exercise(label,input,records,withRich=false){
  const source=unzipSync(input),xml=strFromU8(source[partPath]);
  const result={label,input:sha(input),typeSha256:sha(source[partPath]),declared:records.length,edits:[]};
  const s=open('refresh.xlsx',input,{preview:false});
  try{
    check(s,records);
    assert.deepEqual(Buffer.from(s.serialize()),Buffer.from(input));
    probes.push({xml,label});
    const sheetId=[...s.ast().worksheets.values()].find(sheet=>!sheet.opaqueSource).id;
    s.apply({kind:'sheet.setTypedCell',sheetId,cell:'AZ99',content:{kind:'number',value:96}});
    if(withRich){
      s.apply({kind:'sheet.setRichValue',sheetId,cell:'AZ100',richValue:{type:'Site',
        entries:[{key:'_DisplayString',valueType:'string',value:'Lake'}],fallback:{type:'string',value:'Lake'}}});
      assert.equal(read(s,'cell',{sheetId,cell:'AZ100'}).cell.richValue.displayText,'Lake');
    }
    check(s,records);
    assert.ok(s.undo());
    check(s,records);
    assert.ok(s.redo());
    check(s,records);
    for(const mode of ['incremental','full']){
      const {bytes,report:build}=s.compile({mode});
      if(mode==='incremental')assert.deepEqual(build.unplanned,[]);
      const z=unzipSync(bytes);validate(z);
      assert.deepEqual(z[partPath],source[partPath]);
      const t=open('again.xlsx',bytes,{preview:false});
      try{
        check(t,records);
        assert.equal(read(t,'cell',{sheetId,cell:'AZ99'}).cell.value,96);
        if(withRich)assert.equal(read(t,'cell',{sheetId,cell:'AZ100'}).cell.richValue.displayText,'Lake');
        result.edits.push({mode,sha256:sha(bytes),typeSha256:sha(z[partPath])});
        probes.push({label:label+' '+mode,xml:strFromU8(z[partPath])});
      }finally{t.close()}
    }
    report.runs.push(result);
  }finally{s.close()}
}
test('S-G092 raw corpus and existing type parts',()=>{
  const inv=report.inventory;
  for(const name of readdirSync(fixtures).sort().filter(name=>name.endsWith('.xlsx'))){
    const bytes=readFileSync(join(fixtures,name));
    if(bytes[0]!==80||bytes[1]!==75){inv.encrypted++;continue}
    inv.packages++;
    const z=unzipSync(bytes);
    if(!strFromU8(z[contentTypes]).toLowerCase().includes('application/vnd.ms-excel.rdrichvaluetypes+xml'))continue;
    inv.types.push(name);
    if(strFromU8(z[partPath]).includes(ns))inv.refresh.push(name);
    exercise(name,bytes,[]);
  }
  assert.deepEqual(inv.types,['xlsx-101-harbor-linked-intake.xlsx','xlsx-67-soundings-extension-register.xlsx']);
  assert.deepEqual(inv.refresh,[]);
});
test('S-G092 dual resource IDs, signed values, rich edit and offline AST pagination',()=>{
  exercise('typed',pack(withTypes(original,mixed)),expected,true);
  exercise('different prefix',pack(withTypes(original,mixed.replaceAll('r:refresh','ri:refresh').replaceAll('xmlns:r=','xmlns:ri='))),expected);
});
test('S-G092 opaque vendor wrappers and similarly named namespaces do not bind',()=>{
  exercise('opaque',pack(withTypes(original,mixed.replaceAll(ns,'urn:not-the-refresh-namespace'))),[]);
  exercise('wrapped',pack(withTypes(original,replace(initial,'</type>',list(hidden)+'</type>'))),[]);
});
test('S-G092 §2.1.16 a types part can exist without rich values or sheet metadata',()=>{
  const s=blank('types-only.xlsx');
  try{
    const z=unzipSync(s.serialize());
    z[contentTypes]=strToU8(replace(strFromU8(z[contentTypes]),'</Types>',
      '<Override PartName="/'+partPath+'" ContentType="application/vnd.ms-excel.rdRichValuetypes+xml"/></Types>'));
    exercise('standalone',pack(withTypes(z,mixed)),expected);
  }finally{s.close()}
});

test('S-G092 malformed IDs, interval values, child cardinality and hosts are diagnosed before save',()=>{
  const cases=[
    ['missing ID',' resourceIdInt="0"','',/missing resource ID/,true],
    ['missing seconds',' interval="-1"','',/invalid interval/],
    ['non-number','interval="-1"','interval="NaN"',/invalid interval/],
    ['fraction','interval="-1"','interval="0.1"',/invalid interval/],
    ['large seconds','interval="-1"','interval="2147483648"',/invalid interval/],
    ['small seconds','interval="-1"','interval="-2147483649"',/invalid interval/],
    ['large ID','resourceIdInt="0"','resourceIdInt="2147483648"',/invalid resourceIdInt/],
    ['small ID','resourceIdInt="0"','resourceIdInt="-2147483649"',/invalid resourceIdInt/],
    ['empty ID','resourceIdInt="0"','resourceIdInt=""',/invalid resourceIdInt/],
    ['unknown attribute','resourceIdInt="0"','r:resourceIdInt="0"',/unexpected attribute/],
    ['invalid content','resourceIdInt="0"/>','resourceIdInt="0">no</r:refreshInterval>',/unexpected text/],
    ['foreign entry','<r:refreshInterval ','<refreshInterval ',/unexpected child/],
    ['empty',group,'<r:refreshIntervals/>',/empty refreshIntervals/],
    ['two children',ext(group),ext(group+group),/invalid refreshIntervals host/,true,false],
    ['unwrapped',ext(group),group,/missing refreshIntervals extension/,true,false],
    ['wrong ext',ext(group),'<ext>'+group+'</ext>',/invalid refreshIntervals host/,true,false],
    ['global type','<types>','<global>'+list(ext(group))+'</global><types>',/invalid refreshIntervals host/,true,true],
    ['no extLst','</type>','<r:refreshIntervals xmlns:r="'+ns+'">'+
      '<r:refreshInterval interval="60" resourceIdInt="1"/></r:refreshIntervals></type>',/missing refreshIntervals host/,true,false],
  ];
  for(const [label,a,b,reason,valid=false,hostValid=true] of cases){
    const xml=replace(mixed,a,b),z=withTypes(original,xml);
    assert.throws(()=>validate(z),e=>{
      assert.match(e.message,reason);
      assert.match(e.message,/rich value refresh/);
      report.rejections.push({label,message:e.message});
      return true;
    },label);
    const s=open('issues.xlsx',pack(z),{preview:false});
    try{
      assert.ok(rows(s,'diagnostics').some(item=>item.code==='XLSX_RICH_REFRESH'&&item.partPath===partPath));
      assert.equal(parse(s).items.length,0);
    }finally{s.close()}
    probes.push({label,xml,valid,hostValid});
  }
});
test('S-G092 §5.20 host and §5.31 element validated independently',()=>{
  const code=String.raw`
from pathlib import Path
from lxml import etree as et
import sys,re,hashlib,json
base=Path(sys.argv[1]).resolve()
source=(base/'ms-xlsx.txt').read_bytes()
assert b'[MS-XLSX] - v20261118' in source
ms=re.sub(r'\f\d+ / 437\s+\[MS-XLSX\] - v20261118\s+Excel .*?Release: November 18, 2026\s+', '',source.decode(),flags=re.S)
rd='http://schemas.microsoft.com/office/spreadsheetml/2017/richdata2'
ns='http://schemas.microsoft.com/office/spreadsheetml/2020/richvaluerefresh'
main='http://schemas.openxmlformats.org/spreadsheetml/2006/main'
sml=base/'schema4'/'sml.xsd'
parser=et.XMLParser(resolve_entities=False,no_network=True)
def schema(uri):
 return re.search(r'<xsd:schema\b[^>]*targetNamespace="'+re.escape(uri)+r'"[^>]*>.*?</xsd:schema>',ms,re.S).group()
element=et.XMLSchema(et.fromstring(schema(ns).encode(),parser))
raw=schema(rd)
hostxml=raw[:raw.index('>')+1]+'<xsd:import namespace="'+main+'" schemaLocation="'+sml.as_uri()+'"/>'+raw[raw.index('<xsd:element name="rvTypesInfo"'):]
host=et.XMLSchema(et.fromstring(hostxml.encode(),parser))
summary={'sourceSha256':hashlib.sha256(source).hexdigest(),'smlSha256':hashlib.sha256(sml.read_bytes()).hexdigest(),
         'hosts':{'valid':0,'invalid':0},'elements':{'valid':0,'invalid':0}}
for item in json.load(sys.stdin):
 root=et.fromstring(item['xml'].encode(),parser)
 ok=host.validate(root)
 assert ok==item.get('hostValid',True),(item['label'],host.error_log)
 summary['hosts']['valid' if ok else 'invalid']+=1
 nodes=root.xpath('.//r:refreshIntervals[not(ancestor::v:wrap)]',namespaces={'r':ns,'v':'urn:vendor'})
 results=[element.validate(node) for node in nodes]
 assert all(results)==item.get('valid',True),(item['label'],results,element.error_log)
 summary['elements']['valid']+=results.count(True)
 summary['elements']['invalid']+=results.count(False)
print(json.dumps(summary))
`;
  const proc=spawnSync(process.env.MOKREW_XMLSCHEMA_PYTHON??'python3',['-c',code,runFiles.schema],
    {input:JSON.stringify(probes),encoding:'utf8'});
  assert.equal(proc.status,0,proc.stderr);
  report.schema=JSON.parse(proc.stdout);
  for (const key of ['hosts','elements'])assert.ok(report.schema[key].valid>0&&report.schema[key].invalid>0);
});
after(()=>{if(output)writeFileSync(output,JSON.stringify(report,null,2)+'\n')});
