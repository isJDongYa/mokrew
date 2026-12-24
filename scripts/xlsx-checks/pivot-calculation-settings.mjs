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
import { createXlsxDocumentSession as open, xlsxPart, xlsxSchemaCheck } from '../xlsx-session.mjs';
import assert from 'node:assert/strict';
import {createHash} from 'node:crypto';
import {spawnSync} from 'node:child_process';
import {readFileSync,readdirSync,writeFileSync} from 'node:fs';
import { join } from 'node:path';
import {test,after} from 'node:test';
import {strFromU8,strToU8,unzipSync,zipSync} from 'fflate';

const runFiles=xlsxSchemaCheck('pivot-calculation-settings');
const {validateXlsxPackageForSave}=await xlsxPart('spreadsheet/validation.js');
const {fixtures,reportFile:output}=runFiles;
const dir=runFiles.schema;
const ns='http://schemas.microsoft.com/office/spreadsheetml/2023/pivot2023Calculation';
const file='xlsx-117-shared-harbor-pivot.xlsx';
const part='xl/pivotTables/echoInkPivot1.xml',cache='xl/pivotCache/echoInkCache1.xml';
const source='workbook:sheet:1',port='workbook:sheet:2',shift='workbook:sheet:3';
const original=readFileSync(join(fixtures,file)),seed=unzipSync(original),table=strFromU8(seed[part]);
const pack=z=>Buffer.from(zipSync(z,{mtime:new Date(2026,11,16)}));
const sha=bytes=>createHash('sha256').update(bytes).digest('hex');
const validate=z=>validateXlsxPackageForSave(new Map(Object.entries(z)));
const read=(s,scope,extra={})=>s.readWorkbookView({view:'xlsx-agent-ast',selector:{scope,...extra}}).xlsx;
const cells=(s,sheetId,cells)=>cells.map(cell=>read(s,'cell',{sheetId,cell}).cell.value);
const pivot=s=>s.ast().workbook.advancedData.pivotTables.find(t=>t.partPath===part);
const refresh=s=>s.apply({kind:'sheet.refreshPivotCache',sheetId:port,pivotId:pivot(s).id});
const report={inventory:{packages:0,nonZip:0,tables:[],hits:[]},original:{file,sha256:sha(original)},edits:[],rejections:[]},probes=[];
const old='<dataField name="Sum of Amount" fld="3" subtotal="sum" numFmtId="0"/>';
const unused='<pivotField compact="0" showAll="0"></pivotField>';
const ext=(name,raw)=>'<ext uri="urn:fixture:'+name+'">'+raw+'</ext>';
const list=content=>'<extLst>'+content+'</extLst>';
const aggregation=(name='median',source=' +0003 ')=>
  '<v:aggregationInfo xmlns:v="'+ns+'" aggregationType="'+name+'" sourceField="'+source+'"/>';
const support=(word='Count &amp; Median')=>'<s:featureSupportInfo xmlns:s="'+ns+'" featureName="'+word+'"/>';
const valueEntry=(content,field=1)=>'<dataField name="Local measure" fld="'+field+'" subtotal="sum" numFmtId="0">'+content+'</dataField>';
const ignoredEntry=content=>'<pivotField compact="0" showAll="0" name="fallback" dataField="1">'+content+'</pivotField>';
function derive(a,b){
  let xml=table;
  if(a)xml=xml.replace(old,valueEntry(list(a)));
  if(b)xml=xml.replace(unused,ignoredEntry(list(b)));
  assert.notEqual(xml,table);
  return {...seed,[part]:strToU8(xml)};
}
const rows=s=>read(s,'extensions',{limit:100}).items.filter(item=>item.kind==='pivot-calculation');
function settings(s,op,name){
  const expected=[];
  if(name!==undefined)expected.push({role:'pivotField',index:1,featureName:name,ignored:true});
  if(op)expected.push({role:'dataField',index:0,aggregationType:op,sourceField:3});
  const data=pivot(s);
  assert.deepEqual(data.calculationExtensions??[],expected);
  const agent=read(s,'extensions',{limit:100}).items;
  const hits=rows(s);assert.equal(hits.length,expected.length);
  expected.forEach((row,i)=>{
    const label=row.featureName;
    const props=label===undefined?{}:{featureNameLength:label.length,featureName:label.length>256?label.slice(0,256)+'…':label};
    assert.deepEqual(hits[i],{...row,...props,kind:'pivot-calculation',namespaceUri:ns,cacheId:1,partPath:part,readOnly:true});
    assert.deepEqual(read(s,'extensions',{offset:agent.findIndex(v=>v.kind==='pivot-calculation'&&v.role===row.role),limit:1}).items,[hits[i]]);
  });
  if(name!==undefined){
    assert.equal(data.fields[1].ignored,true);
    assert.equal(data.fields[1].name,undefined);
    assert.equal(data.fields[1].dataField,undefined);
  }
  const measure=data.dataFields[0];
  if(op){
    assert.equal(measure.legacyField,1);assert.equal(measure.legacySubtotal,'sum');
    assert.equal(measure.field,3);assert.equal(measure.subtotal,op);
    assert.equal(measure.sourceField,3);assert.equal(measure.aggregationType,op);
  }else assert.equal(measure.subtotal,'sum');
}
function round(label,s,z,check){
  const record={label,sha256:sha(pack(z)),outputs:[]};
  check(s);
  probes.push({label,xml:strFromU8(z[part])});
  for(const mode of ['incremental','full']){
    const compiled=s.compile({mode});
    if(mode==='incremental')assert.deepEqual(compiled.report.unplanned,[]);
    const out=unzipSync(compiled.bytes),xml=strFromU8(out[part]);
    validate(out);
    const t=open(file,compiled.bytes,{preview:false});
    try{
      check(t,xml);
      record.outputs.push({mode,sha256:sha(compiled.bytes),table:sha(out[part]),port:cells(t,port,['B4','B5','B6'])});
      probes.push({label:label+' '+mode,xml});
    }finally{t.close()}
  }
  report.edits.push(record);
}
test('S-G104 S-G105 original pivot inventory',()=>{
  const inv=report.inventory;
  for(const file of readdirSync(fixtures).sort().filter(name=>name.endsWith('.xlsx'))){
    const bytes=readFileSync(join(fixtures,file));
    if(bytes[0]!==80||bytes[1]!==75){inv.nonZip++;continue}
    inv.packages++;
    const z=unzipSync(bytes),types=strFromU8(z['[Content_Types].xml']);
    for(const item of types.matchAll(/<Override\b[^>]*>/g)){
      if(!/ContentType="application\/vnd\.openxmlformats-officedocument\.spreadsheetml\.pivotTable\+xml"/i.test(item[0]))continue;
      const path=/PartName="\/([^"]+)"/.exec(item[0])[1];
      inv.tables.push({file,path});
      if(strFromU8(z[path]).includes(ns))inv.hits.push({file,path});
    }
  }
  assert.ok(inv.tables.length);assert.deepEqual(inv.hits,[]);
  const s=open(file,original,{preview:false});
  try{settings(s)}finally{s.close()}
});
const expected={distinctCount:[2,2,3],median:[10,30,15],distinctDuplicates:[1,1,2],countValuesDuplicated:[1,1,3],countRepeatValues:[2,2,5]};
for(const [op,totals] of Object.entries(expected))test('S-G104 '+op+' effective field, fallback and grouped totals',()=>{
  const a=ext('aggregation',aggregation(op)),b=ext('feature',support());
  const z=derive(a,b);
  if(op==='median'){
    const refresh='<ext uri="urn:fixture:local"><ar:autoRefresh xmlns:ar="http://schemas.microsoft.com/office/spreadsheetml/2024/pivotAutoRefresh">true</ar:autoRefresh></ext>';
    z[cache]=strToU8(strFromU8(z[cache]).replace('</pivotCacheDefinition>',list(refresh)+'</pivotCacheDefinition>'));
  }
  const bytes=pack(z),s=open(file,bytes,{preview:false});
  try{
    const check=t=>settings(t,op,'Count & Median');
    check(s);assert.deepEqual(Buffer.from(s.serialize()),bytes);
    s.apply({kind:'document.batch',commands:[10,10,20,30,10,30].map((value,index)=>
      ({kind:'sheet.setCell',sheet:source,cell:'D'+(index+2),value}))});
    if(op!=='median')refresh(s);
    assert.deepEqual(cells(s,port,['B4','B5','B6']),totals);
    assert.ok(s.undo());check(s);assert.deepEqual(cells(s,port,['B6']),[210]);
    assert.ok(s.redo());
    const prior=Buffer.from(s.serialize());
    assert.throws(()=>s.apply({kind:'sheet.revisePivotFields',sheetId:port,pivotId:pivot(s).id,rowField:0,columnField:null,
      valueField:3,subtotal:'sum'}),/扩展汇总/);
    assert.deepEqual(Buffer.from(s.serialize()),prior);
    round(op,s,z,(doc,xml)=>{
      check(doc);
      assert.deepEqual(cells(doc,port,['B4','B5','B6']),totals);
      assert.deepEqual(cells(doc,shift,['B6']),[110]);
      if(xml){
        assert.ok(xml.includes(a)&&xml.includes(b));
        assert.match(xml,/<dataField [^>]*fld="1"[^>]*subtotal="sum"/);
        assert.ok(!xml.includes('subtotal="'+op+'"'));
      }
    });
  }finally{s.close()}
});
for(const name of ['','_x000A_','a'.repeat(300)])test('S-G105 feature-only marker length '+name.length,()=>{
  const b=ext('feature',support(name)),z=derive(null,b);
  const bytes=pack(z),s=open(file,bytes,{preview:false});
  try{
    settings(s,undefined,name);assert.deepEqual(Buffer.from(s.serialize()),bytes);
    s.apply({kind:'sheet.setCell',sheet:source,cell:'D2',value:70});refresh(s);
    round('feature '+name.length,s,z,(doc,xml)=>{
      settings(doc,undefined,name);assert.deepEqual(cells(doc,port,['B6']),[270]);
      if(xml)assert.ok(xml.includes(b));
    });
  }finally{s.close()}
});
test('S-G104 S-G105 provider payloads remain opaque',()=>{
  const raw=ext('vendor','<a:container xmlns:a="urn:private">'+aggregation()+support()+'</a:container>')+
    ext('other',support().replace(ns,'urn:other'));
  const z=derive(null,raw),bytes=pack(z),s=open(file,bytes,{preview:false});
  try{
    settings(s);
    s.apply({kind:'sheet.setCell',sheet:source,cell:'AZ99',value:44});
    round('opaque',s,z,(doc,xml)=>{settings(doc);if(xml)assert.ok(xml.includes(raw))});
  }finally{s.close()}
});
test('S-G104 independent declaration with no feature fallback and positive zero',()=>{
  const a=ext('aggregation',aggregation('distinctCount','-0')),z=derive(a,null);
  const bytes=pack(z),s=open(file,bytes,{preview:false});
  try{
    assert.equal(pivot(s).dataFields[0].field,0);
    assert.equal(pivot(s).fields[1].ignored,undefined);
    assert.equal(rows(s).length,1);
    assert.deepEqual(Buffer.from(s.serialize()),bytes);
    s.apply({kind:'sheet.setCell',sheet:source,cell:'AZ99',value:40});
    refresh(s);
    round('independent index zero',s,z,(doc,xml)=>{
      assert.deepEqual(cells(doc,port,['B4','B5','B6']),[1,1,2]);
      assert.equal(pivot(doc).dataFields[0].field,0);if(xml)assert.ok(xml.includes(a));
    });
  }finally{s.close()}
});
for(const key of ['aggregationInfo','featureSupportInfo'])test('S-G104/105 '+key+' lexical, field and structural errors',()=>{
  const measure=key==='aggregationInfo',node=measure?aggregation():support(),tag=ext('local',node);
  const host=ext=>measure?derive(ext,null):derive(null,ext);
  function reject(label,z,reason,shape='valid',hostValid=true){
    assert.throws(()=>validate(z),err=>{
      assert.match(err.message,reason);
      report.rejections.push({key,label,reason:err.message});return true;
    });
    probes.push({label,key,shape,hostValid,xml:strFromU8(z[part])});
  }
  if(measure){
    for(const [value,shape] of [['-1','invalid'],['4294967296','invalid'],['','invalid'],['3.1','invalid'],
      ['1e0','invalid'],['\u00a01','invalid'],['5','valid'],['4294967295','valid']]){
      reject('sourceField='+value,host(ext('local',aggregation('median',value))),/sourceField/,shape);
    }
    for(const value of ['sum','Median','median ',''])reject('aggregationType='+value,host(ext('local',aggregation(value))),/aggregationType/,'invalid');
    reject('missing source',host(tag.replace(' sourceField=" +0003 "','')),/sourceField/,'invalid');
    reject('missing function',host(tag.replace(' aggregationType="median"','')),/aggregationType/,'invalid');
    const fallback=host(tag);
    fallback[part]=strToU8(strFromU8(fallback[part]).replace('fld="1"','fld="5"'));
    reject('fallback index',fallback,/fallback data field/);
  }else{
    reject('missing featureName',host(tag.replace(' featureName="Count &amp; Median"','')),/featureName/,'invalid');
  }
  const prefix=measure?'v':'s';
  reject('attribute',host(tag.replace('/>',' extra="1"/>')),/unexpected attribute/,'invalid');
  reject('qualified attribute',host(tag.replace('/>',' '+prefix+':other="t"/>')),/unexpected attribute/,'invalid');
  reject('text',host(tag.replace('/>','>x</'+prefix+':'+key+'>')),/unexpected text/,'invalid');
  reject('child',host(tag.replace('/>','><x/></'+prefix+':'+key+'>')),/unexpected child/,'invalid');
  reject('two payloads',host(tag.replace('</ext>','<another/></ext>')),/invalid .* host/,'valid',false);
  reject('duplicate extension',host(tag+tag),/host or duplicate/);
  reject('swapped owner',measure?derive(null,tag):derive(tag,null),/host or duplicate/);
  reject('missing ext',host(node),/missing ext/,'valid',false);
  reject('missing list',{...seed,[part]:strToU8(measure?table.replace(old,valueEntry(node)):table.replace(unused,ignoredEntry(node)))},
    /unwrapped/,'valid',false);
  reject('report root',{...seed,[part]:strToU8(table.replace('</pivotTableDefinition>',list(tag)+'</pivotTableDefinition>'))},/invalid .* host/);
});
if(dir)test('S-G104/105 §5.40 and pivotTableDefinition schema',()=>{
  const proc=spawnSync(process.env.MOKREW_XMLSCHEMA_PYTHON??'python3',['-c',String.raw`
import hashlib,json,re,sys
from pathlib import Path
from lxml import etree as et
base=Path(sys.argv[1]).resolve()
source=(base/'ms-xlsx.txt').read_bytes()
assert b'[MS-XLSX] - v20261118' in source
ms=re.sub(r'\f\d+ / 437\s+\[MS-XLSX\] - v20261118\s+Excel .*?Release: November 18, 2026\s+', '',source.decode(),flags=re.S)
main=base/'schema4/sml.xsd'
parser=et.XMLParser(resolve_entities=False,no_network=True)
host=et.XMLSchema(et.parse(str(main),parser))
class Resolver(et.Resolver):
 def resolve(self,url,pub,ctx):
  if url=='xlbasictypes.xsd':return self.resolve_filename(str(main),ctx)
parser.resolvers.add(Resolver())
uri=sys.argv[2]
raw=re.search(r'<xsd:schema\b[^>]*targetNamespace="'+re.escape(uri)+r'"[^>]*>.*?</xsd:schema>',ms,re.S).group()
schema=et.XMLSchema(et.fromstring(raw.encode(),parser))
summary={'sourceSha256':hashlib.sha256(source).hexdigest(),'smlSha256':hashlib.sha256(main.read_bytes()).hexdigest()}
names=['aggregationInfo','featureSupportInfo']
for name in [*names,'host']:summary[name]={'valid':0,'invalid':0}
for item in json.load(sys.stdin):
 root=et.fromstring(item['xml'].encode(),parser)
 ok=host.validate(root)
 assert ok==item.get('hostValid',True),(item['label'],host.error_log)
 summary['host']['valid' if ok else 'invalid']+=1
 for name in names:
  for node in root.iter('{'+uri+'}'+name):
   if et.QName(node.getparent()).localname not in ('ext','extLst','dataField','pivotField'):continue
   valid=schema.validate(node)
   assert valid==(item.get('shape')!='invalid'),(item['label'],name,schema.error_log)
   summary[name]['valid' if valid else 'invalid']+=1
print(json.dumps(summary))
`,dir,ns],{input:JSON.stringify(probes),encoding:'utf8'});
  assert.equal(proc.status,0,proc.stderr);
  report.schema=JSON.parse(proc.stdout);
  for(const name of ['aggregationInfo','featureSupportInfo','host'])assert.ok(report.schema[name].valid&&report.schema[name].invalid);
});
after(()=>{if(output)writeFileSync(output,JSON.stringify(report,null,2)+'\n')});
