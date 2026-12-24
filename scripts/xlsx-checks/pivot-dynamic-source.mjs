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
import assert from 'node:assert/strict';
import {createHash} from 'node:crypto';
import {spawnSync} from 'node:child_process';
import {readFileSync,readdirSync,writeFileSync} from 'node:fs';
import {join,resolve} from 'node:path';
import {test,after} from 'node:test';
import {strFromU8,strToU8,unzipSync,zipSync} from 'fflate';

const runFiles=xlsxSchemaCheck('pivot-dynamic-source');
const {validateXlsxPackageForSave}=await xlsxPart('spreadsheet/validation.js');
const {fixtures,reportFile:output}=runFiles;
const dir=runFiles.schema;
const prefix='http://schemas.microsoft.com/office/spreadsheetml/';
const ns=prefix+'2025/pivotDataSource',xm='http://schemas.microsoft.com/office/excel/2006/main';
const file='xlsx-117-shared-harbor-pivot.xlsx',part='xl/pivotCache/echoInkCache1.xml';
const original=readFileSync(join(fixtures,file)),seed=unzipSync(original);
const source='workbook:sheet:1',ports=['workbook:sheet:2','workbook:sheet:3'];
const sha=bytes=>createHash('sha256').update(bytes).digest('hex');
const pack=z=>Buffer.from(zipSync(z,{mtime:new Date(2026,11,16)}));
const parse=z=>validateXlsxPackageForSave(new Map(Object.entries(z)));
const report={inventory:{packages:0,nonZip:0,caches:[],hits:[]},original:{file,sha256:sha(original)},edits:[],rejections:[]},probes=[];
const read=(s,scope,extra={})=>s.readWorkbookView({view:'xlsx-agent-ast',selector:{scope,...extra}}).xlsx;
const data=s=>s.ast().workbook.advancedData;
const cache=s=>data(s).pivotCacheDefinitions[0];
const refresh=(s,args={})=>s.apply({kind:'sheet.refreshPivotCache',sheetId:ports[0],pivotId:data(s).pivotTables[0].id,...args});
const set=(s,cell,value)=>s.apply({kind:'sheet.setCell',sheet:source,cell,value});
const tag=(a='',body='')=>'<d:pivotCacheDataSource xmlns:d="'+ns+'"'+a+(body?'>'+body+'</d:pivotCacheDataSource>':'/>');
const formula=expr=>'<m:f xmlns:m="'+xm+'">'+expr+'</m:f>';
const ext=value=>'<ext uri="urn:fixture:pivotSource">'+value+'</ext>';
const auto='<ext uri="urn:fixture:refresh"><r:autoRefresh xmlns:r="'+prefix+'2024/pivotAutoRefresh">true</r:autoRefresh></ext>';
const legacy='<worksheetSource sheet="Source data" ref="A1:E7"/>';
const sample=(base,fragment,host='pivotCacheDefinition')=>{
  const xml=strFromU8(base[part]),list='<extLst>'+fragment+'</extLst>';
  const after=host==='pivotCacheDefinition'?xml.replace('</pivotCacheDefinition>',list+'</pivotCacheDefinition>'):
    host==='cacheSource'?xml.replace(legacy,list):host(xml,fragment);
  assert.notEqual(after,xml);
  return {...base,[part]:strToU8(after)};
};
function anchor(){
  const s=open(file,original,{preview:false});
  try{
    s.apply({kind:'sheet.setCell',sheet:source,cell:'G1',value:null,formula:{kind:'dynamicArray',text:'A1:E6',range:'G1:K6'}});
    assert.equal(read(s,'cell',{sheetId:source,cell:'G1'}).cell.formula.kind,'dynamicArray');
    return unzipSync(s.serialize());
  }finally{s.close()}
}
const array=anchor();
function settings(s,expected){
  assert.deepEqual(cache(s).dynamicSource,expected);
  const all=read(s,'extensions',{limit:100}).items;
  const hits=all.filter(x=>x.kind==='pivot-cache-data-source');
  assert.equal(hits.length,expected?1:0);
  if(!expected)return;
  const {kind,host,ref,formula}=expected;
  assert.deepEqual(hits[0],{kind:'pivot-cache-data-source',cacheId:1,partPath:part,namespaceUri:ns,host,sourceKind:kind,
    readOnly:true,network:false,execution:'blocked',...(ref?{ref}:formula?{formulaLength:formula.length}:{})});
  assert.deepEqual(read(s,'extensions',{offset:all.indexOf(hits[0]),limit:1}).items,hits);
  if(formula)assert.ok(!JSON.stringify(all).includes(formula));
}
function round(label,z,s,check){
  const record={label,inputSha256:sha(pack(z)),outputs:[]};
  probes.push({label,xml:strFromU8(z[part])});check(s);
  for(const mode of ['incremental','full']){
    const compiled=s.compile({mode});
    if(mode==='incremental')assert.deepEqual(compiled.report.unplanned,[]);
    const out=unzipSync(compiled.bytes),xml=strFromU8(out[part]);
    parse(out);
    const t=open(file,compiled.bytes,{preview:false});
    try{
      check(t,xml);
      probes.push({label:label+' '+mode,xml});
      record.outputs.push({mode,sha256:sha(compiled.bytes),cache:sha(out[part]),recordCount:cache(t).records.rows.length,
        totals:ports.map(sheetId=>read(t,'cell',{sheetId,cell:'B6'}).cell.value)});
    }finally{t.close()}
  }
  report.edits.push(record);
}
test('S-G112 pivot cache inventory and negative control',()=>{
  const inv=report.inventory;
  for(const file of readdirSync(fixtures).sort().filter(v=>v.endsWith('.xlsx'))){
    const bytes=readFileSync(join(fixtures,file));
    if(bytes[0]!==80||bytes[1]!==75){inv.nonZip++;continue}
    inv.packages++;
    const z=unzipSync(bytes),types=strFromU8(z['[Content_Types].xml']);
    for(const item of types.matchAll(/<Override\b[^>]*>/g)){
      if(!/ContentType="application\/vnd\.openxmlformats-officedocument\.spreadsheetml\.pivotCacheDefinition\+xml"/i.test(item[0]))continue;
      const path=/PartName="\/([^"]+)"/.exec(item[0])[1];
      inv.caches.push({file,path});
      if(strFromU8(z[path]).includes(ns))inv.hits.push({file,path});
    }
  }
  const baseline=xlsxFixtureBaseline(fixtures);
  assert.equal(inv.caches.filter(row=>baseline.has(row.file)).length,20);
  assert.deepEqual(inv.hits.filter(row=>baseline.has(row.file)),[]);
  const s=open(file,original,{preview:false});try{settings(s)}finally{s.close()}
});
const direct="'Source data'!$A$1:$E$6";
for(const [label,base,expr,automatic,host='pivotCacheDefinition'] of [
  ['dynamic',array,null,false],['dynamic auto',array,null,true],
  ['range',seed,direct,false],['cache source',seed,direct,false,'cacheSource'],
  ['anchor formula',array,"_xlfn.ANCHORARRAY('Source data'!G1)",false],
  ['relative',seed,'A1:E6',true],
])test('S-G112 effective source '+label,()=>{
  const value=expr?tag('',formula(expr)):tag(' ref="$G$1"');
  const expected=expr?{host,kind:'formula',formula:expr}:{host,kind:'anchor',ref:'G1'};
  const z=sample(base,ext(value)+(automatic?auto:''),host);
  const bytes=pack(z),s=open(file,bytes,{preview:false});
  try{
    settings(s,expected);assert.deepEqual(Buffer.from(s.serialize()),bytes);
    set(s,'D2',15);
    if(!automatic)refresh(s);
    assert.equal(cache(s).records.rows.length,5);
    assert.equal(cache(s).records.rows[0][3],15);
    assert.ok(s.undo());settings(s,expected);assert.equal(cache(s).records.rows.length,6);
    assert.ok(s.redo());
    assert.throws(()=>refresh(s,{sourceRange:'A1:E7'}),/动态数组或公式/);
    round(label,z,s,(doc,xml)=>{
      settings(doc,expected);
      assert.equal(cache(doc).recordCount,5);
      for(const sheetId of ports)assert.equal(read(doc,'cell',{sheetId,cell:'B6'}).cell.value,155);
      if(base===array)assert.equal(read(doc,'cell',{sheetId:source,cell:'J2'}).cell.value,15);
      if(xml){assert.ok(xml.includes(ext(value)));assert.equal(xml.includes(legacy),host!=='cacheSource')}
    });
  }finally{s.close()}
});
for(const [label,value,expected] of [
  ['empty',ext(tag()),{host:'pivotCacheDefinition',kind:'empty'}],
  ['nested',ext('<m:container xmlns:m="urn:private">'+tag(' ref="A1"')+'</m:container>'),undefined],
  ['inert formula',ext(tag('',formula('SUM(A1:E7)'))),{host:'pivotCacheDefinition',kind:'formula',formula:'SUM(A1:E7)'}]
])test('S-G112 preserve '+label,()=>{
  const z=sample(seed,value),bytes=pack(z),s=open(file,bytes,{preview:false});
  try{
    settings(s,expected);assert.deepEqual(Buffer.from(s.serialize()),bytes);
    if(expected?.kind==='formula')assert.throws(()=>refresh(s),/本地工作表区域/);
    set(s,'AZ99',22);
    round(label,z,s,(doc,xml)=>{settings(doc,expected);if(xml)assert.ok(xml.includes(value))});
  }finally{s.close()}
});
for(const mode of ['rename','insert'])test('S-G112 '+mode+' preserves the effective source binding',()=>{
  const expr=mode==='rename'?direct:'A1:E6';
  const z=sample(seed,ext(tag('',formula(expr))));
  const s=open(file,pack(z),{preview:false});
  try{
    if(mode==='rename')s.apply({kind:'workbook.renameSheet',sheetId:source,name:'Renamed source'});
    else s.apply({kind:'sheet.insertRows',sheetId:source,beforeRow:1,count:1});
    const next=mode==='rename'?"'Renamed source'!$A$1:$E$6":'A2:E7';
    assert.equal(cache(s).dynamicSource.formula,next);
    refresh(s);
    round(mode,z,s,doc=>{
      settings(doc,{kind:'formula',host:'pivotCacheDefinition',formula:next});
      assert.equal(cache(doc).recordCount,5);
      for(const sheetId of ports)assert.equal(read(doc,'cell',{sheetId,cell:'B6'}).cell.value,150);
    });
  }finally{s.close()}
});
test('S-G112 invalid source, shape, sheet or anchor',()=>{
  const direct=tag(' ref="G1"'),f=formula('A1:E7');
  function reject(label,fragment,problem,shape='valid',host='pivotCacheDefinition',hostValid=true){
    const z=sample(array,fragment,host);
    assert.throws(()=>parse(z),err=>{
      assert.match(err.message,problem);
      report.rejections.push({label,reason:err.message});return true;
    });
    probes.push({label,shape,hostValid,xml:strFromU8(z[part])});
  }
  for(const ref of ['','G1:H2','G1:G1','G1#','XFE1','A1048577','Sheet1!G1','G0'])
    reject('ref '+ref,ext(tag(' ref="'+ref+'"')),/one cell/);
  for(const ref of ['A1','H1','AZ5'])reject('not anchor '+ref,ext(tag(' ref="'+ref+'"')),/dynamic array/);
  reject('both',ext(tag(' ref="G1"',f)),/mutually exclusive/);
  reject('unknown attribute',ext(tag(' name="n"')),/attribute/,'invalid');
  reject('qualified attribute',ext(tag(' d:ref="G1"')),/attribute/,'invalid');
  reject('direct text',ext(tag('','bad')),/unexpected/,'invalid');
  reject('wrong namespace',ext(tag('',f.replace(xm,'urn:foreign'))),/xm:f/,'invalid');
  reject('two f',ext(tag('',f+f)),/xm:f/,'invalid');
  reject('child of f',ext(tag('',formula('<d:unexpected/>'))),/invalid xm:f/,'invalid');
  reject('empty formula',ext(tag('',formula(''))),/invalid xm:f/);
  reject('unclosed',ext(tag('',formula('SUM('))),/invalid source formula/);
  reject('duplicate',ext(direct)+ext(direct),/host or duplicate/);
  reject('second payload',ext(direct+'<extra/>'),/host or duplicate/,'valid',undefined,false);
  reject('no extension',direct,/missing ext/,'valid',undefined,false);
  reject('no list',direct,/extension host/,'valid',(xml,e)=>xml.replace('</pivotCacheDefinition>',e+'</pivotCacheDefinition>'),false);
  reject('cacheField',ext(direct),/host or duplicate/,'valid',(xml,e)=>xml.replace('</cacheField>','<extLst>'+e+'</extLst></cacheField>'));
  reject('ambiguous sheet',ext(direct),/no worksheet/,'valid','cacheSource');
  reject('external',ext(direct),/local worksheet/,'valid',(xml,e)=>xml.replace('type="worksheet"','type="external"')
    .replace('</pivotCacheDefinition>','<extLst>'+e+'</extLst></pivotCacheDefinition>'));
});
if(dir)test('S-G112 §5.45, §5.1 and pivotCacheDefinition XSD',()=>{
  const result=spawnSync(process.env.MOKREW_XMLSCHEMA_PYTHON??'python3',['-c',String.raw`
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
def schema(uri):
 return re.search(r'<xsd:schema\b[^>]*targetNamespace="'+re.escape(uri)+r'"[^>]*>.*?</xsd:schema>',ms,re.S).group()
class Resolver(et.Resolver):
 def resolve(self,url,pub,ctx):
  if url=='xlbasictypes.xsd':return self.resolve_filename(str(main),ctx)
  if url=='xlmbasictypes.xsd':return self.resolve_string(schema(sys.argv[3]).encode(),ctx)
parser.resolvers.add(Resolver())
declaration=et.XMLSchema(et.fromstring(schema(sys.argv[2]).encode(),parser))
summary={'sourceSha256':hashlib.sha256(source).hexdigest(),'smlSha256':hashlib.sha256(main.read_bytes()).hexdigest()}
for name in ['host','source']:summary[name]={'valid':0,'invalid':0}
for item in json.load(sys.stdin):
 root=et.fromstring(item['xml'].encode(),parser)
 ok=host.validate(root)
 assert ok==item.get('hostValid',True),(item['label'],host.error_log)
 summary['host']['valid' if ok else 'invalid']+=1
 for node in root.iter('{'+sys.argv[2]+'}pivotCacheDataSource'):
  if et.QName(node.getparent()).localname not in ('ext','extLst','pivotCacheDefinition'):continue
  valid=declaration.validate(node)
  assert valid==(item.get('shape')!='invalid'),(item['label'],declaration.error_log)
  summary['source']['valid' if valid else 'invalid']+=1
print(json.dumps(summary))
`,dir,ns,xm],{input:JSON.stringify(probes),encoding:'utf8'});
  assert.equal(result.status,0,result.stderr);
  report.schema=JSON.parse(result.stdout);
  for(const name of ['source','host'])assert.ok(report.schema[name].valid&&report.schema[name].invalid);
});
after(()=>{if(output)writeFileSync(output,JSON.stringify(report,null,2)+'\n')});
