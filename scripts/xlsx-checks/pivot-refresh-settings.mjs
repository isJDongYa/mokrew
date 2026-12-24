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
import { join } from 'node:path';
import {test,after} from 'node:test';
import {strFromU8,strToU8,unzipSync,zipSync} from 'fflate';

const runFiles=xlsxSchemaCheck('pivot-refresh-settings');
const baseline = xlsxFixtureBaseline(runFiles.fixtures);
const {validateXlsxPackageForSave}=await xlsxPart('spreadsheet/validation.js');
const {fixtures,reportFile:output}=runFiles;
const dir=runFiles.schema;
const prefix='http://schemas.microsoft.com/office/spreadsheetml/';
const namespaces={autoRefresh:prefix+'2024/pivotAutoRefresh',dataSourceClean:prefix+'2026/pivotDataSourceClean'};
const flag=(key,value,pre='p')=>'<'+pre+':'+key+' xmlns:'+pre+'="'+namespaces[key]+'">'+value+'</'+pre+':'+key+'>';
const ext=(key,value,pre='p')=>'<ext uri="urn:fixture:'+key+'">'+flag(key,value,pre)+'</ext>';
const auto=val=>ext('autoRefresh',val),clean=val=>ext('dataSourceClean',val,'ps');
const source='workbook:sheet:1',port='workbook:sheet:2',shift='workbook:sheet:3';
const part='xl/pivotCache/echoInkCache1.xml',records='xl/pivotCache/echoInkRecords1.xml';
const shared='xlsx-117-shared-harbor-pivot.xlsx',timeline='xlsx-121-harbor-native-timeline.xlsx';
const original=file=>readFileSync(join(fixtures,file));
const pack=z=>Buffer.from(zipSync(z,{mtime:new Date(2026,11,16)}));
const sha=bytes=>createHash('sha256').update(bytes).digest('hex');
const parse=z=>validateXlsxPackageForSave(new Map(Object.entries(z)));
const read=(s,scope,extra={})=>s.readWorkbookView({view:'xlsx-agent-ast',selector:{scope,...extra}}).xlsx;
const put=(cell,value)=>({kind:'sheet.setCell',sheet:source,cell,value});
const set=(s,cell,value)=>s.apply(put(cell,value));
const book=s=>s.ast().workbook;
const cache=s=>book(s).advancedData.pivotCacheDefinitions[0];
const refresh=s=>s.apply({kind:'sheet.refreshPivotCache',sheetId:port,pivotId:book(s).advancedData.pivotTables[0].id});
const totals=(s,expected)=>{
  for(const sheet of [port,shift]){
    const pivot=book(s).advancedData.pivotTables.find(t=>t.sourcePart===s.ast().worksheets.get(sheet).partPath);
    const last=Number(pivot.location.reference.split(':')[1].replace(/[^0-9]/g,''));
    assert.equal(read(s,'cell',{sheetId:sheet,cell:'A'+last}).cell.value,'Grand Total');
    assert.equal(read(s,'cell',{sheetId:sheet,cell:'B'+last}).cell.value,expected);
  }
};
const report={inventory:{packages:0,nonZip:0,caches:[],hits:[]},originals:[],edits:[],rejections:[]},probes=[];
const append=(xml,content)=>xml.includes('</extLst>')?xml.replace('</extLst>',content+'</extLst>'):
  xml.replace('</pivotCacheDefinition>','<extLst>'+content+'</extLst></pivotCacheDefinition>');
function derive(file,extra,mutate=append){
  const z=unzipSync(original(file)),xml=strFromU8(z[part]);
  const after=mutate(xml,extra);assert.notEqual(after,xml);
  z[part]=strToU8(after);
  return z;
}
function settings(s,flags){
  const entries=(book(s).extensions.sources?.items??[]).filter(x=>x.kind==='pivot-cache-refresh');
  const all=read(s,'extensions',{limit:100}).items;
  const rows=all.filter(x=>x.kind==='pivot-cache-refresh');
  const expected=flags?[{kind:'pivot-cache-refresh',partPath:part,cacheId:cache(s).cacheId,relationshipId:cache(s).relationshipId,...flags}]:[];
  assert.deepEqual(entries,expected);
  assert.deepEqual(rows,expected.map(item=>({...item,network:false,execution:'blocked',readOnly:true})));
  if(flags)assert.deepEqual(read(s,'extensions',{offset:all.indexOf(rows[0]),limit:1}).items,rows);
}
function round(s,z,label,verify){
  const result={label,sha256:sha(pack(z)),outputs:[]};
  verify(s);
  probes.push({label,xml:strFromU8(z[part])});
  for(const mode of ['incremental','full']){
    const compiled=s.compile({mode});
    if(mode==='incremental')assert.deepEqual(compiled.report.unplanned,[]);
    const out=unzipSync(compiled.bytes);
    parse(out);
    const t=open('reopen.xlsx',compiled.bytes,{preview:false});
    try{
      verify(t,out);
      result.outputs.push({mode,sha256:sha(compiled.bytes),cache:sha(out[part]),records:sha(out[records])});
      probes.push({label:label+' '+mode,xml:strFromU8(out[part])});
    }finally{t.close()}
  }
  report.edits.push(result);
}
function load(t,file,fragment){
  const z=derive(file,fragment),bytes=pack(z),s=open(file,bytes,{preview:false});
  t.after(()=>s.close());
  assert.deepEqual(Buffer.from(s.serialize()),bytes);
  return {s,z};
}
test('S-G106 S-G116 source inventory and negative controls',()=>{
  const inv=report.inventory;
  for(const file of readdirSync(fixtures).sort().filter(v=>v.endsWith('.xlsx'))){
    const bytes=original(file);
    if(bytes[0]!==80||bytes[1]!==75){inv.nonZip++;continue}
    inv.packages++;
    const z=unzipSync(bytes),xml=strFromU8(z['[Content_Types].xml']);
    for(const item of xml.matchAll(/<Override\b[^>]*>/g)){
      if(!/ContentType="application\/vnd\.openxmlformats-officedocument\.spreadsheetml\.pivotCacheDefinition\+xml"/i.test(item[0]))continue;
      const path=/PartName="\/([^"]+)"/.exec(item[0])[1];
      inv.caches.push({file,path});
      if(Object.values(namespaces).some(uri=>strFromU8(z[path]).includes(uri)))inv.hits.push({file,path});
    }
    if(![shared,timeline].includes(file))continue;
    const s=open(file,bytes,{preview:false});
    try{settings(s);report.originals.push({file,sha256:sha(bytes)})}finally{s.close()}
  }
  assert.equal(inv.caches.filter(item=>baseline.has(item.file)).length,20);
  assert.deepEqual(inv.hits,[]);
});
for(const file of [shared,timeline])test('S-G106 enabled, linked reports and clean after data edit '+file,t=>{
  const fragment=auto(file===shared?' 1 ':'true')+clean(file===shared?'true':'1');
  const {s,z}=load(t,file,fragment);
  const flags={autoRefresh:true,dataSourceClean:true};
  settings(s,flags);totals(s,210);
  const result=s.apply({kind:'document.batch',commands:[put('D4',27),put('D4',24)]});
  assert.ok(result.changedParts.includes(file===timeline?part:records));
  assert.equal(cache(s).records.rows[2][3],24);
  assert.ok(s.undo());settings(s,flags);totals(s,210);assert.equal(cache(s).records.rows[2][3],20);
  assert.ok(s.redo());
  round(s,z,file+' automatic',(doc,out)=>{
    settings(doc,flags);totals(doc,214);
    assert.equal(cache(doc).records.rows[2][3],24);
    if(out)assert.ok(strFromU8(out[part]).includes(fragment));
  });
});
for(const value of ['0','false',undefined])test('S-G116 stale marker is removed, autoRefresh='+value,t=>{
  const other=value===undefined?'':auto(value);
  const {s,z}=load(t,shared,other+clean(' 1 '));
  const flags=other?{autoRefresh:false}:undefined;
  const both={...flags,dataSourceClean:true};
  settings(s,both);
  const result=set(s,'D2',70);
  assert.ok(result.changedParts.includes(part));
  assert.ok(s.undo());settings(s,both);
  assert.ok(s.redo());
  round(s,z,'stale '+value,(doc,out)=>{
    settings(doc,flags);totals(doc,210);
    assert.equal(cache(doc).records.rows[0][3],10);
    assert.equal(read(doc,'cell',{sheetId:source,cell:'D2'}).cell.value,70);
    if(out){
      assert.ok(!strFromU8(out[part]).includes(namespaces.dataSourceClean));
      if(other)assert.ok(strFromU8(out[part]).includes(other));
      assert.deepEqual(out[records],z[records]);
    }
  });
  if(value==='false'){
    refresh(s);
    round(s,z,'explicit refresh after stale',(doc,out)=>{
      settings(doc,flags);totals(doc,270);
      assert.equal(cache(doc).records.rows[0][3],70);
      if(out)assert.ok(!strFromU8(out[part]).includes(namespaces.dataSourceClean));
    });
  }
});
test('S-G106 auto refresh without a source cleanliness assertion',t=>{
  const {s,z}=load(t,shared,auto('true'));
  set(s,'D2',70);
  round(s,z,'auto only',doc=>{settings(doc,{autoRefresh:true});totals(doc,270)});
});
test('S-G106 S-G116 unrelated source cells and nested provider payloads',t=>{
  const privateData='<ext uri="urn:private"><a:opaque xmlns:a="urn:vendor">'+flag('autoRefresh','true')+'</a:opaque></ext>';
  const {s,z}=load(t,shared,privateData+auto('false')+clean('true'));
  set(s,'AZ99',15);
  round(s,z,'unrelated',(doc,out)=>{
    settings(doc,{autoRefresh:false,dataSourceClean:true});totals(doc,210);
    if(out)assert.deepEqual(out[part],z[part]);
  });
});
test('S-G106 unsupported header edit defers refresh without asserting clean',t=>{
  const {s,z}=load(t,shared,auto('true')+clean('1'));
  set(s,'D1','Edited header');
  round(s,z,'new header',(doc,out)=>{
    settings(doc,{autoRefresh:true});totals(doc,210);
    if(out)assert.deepEqual(out[records],z[records]);
  });
});
for(const key of Object.keys(namespaces))test(key+' invalid values, ownership and content',()=>{
  const defaultExt=ext(key,'1'),node=flag(key,'1');
  function reject(label,fragment,reason,shape='valid',mutation){
    const z=derive(shared,fragment,mutation);
    assert.throws(()=>parse(z),error=>{
      assert.match(error.message,reason);
      report.rejections.push({key,label,reason:error.message});return true;
    });
    const s=open('invalid.xlsx',pack(z),{preview:false});
    try{
      assert.ok(read(s,'diagnostics',{limit:100}).items.some(i=>i.code==='XLSX_SOURCE_EXTENSION'&&i.severity==='error'));
      settings(s);
    }finally{s.close()}
    probes.push({label,key,shape,xml:strFromU8(z[part])});
  }
  for(const word of ['True','off','-1','2','1.0','0 1','\u00a01',''])reject('word='+word,ext(key,word),/boolean/,
    key==='dataSourceClean'&&word===''?'valid':'invalid');
  if(key==='dataSourceClean')for(const word of ['0','false'])reject('not clean '+word,ext(key,word),/must be true/);
  reject('attribute',defaultExt.replace('<p:'+key,'<p:'+key+' v="1"'),/boolean/,'invalid');
  reject('element',ext(key,'<p:v/>'),/boolean/,'invalid');
  reject('duplicate',defaultExt+defaultExt,/extension host/);
  reject('extra child',defaultExt.replace('</ext>','<vendor/></ext>'),/extension host/);
  reject('cache field',defaultExt,/extension host/,'host',(xml,ext)=>xml.replace('</cacheField>','<extLst>'+ext+'</extLst></cacheField>'));
  reject('direct',node,/extension host/,'host',(xml,ext)=>xml.replace('</pivotCacheDefinition>',ext+'</pivotCacheDefinition>'));
  reject('missing ext',node,/extension host/,'host');
  reject('reserved URI',defaultExt.replace('urn:fixture:'+key,'{725AE2AE-9491-48BE-B2B4-4EB974FC3084}'),/extension host/);
});
if(dir)test('S-G106 §5.41, S-G116 §5.46 and pivotCacheDefinition schema',()=>{
  const proc=spawnSync(process.env.MOKREW_XMLSCHEMA_PYTHON??'python3',['-c',String.raw`
import hashlib,json,re,sys
from pathlib import Path
from lxml import etree as et
base=Path(sys.argv[1]).resolve()
source=(base/'ms-xlsx.txt').read_bytes()
assert b'[MS-XLSX] - v20261118' in source
main=base/'schema4/sml.xsd'
parser=et.XMLParser(resolve_entities=False,no_network=True)
host=et.XMLSchema(et.parse(str(main),parser))
class Resolver(et.Resolver):
 def resolve(self,url,pub,ctx):
  if url=='xlbasictypes.xsd':return self.resolve_filename(str(main),ctx)
parser.resolvers.add(Resolver())
uris=json.loads(sys.argv[2])
checks={}
summary={'sourceSha256':hashlib.sha256(source).hexdigest(),'smlSha256':hashlib.sha256(main.read_bytes()).hexdigest()}
for name,uri in uris.items():
 raw=re.search(r'<xsd:schema\b[^>]*targetNamespace="'+re.escape(uri)+r'"[^>]*>.*?</xsd:schema>',source.decode(),re.S).group()
 checks[name]=et.XMLSchema(et.fromstring(raw.encode(),parser))
for name in [*uris,'host']:summary[name]={'valid':0,'invalid':0}
for item in json.load(sys.stdin):
 root=et.fromstring(item['xml'].encode(),parser)
 ok=host.validate(root)
 assert ok==(item['label'] not in ['direct','missing ext','extra child']),(item['label'],host.error_log)
 summary['host']['valid' if ok else 'invalid']+=1
 for name,uri in uris.items():
  for node in root.iter('{'+uri+'}'+name):
   if et.QName(node.getparent()).localname not in ('ext','extLst','pivotCacheDefinition'):continue
   valid=checks[name].validate(node)
   assert valid==(item.get('shape')!='invalid'),(item['label'],name,checks[name].error_log)
   summary[name]['valid' if valid else 'invalid']+=1
print(json.dumps(summary))
`,dir,JSON.stringify(namespaces)],{input:JSON.stringify(probes),encoding:'utf8'});
  assert.equal(proc.status,0,proc.stderr);
  report.schema=JSON.parse(proc.stdout);
  for(const name of [...Object.keys(namespaces),'host'])assert.ok(report.schema[name].valid&&report.schema[name].invalid);
});
after(()=>{if(output)writeFileSync(output,JSON.stringify(report,null,2)+'\n')});
