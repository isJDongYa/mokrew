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

const runFiles=xlsxSchemaCheck('pivot-subtotal-settings');
const {validateXlsxPackageForSave}=await xlsxPart('spreadsheet/validation.js');
const {fixtures,reportFile:output}=runFiles;
const dir=runFiles.schema;
const ns='http://schemas.microsoft.com/office/spreadsheetml/2023/pivot2023Calculation';
const sml='http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const area='pivotAreaReferenceSubtotals',field='pivotFieldSubtotals',line='pivotFieldSubtotalLineItems';
const keys=[area,field,line];
const file='xlsx-61-pivot-layout-groups-and-shared-cache.xlsx',table='xl/pivotTables/compact-layout.xml';
const cache='xl/pivotCache/shipment-cache.xml',sheet='xl/worksheets/sheet3.xml';
const original=readFileSync(join(fixtures,file)),seed=unzipSync(original);
const sheetId='workbook:sheet:3',source='workbook:sheet:1';
const sha=bytes=>createHash('sha256').update(bytes).digest('hex');
const pack=z=>Buffer.from(zipSync(z,{mtime:new Date(2026,11,16)}));
const parse=z=>validateXlsxPackageForSave(new Map(Object.entries(z)));
const report={inventory:{packages:0,nonZip:0,hits:[]},original:{file,sha256:sha(original)},edits:[],rejections:[]},probes=[];
const data=s=>s.ast().workbook.advancedData;
const pivot=s=>data(s).pivotTables.find(t=>t.partPath===table);
const fold=(s,collapsed)=>s.apply({kind:'sheet.setPivotGroupCollapsed',sheetId,pivotId:pivot(s).id,rowIndex:0,collapsed});
const set=s=>s.apply({kind:'sheet.setCell',sheet:source,cell:'AZ99',value:41});
const read=(s,scope,extra={})=>s.readWorkbookView({view:'xlsx-agent-ast',selector:{scope,...extra}}).xlsx;
const cells=(s,...refs)=>refs.map(cell=>read(s,'cell',{sheetId,cell}).cell.value);
const replace=(xml,at,value)=>{const next=xml.replace(at,value);assert.notEqual(next,xml);return next};
const mutate=(z,path,at,value)=>({...z,[path]:strToU8(replace(strFromU8(z[path]),at,value))});
const entry=(key,type='median',where='2')=>'<p:'+(key===line?'subtotalLineItem':'subtotal')+' subtotalType="'+type+'"'+
  (key===area?'':' itemLocation="'+where+'"')+'/>';
const decl=(key,body=entry(key))=>'<p:'+key+' xmlns:p="'+ns+'">'+body+'</p:'+key+'>';
const ext=(node,uri='urn:fixture:subtotal')=>'<ext uri="'+uri+'">'+node+'</ext>';
const list=node=>'<extLst>'+node+'</extLst>';
const areaRef=content=>'<pivotArea axis="axisRow"><references count="1"><reference field="0" count="1"><x v="0"/>'+
  content+'</reference></references></pivotArea>';
const host=(key,fragment,z=seed)=>{
  if(key===area)return mutate(z,table,'</items></pivotField>','</items><autoSortScope>'+areaRef(list(fragment))+'</autoSortScope></pivotField>');
  if(key===field)return mutate(z,table,'<items count="2"><item x="0"/><item x="1"/></items></pivotField>',
    '<items count="3"><item x="0"/><item x="1"/><item t="default"/></items>'+list(fragment)+'</pivotField>');
  return mutate(z,table,'</pivotTableDefinition>',list(fragment)+'</pivotTableDefinition>');
};
const rows=s=>{
  const found=[],all=read(s,'extensions',{limit:100}).items;
  for(const [index,row] of all.entries())if(row.kind==='pivot-subtotal'){
    assert.equal(row.readOnly,true);assert.equal(row.namespaceUri,ns);
    assert.deepEqual(read(s,'extensions',{offset:index,limit:1}).items,[row]);found.push(row);
  }
  return found;
};
const collect=(label,z,paths)=>{for(const path of paths)probes.push({label,path,xml:strFromU8(z[path])})};
function round(label,z,s,check,paths=[table]){
  const result={label,input:sha(pack(z)),outputs:[]};
  check(s);collect(label,z,paths);
  for(const mode of ['incremental','full']){
    const {bytes,report:build}=s.compile({mode});
    if(mode==='incremental')assert.deepEqual(build.unplanned,[]);
    const out=unzipSync(bytes);parse(out);
    const t=open(file,bytes,{preview:false});
    try{
      check(t,out);
      result.outputs.push({mode,sha256:sha(bytes),table:sha(out[table]),rows:rows(t),amounts:cells(t,...pivot(t).rowAxis.items.map((_,i)=>'C'+(5+i)))});
      collect(label+' '+mode,out,paths);
    }finally{t.close()}
  }
  report.edits.push(result);
}
test('S-G111/113/114 inventory and original shapes',()=>{
  const inv=report.inventory;
  for(const name of readdirSync(fixtures).sort().filter(v=>v.endsWith('.xlsx'))){
    const bytes=readFileSync(join(fixtures,name));
    if(bytes[0]!==80||bytes[1]!==75){inv.nonZip++;continue}
    inv.packages++;
    for(const [path,raw] of Object.entries(unzipSync(bytes)))if(path.endsWith('.xml')&&strFromU8(raw).includes(ns))
      inv.hits.push({name,path});
  }
  assert.deepEqual(inv.hits,[]);
  const s=open(file,original,{preview:false});
  try{assert.deepEqual(rows(s),[]);assert.deepEqual(cells(s,'C5','C6','C7','C8','C9'),[300,300,450,450,750])}
  finally{s.close()}
});
const types=['median','distinctCount','distinctDuplicates','countValuesDuplicated','countRepeatValues'];
test('S-G111 bind cache, worksheet selection and auto-sort reference to their owners',()=>{
  const fragment=ext(decl(area,types.map(t=>entry(area,t)).join('')));
  const a=host(area,fragment);
  const b=mutate(a,cache,'</reference>',list(fragment)+'</reference>');
  const z=mutate(b,sheet,'<x:sheetFormatPr','<x:sheetViews><x:sheetView workbookViewId="0">'+
    '<x:pivotSelection xmlns="'+sml+'">'+areaRef(list(fragment))+'</x:pivotSelection></x:sheetView></x:sheetViews><x:sheetFormatPr');
  const bytes=pack(z),s=open(file,bytes,{preview:false});
  try{
    const check=(doc,out)=>{
      const items=rows(doc);assert.equal(items.length,15);
      for(const [i,owner] of [cache,table,sheet].entries()){
        const group=items.filter(r=>i===2?r.sheetId===sheetId:r.partPath===owner);
        assert.deepEqual(group.map(row=>row.subtotalType),types);
        assert.ok(group.every(row=>row.element===area&&row.host==='reference'&&row.binding==='reference'&&
          row.axis==='axisRow'&&row.area===0&&row.index===0&&row.field===(i?0:3)));
        if(out)assert.ok(strFromU8(out[owner]).includes(fragment));
      }
    };
    check(s);assert.deepEqual(Buffer.from(s.serialize()),bytes);
    fold(s,true);assert.ok(s.undo());check(s);assert.ok(s.redo());
    round('reference owners',z,s,check,[cache,table,sheet]);
  }finally{s.close()}
});
const expected={median:[150,225],distinctCount:[2,2],distinctDuplicates:[0,0],countValuesDuplicated:[0,0],countRepeatValues:[0,0]};
for(const [type,[left,right]] of Object.entries(expected))test('S-G114 grouped '+type+' totals and detail folds',()=>{
  const fragment=ext(decl(field,entry(field,type,' +0002 '))),z=host(field,fragment);
  const bytes=pack(z),s=open(file,bytes,{preview:false});
  try{
    const check=(doc,out)=>{
      const [row]=rows(doc);assert.equal(row.element,field);assert.equal(row.field,0);
      assert.equal(row.subtotalType,type);assert.equal(row.itemLocation,2);assert.equal(row.itemKind,'default');
      assert.equal(row.binding,'field');assert.equal(row.axis,'axisRow');
      assert.equal(pivot(doc).subtotalExtensions[0].subtotals[0].subtotalType,type);
      if(out)assert.ok(strFromU8(out[table]).includes(fragment));
    };
    check(s);assert.deepEqual(Buffer.from(s.serialize()),bytes);
    fold(s,true);
    assert.deepEqual(cells(s,'C5','C6','C7','C8'),[left,right,450,750]);
    assert.ok(s.undo());assert.deepEqual(cells(s,'C5','C6','C7','C8','C9'),[300,300,450,450,750]);
    assert.ok(s.redo());check(s);
    fold(s,false);
    round(type,z,s,(doc,out)=>{
      check(doc,out);
      assert.deepEqual(cells(doc,'C5','C6','C7','C8','C9'),[left,300,right,450,750]);
    });
  }finally{s.close()}
});
test('S-G114 multiple subtotals use their physical slots and preserve source order',()=>{
  const fragment=ext(decl(field,entry(field,'distinctCount',3)+entry(field,'median',2)));
  const withCount=mutate(host(field,fragment),table,'<items count="3">','<items count="4">');
  const z=mutate(withCount,table,'<item t="default"/>','<item t="sum"/><item t="count"/>');
  const bytes=pack(z),s=open(file,bytes,{preview:false});
  try{
    const declarations=doc=>assert.deepEqual(rows(doc).map(i=>[i.subtotalType,i.binding,i.itemLocation,i.itemKind]),
      [['distinctCount','field',3,'count'],['median','field',2,'sum']]);
    declarations(s);assert.deepEqual(Buffer.from(s.serialize()),bytes);
    fold(s,true);
    assert.deepEqual(cells(s,'C5','C6','C7','C8','C9','C10'),[150,2,225,2,450,750]);
    fold(s,false);
    fold(s,true);
    assert.ok(s.undo());assert.ok(s.redo());fold(s,false);
    round('multiple field slots',z,s,(doc,out)=>{
      declarations(doc);
      assert.deepEqual(cells(doc,'C5','C6','C7','C8','C9','C10','C11'),[150,2,300,225,2,450,750]);
      assert.deepEqual(pivot(doc).rowAxis.items.map(row=>row.kind),['sum','count','data','sum','count','data','grand']);
      if(out)assert.ok(strFromU8(out[table]).includes(fragment));
    });
  }finally{s.close()}
});
test('S-G114 repeated values distinguish distinct duplicates, repeats after first and all repeats',()=>{
  const records='xl/pivotCache/shipment-records.xml';
  const fragment=ext(decl(field,types.slice(2).map((name,i)=>entry(field,name,i+2)).join('')));
  let z=mutate(host(field,fragment),table,'<items count="3">','<items count="5">');
  z=mutate(z,table,'<item t="default"/>','<item t="sum"/><item t="count"/><item t="max"/>');
  z=mutate(z,cache,'recordCount="4"','recordCount="6"');
  z=mutate(z,records,'count="4"','count="6"');
  z=mutate(z,records,/<r>.*?<\/r>/u,row=>row.repeat(3));
  const bytes=pack(z),s=open(file,bytes,{preview:false});
  try{
    assert.deepEqual(Buffer.from(s.serialize()),bytes);
    fold(s,true);fold(s,false);
    round('nonzero duplicate subtotals',z,s,(doc,out)=>{
      assert.deepEqual(rows(doc).map(i=>i.subtotalType),types.slice(2));
      assert.deepEqual(cells(doc,'C5','C6','C7','C8','C9','C10','C11','C12','C13'),[1,2,3,500,0,0,0,450,950]);
      if(out){
        assert.ok(strFromU8(out[table]).includes(fragment));
        assert.deepEqual(out[records],z[records]);assert.deepEqual(out[cache],z[cache]);
      }
    },[table,cache,records]);
  }finally{s.close()}
});
for(const [label,key,body,binding,count] of [
  ['data member',field,entry(field,'median','1'),'unresolved-item',1],
  ['same slot',field,entry(field)+entry(field,'distinctCount'),'unresolved-item',2],
  ['empty field',field,'','field',0],
  ['unknown item',field,entry(field,'median','4294967295'),'unresolved-item',1],
  ['line values',line,types.map((t,i)=>entry(line,t,i)).join(''),'unresolved-line',5],
  ['line max',line,entry(line,'distinctCount','4294967295'),'unresolved-line',1]
])test('S-G113/114 '+label+' remains inert without an addressable slot',()=>{
  const fragment=ext(decl(key,body)),z=host(key,fragment),bytes=pack(z),s=open(file,bytes,{preview:false});
  try{
    const check=(doc,out)=>{
      const items=rows(doc);assert.equal(items.length,count||1);
      assert.ok(items.every(row=>row.element===key&&row.binding===binding&&row.count===count));
      if(count===5)assert.deepEqual(items.map(i=>[i.subtotalType,i.itemLocation]),types.map((t,i)=>[t,i]));
      if(out)assert.deepEqual(out[table],z[table]);
    };
    check(s);assert.deepEqual(Buffer.from(s.serialize()),bytes);
    if(binding.startsWith('unresolved')){
      assert.throws(()=>fold(s,true),/cannot be safely updated|cannot change/);
      if(key===line)assert.throws(()=>s.apply({kind:'sheet.setPivotOptions',sheetId,pivotId:pivot(s).id,clear:true}),/扩展小计/);
      assert.deepEqual(Buffer.from(s.serialize()),bytes);
    }
    set(s);
    round(label,z,s,check);
  }finally{s.close()}
});
test('S-G111/113/114 opaque vendor container must not activate sample data',()=>{
  const opaque=ext('<v:example xmlns:v="urn:vendor">'+keys.map(key=>decl(key)).join('')+'</v:example>');
  const z=host(line,opaque),s=open(file,pack(z),{preview:false});
  try{
    set(s);
    round('opaque',z,s,(doc,out)=>{assert.deepEqual(rows(doc),[]);if(out)assert.deepEqual(out[table],z[table])});
  }finally{s.close()}
});
for(const key of keys)test(key+' rejects malformed or misplaced payloads',()=>{
  function reject(label,z,reason,shape='invalid',hostValid=true){
    assert.throws(()=>parse(z),err=>{
      assert.match(err.message,reason,label);
      report.rejections.push({key,label,reason:err.message});return true;
    },label);
    probes.push({key,label,shape,hostValid,xml:strFromU8(z[table])});
  }
  const fragment=ext(decl(key)),part=entry(key);
  const child=key===line?'subtotalLineItem':'subtotal';
  const inject=body=>host(key,ext(decl(key,body)));
  if(key!==field)reject('empty',inject(''),/empty/);
  if(key===area)reject('itemLocation on reference',inject(entry(field)),/unexpected attribute/);
  else{
    reject('missing itemLocation',inject(part.replace(' itemLocation="2"','')),/itemLocation/);
    for(const value of ['-1','4294967296','3.1','1e0','','\u00a01'])reject('location '+value,inject(entry(key,'median',value)),/itemLocation/);
  }
  for(const value of ['sum','Median','median ',''])reject('type '+value,inject(entry(key,value)),/subtotalType/);
  reject('missing subtotalType',inject(part.replace(' subtotalType="median"','')),/subtotalType/);
  reject('attribute',inject(part.replace('/>',' extra="1"/>')),/unexpected attribute/);
  reject('qualified attribute',inject(part.replace('/>',' p:other="t"/>')),/unexpected attribute/);
  reject('text',inject(part.replace('/>','>x</p:'+child+'>')),/unexpected text/);
  reject('nested',inject(part.replace('/>','><x/></p:'+child+'>')),/unexpected child/);
  reject('foreign',inject(part.replace('p:','')),/unexpected child/);
  reject('swapped child',inject(entry(key===line?field:line)),/unexpected child/);
  reject('two payloads',host(key,fragment.replace('</ext>','<another/></ext>')),/invalid host/,'valid',false);
  reject('duplicate',host(key,fragment+fragment),/host or duplicate/,'valid');
  reject('swapped owner',host(key===area?field:area,fragment),/expected/,'valid');
  reject('missing ext',host(key,decl(key)),/missing ext/,'valid',false);
  reject('missing list',mutate(host(key,fragment),table,list(fragment),decl(key)),/unwrapped/,'valid',false);
  if(key===line)for(const which of ['rowItems','colItems']){
    const marker='</'+which+'>';
    reject('forbidden '+which+' host',mutate(seed,table,marker,list(fragment)+marker),/line host/,'valid',false);
    reject('forbidden '+which+'/i host',mutate(seed,table,'</i>'+marker,list(fragment)+'</i>'+marker),/line host/,'valid',false);
  }
});
if(dir)test('S-G111/113/114 §5.40 and SpreadsheetML host schemas',()=>{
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
names=['pivotAreaReferenceSubtotals','pivotFieldSubtotals','pivotFieldSubtotalLineItems']
for name in [*names,'host']:summary[name]={'valid':0,'invalid':0}
for item in json.load(sys.stdin):
 root=et.fromstring(item['xml'].encode(),parser)
 ok=host.validate(root)
 assert ok==item.get('hostValid',True),(item['label'],host.error_log)
 summary['host']['valid' if ok else 'invalid']+=1
 for name in names:
  for node in root.iter('{'+uri+'}'+name):
   if et.QName(node.getparent()).localname=='example':continue
   valid=schema.validate(node)
   assert valid==(item.get('shape')!='invalid'),(item['label'],name,schema.error_log)
   summary[name]['valid' if valid else 'invalid']+=1
print(json.dumps(summary))
`,dir,ns],{input:JSON.stringify(probes),encoding:'utf8'});
  assert.equal(proc.status,0,proc.stderr);
  report.schema=JSON.parse(proc.stdout);
  for(const name of ['pivotAreaReferenceSubtotals','pivotFieldSubtotals','pivotFieldSubtotalLineItems','host'])assert.ok(report.schema[name].valid&&report.schema[name].invalid);
});
after(()=>{if(output)writeFileSync(output,JSON.stringify(report,null,2)+'\n')});
