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
import {readFileSync,readdirSync,writeFileSync} from 'node:fs';
import {join,resolve} from 'node:path';
import {test,after} from 'node:test';
import {pathToFileURL} from 'node:url';
import {strFromU8,strToU8,unzipSync,zipSync} from 'fflate';

const runtime=resolve(process.env.MOKREW_DOCUMENT_TREE??'dist/tree','node_modules/@mokrew/growth.document.xlsx/dist/engine/xlsxRuntime');
const {createEmptyXlsxDocumentSession:blank,createXlsxDocumentSession:open}=await import(pathToFileURL(join(runtime,'session.js')));
const {validateXlsxPackageForSave}=await import(pathToFileURL(join(runtime,'spreadsheet/validation.js')));
const [fixtures=process.env.MOKREW_XLSX_FIXTURES,returns,output]=process.argv.slice(2);
const sheet='workbook:sheet:1';
const sid=sheet;
const en=(key,valueType,value)=>({key,valueType,value}), local=id=>({kind:'local',id});
const make=()=>({kind:'sheet.setRichValue',sheetId:sid,cell:'D2',richValue:{type:'Site',entries:[
  en('_DisplayString','string','North'),en('Station','richValueReference',local('location')),en('Matrix','richArrayReference',local('grid')),
  en('Spare','supportingPropertyBagReference',local('other')),en('Visible','boolean',true)],
  fallback:{type:'string',value:'North'},
  resources:{
    richValues:[{id:'location',type:'SiteInfo',entries:[en('Code','integer',101),en('Name','string','Blue river')]}],
    arrays:[{id:'row',rows:1,columns:1,values:[en('','richValueReference',local('location'))]},
      {id:'grid',rows:2,columns:2,values:[en('','richArrayReference',local('row')),en('','number',3),en('','boolean',true),en('','string','hi')]}],
    supportingPropertyBagArrays:[{id:'states',values:[en('','integer',5),en('','string','ok')]}],
    supportingPropertyBags:[{id:'other',entries:[en('Code','integer',2),en('Tags','supportingPropertyBagArrayReference',local('states'))]}],
  }}});
const report={standard:'MS-XLSX v20261118 §§2.1.10–12, 2.1.14–16',originals:[],replays:[],created:[],rejected:[]};
const sha=bytes=>createHash('sha256').update(bytes).digest('hex');
const pack=z=>Buffer.from(zipSync(z,{mtime:new Date(2026,11,16)}));
const validate=z=>validateXlsxPackageForSave(new Map(Object.entries(z)));
const catalog=s=>s.ast().metadataCatalog?.richValues;
const xmlInputs=[];
function change(z,path,before,after){
  const xml=strFromU8(z[path]);
  const next=xml.replace(before,after);
  assert.notEqual(next,xml,path+' '+before);
  z[path]=strToU8(next);
  return z;
}
const base='xl/richData/',rv=base+'rich-values.xml',structures=base+'rich-value-structures.xml',
  arr=base+'rich-value-arrays.xml',bags=base+'supporting-property-bags.xml',
  bagKeys=base+'supporting-property-bag-structures.xml',flags=base+'flags.xml',
  rels=base+'_rels/rich-values.xml.rels',types='[Content_Types].xml';
function seed(){
  const s=blank('site.xlsx');
  try{
    s.apply(make());
    const z=unzipSync(s.compile().bytes);
    z[flags]=strToU8('<rvTypesInfo xmlns="http://schemas.microsoft.com/office/spreadsheetml/2017/richdata2">'+
      '<global><keyFlags><key name="Station"><flag name="ShowInCardView" value="1"/><flag name="ShowInDotNotation" value="true"/></key></keyFlags></global>'+
      '<types><type name="Site"><keyFlags><key name="Station"><flag name="ShowInCardView" value="0"/></key></keyFlags></type></types></rvTypesInfo>');
    z[base+'_rels/rich-value-structures.xml.rels']=strToU8('<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'+
      '<Relationship Id="rFlags" Type="http://schemas.microsoft.com/office/2017/06/relationships/rdRichValueTypes" Target="flags.xml"/></Relationships>');
    return change(z,types,'</Types>','<Override PartName="/'+flags+'" ContentType="application/vnd.ms-excel.rdRichValuetypes+xml"/></Types>');
  }finally{s.close()}
}
const sample=seed();
function blocks(s){
  const metadata=s.ast().metadataCatalog;
  const index=metadata.futureMetadata.find(f=>f.name==='XLRICHVALUE')?.blocks.map(b=>b.richValueIndex);
  assert.ok(index?.length);
  for(const id of index)assert.equal(metadata.richValues.values[id].index,id);
  return index;
}
function roundTrip(s,label,original){
  const before=catalog(s);
  assert.ok(before,label);
  const result={label,values:before.values.length,structures:before.structures.length,workbookOwned:before.workbookOwned??[],
    bindings:blocks(s),parts:{},outputs:{}};
  for(const [name,path] of Object.entries(before.parts)){
    if(name!=='relations') result.parts[name]={path};
  }
  for(const mode of ['incremental','full']){
    const {bytes,report:build}=s.compile({mode});
    if(mode==='incremental')assert.deepEqual(build.unplanned,[]);
    const z=unzipSync(bytes),next=open('round.xlsx',bytes);
    try{
      assert.deepEqual(catalog(next),before,label+' '+mode);
      assert.deepEqual(blocks(next),result.bindings);
      const metadata=next.ast().metadataCatalog.partPath;
      xmlInputs.push({label,name:'rvb',mode,xml:strFromU8(z[metadata]),bindings:result.bindings,valid:true});
      result.outputs[mode]=sha(bytes);
      for(const [name,part] of Object.entries(result.parts)){
        const xml=z[part.path],hash=sha(xml);
        if(original)assert.equal(hash,sha(original[part.path]),label+' '+part.path);
        if(part.sha256)assert.equal(hash,part.sha256);
        part.sha256=hash;
        xmlInputs.push({label,name,mode,xml:strFromU8(xml),valid:true});
      }
    }finally{next.close()}
  }
  return result;
}
function touch(s){
  const sheetId=[...s.ast().worksheets.values()].find(grid=>!grid.opaqueSource).id;
  s.apply({kind:'sheet.setTypedCell',sheetId,cell:'AZ99',content:{kind:'number',value:96}});
}
test('rich values, typed arrays and supporting property bags survive both compilers and paged agent reads',()=>{
  const s=open('site.xlsx',pack(sample));
  try{
    const c=catalog(s);
    assert.deepEqual(c.values.map(v=>[v.type,v.index,v.structureIndex,v.unknownType]),[['SiteInfo',0,1,true],['Site',1,0,false]]);
    const site=c.values[1];
    assert.deepEqual(site.fallback,{type:'string',value:'North'});
    assert.deepEqual(site.entries.map(e=>e.value),['North',{kind:'richValueReference',index:0},{kind:'richArrayReference',index:1},{kind:'supportingPropertyBagReference',index:0},true]);
    assert.deepEqual(c.arrays.map(a=>[a.rows,a.columns]),[[1,1],[2,2]]);
    assert.deepEqual(c.arrays[1].values.map(v=>v.value),[{kind:'richArrayReference',index:0},3,true,'hi']);
    assert.deepEqual(c.supportingPropertyBags[0].entries.map(e=>[e.key,e.value]),[['Code',2],['Tags',{kind:'supportingPropertyBagArrayReference',index:0}]]);
    assert.deepEqual(c.supportingPropertyBagArrays[0].values.map(e=>e.value),[5,'ok']);
    const view=(scope,args={})=>s.readWorkbookView({view:'xlsx-agent-ast',selector:{scope,sheetId:sid,cell:'D2',...args}}).xlsx;
    assert.equal(view('cell').cell.richValue.displayText,'North');
    const page=view('details',{offset:1,limit:2}).richFields;
    assert.equal(page.total,5);
    assert.equal(page.nextOffset,3);
    assert.deepEqual(page.items.map(e=>e.key),['Station','Matrix']);
    assert.equal(page.items[0].visibility.showInCardView,false);
    assert.equal(page.items[0].visibility.showInDotNotation,true);
    page.items[0].value.index=321;
    assert.equal(view('details').richFields.items[1].value.index,0);
    const cmd=make();
    cmd.richValue.entries[0].value=cmd.richValue.fallback.value='West';
    s.apply(cmd);
    assert.equal(view('cell').cell.richValue.displayText,'West');
    s.undo();
    assert.deepEqual(catalog(s),c);
    s.redo();
    assert.equal(view('cell').cell.richValue.displayText,'West');
    report.created.push(roundTrip(s,'direct edit, undo, redo'));
  }finally{s.close()}
});
for(const [folder,records,count] of [[fixtures,report.originals,6],[returns,report.replays,42]]){
  if(folder)test('preserve '+count+' rich data inputs through unrelated edits and save/reopen',()=>{
    for(const file of readdirSync(folder).sort()){
      if(!/\.xls[xm]$/i.test(file))continue;
      const bytes=readFileSync(join(folder,file));
      if(bytes[0]!==80||bytes[1]!==75)continue;
      const z=unzipSync(bytes);
      if(!Object.keys(z).some(k=>k.endsWith('.rels')&&/\/rdRichValue["']/.test(strFromU8(z[k]))))continue;
      const s=open(file,bytes);
      try{
        const c=catalog(s);
        assert.ok(c,file);
        touch(s);
        assert.deepEqual(catalog(s),c,file);
        records.push({...roundTrip(s,file,z),input:sha(bytes)});
      }finally{s.close()}
    }
    assert.equal(records.length,count);
  });
}

test('optional spbArrays, one-column default, and extension ordering on every modified collection',()=>{
  const z={...sample};
  change(z,bags,/<spbArrays.*?<\/spbArrays>/,'');
  change(z,bagKeys,'t="spba"','t="i"');
  change(z,arr,' c="1"','');
  for(const [p,root] of [[rv,'rvData'],[structures,'rvStructures'],[arr,'arrayData'],[bags,'spbData'],[bagKeys,'spbStructures']])
    change(z,p,'</'+root+'>','<extLst><ext xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" uri="urn:test"><note xmlns="urn:example">keep</note></ext></extLst></'+root+'>');
  const s=open('optional.xlsx',pack(z));
  try{
    assert.equal(catalog(s).supportingPropertyBagArrays.length,0);
    assert.equal(catalog(s).arrays[0].columns,1);
    const cmd=make();
    cmd.cell='E2';
    cmd.richValue.type='Second';
    s.apply(cmd);
    assert.equal(catalog(s).supportingPropertyBagArrays.length,1);
    const compiled=unzipSync(s.compile().bytes);
    for(const part of [rv,structures,arr,bags,bagKeys])assert.match(strFromU8(compiled[part]),/>keep<\/note>/);
    report.created.push(roundTrip(s,'optional container and extensions'));
  }finally{s.close()}
});
test('ST_Xstring escapes apply once to keys and values, not to the plain string fallback',()=>{
  const s=blank('escapes.xlsx'),cmd=make(),r=cmd.richValue;
  const text='_x0041_\u0003中文';
  r.entries[0].value=text;
  r.entries[4].key=text;
  r.fallback.value='_x0041_';
  r.resources.arrays[1].values[3].value=text;
  r.resources.supportingPropertyBags[0].entries[0].key=text;
  r.resources.supportingPropertyBagArrays[0].values[1].value=text;
  try{
    s.apply(cmd);
    const c=catalog(s);
    assert.equal(c.values[1].displayText,text);
    assert.equal(c.values[1].entries[4].key,text);
    assert.equal(c.values[1].fallback.value,'_x0041_');
    assert.equal(c.arrays[1].values[3].value,text);
    assert.equal(c.supportingPropertyBags[0].entries[0].key,text);
    assert.equal(c.supportingPropertyBagArrays[0].values[1].value,text);
    const z=unzipSync(s.compile().bytes);
    for(const part of [rv,structures,arr,bags,bagKeys])assert.match(strFromU8(z[part]),/_x005F_x0041__x0003_中文/);
    report.created.push(roundTrip(s,'ST_Xstring'));
  }finally{s.close()}
});
test('out-of-domain rich commands cannot create a partial catalog',()=>{
  for(const mutate of [
    r=>r.entries[1].valueType='constructor',
    r=>r.fallback.type='integer',
    r=>r.resources.arrays[0].values[0].valueType='supportingPropertyBagReference',
    r=>r.resources.supportingPropertyBagArrays[0].values[1].valueType='supportingPropertyBagArrayReference',
    r=>r.resources.supportingPropertyBags[0].entries[0].valueType='error',
  ]){
    const s=blank('bad-command.xlsx'),cmd=make();
    try{
      mutate(cmd.richValue);
      assert.throws(()=>s.apply(cmd));
      assert.equal(catalog(s),undefined);
    }finally{s.close()}
  }
});
test('empty supporting bag arrays are rejected at command time and do not create metadata',()=>{
  const s=blank('empty.xlsx'),cmd=make();
  try{
    cmd.richValue.resources.supportingPropertyBagArrays[0].values=[];
    assert.throws(()=>s.apply(cmd),/must not be empty/);
    assert.equal(catalog(s),undefined);
  }finally{s.close()}
});
const metadata='xl/metadata/rich-values.xml';
const bad=[
  [metadata,' i="1"/>',' i="99"/>',/rich value .*out of range/],
  [metadata,' i="1"/>','/>',/binding index is required/],
  [metadata,'3e2802c4','3e2802c3',/one rich value binding/],
  [metadata,'xlrd:rvb ','xlrd:other ',/one rich value binding/],
  [metadata,' i="1"/>',' i="1"><xlrd:v/></xlrd:rvb>',/rich value binding/],
  [rv,' s="1"',' s="9"',/structure/,true],
  [rv,'<fb t="s">North</fb><v>North</v>','<v>North</v><fb t="s">North</fb>',/out-of-order/,false],
  [rv,'<fb t="s">','<fb t="i">',/fallback type/,false],
  [rv,'<v>North</v><v>0</v>','<v>North</v><v>1</v>',/must precede/,true],
  [rv,'<v>101</v>','<v>1.2</v>',/integer/,true],
  [rv,'<v>Blue river</v>','',/value count/,true],
  [rv,'<v>1</v></rv>','<v>yes</v></rv>',/boolean/,true],
  [rv,'<v>1</v><v>0</v>','<v>1</v><v>7</v>',/bag reference/,true],
  [structures,'n="Station"','n="Matrix"',/duplicated/,true],
  [structures,'t="r"','t="constructor"',/type is invalid/,false],
  [structures,'<k n="Station" t="r"/>','<k t="r"/>',/name is required/,false],
  [structures,'n="_DisplayString" t="s"','n="_DisplayString" t="b"',/boolean|must be a string/,true],
  [arr,'r="1"','r="1048577"',/out of range/,true],
  [arr,'c="1"','c="16385"',/out of range/,true],
  [arr,'c="2"','c="3"',/does not match/,true],
  [arr,'t="a">0','t="a">1',/must precede/,true],
  [arr,'t="r">0','t="r">1',/must precede/,true],
  [arr,'t="r">0','t="r">9',/out of range/,true],
  [arr,'t="r"','t="spb"',/type is invalid/,false],
  [bags,'<spb s="0">','<spb s="5">',/structure/,true],
  [bags,'<v>0</v>','<v>1</v>',/array reference/,true],
  [bags,'<v>0</v>','',/count/,true],
  [bags,'<v t="i">5</v>','<v t="spb">2</v>',/out of range/,true],
  [bags,'<v t="s">ok</v>','<v t="spba">0</v>',/type is invalid/,false],
  [bags,/<a count="2">.*?<\/a>/,'<a count="0"/>',/must not be empty/,false],
  [bags,/(<spbArrays.*?<\/spbArrays>)(<spbData.*?<\/spbData>)/,'$2$1',/out-of-order/,false],
  [bagKeys,'n="Tags"','n="Code"',/duplicated/,true],
  [bagKeys,'t="spba"','t="spb"',/must precede/,true],
  [bagKeys,'t="spba"','t="__proto__"',/type is invalid/,false],
  [flags,'</types>','<type name="Site"/></types>',/duplicated/,true],
  [flags,'name="ShowInDotNotation"','name="ShowInCardView"',/duplicated/,true],
  [flags,'name="ShowInDotNotation"','name="Other"',/flag is invalid/,true],
  [flags,'value="true"','value="yes"',/boolean/,false],
  [flags,/(<global>.*?<\/global>)(<types>.*?<\/types>)/,'$2$1',/out-of-order/,false],
  [rels,'/rdRichValueStructure"','/other"',/structure relationship/],
  [rels,'/rdArray"','/other"',/rich array reference/],
  [base+'_rels/supporting-property-bags.xml.rels','/rdSupportingPropertyBagStructure"','/other"',/relationship is missing/],
  [rels,' Target="rich-value-arrays.xml"',' Target="rich-value-arrays.xml" TargetMode="External"',/internal/],
  [types,'rdArray+xml','wrong+xml',/content type/],
  ['xl/_rels/workbook.xml.rels','</Relationships>','<Relationship Id="rBad" Type="http://schemas.microsoft.com/office/2017/06/relationships/rdArray" Target="richData/rich-value-arrays.xml"/></Relationships>',/invalid owner/],
];
for(const [path,attr] of [[rv,' count="2"'],[structures,' count="2"'],[arr,' count="2"'],[bags,'<spbArrays count="1"'],[bags,'<spbData count="1"'],[bagKeys,' count="1"']]){
  bad.push([path,attr,attr.split(' count=')[0],/count is required/,false]);
  bad.push([path,attr,attr.replace(/[12]/,'8'),/does not match/,true]);
}
for(const [path,match,replace,pattern,valid] of bad){
  const name=path+' '+match+' → '+replace;
  test('reject '+name,()=>{
    const z=change({...sample},path,match,replace);
    assert.throws(()=>validate(z),err=>{
      assert.match(err.message,pattern);
      report.rejected.push({case:name,reason:err.message});
      return true;
    });
    if(valid!==undefined)xmlInputs.push({label:name,xml:strFromU8(z[path]),valid,mutation:true});
  });
}

const corpus=process.env.MOKREW_XLSX_SCHEMA_ROOT;
if(corpus)test('independent MS-XLSX §§5.20–21 validation distinguishes XML constraints from semantic checks',()=>{
  const code=String.raw`
from pathlib import Path
from lxml import etree as et
import sys,json,re,hashlib
base=Path(sys.argv[1])
raw=(base/'ms-xlsx.txt').read_bytes()
assert b'[MS-XLSX] - v20261118' in raw
ms=re.sub(r'\f\d+ / 437\s+\[MS-XLSX\] - v20261118\s+Excel .*?Release: November 18, 2026\s+', '', raw.decode('utf-8'),flags=re.S)
ns='http://www.w3.org/2001/XMLSchema'
x='http://schemas.openxmlformats.org/spreadsheetml/2006/main'
legacy=et.Element('{'+ns+'}schema',nsmap={'xsd':ns,None:x},targetNamespace=x,elementFormDefault='qualified')
for file,names in [('sml.xsd',['CT_Extension','CT_ExtensionList','EG_ExtensionList']),('shared-commonSimpleTypes.xsd',['ST_Xstring'])]:
 for el in et.parse(str(base/'schema4'/file)).getroot():
  if el.get('name') in names:legacy.append(el)
class Resolver(et.Resolver):
 def resolve(self,url,public,ctx):
  if url!='urn:sml':raise ValueError(url)
  return self.resolve_string(et.tostring(legacy),ctx)
parser=et.XMLParser(resolve_entities=False,no_network=True)
parser.resolvers.add(Resolver())
schemas={}
summary={'sourceSha256':hashlib.sha256(raw).hexdigest(),'schemas':{},'direct':0,'mcIgnorable':0,'semanticOnly':0,'schemaRejected':0}
for suffix in ('richdata','richdata2'):
 uri='http://schemas.microsoft.com/office/spreadsheetml/2017/'+suffix
 section=re.search(r'<xsd:schema\b[^>]*targetNamespace="'+re.escape(uri)+r'"[^>]*>.*?</xsd:schema>',ms,re.S).group()
 body=section[section.index('<xsd:element name="rvData"'):] if suffix=='richdata' else (
   section[section.index('<xsd:element name="supportingPropertyBags"'):section.index('<xsd:element name="richStyleSheet"')]+
   section[section.index('<xsd:element name="rvTypesInfo"'):])
 xml=section[:section.index('>')+1]+'<xsd:import namespace="'+x+'" schemaLocation="urn:sml"/>'+body
 schemas[uri]=et.XMLSchema(et.fromstring(xml.encode(),parser))
 summary['schemas'][uri]=hashlib.sha256(xml.encode()+et.tostring(legacy)).hexdigest()
summary['rvb']=0
for part in json.load(sys.stdin):
 root=et.fromstring(part['xml'].encode(),parser)
 if part.get('bindings'):
  r='http://schemas.microsoft.com/office/spreadsheetml/2017/richdata'
  tags={'s':et.QName(root).namespace,'r':r}
  bindings=root.xpath('s:futureMetadata[@name="XLRICHVALUE"]/s:bk/s:extLst/s:ext/r:rvb',namespaces=tags)
  assert [int(element.get('i')) for element in bindings]==part['bindings']
  for element in bindings:
   schemas[r].assertValid(element)
   summary['rvb']+=1
  continue
 schema=schemas[et.QName(root).namespace]
 ok=schema.validate(root)
 category='direct'
 mc='{http://schemas.openxmlformats.org/markup-compatibility/2006}Ignorable'
 if not ok and root.get(mc)=='x' and root.nsmap.get('x')==x:
  del root.attrib[mc]
  category='mcIgnorable'
  ok=schema.validate(root)
 assert ok==part['valid'],(part['label'],part.get('name'),str(schema.error_log))
 if part.get('mutation'): category='semanticOnly' if ok else 'schemaRejected'
 summary[category]+=1
print(json.dumps(summary))
`;
  const proc=spawnSync(process.env.MOKREW_XMLSCHEMA_PYTHON??'python3',['-c',code,corpus],
    {input:JSON.stringify(xmlInputs),encoding:'utf8',maxBuffer:8*1024*1024});
  assert.equal(proc.status,0,proc.stderr);
  report.schema=JSON.parse(proc.stdout);
  assert.ok(report.schema.direct>0&&report.schema.schemaRejected>0&&report.schema.semanticOnly>0);
});
after(()=>{
  if(output)writeFileSync(output,JSON.stringify(report,null,2)+'\n');
});
