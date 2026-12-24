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
// MS-XLSX §§2.1.13, 2.3.6.3–4, 2.6.167–173. The native sample supplies
// the real metadata bindings. No fixture on disk is rewritten.
import assert from 'node:assert/strict';
import { test, after } from 'node:test';
import { spawnSync } from 'node:child_process';
import { createHash } from 'node:crypto';
import { readFileSync, readdirSync, writeFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { unzipSync, zipSync, strFromU8 as text, strToU8 as bytes } from 'fflate';

const runFiles=xlsxSchemaCheck('rich-styles');
const {validateXlsxPackageForSave:validate}=await xlsxPart('spreadsheet/validation.js');
const fx=runFiles.fixtures;
const root=runFiles.schema;
const hash=value=>createHash('sha256').update(value).digest('hex');
const mapping=parts=>new Map(Object.entries(parts));
const ns='http://schemas.microsoft.com/office/spreadsheetml/2017/richdata2';
const x='http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const role='http://schemas.microsoft.com/office/2017/06/relationships/';
const mime='application/vnd.ms-excel.richStyles+xml';
const content='[Content_Types].xml', styles='xl/styles.xml', sheet='xl/worksheets/sheet1.xml';
const value='xl/richData/rdrichvalue.xml', structure='xl/richData/rdrichvaluestructure.xml';
const dataRels='xl/richData/_rels/rdrichvalue.xml.rels';
const bags='extras/bags.xml', keys='extras/keys.xml', bagRels='extras/_rels/bags.xml.rels', paint='extras/field-styles.xml';
const file='xlsx-26-metadata-merge-and-split.xlsx';
const raw=readFileSync(resolve(fx,file)), original=unzipSync(raw);
const record={basis:{file,sha256:hash(raw)},modes:[],rejected:[]};

function change(parts,path,from,to) {
  const xml=text(parts[path]), changed=xml.replace(from,to);
  assert.notEqual(changed,xml,path+' '+from);
  return {...parts,[path]:bytes(changed)};
}
const bagLink='<Relationship Id="bag" Type="'+role+'rdSupportingPropertyBag" Target="../../extras/bags.xml"/>';
const styleLink='<Relationship Id="paint" Type="'+role+'richStyles" Target="field-styles.xml"/>';
const formats='<x:dxfs count="1"><x:dxf><x:font><x:b/></x:font><x:numFmt numFmtId="2" formatCode="0.00"/></x:dxf></x:dxfs>';
function sample() {
  let parts=change(original,content,'</Types>',[
    [bags,'rdSupportingPropertyBag'], [keys,'rdSupportingPropertyBagStructure'], [paint,'richStyles'],
  ].map(([path,type])=>'<Override PartName="/'+path+'" ContentType="application/vnd.ms-excel.'+type+'+xml"/>').join('')+'</Types>');
  parts=change(parts,dataRels,'</Relationships>',bagLink+'</Relationships>');
  parts=change(parts,structure,'<xlrd:k n="Supporting inspection" t="r" />',
    '$&<xlrd:k n="_Format" t="spb"/>');
  parts=change(parts,value,/<xlrd:rv s="1">.*?<\/xlrd:rv>/gu,row=>
    row.replace('</xlrd:rv>','<xlrd:v>'+(row.includes('ANCH-025')?0:1)+'</xlrd:v></xlrd:rv>'));
  parts=change(parts,sheet,'r="B5" s="8" t="e" cm="2" vm="1"><v>#VALUE!</v>',
    'r="B5" s="14" t="n" cm="2" vm="1"><v>0.125</v>');
  parts=change(parts,styles,'formatCode="0"','formatCode="0.0000"');
  parts=change(parts,styles,'</x:styleSheet>',formats+'</x:styleSheet>');
  parts[bagRels]=bytes('<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'+
    '<Relationship Id="keys" Type="'+role+'rdSupportingPropertyBagStructure" Target="keys.xml"/>'+styleLink+'</Relationships>');
  parts[keys]=bytes('<spbStructures xmlns="'+ns+'" count="1"><s><k n="Berth code" t="i"/><k n="_Self" t="i"/>'+
    '<k n="Supporting inspection" t="i"/></s></spbStructures>');
  parts[bags]=bytes('<supportingPropertyBags xmlns="'+ns+'"><spbData count="2">'+
    '<spb s="0"><v>1</v><v>0</v><v>2</v></spb><spb s="0"><v>0</v><v>1</v><v>2</v></spb></spbData></supportingPropertyBags>');
  parts[paint]=bytes('<richStyleSheet xmlns="'+ns+'" xmlns:x="'+x+'">'+
    '<dxfs count="2"><x:dxf><x:numFmt numFmtId="10" formatCode="0.00%"/></x:dxf><x:dxf/></dxfs>'+
    '<richProperties><rPr n="IsTitleFlag" t="b"/><rPr n="Scale" t="n"/><rPr n="Order" t="i"/><rPr n="Note_x0020_key" t="s"/></richProperties>'+
    '<richStyles><rSty dxfid="0"><rpv i="2">-2</rpv><rpv i="1">1.5E1</rpv></rSty>'+
    '<rSty><rpv i="0">true</rpv><rpv i="3"> A &amp; B _x0041_ </rpv></rSty><rSty/></richStyles>'+
    '<extLst><x:ext uri="urn:custom"><z:mark xmlns:z="urn:future">preserve</z:mark></x:ext></extLst></richStyleSheet>');
  return parts;
}
const source=sample();
const read=(s,scope,cell,page={})=>s.readWorkbookView({view:'xlsx-agent-ast',selector:{
  scope,sheetId:s.ast().workbook.sheets[0].id,cell,...page,
}}).xlsx;
const catalog=s=>s.ast().metadataCatalog.richValues.richStyles;

test('S-M13 inventories the unchanged fixtures before constructing the format-specific variant',()=>{
  const inventory={packages:0,nonZip:0,richData:[],richStyles:[]};
  for (const name of readdirSync(fx).sort()) {
    if (!/\.xls[xm]$/iu.test(name)) continue;
    const fileBytes=readFileSync(resolve(fx,name));
    if (fileBytes[0]!==80 || fileBytes[1]!==75) {inventory.nonZip++;continue;}
    inventory.packages++;
    const rels=unzipSync(fileBytes,{filter:f=>f.name.endsWith('.rels')});
    const urls=Object.values(rels).map(r=>text(r));
    if (urls.some(xml=>xml.includes(role+'rdRichValue"') || xml.includes(role+"rdRichValue'"))) inventory.richData.push(name);
    if (urls.some(xml=>xml.includes(role+'richStyles'))) {
      const book=open(name,fileBytes);
      try {
        assert.ok(catalog(book));
        inventory.richStyles.push({name,part:catalog(book).partPath,sha256:hash(fileBytes)});
      } finally {book.close();}
    }
  }
  assert.ok(inventory.richData.includes(file));
  record.inventory=inventory;
});
const entry=(key,valueType,value)=>({key,valueType,value});
const existing=index=>({kind:'existing',index});
const richEdit=(sheetId,index)=>({kind:'sheet.setRichValue',sheetId,cell:'Z2',richValue:{
  type:'HarborMetrics',fallback:{type:'number',value:20},entries:[
    entry('Berth code','string','OR-2'),entry('Supporting inspection','number',22),
    entry('_Format','supportingPropertyBagReference',existing(index)),
  ]}});

function check(s,edited=false) {
  const m=catalog(s);
  assert.equal(m.partPath,paint); assert.equal(m.ownerPart,bags); assert.equal(m.relationshipId,'paint');
  assert.equal(s.ast().metadataCatalog.richValues.parts.richStyles,paint);
  assert.equal(m.stylesPart,styles); assert.equal(m.differentialFormats.length,2);
  assert.equal(m.differentialFormats[0].numberFormat.code,'0.00%');
  assert.equal(m.styles.length,3);
  assert.deepEqual(m.properties.map(field=>field.name),['IsTitleFlag','Scale','Order','Note key']);
  const d=read(s,'details','B5'), c=read(s,'cell','B5').cell;
  assert.equal(d.richStyles.partPath,paint);
  assert.deepEqual(d.richStyles.items.map(item=>[item.key,item.styleIndex]),[
    ['Berth code',1],['_Self',0],['Supporting inspection',2],
  ]);
  assert.equal(d.richStyles.bagIndex,0);
  assert.equal(d.richStyles.total,3);
  const [berth,self,other]=d.richStyles.items;
  assert.equal(self.dxfId,0);
  assert.equal(self.differentialFormat.font.bold,true);
  assert.equal(self.differentialFormat.numberFormat.code,'0.00');
  assert.deepEqual(self.properties.map(p=>[p.name,p.raw,p.value]),[['Order','-2',-2],['Scale','1.5E1',15]]);
  assert.deepEqual(berth.properties.map(p=>p.value),[true,' A & B _x0041_ ']);
  assert.equal(berth.dxfId,undefined); assert.deepEqual(other.properties,[]);
  const page=read(s,'details','B5',{offset:1,limit:1}).richStyles;
  assert.deepEqual(page.items,[self]); assert.equal(page.nextOffset,2);
  assert.equal(c.value,0.125);
  assert.deepEqual(c.richValue.fallback,{type:'string',value:'Anchor clearance fallback'});
  assert.equal(c.formattedValue,edited?'12.500%':'0.1250');
  assert.equal(d.numberFormat,edited?'0.000%':'0.0000');
  assert.deepEqual(read(s,'details','B9').richStyles.items.map(item=>item.styleIndex),[0,1,2]);
  assert.equal(read(s,'details','C6').richStyles,undefined);
  assert.equal(read(s,'cell','C6').cell.richValue.type,'HarborComponent');
  return {numberFormat:d.numberFormat,formattedValue:c.formattedValue,fallback:c.richValue.fallback,richStyles:d.richStyles};
}
test('S-M13 follows actual relationship targets and keeps the ordinary cell format on recompile',()=>{
  validate(mapping(original));
  assert.equal(catalog(open(file,raw)),undefined);
  validate(mapping(source));
  const s=open(file,zipSync(source));
  record.original=check(s);
  const sheetId=s.ast().workbook.sheets[0].id;
  s.apply({kind:'sheet.setRangeStyle',sheetId,range:'B5',style:{numberFormat:'0.000%'}});
  s.apply({kind:'sheet.setTypedCell',sheetId,cell:'Z99',content:{kind:'number',value:46317}});
  check(s,true);
  for (const mode of ['incremental','full']) {
    const out=s.compile({mode}).bytes,p=unzipSync(out);
    validate(mapping(p));
    const saved=open(file,out);
    assert.equal(read(saved,'cell','Z99').cell.value,46317);
    assert.deepEqual(catalog(saved),catalog(s));
    const {formattedValue,numberFormat}=check(saved,true);
    const hashes={};
    for (const path of [paint,bags,bagRels,keys,value,structure]) {
      assert.equal(hash(p[path]),hash(source[path]),path);
      hashes[path]=hash(p[path]);
    }
    record.modes.push({mode,formattedValue,numberFormat,hashes});
  }
});
test('S-M13 rejects a failed binding atomically and creates, retargets and clears a reference',()=>{
  const s=open(file,zipSync(source)),sheetId=s.ast().workbook.sheets[0].id;
  const broken=richEdit(sheetId,0);
  broken.richValue.entries[0].key='unrelated';
  assert.throws(()=>s.apply(broken),/unknown _Format key Berth code/u);
  assert.equal(read(s,'cell','Z2').cell.richValue,undefined);
  check(s);
  record.rebinding=[];
  for (const index of [1,0,null]) {
    s.apply(index===null?{kind:'sheet.setRichValue',sheetId,cell:'Z2',richValue:null}:richEdit(sheetId,index));
    for (const mode of ['incremental','full']) {
      const out=s.compile({mode}).bytes,p=unzipSync(out);
      validate(mapping(p)); assert.equal(hash(p[paint]),hash(source[paint]));
      const saved=open(file,out);
      for (const book of [s,saved]) {
        check(book);
        const d=read(book,'details','Z2'), c=read(book,'cell','Z2').cell;
        if (index===null) {
          assert.equal(d.richStyles,undefined); assert.equal(c.richValue,undefined);
        } else {
          assert.equal(d.richStyles.bagIndex,index);
          assert.deepEqual(d.richStyles.items.map(item=>item.styleIndex),index?[0,1,2]:[1,0,2]);
          assert.deepEqual(c.richValue.fallback,{type:'number',value:20});
        }
      }
      record.rebinding.push({mode,bag:index});
    }
  }
});
test('S-M13 allows a property-only format with no workbook DXF or richStyleSheet.dxfs',()=>{
  let p=change(source,styles,formats,'');
  p=change(p,paint,/<dxfs.*?<\/dxfs>/u,'');
  p=change(p,paint,' dxfid="0"','');
  validate(mapping(p)); const s=open(file,zipSync(p));
  const d=read(s,'details','B5');
  assert.equal(d.richStyles.items[1].properties[1].value,15);
  assert.equal(d.richStyles.items[1].dxfId,undefined);
  assert.equal(d.numberFormat,'0.0000');
});

const schemaCases=[{label:'complete',xml:text(source[paint]),valid:true}];
test('S-M13 rejects bad owners, indices, names, XML forms and lexical values',()=>{
  const reject=(p,label,pattern,xsd)=>{
    assert.throws(()=>validate(mapping(p)),err=>{
      assert.match(err.message,pattern,label+': '+err.message);
      record.rejected.push({label,reason:err.message});
      return true;
    },label);
    if (xsd!==undefined) schemaCases.push({label,xml:text(p[paint]),valid:xsd});
  };
  const alter=(label,path,from,to,pattern,xsd)=>reject(change(source,path,from,to),label,pattern,xsd);
  const link=/rich style relationship/u;
  alter('wrong content type',content,mime,'application/xml',link);
  alter('wrong source role',bagRels,role+'richStyles"','urn:fake/richStyles"',link);
  alter('external target',bagRels,'Target="field-styles.xml"','TargetMode="External" Target="https://example.invalid/paint"',link);
  alter('two relationships',bagRels,styleLink,styleLink+styleLink.replace('"paint"','"paint2"'),link);
  alter('missing relationship',bagRels,styleLink,'',link);
  alter('missing bag structure',bagRels,/(<Relationship Id="keys".*?\/>)/u,'',/supporting property bag structure/u);
  alter('wrong owner',dataRels,'</Relationships>',styleLink.replace('field-styles.xml','../../extras/field-styles.xml')+'</Relationships>',/invalid owner/u);
  reject({...original,[paint]:source[paint],[content]:bytes(text(original[content]).replace('</Types>',
    '<Override PartName="/'+paint+'" ContentType="'+mime+'"/></Types>'))},'orphan part',/unbound rich data part/u);
  alter('_Format must point to a bag',structure,'n="_Format" t="spb"','n="_Format" t="i"',/_Format must refer/u);
  alter('unknown rich value key',keys,'Berth code','Anchor',/unknown _Format key/u);
  alter('string style index',keys,'n="Berth code" t="i"','n="Berth code" t="s"',/index out of range for _Format/u);
  alter('negative style index',bags,'<v>1</v>','<v>-1</v>',/index out of range for _Format/u);
  alter('past last style',bags,'<v>2</v>','<v>3</v>',/index out of range for _Format/u);
  alter('wrong root namespace',paint,ns,'urn:fake',/rich style root/u,false);
  alter('property follows styles',paint,/(<richProperties>.+?<\/richProperties>)(<richStyles>.+?<\/richStyles>)/u,'$2$1',/misplaced/u,false);
  alter('duplicate list',paint,'</richStyles>','</richStyles><richStyles><rSty/></richStyles>',/misplaced/u,false);
  alter('empty list',paint,/<richStyles>.*?<\/richStyles>/u,'<richStyles/>',/expected rSty/u,false);
  alter('missing property name',paint,'n="IsTitleFlag" ','',/invalid property definition/u,false);
  alter('bad property type',paint,'t="b"','t="d"',/invalid property definition/u,false);
  alter('missing property index',paint,' i="0"','',/invalid unsigned/u,false);
  alter('unsigned overflow',paint,' i="0"',' i="4294967296"',/invalid unsigned/u,false);
  alter('bad style index',paint,'dxfid="0"','dxfid="-1"',/invalid unsigned/u,false);
  alter('incorrectly cased dxfId',paint,'dxfid="0"','dxfId="0"',/invalid attribute/u,false);
  alter('mixed content',paint,'<rSty/>','<rSty>text</rSty>',/unexpected text/u,false);
  alter('empty extension',paint,/<z:mark.*?<\/z:mark>/u,'',/invalid extension payload/u,false);
  alter('index only present in local DXFs',paint,'dxfid="0"','dxfid="1"',/dxfid out of range/u,true);
  alter('missing ordinary DXFs',styles,formats,'',/dxfid out of range/u);
  alter('local DXF count',paint,'dxfs count="2"','dxfs count="3"',/count mismatch/u,true);
  alter('local DXF wrong namespace',paint,'<x:dxf/>','<dxf/>',/expected dxf/u,false);
  alter('property index out of range',paint,' i="2"',' i="4"',/property index out of range/u,true);
  alter('Boolean',paint,'>true<','>yes<',/invalid b value/u,true);
  alter('integer',paint,'>-2<','>2.1<',/invalid i value/u,true);
  alter('real',paint,'>1.5E1<','>NaN<',/invalid n value/u,true);
});

test('MS-XLSX §5.20 richStyleSheet fragment and Transitional SpreadsheetML types', {skip:!root},()=>{
  const py=String.raw`
import hashlib,json,re,sys
from pathlib import Path
from lxml import etree as ET
root=Path(sys.argv[1])
parser=ET.XMLParser(no_network=True,resolve_entities=False)
src=(root/'ms-xlsx.txt').read_text(encoding='utf-8')
assert '[MS-XLSX] - v20261118' in src
ns='http://schemas.microsoft.com/office/spreadsheetml/2017/richdata2'
x='http://schemas.openxmlformats.org/spreadsheetml/2006/main'
shared='http://schemas.openxmlformats.org/officeDocument/2006/sharedTypes'
sml=root/'schema4/sml.xsd'
start=src.index('<xsd:element name="richStyleSheet"',src.index('5.20 '+ns+' Schema'))
excerpt=src[start:src.index('<xsd:element name="rvTypesInfo"',start)]
excerpt=re.sub(r'\f\d+ / 437\s+\[MS-XLSX\] - v20261118\s+Excel .*?Release: November 18, 2026\s+','',excerpt,flags=re.S)
# MS names ST_Xstring through its flattened xlbasictypes. The ISO distribution
# exposes this same simple type in the shared namespace.
body=excerpt.replace('x:ST_Xstring','s:ST_Xstring')
header=('<xsd:schema xmlns:xsd="http://www.w3.org/2001/XMLSchema" targetNamespace="'+ns+'" '
  'elementFormDefault="qualified" xmlns:x="'+x+'" xmlns:s="'+shared+'" xmlns="'+ns+'">'+
  '<xsd:import namespace="'+x+'" schemaLocation="'+sml.as_uri()+'"/>'+
  '<xsd:import namespace="'+shared+'" schemaLocation="'+(sml.parent/'shared-commonSimpleTypes.xsd').as_uri()+'"/>')
schema=ET.XMLSchema(ET.fromstring((header+body+'</xsd:schema>').encode(),parser))
cases=json.load(sys.stdin)
for c in cases:
    ok=schema.validate(ET.fromstring(c['xml'].encode(),parser))
    if ok!=c['valid']: raise RuntimeError((c['label'],str(schema.error_log.last_error)))
print(json.dumps({'source':'MS-XLSX v20261118 §5.20','sourceSHA256':hashlib.sha256((root/'ms-xlsx.txt').read_bytes()).hexdigest(),'fragmentSHA256':hashlib.sha256(excerpt.encode()).hexdigest(),
  'smlSHA256':hashlib.sha256(sml.read_bytes()).hexdigest(),
  'cases':[{k:v for k,v in c.items() if k!='xml'} for c in cases]},ensure_ascii=False))
`;
  const result=spawnSync(process.env.MOKREW_XMLSCHEMA_PYTHON??'python3',['-c',py,root],
    {input:JSON.stringify(schemaCases),encoding:'utf8'});
  assert.equal(result.status,0,result.stderr);
  record.schema=JSON.parse(result.stdout);
});
after(()=>{
  const output=runFiles.reportFile;
  if (output && record.original && record.schema && record.modes.length===2 && record.rebinding?.length===6)
    writeFileSync(output,JSON.stringify(record,null,2)+'\n');
});
