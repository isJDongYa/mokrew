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
import {test,after} from 'node:test';
import {spawnSync} from 'node:child_process';
import {join} from 'node:path';
import {readFileSync,writeFileSync,mkdtempSync,rmSync} from 'node:fs';
import {tmpdir} from 'node:os';
import {createHash} from 'node:crypto';
import {strFromU8 as text,strToU8 as xml,unzipSync,zipSync} from 'fflate';

import { createXlsxDocumentSession as open, createEmptyXlsxDocumentSession as blank, xlsxPart, xlsxSchemaCheck, xlsxReference, xlsxFixtureBaseline } from '../xlsx-session.mjs';

const {validateXlsxPackageForSave:validate}=await xlsxPart('spreadsheet/validation.js');
const {resolveXlsxDifferentialFormat}=await xlsxPart('spreadsheet/styles.js');
const {fixtures:home, schema:schemas, reportFile}=xlsxSchemaCheck('feature-property-bags');
const external=xlsxReference('checkboxes','controls.xlsx');
const results={sources:[],positive:[],negative:[]},schemaInput=[];
after(()=>{writeFileSync(reportFile,JSON.stringify(results,null,2)+'\n')});
const inventory=String.raw`
from pathlib import Path
from xml.etree import ElementTree as et
import sys,json,zipfile
home=Path(sys.argv[1])
paths=[home/f for f in json.load(sys.stdin)] + [Path(sys.argv[2])]
manifest=[]
for path in paths:
 if not zipfile.is_zipfile(path):continue
 with zipfile.ZipFile(path) as z:
  links=et.fromstring(z.read('xl/_rels/workbook.xml.rels')) if 'xl/_rels/workbook.xml.rels' in z.namelist() else []
  matches=[r for r in links if r.get('Type')=='http://schemas.microsoft.com/office/2022/11/relationships/FeaturePropertyBag']
  if not matches:continue
  assert len(matches)==1
  ss=et.fromstring(z.read('xl/styles.xml'))
  formats=[i for i,xf in enumerate(ss.find('{*}cellXfs')) if xf.find('.//{*}xfComplement') is not None]
  cells=[]
  for f in z.namelist():
   if not f.startswith('xl/worksheets/sheet') or not f.endswith('.xml'):continue
   worksheet=et.fromstring(z.read(f))
   for c in worksheet.iterfind('.//{*}c'):
    style=int(c.get('s','0'))
    if style not in formats:continue
    assert c.get('t')=='b'
    cells.append([f,c.get('r'),style,c.findtext('{*}v') in ('true','1')])
  manifest.append({'file':path.name,'link':matches[0].get('Id'),'formats':formats,'cells':cells})
print(json.dumps(manifest))
`;
const python=process.env.MOKREW_XMLSCHEMA_PYTHON??'python3';
const input=spawnSync(python,['-c',inventory,home,external],{
  input:JSON.stringify([...xlsxFixtureBaseline(home)].filter(f=>f.endsWith('.xlsx')).sort()),encoding:'utf8'
});
assert.equal(input.status,0,input.stderr);
const files=JSON.parse(input.stdout);
assert.equal(files.length,14);
const part='xl/featurePropertyBag/featurePropertyBag.xml',style='xl/styles.xml',book='xl/_rels/workbook.xml.rels';
const ns='http://schemas.microsoft.com/office/spreadsheetml/2022/featurepropertybag';
const role='http://schemas.microsoft.com/office/2022/11/relationships/FeaturePropertyBag';
const mime='application/vnd.ms-excel.featurepropertybag+xml';
const xfUri='{C7286773-470A-42A8-94C5-96B5CB345126}',dxfUri='{0417FA29-78FA-4A13-93AC-8FF0FAFDF519}';
const seed=readFileSync(join(home,'xlsx-107-native-form-controls.xlsx'));
const hash=data=>createHash('sha256').update(data).digest('hex');
const signature=(pkg,path)=>hash(path===style?text(pkg[style]).replace('encoding="utf-8"','encoding="UTF-8"').replaceAll(' />','/>'):pkg[path]);
const read=(doc,selector)=>doc.readWorkbookView({view:'xlsx-agent-ast',selector}).xlsx;
const records=doc=>read(doc,{scope:'extensions',limit:100}).items.filter(i=>i.kind==='featurePropertyBag');
const formats=doc=>read(doc,{scope:'extensions',limit:100}).items.filter(i=>i.kind==='cellControlFormat');
const cell=(doc,sheetId,cell)=>read(doc,{scope:'cell',sheetId,cell}).cell;
const control=(sheetId,cell,checked)=>({kind:'sheet.setCellCheckbox',sheetId,cell,checked});
const owner=(doc,partPath)=>doc.ast().workbook.sheets.find(s=>s.partPath===partPath).id;
const start=(t,pkg)=>{
  const doc=open('Bags.xlsx',zipSync(pkg),{preview:false});
  t.after(()=>doc.close());return doc;
};
function change(pkg,path,from,to){
  const before=text(pkg[path]),after=before.replace(from,to);
  assert.notEqual(before,after,path+' '+from);pkg[path]=xml(after);
  return pkg;
}
function round(doc,check,guard=[]){
  check(doc);
  for(const mode of ['incremental','full']){
    const compiled=doc.compile({mode});
    const pkg=unzipSync(compiled.bytes);
    for(const [path,digest]of guard)assert.equal(signature(pkg,path),digest,path+' '+mode);
    validate(new Map(Object.entries(pkg)));
    const body=Object.keys(pkg).find(key=>key.startsWith('xl/featurePropertyBag/')&&key.endsWith('.xml'));
    assert.ok(body);
    schemaInput.push([mode+' '+body,text(pkg[body]),true],[mode+' '+style,text(pkg[style]),'style']);
    const again=open('Bags.xlsx',compiled.bytes,{preview:false});
    try{check(again)}finally{again.close()}
  }
}

for(const [index,sample]of files.entries())test('S-M22 '+sample.file,t=>{
  const raw=readFileSync(index<13?join(home,sample.file):external),pkg=unzipSync(raw);
  const doc=open(sample.file,raw,{preview:false});t.after(()=>doc.close());
  const [first,ref,,initial]=sample.cells[0];
  const verify=(target,edited)=>{
    const bags=records(target);
    assert.deepEqual(bags.map(row=>row.type),['Checkbox','XFControls','XFComplement','XFComplements']);
    assert.equal(bags[0].relationshipId,sample.link);
    assert.equal(bags[0].partPath,part);
    assert.deepEqual(formats(target).map(i=>i.styleIndex),sample.formats);
    for(const [path,name,index,flag]of sample.cells){
      const sheetId=owner(target,path),info=cell(target,sheetId,name);
      const value=edited&&path===first&&name===ref?!initial:flag;
      assert.equal(info.value,value);
      assert.equal(info.cellControl.checked,value);
      assert.equal(info.cellControl.defaultChecked,false);
      assert.equal(target.ast().worksheets.get(sheetId).cellPresentations.get(name).effectiveStyleIndex,index);
    }
  };
  verify(doc,false);
  doc.apply(control(owner(doc,first),ref,!initial));
  assert.ok(doc.undo());verify(doc,false);
  assert.ok(doc.redo());
  const guard=[part,style].map(path=>[path,signature(pkg,path)]);
  round(doc,next=>verify(next,true),guard);
  results.sources.push({...sample,sha256:hash(raw),reversed:ref,originalStyle:hash(pkg[style]),retained:Object.fromEntries(guard)});
});


function withDifferential(){
  const pkg=unzipSync(seed);
  const extra='<xfpb:bag type="Checkbox"><xfpb:i k="default">2</xfpb:i></xfpb:bag>'+
    '<xfpb:bag type="XFControls"><xfpb:bagId k="CellControl">4</xfpb:bagId></xfpb:bag>'+
    '<xfpb:bag type="XFComplement"><xfpb:bagId k="XFControls">5</xfpb:bagId></xfpb:bag>'+
    '<xfpb:bag type="DXFComplements"><xfpb:a k="MappedFeaturePropertyBags"><xfpb:bagId>6</xfpb:bagId></xfpb:a></xfpb:bag>';
  change(pkg,part,'</xfpb:FeaturePropertyBags>',extra+'</xfpb:FeaturePropertyBags>');
  change(pkg,part,'<xfpb:FeaturePropertyBags ','<xfpb:FeaturePropertyBags count="8" ');
  change(pkg,style,'</x:styleSheet>',
    `<x:dxfs count="1"><x:dxf><x:extLst><x:ext uri="${dxfUri}"><xfpb:DXFComplement xmlns:xfpb="${ns}" i="0"/>`+
    '</x:ext></x:extLst></x:dxf></x:dxfs></x:styleSheet>');
  return pkg;
}
test('S-M22 xf and dxf zero are different maps, both survive checkbox and value edits',t=>{
  const pkg=withDifferential(),doc=start(t,pkg);
  const sheetId=owner(doc,'xl/worksheets/sheet2.xml');
  const check=target=>{
    const rows=formats(target);
    assert.deepEqual(rows.find(r=>r.collection==='dxfs'&&r.styleIndex===0)?.bagId,6);
    assert.deepEqual(rows.find(r=>r.collection==='cellXfs'&&r.styleIndex===2)?.bagId,2);
    const {styles,theme}=target.ast().textResources;
    assert.equal(resolveXlsxDifferentialFormat(styles,theme,0).cellControl.defaultChecked,null);
    assert.equal(cell(target,sheetId,'B4').cellControl.defaultChecked,false);
  };
  check(doc);
  doc.apply(control(sheetId,'Z1',true));
  doc.apply(control(sheetId,'Z2',null));
  doc.apply(control(sheetId,'Z3',false));
  doc.apply(control(sheetId,'Z4',true));
  doc.apply({kind:'sheet.setRangeStyle',sheetId,range:'Z1',style:{font:{bold:true}}});
  doc.apply({kind:'sheet.setTypedCell',sheetId,cell:'Z1',content:{kind:'boolean',value:false}});
  doc.apply({kind:'sheet.setCellCheckbox',sheetId,cell:'Z4',remove:true});
  round(doc,target=>{
    check(target);
    const values=['Z1','Z2','Z3','Z4'].map(ref=>cell(target,sheetId,ref));
    assert.deepEqual(values.map(v=>v.cellControl?.defaultChecked),[true,null,false,undefined]);
    assert.deepEqual(values.map(v=>v.cellControl?.checked),[false,null,false,undefined]);
    assert.deepEqual(values.map(v=>v.valueKind),['boolean','blank','boolean','boolean']);
    assert.equal(values[3].value,true);
    assert.equal(records(target).length,14);
    assert.equal(target.ast().worksheets.get(sheetId).cellPresentations.get('Z1').resolvedStyle.font.bold,true);
  });
  results.positive.push({test:'differential',formats:formats(doc),records:records(doc)});
});

test('S-M22 extension properties, arbitrary integers and typed arrays round trip unchanged',t=>{
  const pkg=unzipSync(seed);
  const extension='<xfpb:bag type="LocalFuture" bagExtId="0" att="unused">'+
    '<xfpb:i k="int">-123456789012345678901234567890</xfpb:i><xfpb:b k="flag">true</xfpb:b>'+
    '<xfpb:d k="ratio">-2.5E+5</xfpb:d><xfpb:s k="label">  two spaces  </xfpb:s>'+
    '<xfpb:rel k="foo">aux</xfpb:rel><xfpb:a k="array"><xfpb:bagId>2</xfpb:bagId>'+
    '<xfpb:i>+2</xfpb:i><xfpb:s>001</xfpb:s><xfpb:b>0</xfpb:b><xfpb:d>INF</xfpb:d><xfpb:rel>aux</xfpb:rel>'+
    '</xfpb:a></xfpb:bag>';
  change(pkg,part,'<xfpb:bag type="Checkbox" />','<xfpb:bagExt/><xfpb:bag type="Checkbox"><xfpb:i k="default">0</xfpb:i></xfpb:bag>');
  change(pkg,part,'</xfpb:FeaturePropertyBags>',extension+'</xfpb:FeaturePropertyBags>');
  const edge='xl/featurePropertyBag/_rels/featurePropertyBag.xml.rels';
  pkg[edge]=xml('<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'+
    '<Relationship Id="aux" Type="urn:example:resource" Target="../theme/theme1.xml"/></Relationships>');
  const doc=start(t,pkg),sheetId=owner(doc,'xl/worksheets/sheet2.xml');
  doc.apply(control(sheetId,'B4',true));
  round(doc,target=>{
    const row=records(target)[4];
    assert.equal(row.extension,0);
    assert.deepEqual(row.properties.slice(0,5).map(p=>p.value),
      ['-123456789012345678901234567890',true,'-2.5E+5','  two spaces  ','aux']);
    assert.deepEqual(row.properties[5].value.map(v=>v.value),[2,'+2','001',false,'INF','aux']);
    assert.equal(cell(target,sheetId,'B4').cellControl.checked,true);
    assert.equal(cell(target,sheetId,'B4').cellControl.defaultChecked,false);
  },[part,style,edge].map(path=>[path,signature(pkg,path)]));
  results.positive.push({test:'typed',record:records(doc)[4]});
});


test('S-M22 produce three distinct defaults, keep checked state separate, remove without erasing value',t=>{
  const doc=blank('Controls.xlsx');
  t.after(()=>doc.close());
  const sheetId=doc.ast().workbook.sheets[0].id;
  for(const [index,value]of [true,false,null,true].entries())doc.apply(control(sheetId,'A'+(index+1),value));
  doc.apply(control(sheetId,'A1',false));
  doc.apply(control(sheetId,'A2',true));
  doc.apply(control(sheetId,'A3',true));
  doc.apply({kind:'sheet.setCellCheckbox',sheetId,cell:'A4',remove:true});
  round(doc,target=>{
    const rows=['A1','A2','A3','A4'].map(ref=>cell(target,sheetId,ref));
    assert.deepEqual(rows.map(i=>i.cellControl?.defaultChecked),[true,false,null,undefined]);
    assert.deepEqual(rows.map(i=>i.value),[false,true,true,true]);
    assert.equal(records(target).length,10);
    assert.deepEqual(records(target)[3].properties[0].value.map(v=>v.value),[2,6,9]);
  });
  results.positive.push({test:'creation',records:records(doc)});
});

test('S-M22 malformed relationships, bag records, property values, XF and DXF indices',t=>{
  const check=(label,parts,bySchema=false)=>{
    assert.throws(()=>validate(new Map(Object.entries(parts))),e=>{
      assert.match(e.message,/feature property bag/iu,label+' '+e.message);
      results.negative.push({label,reason:e.message});
      return true;
    },label);
    if(bySchema)schemaInput.push([label,text(parts[part]),false]);
  };
  const replace=(label,path,from,to,bySchema=false,pkg=unzipSync(seed))=>{
    check(label,change(pkg,path,from,to),bySchema);
  };
  replace('missing target',book,'Target="/xl/featurePropertyBag/featurePropertyBag.xml"','Target="/xl/missing.xml"');
  replace('external target',book,'Target="/xl/featurePropertyBag/featurePropertyBag.xml"','TargetMode="External" Target="https://example.invalid/bags.xml"');
  replace('unknown role',book,role,'urn:example:bags');
  replace('wrong type','[Content_Types].xml',mime,'application/xml');
  replace('multiple targets',book,'</Relationships>',
    `<Relationship Type="${role}" Target="/${part}" Id="repeat"/></Relationships>`);
  const wrong=unzipSync(seed);
  change(wrong,book,/<Relationship Type="[^"]+\/FeaturePropertyBag"[^>]*\/>/u,'');
  change(wrong,'xl/worksheets/_rels/sheet1.xml.rels','</Relationships>',
    `<Relationship Id="out" Type="${role}" Target="/${part}"/></Relationships>`);
  check('wrong owner',wrong);
  const noPart=unzipSync(seed);
  delete noPart[part];
  change(noPart,book,/<Relationship Type="[^"]+\/FeaturePropertyBag"[^>]*\/>/u,'');
  change(noPart,'[Content_Types].xml',/<Override [^>]*featurepropertybag\+xml[^>]+\/>/u,'');
  check('format with no property bag',noPart);
  const checkbox='<xfpb:bag type="Checkbox" />';
  for(const [label,from,to,xsd]of [
    ['wrong root',/xfpb:FeaturePropertyBags/gu,'xfpb:BagList',true],
    ['unknown namespace',ns,'urn:example:bogus',true],
    ['count mismatch','<xfpb:FeaturePropertyBags ','<xfpb:FeaturePropertyBags count="8" '],
    ['bad count','<xfpb:FeaturePropertyBags ','<xfpb:FeaturePropertyBags count="-1" ',true],
    ['missing type','type="Checkbox"','',true],
    ['unknown extension id','type="Checkbox"','type="Checkbox" bagExtId="0"'],
    ['negative extension id','type="Checkbox"','type="Checkbox" bagExtId="-1"',true],
    ['extension position','</xfpb:FeaturePropertyBags>','<xfpb:bagExt/></xfpb:FeaturePropertyBags>',true],
    ['missing key','k="CellControl"','',true],
    ['bad key','k="CellControl"','k="Controls"'],
    ['forward bagId','k="CellControl">0','k="CellControl">2'],
    ['self reference','k="CellControl">0','k="CellControl">1'],
    ['missing direct reference','k="CellControl">0','k="CellControl">500'],
    ['wrong control type','type="Checkbox"','type="LocalFuture"'],
    ['wrong controls type','k="XFControls">1','k="XFControls">0'],
    ['bad array target','<xfpb:bagId>2','<xfpb:bagId>1'],
    ['missing array target','<xfpb:bagId>2','<xfpb:bagId>99'],
    ['empty mapping','<xfpb:bagId>2</xfpb:bagId>',''],
    ['typed array mismatch','<xfpb:bagId>2</xfpb:bagId>','<xfpb:i>2</xfpb:i>'],
    ['unsigned bound','<xfpb:bagId>2','<xfpb:bagId>4294967296',true],
    ['duplicate mapping record','</xfpb:FeaturePropertyBags>',
      '<xfpb:bag type="XFComplements"><xfpb:a k="MappedFeaturePropertyBags"><xfpb:bagId>2</xfpb:bagId></xfpb:a></xfpb:bag></xfpb:FeaturePropertyBags>'],
  ])replace(label,part,from,to,xsd);
  for(const [label,body,xsd]of [
    ['invalid integer','<xfpb:i k="default">2.0</xfpb:i>',true],
    ['invalid boolean','<xfpb:b k="next">yes</xfpb:b>',true],
    ['invalid double','<xfpb:d k="next">2.0z</xfpb:d>',true],
    ['invalid relationship','<xfpb:rel k="next">missing</xfpb:rel>'],
    ['invalid array relationship','<xfpb:a k="next"><xfpb:rel>missing</xfpb:rel></xfpb:a>'],
    ['invalid checkbox default','<xfpb:i k="default">3</xfpb:i>'],
    ['wrong default type','<xfpb:b k="default">true</xfpb:b>'],
    ['duplicate default','<xfpb:i k="default">0</xfpb:i><xfpb:i k="default">1</xfpb:i>'],
    ['unknown scalar','<xfpb:raw k="next">1</xfpb:raw>',true],
  ])replace(label,part,checkbox,'<xfpb:bag type="Checkbox">'+body+'</xfpb:bag>',xsd);
  replace('wrong XF URI',style,xfUri,dxfUri);
  replace('missing XF index',style,'xfComplement i="0"','xfComplement');
  replace('wrong DXF URI',style,dxfUri,xfUri,false,withDifferential());
  replace('DXF out of range',style,'i="0"/>','i="1"/>',false,withDifferential());
  replace('DXF map missing',part,'type="DXFComplements"','type="Future"',false,withDifferential());
  const malformed=change(unzipSync(seed),style,'xfComplement i="0"','xfComplement i="1"');
  check('XF out of range',malformed);
  const doc=start(t,malformed),sheetId=owner(doc,'xl/worksheets/sheet2.xml');
  assert.ok(read(doc,{scope:'diagnostics'}).items.some(i=>i.code==='XLSX_FEATURE_PROPERTY_BAG'));
  assert.equal(cell(doc,sheetId,'B4').value,false);
  assert.equal(cell(doc,sheetId,'B4').cellControl,undefined);
});


test('MS-XLSX section 5.36 complete XSD for feature property bags, xfComplement and DXFComplement',()=>{
  schemaInput.push(['no XF index',`<xfComplement xmlns="${ns}"/>`,false],
    ['negative DXF index',`<DXFComplement xmlns="${ns}" i="-1"/>`,false]);
  const code=String.raw`
import json,hashlib,re,sys
from pathlib import Path
from lxml import etree as et
base=Path(sys.argv[1]).resolve()
data=(base/'ms-xlsx.txt').read_bytes()
ms=data.decode('utf-8')
assert '[MS-XLSX] - v20261118' in ms
ms=re.sub(r'\f\d+ / 437\s+\[MS-XLSX\] - v20261118\s+Excel .*?Release: November 18, 2026\s+', '',ms,flags=re.S)
ns='http://schemas.microsoft.com/office/spreadsheetml/2022/featurepropertybag'
xml=re.search(r'<xsd:schema\b[^>]*targetNamespace="'+re.escape(ns)+r'"[^>]*>.*?</xsd:schema>',ms,re.S).group()
parts={}
class Resolver(et.Resolver):
 def resolve(self,url,public,ctx):
  names={'orel.xsd':'shared-relationshipReference.xsd','xlbasictypes.xsd':'sml.xsd'}
  name=Path(url).name
  local=base/'schema4'/names.get(name,name)
  assert local.suffix=='.xsd' and local.is_file(),url
  parts[name]=local.read_bytes()
  return self.resolve_string(parts[name],ctx)
parser=et.XMLParser(resolve_entities=False,no_network=True)
parser.resolvers.add(Resolver())
validator=et.XMLSchema(et.fromstring(xml.encode(),parser))
summary={'sourceSha256':hashlib.sha256(data).hexdigest(),
  'schemaSha256':hashlib.sha256(xml.encode()+b''.join(parts.values())).hexdigest(),
  'passed':0,'rejected':0,'xfComplement':0,'DXFComplement':0}
for label,raw,expected in json.loads(Path(sys.argv[2]).read_bytes()):
 root=et.fromstring(raw.encode(),parser)
 if expected=='style':
  for role in ['xfComplement','DXFComplement']:
   for item in root.iter('{'+ns+'}'+role):
    assert validator.validate(item),(label,validator.error_log)
    summary[role]+=1
 else:
  assert validator.validate(root)==expected,(label,validator.error_log)
  summary['passed' if expected else 'rejected']+=1
print(json.dumps(summary))
`;
  // Under concurrent macOS runs, spawnSync can leave the large input pipe
  // open while lxml waits for EOF. Provide a complete, private fixture file.
  const directory=mkdtempSync(join(tmpdir(),'xlsx-feature-schema-'));
  try{
    const file=join(directory,'input.json');
    writeFileSync(file,JSON.stringify(schemaInput),{mode:0o600});
    const result=spawnSync(python,['-c',code,schemas,file],{encoding:'utf8',timeout:60_000});
    if(result.error)throw result.error;
    assert.equal(result.status,0,result.stderr);
    results.xsd=JSON.parse(result.stdout);
  }finally{rmSync(directory,{recursive:true,force:true})}
  assert.equal(results.xsd.passed,34);
  assert.equal(results.xsd.DXFComplement,2);
  assert.ok(results.xsd.xfComplement>52);
  assert.equal(results.xsd.rejected,14);
});
