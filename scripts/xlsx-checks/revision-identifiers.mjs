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

const runFiles=xlsxSchemaCheck('revision-identifiers');
const baseline = xlsxFixtureBaseline(runFiles.fixtures);
const {validateXlsxPackageForSave}=await xlsxPart('spreadsheet/validation.js');

const root=runFiles.fixtures,output=runFiles.reportFile;
const base='http://schemas.microsoft.com/office/spreadsheetml/';
const uris=['2015/revision2','2016/revision3','2016/revision9','2014/revision','2016/revision10','2016/revision6'].map(s=>base+s);
const xr10=uris[4],book='xl/workbook.xml',pivot='workbook:sheet:2';
const report={files:[],roundTrips:[],rejections:[],agent:[],schema:{}};
const sha=bytes=>createHash('sha256').update(bytes).digest('hex');
const bytes=n=>readFileSync(join(root,readdirSync(root).find(f=>f.startsWith('xlsx-'+n+'-')&&f.endsWith('.xlsx'))));
const guid=i=>'{ABCDEF0'+i+'-FA94-4667-834B-BA5567E95509}';
const pack=z=>Buffer.from(zipSync(z));
const validate=z=>validateXlsxPackageForSave(new Map(Object.entries(z)));
const change=(z,p,from,to)=>{
  const old=strFromU8(z[p]),next=old.replace(from,to);
  assert.notEqual(next,old,[p,from].join(' '));z[p]=strToU8(next);
};
function read(s){
  const items=[];
  for(let offset=0;offset!==undefined;){
    const page=s.readWorkbookView({view:'xlsx-agent-ast',selector:{scope:'extensions',offset,limit:8}}).xlsx;
    items.push(...page.items.filter(item=>item.kind==='revision-identifier'));offset=page.nextOffset;
  }
  return items;
}
function save(s,scenario,check){
  for (const mode of ['incremental','full']){
    const {bytes,report:plan}=s.compile({mode});
    if(mode==='incremental')assert.deepEqual(plan.unplanned,[]);
    const z=unzipSync(bytes);validate(z);
    const t=open('test.xlsx',bytes,{preview:false});
    try{const identifiers=read(t);check(identifiers,z);report.roundTrips.push({scenario,mode,identifiers});}
    finally{t.close();}
  }
}
function probe(s){
  s.apply({kind:'sheet.setCell',sheet:s.ast().workbook.sheets[0].id,cell:'AZ999',value:77});
}
function reject(z,name,match){
  assert.throws(()=>validate(z),error=>{
    assert.match(error.message,match);report.rejections.push({name,diagnostic:error.message});return true;
  });
}
test('S-A007,010 original packages keep the identifiers of rules, groups, views and sheets',()=>{
  let files=0,zipFiles=0;
  for(const file of readdirSync(root).filter(f=>f.endsWith('.xlsx')).sort()){
    ++files;
    const b=readFileSync(join(root,file));if(b[0]!==80||b[1]!==75)continue;
    ++zipFiles;
    const count=Object.values(unzipSync(b,{filter:f=>f.name.endsWith('.xml')})).reduce((total,xml)=>
      total+(strFromU8(xml).match(/\b[\w.-]+:uid\s*=/g)?.length??0),0);
    if(!count)continue;
    const s=open(file,b,{preview:false});
    try {
      const ids=read(s);assert.equal(ids.length,count,file);
      assert.ok(ids.every(x=>x.valid&&x.readOnly&&uris.includes(x.namespaceUri)));
      report.files.push({file,sha256:sha(b),ids});
      probe(s);save(s,file,after=>assert.deepEqual(after,ids));
    }finally{s.close();}
  }
  report.input={files,zipFiles};
  const originals=report.files.filter(entry=>baseline.has(entry.file));
  assert.equal(originals.filter(r=>r.ids.some(i=>i.namespaceUri===uris[0])).length,4);
  assert.equal(originals.filter(r=>r.ids.some(i=>i.namespaceUri===uris[3])).length,6);
});
test('S-A008/009/012 qualified attributes retain their distinct namespaces; no synthetic binding for unassigned hosts',()=>{
  const z=unzipSync(bytes(67)),table='xl/tables/soundings.xml';
  const mc='http://schemas.openxmlformats.org/markup-compatibility/2006';
  change(z,table,'<table ','<table xmlns:mc="'+mc+'" xmlns:col="'+uris[1]+'" mc:Ignorable="col" ');
  change(z,table,'<tableColumn id="2"','<tableColumn col:uid="'+guid(1)+'" id="2"');
  const wrapper='<x:ext uri="urn:probe"><v:attributes xmlns:v="urn:vendor" v:uid="ignore" xmlns:a="'+uris[2]+'" a:uid="'+guid(2)+'" xmlns:b="'+uris[5]+'" b:uid="'+guid(3)+'"/></x:ext>';
  const ext=strFromU8(z[book]).includes('</x:extLst>')?'</x:extLst>':'</x:workbook>';
  change(z,book,ext,(ext==='</x:extLst>'?wrapper:'<x:extLst>'+wrapper+'</x:extLst>')+ext);
  const s=open('qualified.xlsx',pack(z),{preview:false});
  try{
    const ids=read(s);assert.deepEqual(ids.map(i=>i.value).sort(),[guid(1),guid(2),guid(3)]);
    assert.equal(ids.find(i=>i.owner==='tableColumn').namespaceUri,uris[1]);
    probe(s);save(s,'qualified',after=>assert.deepEqual(after,ids));
  }finally{s.close();}
  change(z,book,guid(2),'invalid');
  const t=open('invalid-vendor.xlsx',pack(z),{preview:false});
  try{
    const diagnostic=read(t).find(i=>i.namespaceUri===uris[2]);assert.equal(diagnostic.valid,false);
    assert.equal(diagnostic.value,undefined);report.agent.push(diagnostic);
  }finally{t.close();}
});
const controls=[
 ['xl/slicerCaches/shipping-categories.xml','x14:slicerCacheDefinition'],
 ['xl/slicers/shipping-views.xml','x14:slicer'],
 ['xl/timelineCaches/ship-date.xml','x15:timelineCacheDefinition'],
 ['xl/timelines/calendar-views.xml','x15:timeline'],
];
function setUid(z,p,tag,n){
  change(z,p,'<'+tag+' ','<'+tag+' xmlns:rev="'+xr10+'" rev:uid="'+guid(n)+'" ');
}
test('S-A011 four control types have independent uid sets',()=>{
  const z=unzipSync(bytes(63));
  for(const [p,tag] of controls)setUid(z,p,tag,1);
  validate(z);
  const s=open('control.xlsx',pack(z));
  try{probe(s);save(s,'controls',ids=>{
    assert.equal(ids.filter(item=>item.namespaceUri===xr10&&item.value===guid(1)).length,4);
  });}finally{s.close();}
  for(const [p,tag] of controls){
    const bad={...z};change(bad,p,guid(1),'invalid');reject(bad,tag,/xr10:uid/);
  }
});
const insert=(s,field)=>{
  const {pivotId}=s.readWorkbookView({view:'pivotSlicerOptions',sheetId:pivot,cell:'A3'});
  s.apply({kind:'sheet.insertPivotSlicer',sheetId:pivot,pivotId,field,cell:field?'H3':'D3'});
};
for(const [caches,views] of [[true,true],[false,true],[true,false]])test('S-A011 insert a second slicer with independent policies '+caches+' '+views,()=>{
  const first=open('first.xlsx',readFileSync(join(root,'xlsx-121-harbor-pivot-slicers.xlsx')));
  let z;
  try{insert(first,0);z=unzipSync(first.serialize());}finally{first.close();}
  if(caches)setUid(z,'xl/slicerCaches/mokrewFilter1.xml','x14:slicerCacheDefinition',1);
  if(views)setUid(z,'xl/slicers/mokrewSlicer1.xml','x14:slicer',2);
  const s=open('second.xlsx',pack(z));
  try{
    const before=read(s);insert(s,1);const ids=read(s);
    assert.equal(ids.length,before.length*2);
    assert.equal(new Set(ids.map(i=>i.value)).size,ids.length);
    assert.ok(s.undo());assert.deepEqual(read(s),before);
    assert.ok(s.redo());assert.deepEqual(read(s),ids);
    save(s,'add '+caches+' '+views,after=>assert.deepEqual(after,ids));
    if(caches&&views){
      const out=unzipSync(s.serialize());
      for(const i of ids.filter(i=>!before.some(b=>b.value===i.value))){
        const first=before.find(b=>b.owner===i.owner);
        const duplicate={...out},partial={...out};
        change(duplicate,i.partPath,i.value,first.value);
        reject(duplicate,'duplicate '+i.owner,/xr10:uid/);
        change(partial,i.partPath,' xr10:uid="'+i.value+'"','');
        reject(partial,'missing '+i.owner,/xr10:uid/);
      }
    }
  }finally{s.close();}
});
test('S-A010 duplicate validation identifiers do not alias one another',()=>{
  const z=unzipSync(bytes(30)),p='xl/worksheets/sheet1.xml';
  change(z,p,/<x14:dataValidation\b.*?<\/x14:dataValidation>/s,'$&$&');
  change(z,p,/<x14:dataValidations\b[^>]*count="1"/,x=>x.replace('count="1"','count="2"'));
  reject(z,'duplicate validation uid',/validation UID/);
});
after(()=>{if(output)writeFileSync(output,JSON.stringify(report,null,2)+'\n')});

test('MS-XLSX §§5.12–17 global uid declarations with ECMA ST_Guid',()=>{
  const program=String.raw`
import sys,json,re,hashlib
from pathlib import Path
from lxml import etree as et
base=Path(sys.argv[1])
doc=(base/'ms-xlsx.txt').read_bytes()
assert b'[MS-XLSX] - v20261118' in doc
ms=re.sub(r'\f\d+ / 437\s+\[MS-XLSX\] - v20261118\s+Excel .*?Release: November 18, 2026\s+', '', doc.decode(),flags=re.S)
x='http://schemas.openxmlformats.org/spreadsheetml/2006/main'
ns='http://www.w3.org/2001/XMLSchema'
legacy=et.Element('{'+ns+'}schema',nsmap={'xsd':ns,None:x},targetNamespace=x,elementFormDefault='qualified')
for node in et.parse(str(base/'schema4'/'shared-commonSimpleTypes.xsd')).getroot():
 if node.get('name')=='ST_Guid':legacy.append(node)
class Resolver(et.Resolver):
 def resolve(self,url,public,ctx):
  if url!='urn:sml':raise ValueError(url)
  return self.resolve_string(et.tostring(legacy),ctx)
parser=et.XMLParser(resolve_entities=False,no_network=True)
parser.resolvers.add(Resolver())
result={}
for uri,values in json.load(sys.stdin).items():
 schema=re.search(r'<xsd:schema\b[^>]*targetNamespace="'+re.escape(uri)+r'"[^>]*>.*?</xsd:schema>',ms,re.S).group()
 attribute=et.fromstring(schema.encode(),parser).find('{'+ns+'}attribute[@name="uid"]')
 assert attribute is not None and attribute.get('type')=='x:ST_Guid'
 root=et.Element('{'+ns+'}schema',nsmap={'xs':ns,'x':x,'r':uri},targetNamespace=uri,elementFormDefault='qualified')
 et.SubElement(root,'{'+ns+'}import',namespace=x,schemaLocation='urn:sml')
 root.append(attribute)
 el=et.SubElement(root,'{'+ns+'}element',name='probe')
 typ=et.SubElement(el,'{'+ns+'}complexType')
 et.SubElement(typ,'{'+ns+'}attribute',ref='r:uid',use='required')
 validator=et.XMLSchema(et.fromstring(et.tostring(root),parser))
 def valid(value):
  item=et.Element('{'+uri+'}probe')
  item.set('{'+uri+'}uid',value)
  return validator.validate(item)
 assert all(valid(v) for v in values)
 bad=['invalid','{}',values[0][1:-1],'{abcdefab-0000-0000-0000-000000000000}']
 assert not any(valid(v) for v in bad)
 result[uri]=dict(valid=len(values),invalid=len(bad))
print(json.dumps(dict(source=hashlib.sha256(doc).hexdigest(),results=result)))
`;
  const ids=report.roundTrips.flatMap(result=>result.identifiers);
  const input=Object.fromEntries(uris.map(ns=>[ns,ids.filter(i=>i.namespaceUri===ns).map(i=>i.value)]));
  for(const values of Object.values(input))assert.ok(values.length);
  const proc=spawnSync(process.env.MOKREW_XMLSCHEMA_PYTHON??'python3',['-c',program,runFiles.schema],
    {input:JSON.stringify(input),encoding:'utf8'});
  assert.equal(proc.status,0,proc.stderr);report.schema=JSON.parse(proc.stdout);
});
