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
import {test,after} from 'node:test';
import {spawnSync} from 'node:child_process';
import { join } from 'node:path';
import {readFileSync,writeFileSync} from 'node:fs';
import {createHash} from 'node:crypto';
import {strFromU8 as text,strToU8 as xml,unzipSync,zipSync} from 'fflate';

const runFiles=xlsxSchemaCheck('rich-filter-sorts');
const {validateXlsxPackageForSave:validate}=await xlsxPart('spreadsheet/validation.js');
const home=runFiles.fixtures;
assert.ok(home,'Supply the fixture directory');
const python=process.env.MOKREW_XMLSCHEMA_PYTHON??'python3';
const results={sources:[],edits:[],rejected:[]},schemaInput=[];
after(()=>{writeFileSync(runFiles.reportFile,JSON.stringify(results,null,2)+'\n')});
const ns='http://schemas.microsoft.com/office/spreadsheetml/2017/richdata2';
const filterId='{68452572-C921-441B-96FD-77FB3E787301}',sortId='{0FC57C36-975A-43D2-8416-536B9B585D1B}';
const inventory=String.raw`
from pathlib import Path
from xml.etree import ElementTree as et
import sys,json,zipfile
seen={k:[] for k in ['filterColumn','richSortCondition']}
scanned=0
for file in sorted(Path(sys.argv[1]).glob('*.xlsx')):
 if not zipfile.is_zipfile(file):continue
 with zipfile.ZipFile(file) as z:
  scanned+=1
  for path in z.namelist():
   if not path.endswith('.xml'):continue
   raw=z.read(path)
   if not any(pattern in raw for pattern in (b'richdata2',b'r\x00i\x00c\x00h\x00d\x00a\x00t\x00a\x002')):continue
   try:root=et.fromstring(raw)
   except et.ParseError:continue
   for local in seen:
    if any(True for item in root.iter('{'+sys.argv[2]+'}'+local)):seen[local].append([file.name,path])
print(json.dumps({'scanned':scanned,'occurrences':seen}))
`;
const scan=spawnSync(python,['-c',inventory,home,ns],{encoding:'utf8'});
assert.equal(scan.status,0,scan.stderr);
results.inventory=JSON.parse(scan.stdout);
const hash=data=>createHash('sha256').update(data).digest('hex');
const page='xl/worksheets/sheet2.xml',sheetId='workbook:sheet:2',first='workbook:sheet:1';
const table='xl/tables/soundings.xml';
const input=file=>{
  const pkg=readFileSync(join(home,file));
  results.sources.push({file,sha256:hash(pkg)});
  return unzipSync(pkg);
};
const source=input('xlsx-26-metadata-merge-and-split.xlsx'),tab=input('xlsx-67-soundings-extension-register.xlsx');
const nested='#21#Supporting inspection#10#Asset code';
const sample=`<k:filters><k:filter key="${nested}" val="SUP-01"/></k:filters>`;
const boundary=`<ext uri="urn:unrelated"><q:marker xmlns:q="urn:test" id="unchanged"/></ext>`;
function filter(body,idx=1){
  return `<filterColumn colId="${idx}"><extLst><ext uri="${filterId}"><k:filterColumn xmlns:k="${ns}">${body}</k:filterColumn></ext></extLst></filterColumn>`;
}
function sort(condition='ref="B5:B8" richSortKey="Berth code" descending="1"',extra='',ref='A5:D8'){
  return `<sortState ref="${ref}" ${extra}><extLst><ext uri="${sortId}"><k:richSortCondition xmlns:k="${ns}" ${condition}/></ext>${boundary}</extLst></sortState>`;
}
function book(criteria=sample,sorting=sort(),inside=true) {
  const host=`<autoFilter ref="A4:D8">${filter(criteria)}${inside?sorting:''}</autoFilter>${inside?'':sorting}`;
  return {...source,[page]:xml(text(source[page]).replace('</sheetData>',`</sheetData>${host}`))};
}
const raw=pkg=>zipSync(pkg,{mtime:new Date(2026,11,16)});
const start=(t,pkg)=>{
  const s=open('rich.xlsx',raw(pkg),{preview:false});
  t.after(()=>s.close());return s;
};
const grid=(s,id=sheetId)=>s.ast().worksheets.get(id);
const agent=(s,id=sheetId)=>s.readWorkbookView({view:'xlsx-agent-ast',selector:{scope:'extensions',sheetId:id}}).xlsx.items;
const details=(s,id)=>agent(s,id).filter(i=>i.kind==='richSortCondition'||i.kind==='richFilterColumn');
const hidden=s=>grid(s).rows.filter(r=>r.hidden).map(r=>r.index);
const trigger={kind:'sheet.setAutoFilterColumn',sheetId,columnId:0,criteria:{kind:'custom',conditions:[{operator:'notEqual',value:'never'}]}};
function round(s,label,check,path=page){
  check(s);
  const modes=[];
  for(const mode of ['incremental','full']){
    const bytes=s.compile({mode}).bytes,pkg=unzipSync(bytes);
    validate(new Map(Object.entries(pkg)));
    const part=text(pkg[path]);
    schemaInput.push([label+' '+mode,part,true]);
    if(part.includes(sortId))assert.match(part,/urn:unrelated/);
    const reopened=open('rich.xlsx',bytes,{preview:false});
    try{check(reopened)}finally{reopened.close()}
    modes.push({mode,partSha256:hash(pkg[path])});
  }

  results.edits.push({label,path,modes});
}

test('S-G083/084 nested KVP uses real rich metadata, preserves the ordinary column and protects rich criteria',t=>{
  const s=start(t,book());
  assert.equal(grid(s).cells.find(c=>c.reference==='B5').metadata.richValue.displayText,'Anchor clearance');
  const [criterion,key]=details(s);
  assert.deepEqual(criterion.criteria.conditions[0].keyPath,['Supporting inspection','Asset code']);
  assert.equal(criterion.criteria.conditions[0].value,'SUP-01');
  assert.equal(key.richSortKey,'Berth code');
  assert.equal(key.descending,true);
  assert.equal(key.reference,'B5:B8');
  for(const action of [{...trigger,columnId:1},{...trigger,reference:'A4:C8'},
    {kind:'sheet.setAutoFilter',sheetId,filter:{reference:'A4:D8',columns:[]}},
    {kind:'sheet.setSortState',sheetId,sortState:{reference:'A4:D8',conditions:[{reference:'B5:B8'}]}}]){
    assert.throws(()=>s.apply(action),/rich/iu);
    assert.deepEqual(details(s),[criterion,key]);
    results.rejected.push({action:action.kind,reference:action.reference,columnId:action.columnId});
  }
  s.apply(trigger);assert.ok(s.undo());assert.ok(s.redo());
  round(s,'nested KVP and companion column',doc=>{
    assert.deepEqual(details(doc),[criterion,key]);assert.deepEqual(hidden(doc),[6,7]);
  });
});
test('S-G083/084 column and row edits update field id, nested sort state, key range and cell metadata',t=>{
  const s=start(t,book());
  s.apply({kind:'sheet.insertRows',sheetId,beforeRow:7,count:2});
  s.apply({kind:'sheet.insertColumns',sheetId,beforeColumn:2,count:1});
  round(s,'insert inside worksheet autoFilter',doc=>{
    const [c,k]=details(doc);
    assert.equal(c.reference,'A4:E10');assert.equal(c.columnId,2);
    assert.equal(k.sortRange,'A5:E10');assert.equal(k.reference,'C5:C10');
    assert.equal(grid(doc).cells.find(c=>c.reference==='C5').metadata.richValue.displayText,'Anchor clearance');
  });
  s.apply({kind:'sheet.deleteColumns',sheetId,startColumn:3,count:1});
  round(s,'remove key column only',doc=>assert.deepEqual(details(doc),[]));
  const saved=text(unzipSync(s.compile().bytes)[page]);
  assert.match(saved,/urn:unrelated/);assert.ok(!saved.includes(filterId)&&!saved.includes(sortId));
});
test('S-G083/084 rich filter and rich sort in a table, shifted together',t=>{
  const auto=`<autoFilter ref="A4:B8">${filter(sample)}${sort('ref="B5:B8" richSortKey="License"','','A5:B8')}</autoFilter>`;
  const pkg={...tab,[table]:xml(text(tab[table]).replace('<autoFilter ref="A4:B8"/>',auto))};
  const s=start(t,pkg);
  s.apply({kind:'sheet.insertRows',sheetId:first,beforeRow:4,count:2});
  round(s,'table filter and sort',doc=>{
    const [c,k]=details(doc,first);
    assert.equal(c.ownerId,grid(doc,first).tables[0].id);assert.equal(c.reference,'A6:B10');
    assert.equal(k.reference,'B7:B10');assert.equal(k.sortRange,'A7:B10');
  },table);
  const before=s.ast();
  assert.throws(()=>s.apply({kind:'sheet.insertCells',sheetId:first,range:'B7',direction:'right'}),/表格|table/iu);
  assert.equal(s.ast(),before);
  s.apply({kind:'sheet.insertCells',sheetId:first,range:'A6:A10',direction:'right'});
  round(s,'uniform table translation',doc=>{
    const [c,k]=details(doc,first);
    assert.equal(c.reference,'B6:C10');assert.equal(c.columnId,1);
    assert.equal(k.reference,'C7:C10');assert.equal(k.sortRange,'B7:C10');
  },table);
});

const ncount='#21#Supporting inspection#16#Inspection count';
for(const [label,body,expected] of [
  ['literal value and No Data','<k:filters><k:filter key="Berth code" val="ANCH-025" nodata="1"/></k:filters>',[]],
  ['blank differs from No Data','<k:filters><k:filter key="Berth code" val="ANCH-025" blank="true"/></k:filters>',[6,7]],
  ['two operator conditions',`<k:customFilters and="1"><k:customFilter key="${ncount}" operator="greaterThan" val="10"/><k:customFilter key="Berth code" val="ANCH*"/></k:customFilters>`,[6,7]],
  ['saved bottom threshold','<k:top10 key="Inspection count" top="0" percent="true" val="10" filterVal="8"/>',[5,6,8]],
  ['saved dynamic threshold',`<k:dynamicFilter key="${ncount}" type="aboveAverage" val="50"/>`,[6,7]],
  ['serial date group',`<k:filters><k:dateGroupItem key="${ncount}" year="1900" month="3" dateTimeGrouping="month"/></k:filters>`,[6,7]],
])test('S-G083 '+label,t=>{
  const s=start(t,book(body,''));
  s.apply(trigger);
  round(s,label,d=>assert.deepEqual(hidden(d),expected));
});
test('S-G083/084 character counts, escaped key, custom order, horizontal sort and opaque extension',t=>{
  const body='<k:filters><k:filter key="#4##SKU#1#😀" val="a_x000A_b"/><k:filter key="_x005F_x000A_" val="ok"/><k:extLst/></k:filters>';
  const s=start(t,book(body,sort('ref="$A$5:$D$5" richSortKey="#literal" customList="A_x000A_,B"','columnSort="true"'),false));
  s.apply({kind:'sheet.insertRows',sheetId,beforeRow:5,count:1});
  round(s,'horizontal rich key',doc=>{
    const [c,k]=details(doc);
    assert.deepEqual(c.criteria.conditions[0].keyPath,['#SKU','😀']);assert.equal(c.criteria.conditions[0].value,'a\nb');
    assert.equal(c.criteria.conditions[1].key,'_x000A_');assert.equal(c.criteria.hasExtensions,true);
    assert.equal(k.columnSort,true);assert.equal(k.reference,'A6:D6');assert.equal(k.customList,'A\n,B');
    assert.equal(k.richSortKey,'#literal');assert.equal(k.descending,false);
  });
});
for(const [label,filterXml,extra] of [
  ['x14 icon','<k:customFilters><k:extLst/><k:customFilter key="Berth code" val="ok"/></k:customFilters>','sortBy="icon" iconSet="5Boxes" iconId="4" customList="ignore"'],
  ['color','<k:dynamicFilter key="K" type="today" valIso="2026-12-01T00:00:00" maxValIso="2026-12-02T00:00:00"/>','sortBy="cellColor" dxfId="0"'],
  ['unkeyed','<k:filters><k:filter nodata="true"/></k:filters>',''],
  ['empty choice','',''],
  ['max lengths',`<k:filters><k:filter key="${'#1#a'.repeat(16382)}#4#last" val="${'x'.repeat(65535)}"/></k:filters>`,`richSortKey="${'v'.repeat(255)}"`],
])test('S-G083/084 '+label,t=>{
  const s=start(t,book(filterXml,sort(`ref="B5:B8" ${extra}`)));
  const [c,k]=details(s);assert.ok(c&&k);assert.equal(k.customList,undefined);
  if(label==='x14 icon')assert.deepEqual([k.iconSet,k.iconId],['5Boxes',4]);
  if(label==='color')assert.equal(k.differentialFormatId,0);
  if(label==='max lengths')assert.equal(grid(s).autoFilter.columns[0].criteria.conditions[0].key.length,65535);
  s.apply({kind:'sheet.setTypedCell',sheetId,cell:'Z31',content:{kind:'number',value:17}});
  round(s,label,doc=>assert.deepEqual(details(doc),[c,k]));
});

test('S-G083/084 invalid declarations and crossed extension hosts are rejected',()=>{
  function reject(label,pkg,xsd=false) {
    if(xsd)schemaInput.push([label,text(pkg[page]),false]);
    let reason;
    assert.throws(()=>validate(new Map(Object.entries(pkg))),error=>{
      reason=error.message;assert.match(reason,/XLSX|rich|filter|sort|reference/iu);return true;
    },label);
    const s=open('broken.xlsx',raw(pkg),{preview:false});
    try{
      const before=s.ast();
      assert.equal(grid(s).opaqueSource,true,label);
      assert.throws(()=>s.apply(trigger),/unavailable/iu);
      assert.throws(()=>s.apply({kind:'sheet.setTypedCell',sheetId,cell:'Z20',content:{kind:'number',value:5}}),/cannot be edited/iu);
      assert.equal(s.ast(),before);assert.equal(s.state().dirty,false);
      const bytes=s.compile({mode:'incremental'}).bytes;
      assert.equal(hash(unzipSync(bytes)[page]),hash(pkg[page]));
      const copy=open('retained.xlsx',bytes,{preview:false});
      try{assert.equal(grid(copy).opaqueSource,true)}finally{copy.close()}
      assert.throws(()=>s.compile({mode:'full'}),/save validation failed/iu);
    }finally{s.close()}
    results.rejected.push({label,xsd,reason,retainedOpaque:true,blockedEdits:true,blockedFullSave:true});
  }
  for(const [label,form,xsd] of [
    ['multiple filter choices',sample+'<k:top10 val="1"/>',true],
    ['malformed boolean','<k:filters><k:filter nodata="yes"/></k:filters>',true],
    ['unsupported criterion','<k:colorFilter/>',true],
    ['misordered values','<k:filters><k:dateGroupItem year="2026" dateTimeGrouping="year"/><k:filter/></k:filters>',true],
    ['extra custom criterion','<k:customFilters><k:customFilter/><k:customFilter/><k:customFilter/></k:customFilters>',true],
    ['wrong dynamic enumeration','<k:dynamicFilter type="tomorrows"/>',true],
    ['required threshold','<k:top10 key="N"/>',true],
    ['invalid month','<k:filters><k:dateGroupItem year="2026" month="13" dateTimeGrouping="month"/></k:filters>'],
    ['short key',sample.replace('#21#','#20#')],
    ['long key',sample.replace('#10#','#11#')],
    ['uncounted key',sample.replace(nested,'#SKU')],
    ['scalar exceeds 255',sample.replace(nested,'r'.repeat(256))],
    ['segment exceeds 255',sample.replace(nested,'#256#'+'r'.repeat(256))],
    ['path exceeds 65535',sample.replace(nested,'#1#a'.repeat(16384))],
    ['value exceeds 65535',sample.replace('SUP-01','v'.repeat(65536))],
    ['custom value exceeds 65535',`<k:customFilters><k:customFilter val="${'v'.repeat(65536)}"/></k:customFilters>`],
  ])reject(label,book(form),xsd);
  for(const [label,condition,extra='',xsd] of [
    ['missing ref','richSortKey="A"','',true],
    ['outside sort state','ref="E5:E8"'],
    ['multiple columns','ref="A5:B8"'],
    ['multiple rows','ref="B5:B8"','columnSort="true"'],
    ['oversized sort key',`ref="B5:B8" richSortKey="${'k'.repeat(256)}"`],
    ['dxf on value','ref="B5:B8" dxfId="1"'],
    ['icon on color','ref="B5:B8" sortBy="cellColor" iconSet="3Stars"'],
    ['icon index outside set','ref="B5:B8" sortBy="icon" iconSet="3Stars" iconId="3"'],
    ['unknown icon set','ref="B5:B8" sortBy="icon" iconSet="2Stars"','',true],
    ['invalid unsigned id','ref="B5:B8" sortBy="icon" iconId="-1"','',true],
  ])reject(label,book(sample,sort(condition,extra)),xsd);
  for(const [label,from,to] of [
    ['wrong filter URI',filterId,sortId],['wrong sort URI',sortId,'urn:elsewhere'],
    ['wrong namespace',ns,'urn:different'],['wrong root','<k:richSortCondition','<k:other']
  ]){
    const pkg=book();pkg[page]=xml(text(pkg[page]).replace(from,to));reject(label,pkg);
  }
});
test('S-G084 unrelated descendant with identical QName retains opaque reference guard',t=>{
  const pkg=book();
  pkg[page]=xml(text(pkg[page]).replace('</worksheet>',`<extLst><ext uri="urn:unknown"><k:richSortCondition xmlns:k="${ns}" ref="C6:C7"/></ext></extLst></worksheet>`));
  const s=start(t,pkg);
  assert.throws(()=>s.apply({kind:'sheet.insertRows',sheetId,beforeRow:5,count:1}),error=>error.code==='XLSX_OPAQUE_REFERENCE');
  assert.equal(details(s)[1].reference,'B5:B8');
});

test('S-G084 namespaced look-alike attributes remain foreign, including on a recognized owner',t=>{
  const pkg=book(sample,sort('xmlns:f="urn:outside" f:ref="Z40:Z41" ref="B5:B8" f:richSortKey="Outside" richSortKey="Berth code"'));
  const s=start(t,pkg),before=s.ast();
  const key=details(s)[1];
  assert.equal(key.reference,'B5:B8');assert.equal(key.richSortKey,'Berth code');
  assert.throws(()=>s.apply({kind:'sheet.insertRows',sheetId,beforeRow:6,count:1}),error=>{
    assert.equal(error.code,'XLSX_OPAQUE_REFERENCE');assert.equal(error.binding.range,'Z40:Z41');
    assert.equal(error.binding.namespace,'urn:outside');return true;
  });
  assert.equal(s.ast(),before);
  s.apply({kind:'sheet.insertRows',sheetId,beforeRow:43,count:1});
  for(const mode of ['incremental','full']){
    const part=text(unzipSync(s.compile({mode}).bytes)[page]);
    assert.match(part,/f:ref="Z40:Z41"/);assert.match(part,/f:richSortKey="Outside"/);
  }
});
test('S-G083 prefixed foreign attributes cannot redirect an edit to the rich column',t=>{
  const pkg=book();
  pkg[page]=xml(text(pkg[page]).replace('<autoFilter ref="A4:D8"','<autoFilter xmlns:f="urn:outside" f:ref="E40:H41" ref="$A$4:$D$8"')
    .replace('<filterColumn colId="1"','<filterColumn f:colId="0" colId="1"'));
  const s=start(t,pkg);
  s.apply(trigger);
  for(const mode of ['incremental','full']){
    const bytes=s.compile({mode}).bytes;
    const part=text(unzipSync(bytes)[page]);assert.ok(part.includes(filterId));assert.match(part,/f:colId="0"/);
    const copy=open('external.xlsx',bytes,{preview:false});
    try{
      assert.deepEqual(details(copy).map(d=>d.kind),['richFilterColumn','richSortCondition']);
      assert.deepEqual(grid(copy).autoFilter.columns.map(column=>[column.columnId,column.criteria.kind]),[[0,'custom'],[1,'rich']]);
    }finally{copy.close()}
  }
});
test('S-G083/084 partial shift cannot split a covered area, other columns and sheets are independent',t=>{
  const pkg=book(sample,sort('ref="$B$5:$B$8" richSortKey="Berth code"','','$A$5:$D$8'));
  pkg[page]=xml(text(pkg[page]).replace('<autoFilter ref="A4:D8"','<autoFilter ref="$A$4:$D$8"'));
  const s=start(t,pkg),before=s.ast();
  for(const [range,direction,kind]of [['B6','down','insertCells'],['A6','right','insertCells'],['C5','up','deleteCells']]){
    assert.throws(()=>s.apply({kind:'sheet.'+kind,sheetId,range,direction}),error=>
      error.code==='XLSX_OPAQUE_REFERENCE' || /split a rich/iu.test(error.message));
    assert.equal(s.ast(),before);
  }
  s.apply({kind:'sheet.insertCells',sheetId,range:'F6',direction:'down'});
  s.apply({kind:'sheet.insertRows',sheetId:first,beforeRow:5,count:1});
  s.apply({kind:'sheet.insertRows',sheetId,beforeRow:11,count:1});
  round(s,'disjoint edits and absolute key',doc=>{
    const [c,k]=details(doc);assert.equal(c.reference,'A4:D8');assert.equal(k.reference,'B5:B8');
    assert.equal(c.criteria.conditions[0].key,nested);
  });
  for(const mode of ['incremental','full']){
    const part=text(unzipSync(s.compile({mode}).bytes)[page]);
    for(const ref of ['$B$5:$B$8','$A$4:$D$8','$A$5:$D$8'])assert.ok(part.includes(`ref="${ref}"`));
  }
});
test('S-G083/084 external references and incomplete keys fail before any save',()=>{
  for(const condition of ['ref="[2]Other!B5:B8"','ref="Other!B5:B8"','xmlns:f="urn:other" f:ref="B5:B8"']){
    const pkg=book(sample,sort(condition));
    assert.throws(()=>validate(new Map(Object.entries(pkg))),/XLSX|reference/iu);
    results.rejected.push({invalidReference:condition});
  }
});
const base=runFiles.schema;
if(base)test('S-G083/084 independent MS-XLSX 5.20, 5.4 and ECMA base schema',()=>{
  const code=String.raw`
import sys,re,hashlib,json,collections
from lxml import etree as et
from pathlib import Path
base=Path(sys.argv[1])
data=(base/'ms-xlsx.txt').read_bytes()
ms=data.decode('utf-8')
assert '[MS-XLSX] - v20261118' in ms
ms=re.sub(r'\f\d+ / 437\s+\[MS-XLSX\] - v20261118\s+Excel .*?Release: November 18, 2026\s+', '',ms,flags=re.S)
x='http://schemas.openxmlformats.org/spreadsheetml/2006/main'
x14='http://schemas.microsoft.com/office/spreadsheetml/2009/9/main'
r2='http://schemas.microsoft.com/office/spreadsheetml/2017/richdata2'
xs='http://www.w3.org/2001/XMLSchema'
legacy=et.parse(str(base/'schema4'/'sml.xsd')).getroot()
for item in et.parse(str(base/'schema4'/'shared-commonSimpleTypes.xsd')).getroot():
 if item.get('name')=='ST_Xstring':legacy.append(item)
for name,kind in [('autoFilter','CT_AutoFilter'),('sortState','CT_SortState')]:
 legacy.append(et.Element('{'+xs+'}element',name=name,type=kind))
parts={'urn:sml':et.tostring(legacy)}
class Resolver(et.Resolver):
 def resolve(self,url,public,ctx):
  if url not in parts:
   local=base/'schema4'/Path(url).name
   assert local.suffix=='.xsd' and local.is_file(),url
   parts[url]=local.read_bytes()
  return self.resolve_string(parts[url],ctx)
parser=et.XMLParser(resolve_entities=False,no_network=True)
parser.resolvers.add(Resolver())
def subset(ns,keep,imports):
 body=re.search(r'<xsd:schema\b[^>]*targetNamespace="'+re.escape(ns)+r'"[^>]*>.*?</xsd:schema>',ms,re.S).group()
 root=et.fromstring(body.encode(),parser)
 for item in list(root):
  if item.get('name') not in keep:root.remove(item)
 assert sorted(keep)==sorted(item.get('name') for item in root)
 for dep in imports:root.insert(0,et.Element('{'+xs+'}import',namespace=dep,schemaLocation='urn:sml' if dep==x else dep))
 return et.tostring(root)
parts[x14]=subset(x14,['CT_SortCondition','ST_IconSetType'],[x])
raw=subset(r2,['filterColumn','richSortCondition','CT_RichFilterColumn','CT_RichFilters','CT_RichFilter','ST_RichFilterKey',
 'CT_RichDateGroupItem','CT_DynamicRichFilter','CT_RichTop10','CT_CustomRichFilters','CT_CustomRichFilter','CT_RichSortCondition'],[x14,x])
validator=et.XMLSchema(et.fromstring(raw,parser))
stats=collections.Counter()
failures=[]
for label,saved,ok in json.load(sys.stdin):
 root=et.fromstring(saved.encode(),parser)
 caught=False
 for ns,keys in [(x,['autoFilter','sortState']),(r2,['filterColumn','richSortCondition'])]:
  for name in keys:
   for node in root.iter('{'+ns+'}'+name):
    if validator.validate(node):
     if ok:stats[name if ns==r2 else 'x:'+name]+=1
    elif ok:raise AssertionError((label,name,validator.error_log))
    elif ns==r2:caught=True
 if not ok:
  assert caught,label
  failures.append(label)
print(json.dumps({'passed':stats,'rejected':failures,'sourceSha256':hashlib.sha256(data).hexdigest(),
 'schemaSha256':hashlib.sha256(raw+b''.join(parts.values())).hexdigest()}))
`;
  const result=spawnSync(python,['-c',code,base],{encoding:'utf8',input:JSON.stringify(schemaInput),maxBuffer:16*1024*1024});
  assert.equal(result.status,0,result.stderr);
  results.xsd=JSON.parse(result.stdout);
  assert.equal(results.xsd.rejected.length,10);
  assert.equal(results.xsd.passed.filterColumn,34);
  assert.equal(results.xsd.passed.richSortCondition,22);
});
