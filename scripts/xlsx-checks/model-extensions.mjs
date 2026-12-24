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
import {test,after} from 'node:test';
import {createHash} from 'node:crypto';
import {readFileSync,writeFileSync} from 'node:fs';
import {Socket} from 'node:net';
import {join,resolve} from 'node:path';
import processTools from 'node:child_process';
import {strFromU8 as text,strToU8 as xml,unzipSync,zipSync} from 'fflate';
import {assembleWorkbookReport,reportParts,source as reportFile} from '../xlsx-workbook-report-fixture.mjs';

const runFiles=xlsxSchemaCheck('model-extensions', { iso: true });
const {validateXlsxPackageForSave:validate}=await xlsxPart('spreadsheet/validation.js');
const home=runFiles.fixtures;
const hash=b=>createHash('sha256').update(b).digest('hex');
const read=file=>readFileSync(join(home,file));
const modelFile='xlsx-73-harbor-analysis-and-model.xlsx',strictFile='xlsx-39-strict-calibration-schema.xlsx';
const {wb,cube,conn,olap}=reportParts,modelData='xl/model/field-student-model.data';
const x='http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const prefix='http://schemas.microsoft.com/office/spreadsheetml/';
const x15=prefix+'2010/11/main',time=prefix+'2014/11/main';
const cacheUri='{4F2E5C28-24EA-4EB8-9CBF-B6C8F9C3D259}',modelUri='{FCE2AD5D-F65C-4FA6-A056-5C36A1767C68}';
const timeUri='{9835A34E-60A6-4A7C-AAB8-D5F71C897F49}',connUri='{DE250136-89BD-433C-8126-D09CA5730AF9}';
const kinds=['workbook-data-model','model-table','model-relationship','model-time-grouping','model-time-column','pivot-cached-unique-name'];
const levels=['years','quarters','monthsindex','months','daysindex','days','hours','minutes','seconds'];
const info={sources:{},records:[],compiled:[],rejected:[],cases:[]},schema=[];
const parts=file=>unzipSync(read(file));
const pack=pkg=>zipSync(pkg,{mtime:new Date(2026,11,16)});
const verify=pkg=>validate(new Map(Object.entries(pkg)));
const readAst=book=>book.ast().workbook.extensions.sources?.items.filter(item=>kinds.includes(item.kind))??[];
function collect(book,scope='extensions'){
  const items=[];let offset=0;
  for(;;){
    const page=book.readWorkbookView({view:'xlsx-agent-ast',selector:{scope,limit:7,offset}}).xlsx;
    items.push(...page.items);
    if(page.nextOffset===undefined)return items;
    assert.ok(page.nextOffset>offset);
    offset=page.nextOffset;
  }
}
const agent=book=>collect(book).filter(row=>kinds.includes(row.kind));
const issues=book=>collect(book,'diagnostics').filter(row=>row.code==='XLSX_SOURCE_EXTENSION');
function replace(pkg,key,from,to){
  const old=text(pkg[key]),edited=old.replace(from,to);
  assert.notEqual(old,edited,key+' '+from);
  pkg[key]=xml(edited);
}
function testLocal(title,work){
  test(title,t=>{
    const stop=()=>{throw Error('offline only')};
    const hooks=[t.mock.method(Socket.prototype,'connect',stop),t.mock.method(globalThis,'fetch',stop)];
    for(const method of ['spawn','spawnSync','exec','execSync','execFile','execFileSync','fork'])
      hooks.push(t.mock.method(processTools,method,stop));
    work(t);
    for(const h of hooks)assert.equal(h.mock.callCount(),0);
    info.cases.push(title);
  });
}
after(()=>{writeFileSync(runFiles.reportFile,JSON.stringify(info,null,2)+'\n')});
const shared='<sharedItems count="2"><s v="East"/><s v="North"/></sharedItems>';
const mdx='<m:cachedUniqueName index="1" name="[Region].&amp;[North]"/>'+
  '<m:cachedUniqueName index="0" name="[Region].&amp;[East_x0020_A]"/>';
const names='<extLst><ext uri="'+cacheUri+'"><m:cachedUniqueNames xmlns:m="'+x15+'">'+mdx+'</m:cachedUniqueNames></ext></extLst>';
const modelConnection='<extLst><ext uri="'+connUri+'"><m:connection xmlns:m="'+x15+'" model="true" id=""/></ext></extLst>';
const groupRows=levels.map((type,index)=>'<g:calculatedTimeColumn columnName="Part '+index+'" columnId="Column-'+index+
  '" contentType="'+type+'" isSelected="'+['1','false','true','0'][index%4]+'"/>').join('');
const group='<g:modelTimeGrouping tableName="Daily logs" columnName="Date" columnId="Date-1">'+groupRows+'</g:modelTimeGrouping>';
const timeList='<m:extLst><s:ext xmlns:s="'+x+'" uri="'+timeUri+'"><g:modelTimeGroupings xmlns:g="'+time+'">'+group+
  '</g:modelTimeGroupings></s:ext></m:extLst>';
const relationship='<m:modelRelationship fromTable="Daily logs" fromColumn="Key" toTable="Stations" toColumn="Id"/>';
const relations='<m:modelRelationships>'+relationship+'</m:modelRelationships>';
function tables(connection){
  return '<m:modelTables><m:modelTable id="Logs_x0020_1" name="Daily_x0020_logs" connection="'+connection+'"/>'+
    '<m:modelTable id="Sites" name="Stations" connection="'+connection+'"/></m:modelTables>';
}
function addModel(pkg,content,attributes=''){
  const node='<x:ext uri="'+modelUri+'"><m:dataModel xmlns:m="'+x15+'"'+attributes+'>'+content+'</m:dataModel></x:ext>';
  if(text(pkg[wb]).includes('</x:extLst>'))replace(pkg,wb,'</x:extLst>',node+'</x:extLst>');
  else replace(pkg,wb,'</x:workbook>','<x:extLst>'+node+'</x:extLst></x:workbook>');
  return pkg;
}
function combined(){
  const pkg=assembleWorkbookReport(parts(reportFile));
  replace(pkg,conn,'</connection>',modelConnection+'</connection>');
  replace(pkg,cube,'<cacheField name="Region"/>','<cacheField name="Region">'+shared+names+'</cacheField>');
  return addModel(pkg,tables('Offline cube')+relations+timeList);
}
function record(label,pkg){
  for(const part of [wb,cube])if(pkg[part])schema.push([label+' '+part,text(pkg[part]),true]);
}
const sample=(name,pkg)=>open(name,pack(pkg),{preview:false});
function round(t,file,label,pkg,protectedParts,check){
  const book=sample(file,pkg);t.after(()=>book.close());
  verify(pkg);
  const expected=readAst(book);
  check(expected);
  info.records.push({label,expected});
  record(label,pkg);
  const inspect=target=>{
    assert.deepEqual(readAst(target),expected);
    const rows=agent(target);
    assert.equal(rows.length,expected.length);
    for(const [index,{readOnly,execution,network,...row}] of rows.entries()){
      assert.deepEqual([readOnly,execution,network],[true,'blocked',false]);
      assert.deepEqual(row,expected[index]);
    }
    assert.doesNotMatch(JSON.stringify(rows),/Initial Catalog|Provider=|SELECT \*|SECRET/u);
    assert.deepEqual(issues(target),[]);
  };
  inspect(book);
  const sheetId=book.ast().workbook.sheets[file===strictFile?1:0].id;
  book.apply({kind:'sheet.setTypedCell',sheetId,cell:'AA22',content:{kind:'number',value:35}});
  inspect(book);book.undo();inspect(book);book.redo();inspect(book);
  for(const mode of ['incremental','full']){
    const compiled=book.compile({mode}),saved=compiled.bytes,out=unzipSync(saved);
    if(mode==='incremental')assert.deepEqual(compiled.report.unplanned,[]);
    verify(out);
    record(label+' '+mode,out);
    const reopened=open(file,saved,{preview:false});
    try{
      inspect(reopened);
      assert.equal(reopened.readWorkbookView({view:'xlsx-agent-ast',selector:{scope:'cell',sheetId,cell:'AA22'}}).xlsx.cell.value,35);
    }finally{reopened.close()}
    const preserved={};
    for(const part of protectedParts){
      if(part===wb){
        // An ordinary write can update calcPr. Keep the complete extLst identical.
        const list=z=>text(z[wb]).match(/<x:extLst>[\s\S]*?<\/x:extLst>/u)?.[0];
        assert.ok(list(pkg));
        assert.equal(list(out),list(pkg));
        preserved[wb+'#extLst']=hash(list(out));
        continue;
      }
      assert.equal(hash(out[part]),hash(pkg[part]),part);
      preserved[part]=hash(out[part]);
    }
    info.compiled.push({label,mode,sha256:hash(saved),workbookChanged:hash(out[wb])!==hash(pkg[wb]),preserved});
  }
}
testLocal('S-G061/062/071 source packages contain none of these three declarations',t=>{
  for(const file of [strictFile,reportFile,modelFile]){
    const bytes=read(file),book=open(file,bytes,{preview:false});
    t.after(()=>book.close());
    assert.deepEqual(readAst(book),[]);
    assert.deepEqual(agent(book),[]);
    assert.equal(hash(book.serialize()),hash(bytes));
    info.sources[file]=hash(bytes);
  }
});
function inspectTables(rows,id){
  const header=rows.find(r=>r.kind==='workbook-data-model');
  assert.deepEqual([header.tableCount,header.relationshipCount,header.groupCount,header.columnCount],[2,1,1,9]);
  const all=key=>rows.filter(r=>r.kind===key);
  assert.deepEqual(all('model-table').map(r=>[r.tableId,r.name,r.connectionId]),[['Logs 1','Daily logs',id],['Sites','Stations',id]]);
  const [rel]=all('model-relationship');
  assert.deepEqual([rel.fromTableId,rel.fromColumn,rel.toTableId,rel.toColumn],['Logs 1','Key','Sites','Id']);
  const [source]=all('model-time-grouping');
  assert.deepEqual([source.columnId,source.tableId,source.columnCount],['Date-1','Logs 1',9]);
  assert.deepEqual(all('model-time-column').map(c=>[c.columnId,c.contentType,c.isSelected]),
    levels.map((v,i)=>['Column-'+i,v,i%2===0]));
  return header;
}
testLocal('S-G061/062/071 derived OLAP report maps cached names by index and the model by table and connection',t=>{
  round(t,reportFile,'report',combined(),[wb,cube,olap,conn],rows=>{
    const header=inspectTables(rows,24);
    assert.deepEqual([header.minVersionLoad,header.explicitVersion],[5,false]);
    assert.deepEqual(rows.filter(r=>r.kind==='pivot-cached-unique-name').map(r=>
      [r.cacheId,r.connectionId,r.fieldIndex,r.fieldName,r.index,r.itemCount,r.name]),
      [[904,24,0,'Region',1,2,'[Region].&[North]'],[904,24,0,'Region',0,2,'[Region].&[East A]']]);
  });
});
testLocal('S-G062/071 derived model retains independent model binary and explicit version',t=>{
  const pkg=addModel(parts(modelFile),tables('Query - SoundingStations')+relations+timeList,' minVersionLoad="255"');
  round(t,modelFile,'opaque model',pkg,[wb,modelData,'xl/station-connections.xml'],rows=>{
    const header=inspectTables(rows,19);
    assert.deepEqual([header.minVersionLoad,header.explicitVersion],[255,true]);
  });
});
testLocal('S-G062/071 Strict host uses the original SpreadsheetML extension type without inventing absent tables',t=>{
  const pkg=addModel(parts(strictFile),relations+timeList,' minVersionLoad="5"');
  round(t,strictFile,'strict',pkg,[wb],rows=>{
    assert.equal(rows.find(r=>r.kind==='workbook-data-model').tableCount,0);
    assert.equal(rows.find(r=>r.kind==='model-time-grouping').tableId,undefined);
  });
});

testLocal('S-G062 empty model, unknown extensions, partial metadata and distinct model identity',t=>{
  const unknown='<m:extLst><s:ext xmlns:s="'+x+'" uri="urn:private"><v:item xmlns:v="urn:opaque">'+
    '<g:modelTimeGroupings xmlns:g="'+time+'"/></v:item></s:ext></m:extLst>';
  for(const value of ['',unknown,tables('Query - SoundingStations'),relations]){
    const pkg=addModel(parts(modelFile),value);
    verify(pkg);
    const book=sample(modelFile,pkg);t.after(()=>book.close());
    assert.deepEqual(issues(book),[]);
    const summary=agent(book).find(item=>item.kind==='workbook-data-model');
    assert.ok(summary);
    assert.equal(summary.groupCount,0);
    assert.equal(summary.tableCount,value.startsWith('<m:modelTables')?2:0);
  }
});
testLocal('S-G061 code point limits, omitted optional count, cache identity and bounded Agent response',t=>{
  const pkg=combined();
  const name='K'.repeat(65534)+'🗂';
  replace(pkg,cube,'[Region].&amp;[North]',name);
  replace(pkg,cube,'sharedItems count="2"','sharedItems');
  replace(pkg,olap,'<cacheField name="Region"/>','<cacheField name="Region">'+shared+names+'</cacheField>');
  replace(pkg,olap,'[Region].&amp;[North]','[Region].&amp;[_x005F_x0041_]');
  verify(pkg);
  const book=sample(reportFile,pkg);t.after(()=>book.close());
  const namesOf=items=>items.filter(i=>i.kind==='pivot-cached-unique-name'&&i.index===1);
  const expected=namesOf(readAst(book));
  assert.equal(expected.length,2);
  assert.equal(expected.find(i=>i.cacheId===904).name,name);
  assert.equal(expected.find(i=>i.cacheId===903).name,'[Region].&[_x0041_]');
  const clipped=namesOf(agent(book)).find(i=>i.cacheId===904);
  assert.ok(clipped.truncated);
  assert.equal(clipped.name,'K'.repeat(1024)+'…');
  info.boundary={codePoints:65535,agentLength:clipped.name.length,cacheIds:expected.map(i=>i.cacheId)};
  record('boundary',pkg);
  schema.push(['boundary '+olap,text(pkg[olap]),true]);
});
const badCases=[
  ['G061 wrong URI',cube,cacheUri,'urn:incorrect'],
  ['G061 wrong child namespace',cube,'xmlns:m="'+x15+'"','xmlns:m="urn:unknown"'],
  ['G061 invalid parent alias',cube,'<m:cachedUniqueNames ','<m:cachedUniqueNames extra="x" ',true],
  ['G061 missing items',cube,mdx,'',true],
  ['G061 wrong item name',cube,'<m:cachedUniqueName index="1"','<m:other index="1"',true],
  ['G061 missing index',cube,'index="1" name="[Region]','name="[Region]',true],
  ['G061 missing name',cube,' name="[Region].&amp;[North]"','',true],
  ['G061 negative',cube,'index="1" name="[Region]','index="-1" name="[Region]',true],
  ['G061 uint overflow',cube,'index="1" name="[Region]','index="4294967296" name="[Region]',true],
  ['G061 index equals size',cube,'index="1" name="[Region]','index="2" name="[Region]'],
  ['G061 repeated numeric index',cube,'index="0" name="[Region]','index="+01" name="[Region]'],
  ['G061 over 65535',cube,'[Region].&amp;[North]','Q'.repeat(65536)],
  ['G061 no cache item set',cube,shared,''],
  ['G061 fake shared item',cube,'<s v="North"/>','<s xmlns="urn:unrelated" v="North"/>'],
  ['G061 stale shared count',cube,'sharedItems count="2"','sharedItems count="9"'],
  ['G061 duplicate list',cube,names,names+names],
  ['G061 duplicate declaration',cube,names,(names+names).replace('</extLst><extLst>','')],
  ['G061 wrong source type',cube,'type="external"','type="worksheet"'],
  ['G061 misplaced on cacheSource',cube,'connectionId="24"/>','connectionId="24">'+names+'</cacheSource>'],
  ['G061 no model flag',conn,'model="true"','model="false"'],
  ['G061 no connection extension',conn,modelConnection,''],
  ['G061 wrong connection association',conn,'</connections>','<connection id="25" name="Other" type="5" refreshedVersion="6">'+modelConnection+'</connection></connections>'],
  ['G061 at root',cube,'</pivotCacheDefinition>','<m:cachedUniqueNames xmlns:m="'+x15+'">'+mdx+'</m:cachedUniqueNames></pivotCacheDefinition>'],
  ['G062 wrong URI',wb,modelUri,'urn:invalid'],
  ['G062 mixed namespace',wb,'<m:modelTable id','<x:modelTable id',true],
  ['G062 duplicate tables',wb,'</m:modelTables>','</m:modelTables>'+tables('Offline cube'),true],
  ['G062 reversed collections',wb,tables('Offline cube')+relations,relations+tables('Offline cube'),true],
  ['G062 no tables in collection',wb,tables('Offline cube'),'<m:modelTables/>',true],
  ['G062 no relationships in collection',wb,relationship,'',true],
  ['G062 version below 5',wb,'<m:dataModel ','<m:dataModel minVersionLoad="4" '],
  ['G062 version overflow',wb,'<m:dataModel ','<m:dataModel minVersionLoad="256" ',true],
  ['G062 missing table identifier',wb,'id="Sites"','',true],
  ['G062 duplicate decoded id',wb,'id="Sites"','id="Logs 1"'],
  ['G062 connection missing',wb,'connection="Offline cube"','connection="Lost"'],
  ['G062 ambiguous connections',conn,'</connections>','<connection id="25" name="Offline cube" type="5" refreshedVersion="6"/></connections>'],
  ['G062 deleted connection',conn,'name="Offline cube"','name="Offline cube" deleted="1"'],
  ['G062 missing destination column',wb,'toColumn="Id"','',true],
  ['G062 unknown relationship end',wb,'toTable="Stations"','toTable="Missing"'],
  ['G062 ambiguous relationship end',wb,'name="Stations"','name="Daily logs"'],
  ['G071 wrong URI',wb,timeUri,'urn:invalid'],
  ['G071 wrong extension namespace',wb,'xmlns:s="'+x+'"','xmlns:s="'+x15+'"',true],
  ['G071 misplaced on workbook',wb,'</x:extLst>','<x:ext uri="'+timeUri+'"><g:modelTimeGroupings xmlns:g="'+time+'">'+group+'</g:modelTimeGroupings></x:ext></x:extLst>'],
  ['G071 uppercase root',wb,/<(\/?)g:modelTimeGroupings/gu,'<$1g:ModelTimeGroupings'],
  ['G071 missing group',wb,group,'',true],
  ['G071 missing columns',wb,groupRows,'',true],
  ['G071 absent grouping identity',wb,'columnId="Date-1"','',true],
  ['G071 absent grouping label',wb,'columnName="Date"','',true],
  ['G071 missing model table',wb,'tableName="Daily logs"','tableName="Unknown"'],
  ['G071 absent calculated identity',wb,'columnId="Column-0"','',true],
  ['G071 missing selected',wb,'isSelected="1"','',true],
  ['G071 invalid selected',wb,'isSelected="1"','isSelected="on"',true],
  ['G071 invalid type',wb,'contentType="monthsindex"','contentType="monthIndex"',true],
  ['G071 duplicate collection',wb,timeList,timeList+timeList,true],
];
for(const [label,key,from,to,xsd] of badCases)testLocal(label,t=>{
  const pkg=combined();
  if(label==='G061 wrong connection association')replace(pkg,conn,'model="true"','model="false"');
  replace(pkg,key,from,to);
  if(label==='G061 stale shared count'||label==='G061 duplicate list'){
    const mismatch=label==='G061 duplicate list'?/duplicate extLst/u:/pivot cache field 1 shared items count 9 does not match 2/u;
    assert.throws(()=>verify(pkg),mismatch);
    assert.throws(()=>sample(reportFile,pkg),mismatch);
    info.rejected.push({label,openBlocked:true,part:key,reason:mismatch.source});
    return;
  }
  assert.throws(()=>verify(pkg),/model|cachedUniqueName|source extension|connection|cache|extension list|duplicate extLst/iu);
  const book=sample(reportFile,pkg);t.after(()=>book.close());
  const found=issues(book);
  assert.ok(found.length,label);
  const preserved=unzipSync(book.serialize());
  assert.equal(hash(preserved[key]),hash(pkg[key]));
  info.rejected.push({label,diagnostics:found.map(({partPath,reason})=>({part:partPath,reason}))});
  if(xsd)schema.push([label,text(pkg[key]),false]);
});

const standards=runFiles.schema;
if(standards)test('S-G061/062/071 sample inventory and independent MS-XLSX schemas with both editions of cache fields',()=>{
  const run=String.raw`
import sys,re,json,hashlib,collections,zipfile
from pathlib import Path
from lxml import etree as et
base=Path(sys.argv[1])
home=Path(sys.argv[2])
data=(base/'ms-xlsx.txt').read_bytes()
ms=data.decode()
assert '[MS-XLSX] - v20261118' in ms
ms=re.sub(r'\f\d+ / 437\s+\[MS-XLSX\] - v20261118\s+Excel .*?Release: November 18, 2026\s+', '',ms,flags=re.S)
prefix='http://schemas.microsoft.com/office/spreadsheetml/'
x15=prefix+'2010/11/main'
x16=prefix+'2014/11/main'
sml='http://schemas.openxmlformats.org/spreadsheetml/2006/main'
xs='http://www.w3.org/2001/XMLSchema'
names={'{'+x15+'}dataModel','{'+x15+'}cachedUniqueNames','{'+x16+'}modelTimeGroupings'}
def sha(raw):return hashlib.sha256(raw).hexdigest()
def subset(namespace,keys):
 source=re.search(r'<xsd:schema\b[^>]*targetNamespace="'+re.escape(namespace)+r'"[^>]*>.*?</xsd:schema>',ms,re.S).group()
 root=et.fromstring(source.encode())
 for child in list(root):
  if child.get('name') not in keys:root.remove(child)
 assert len(root)==len(keys)
 root.insert(0,et.Element('{'+xs+'}import',namespace=sml,schemaLocation='urn:base'))
 return et.tostring(root)
model=subset(x15,['cachedUniqueNames','CT_CachedUniqueNames','CT_CachedUniqueName',
 'dataModel','CT_DataModel','CT_ModelTables','CT_ModelTable','CT_ModelRelationships','CT_ModelRelationship'])
time=subset(x16,['modelTimeGroupings','CT_ModelTimeGroupings','CT_ModelTimeGrouping','CT_CalculatedTimeColumn',
 'ST_ModelTimeGroupingContentType'])
legacy=et.parse(str(base/'schema4'/'sml.xsd')).getroot()
for child in list(legacy):
 if child.get('name') not in ['CT_ExtensionList','EG_ExtensionList','CT_Extension']:legacy.remove(child)
for item in et.parse(str(base/'schema4'/'shared-commonSimpleTypes.xsd')).getroot():
 if item.get('name')=='ST_Xstring':legacy.append(item)
class Resolve(et.Resolver):
 def resolve(self,url,public,ctx):
  assert url=='urn:base'
  return self.resolve_string(et.tostring(legacy),ctx)
parser=et.XMLParser(resolve_entities=False,no_network=True)
parser.resolvers.add(Resolve())
schemas={x15:et.XMLSchema(et.fromstring(model,parser)),x16:et.XMLSchema(et.fromstring(time,parser))}
valid=collections.Counter()
rejected={}
request=json.load(sys.stdin)
baseline=set(request['baseline'])
for label,raw,expect in request['schema']:
 found=[node for node in et.fromstring(raw.encode()).iter() if node.tag in names]
 assert found,label
 failures=[]
 for node in found:
  typ=et.QName(node)
  schema=schemas[typ.namespace]
  if not schema.validate(node):failures.append(typ.localname)
  elif expect:valid[typ.localname]+=1
 if expect:assert not failures,(label,failures)
 else:
  assert failures,label
  rejected[label]=failures
published={}
for tag,path in [('base',base),('2026',Path(sys.argv[3]))]:
 for edition in ('schema1','schema4'):
  file=path/edition/'sml.xsd'
  if tag=='2026' and not file.is_file():continue
  root=et.parse(str(file)).getroot()
  def members(name):
   node=root.find('{'+xs+'}complexType[@name="'+name+'"]')
   return {child.get('name'):child.get('type') for child in node.iter('{'+xs+'}element')}
  cache=members('CT_CacheField')
  pivot=members('CT_PivotField')
  assert cache['sharedItems']=='CT_SharedItems' and 'CT_Items' not in cache.values()
  assert pivot['items']=='CT_Items'
  published[tag+'/'+edition]=dict(sha256=sha(file.read_bytes()),cache=cache,pivotItems=pivot['items'])
files=collections.Counter()
additions=[]
hits={key:[] for key in sorted(names)}
encrypted=[]
for file in sorted(home.iterdir()):
 if not file.is_file() or file.suffix.lower() not in ['.xlsx','.xlsm','.xltm','.xltx']:continue
 if not zipfile.is_zipfile(file):
  encrypted.append(file.name)
  continue
 files[file.suffix.lower()]+=1
 if file.name not in baseline:additions.append(file.name)
 with zipfile.ZipFile(file) as pkg:
  for part in pkg.namelist():
   data_part=pkg.read(part)
   if not any(k.encode(codec) in data_part for k in ['cachedUniqueNames','dataModel','modelTimeGroupings'] for codec in ['utf-8','utf-16le','utf-16be']):continue
   if not data_part.lstrip().startswith((b'<',b'\xef\xbb\xbf',b'\xff\xfe',b'\xfe\xff',b'\0<')):continue
   for node in et.fromstring(data_part,et.XMLParser(resolve_entities=False,no_network=True)).iter():
    if node.tag in names:hits[node.tag].append([file.name,part])
print(json.dumps(dict(msSha256=sha(data),schemaSha256={'5.3':sha(model),'5.10':sha(time)},valid=valid,
 rejected=rejected,cacheSchemas=published,files=files,additionalFixtures=additions,encrypted=encrypted,hits=hits)))
`;
  const checked=processTools.spawnSync(process.env.MOKREW_XMLSCHEMA_PYTHON??'python3',
    ['-c',run,standards,home,runFiles.iso],
    {encoding:'utf8',input:JSON.stringify({schema,baseline:[...xlsxFixtureBaseline(home)]}),maxBuffer:5_000_000});
  assert.equal(checked.status,0,checked.stderr);
  info.xsd=JSON.parse(checked.stdout);
  assert.equal(Object.values(info.xsd.files).reduce((a,b)=>a+b,0)-info.xsd.additionalFixtures.length,173);
  assert.equal(Object.values(info.xsd.hits).flat().length,0);
});
