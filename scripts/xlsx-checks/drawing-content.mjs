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

const runFiles=xlsxSchemaCheck('drawing-content');
const {validateXlsxPackageForSave:validate}=await xlsxPart('spreadsheet/validation.js');
const home=runFiles.fixtures;

const name='xlsx-59-harbor-archive-objects.xlsm',raw=readFileSync(join(home,name));
const drawing='xl/drawings/archive.xml',rels='xl/drawings/_rels/archive.xml.rels',ink='xl/ink/field-mark.ink';
const prefix='http://schemas.microsoft.com/office/',xdr=prefix+'excel/2010/spreadsheetDrawing';
const a14=prefix+'drawing/2010/main',fallback='xl/media/ink-fallback.png';
const hash=bytes=>createHash('sha256').update(bytes).digest('hex');
const results={name,sha256:hash(raw),outputs:[],invalid:[]},xsd=[];
after(()=>{writeFileSync(runFiles.reportFile,JSON.stringify(results,null,2)+'\n')});
const choice='<mc:Choice xmlns:d="'+xdr+'" xmlns:a14="'+a14+'" Requires="d">';
const minimal='<d:contentPart r:id="rFieldInk"/>';
const body='<d:contentPart r:id="rFieldInk" bwMode="grayWhite">'+
  '<d:nvContentPartPr><d:cNvPr id="7" name="Ink"/><d:cNvContentPartPr isComment="false">'+
  '<a14:cpLocks noMove="1" noResize="true"/></d:cNvContentPartPr></d:nvContentPartPr>'+
  '<d:nvPr fPublished="true" macro="NeverExecute"/>'+
  '<d:xfrm rot="-1800000" flipH="true"><a:off x="-12700" y="1pt"/><a:ext cx="21400" cy="23000"/></d:xfrm>'+
  '<d:extLst><a:ext uri="urn:test"><keep xmlns="urn:inert"/></a:ext></d:extLst></d:contentPart>';
function replace(pkg,key,old,value){
  const before=text(pkg[key]),after=before.replace(old,value);
  assert.notEqual(before,after);pkg[key]=xml(after);
}
function fixture(markup){
  const pkg=unzipSync(raw);
  replace(pkg,drawing,'<mc:Choice Requires="ink"><xdr:contentPart r:id="rFieldInk"/>',choice+markup);
  return pkg;
}
const query=(book,scope)=>book.readWorkbookView({view:'xlsx-agent-ast',selector:{scope,limit:100}}).xlsx.items;
for(const [label,markup] of [['minimal',minimal],['properties',body]])test('S-G070 retained drawing '+label,t=>{
  const pkg=fixture(markup),bytes=zipSync(pkg);
  const expected={namespaceUri:xdr,bwMode:'auto',extensionCount:0};
  if(markup===body)Object.assign(expected,{bwMode:'grayWhite',extensionCount:1,
    properties:{id:7,name:'Ink',hidden:false,isComment:false,locks:['noMove','noResize']},
    published:true,hasMacro:true,transform:{rotation:-1800000,flipH:true,flipV:false,x:-12700,y:12700,cx:21400,cy:23000}});
  const inspect=book=>{
    const records=query(book,'extensions').filter(row=>row.kind==='contentPart');
    assert.equal(records.length,1);
    const [item]=records;
    assert.deepEqual([item.sourcePart,item.relationshipId,item.partPath,item.rootName],[drawing,'rFieldInk',ink,'ink']);
    assert.equal(item.readOnly,true);
    assert.deepEqual(item.declarations,[expected]);
    const object=book.inspectPackage({view:'workbook-package',section:'objects'}).rows.find(row=>row.kind==='ink');
    assert.deepEqual([object?.id,object?.part,object?.fallback],['rFieldInk',ink,fallback]);
    assert.doesNotMatch(JSON.stringify(records),/NeverExecute/);
    assert.ok(!query(book,'diagnostics').some(i=>i.code==='XLSX_XML_STORAGE'));
  };
  const book=open(name,bytes,{preview:false});t.after(()=>book.close());
  inspect(book);
  assert.equal(hash(book.serialize()),hash(bytes));
  xsd.push([label,text(pkg[drawing]),true]);
  book.apply({kind:'sheet.setPrintSettings',sheetId:book.ast().workbook.sheets[0].id,printOptions:{gridLines:true}});
  inspect(book);
  for(const mode of ['incremental','full']){
    const saved=book.compile({mode}).bytes,parts=unzipSync(saved);
    validate(new Map(Object.entries(parts)));
    const protectedParts={};
    for(const path of [drawing,rels,ink,fallback]){
      assert.deepEqual(parts[path],pkg[path],path);
      protectedParts[path]=hash(parts[path]);
    }
    const again=open(name,saved,{preview:false});
    try{inspect(again)}finally{again.close()}
    results.outputs.push({label,mode,expected,sha256:hash(saved),protectedParts});
    xsd.push([label+' '+mode,text(parts[drawing]),true]);
  }
});
for(const [label,from,to,schema=true] of [
  ['missing relationship id','r:id="rFieldInk"',''],['unqualified id','r:id=','id='],
  ['bad black and white mode','grayWhite','translucent'],['missing name','name="Ink"',''],
  ['out of range drawing id','id="7"','id="4294967296"'],['missing cNvPr','<d:cNvPr id="7" name="Ink"/>',''],
  ['bad isComment','isComment="false"','isComment="on"'],['bad lock','noResize="true"','noResize="yes"'],
  ['bad published','fPublished="true"','fPublished="yes"'],['wrong child namespace','a:off','d:off'],
  ['duplicate nvPr','<d:nvPr','<d:nvPr/><d:nvPr'],['wrong order','</d:contentPart>','<d:xfrm/></d:contentPart>'],
  ['bad rotation','-1800000','-2147483649'],['bad coordinate','1pt','1vw'],['negative size','21400','-1'],
  ['missing uri','uri="urn:test"',''],['wrong relationship','rFieldInk','rInkFallback',false],
  ['missing target edge','rFieldInk','lost',false],
])test('S-G070 reject '+label,t=>{
  const pkg=fixture(body.replace(from,to));
  assert.notEqual(body,body.replace(from,to));
  if(schema)xsd.push([label,text(pkg[drawing]),false]);
  const book=open(name,zipSync(pkg),{preview:false});t.after(()=>book.close());
  const issue=query(book,'diagnostics').find(row=>row.code==='XLSX_XML_STORAGE');
  assert.ok(issue,label);
  assert.throws(()=>validate(new Map(Object.entries(pkg))),/contentPart|drawing|relationship/iu);
  results.invalid.push({label,issue});
});
test('S-G070 a missing drawing relationship cannot be repaired by a fallback picture',t=>{
  const pkg=fixture(body);
  replace(pkg,rels,/<Relationship Id="rFieldInk".*?\/>/u,'');
  const book=open(name,zipSync(pkg),{preview:false});t.after(()=>book.close());
  const issue=query(book,'diagnostics').find(row=>row.code==='XLSX_XML_STORAGE');
  assert.ok(issue);
  assert.throws(()=>validate(new Map(Object.entries(pkg))));
  results.invalid.push({label:'removed relationship',issue});
});

test('S-G070 independent MS-XLSX §5.8, MS-ODRAWXML 2010 properties and DrawingML schemas',()=>{
  const code=String.raw`
import re,json,hashlib,sys
from pathlib import Path
from lxml import etree as et
base=Path(sys.argv[1])
def read(name,version,pages):
 data=(base/(name+'.txt')).read_bytes()
 source=data.decode()
 assert version in source
 return re.sub(r'\f\d+ / '+str(pages)+r'\s+\['+name.upper()+r'\] - .+?Release: [^\n]+\n','',source,flags=re.S),hashlib.sha256(data).hexdigest()
ms,xhash=read('ms-xlsx','v20261118',437)
od,ohash=read('ms-odrawxml','v20261006',423)
prefix='http://schemas.microsoft.com/office/'
uri=prefix+'excel/2010/spreadsheetDrawing'
dml='http://schemas.openxmlformats.org/drawingml/2006/main'
urn=prefix+'drawing/2010/main'
def section(source,ns):
 return re.search(r'<xsd:schema\b[^>]*targetNamespace="'+re.escape(ns)+r'"[^>]*>.*?</xsd:schema>',source,re.S).group().encode()
root=section(ms,uri)
a14=et.fromstring(section(od,urn))
for child in list(a14):
 if child.get('name') not in ['CT_NonVisualInkContentPartProperties','CT_ContentPartLocking'] and child.get('schemaLocation')!='oartdocprop.xsd':a14.remove(child)
assert len(a14)==3
class Resolve(et.Resolver):
 def resolve(self,url,public,ctx):
  path=Path(url).name
  if path=='oart14docprop.xsd':return self.resolve_string(et.tostring(a14),ctx)
  if path==a14[0].get('schemaLocation') or path=='oartdocprop.xsd':path='dml-main.xsd'
  if path=='orel.xsd':path='shared-relationshipReference.xsd'
  assert path.endswith('.xsd')
  return self.resolve_string((base/'schema4'/path).read_bytes(),ctx)
parser=et.XMLParser(resolve_entities=False,no_network=True)
parser.resolvers.add(Resolve())
schema=et.XMLSchema(et.fromstring(root,parser))
results={}
for label,raw,expect in json.load(sys.stdin):
 item,=et.fromstring(raw.encode()).iter('{'+uri+'}contentPart')
 actual=schema.validate(item)
 assert actual==expect,(label,schema.error_log)
 results[label]=actual
print(json.dumps(dict(xlsx=xhash,odrawxml=ohash,schema=hashlib.sha256(root).hexdigest(),results=results)))
`;
  const result=spawnSync(process.env.MOKREW_XMLSCHEMA_PYTHON??'python3',['-c',code,runFiles.schema],
    {input:JSON.stringify(xsd),encoding:'utf8'});
  assert.equal(result.status,0,result.stderr);
  results.xsd=JSON.parse(result.stdout);
});
