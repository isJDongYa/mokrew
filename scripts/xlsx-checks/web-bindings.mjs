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
import { createXlsxDocumentSession as open, createEmptyXlsxDocumentSession as blank, xlsxPart, xlsxSchemaCheck } from '../xlsx-session.mjs';
import assert from 'node:assert/strict';
import {test,after} from 'node:test';
import {spawnSync} from 'node:child_process';
import { writeFileSync } from 'node:fs';
import {createHash} from 'node:crypto';
import {strFromU8 as text,strToU8 as xml,unzipSync,zipSync} from 'fflate';

const runFiles=xlsxSchemaCheck('web-bindings');
const {validateXlsxPackageForSave:validate}=await xlsxPart('spreadsheet/validation.js');
const home=runFiles.fixtures;

const result={accepted:[],rejected:[],roundTrips:[]},schema=[];
const page='xl/worksheets/sheet1.xml',sheetId='workbook:sheet:1';
const task='xl/webextensions/taskpanes.xml',taskLinks='xl/webextensions/_rels/taskpanes.xml.rels';
const app='xl/webextensions/offline.xml',rel='http://schemas.openxmlformats.org/package/2006/relationships';
const r='http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const prefix='http://schemas.microsoft.com/office/',role=prefix+'2011/relationships/webextension';
const x15=prefix+'spreadsheetml/2010/11/main',xm=prefix+'excel/2006/main';
const web=prefix+'webextensions/webextension/2010/11',wetp=prefix+'webextensions/taskpanes/2010/11';
const uri='{F7C9EE02-42E1-4005-9D12-6889AFFD525C}',reference='Sheet1!$D$4:$F$8';
const typed='application/vnd.ms-office.webextension';
const row='<w:webExtension appRef="Item_x0020_A"><m:f>'+reference+'</m:f></w:webExtension>';
const alt='<w:webExtension appRef="Item B"><m:f>Sheet1!$B$3</m:f></w:webExtension>';
const binding='<we:binding id="bindingA" type="matrix" appref="Item A"/>';
const hash=bytes=>createHash('sha256').update(bytes).digest('hex');
const original=blank('Web.xlsx',{preview:false}),base=original.serialize();
original.close();
after(()=>{writeFileSync(runFiles.reportFile,JSON.stringify(result,null,2)+'\n')});
function replace(pkg,key,from,to){
  const old=text(pkg[key]),after=old.replace(from,to);
  assert.notEqual(after,old);
  pkg[key]=xml(after);
}
function fixture(){
  const pkg=unzipSync(base);
  replace(pkg,'[Content_Types].xml','</Types>','<Override PartName="/'+task+'" ContentType="'+typed+
    'taskpanes+xml"/><Override PartName="/'+app+'" ContentType="'+typed+'+xml"/></Types>');
  replace(pkg,'_rels/.rels','</Relationships>','<Relationship Id="tasks" Type="'+role+'taskpanes" Target="'+task+'"/></Relationships>');
  pkg[task]=xml('<taskpanes xmlns="'+wetp+'" xmlns:r="'+r+'"><taskpane dockstate="right" visibility="0" width="180" row="0">'+
    '<webextensionref r:id="app"/></taskpane></taskpanes>');
  pkg[taskLinks]=xml('<Relationships xmlns="'+rel+'"><Relationship Id="app" Type="'+role+'" Target="offline.xml"/></Relationships>');
  pkg[app]=xml('<we:webextension xmlns:we="'+web+'" id="{71C29F9E-A308-496A-96D6-0A42489BC72C}">'+
    '<we:reference id="Offline" version="1.0.0.0" store="en-US" storeType="OMEX"/>'+
    '<we:properties><we:property name="private" value="NEVER_EXPORT"/></we:properties>'+
    '<we:bindings>'+binding+'<we:binding id="bindingB" type="text" appref="Item B"/></we:bindings><we:snapshot/></we:webextension>');
  replace(pkg,page,'</worksheet>','<extLst><ext uri="'+uri+'"><w:webExtensions xmlns:w="'+x15+'" xmlns:m="'+xm+'">'+
    row+alt+'</w:webExtensions></ext></extLst></worksheet>');
  return pkg;
}
const selected=book=>book.readWorkbookView({view:'xlsx-agent-ast',selector:{scope:'extensions',sheetId}}).xlsx.items
  .find(item=>item.kind==='webExtensions');
function inspect(book,first,second){
  const entry=selected(book);
  assert.equal(entry.policy,'blocked-never-execute');
  assert.equal(entry.readOnly,true);
  assert.equal(entry.network,false);
  assert.equal(entry.execution,'blocked');
  assert.doesNotMatch(JSON.stringify(entry),/NEVER_EXPORT/);
  assert.deepEqual(entry.bindings,[{appRef:'Item A',formula:first,bindingId:'bindingA',bindingType:'matrix',partPath:app},
    {appRef:'Item B',formula:second,bindingId:'bindingB',bindingType:'text',partPath:app}]);
}
const verify=pkg=>validate(new Map(Object.entries(pkg)));
test('S-G042 bind task panes via package links, move ranges and reopen without executing',t=>{
  const pkg=fixture(),bytes=zipSync(pkg),book=open('Web.xlsx',bytes,{preview:false});t.after(()=>book.close());
  verify(pkg);
  assert.equal(hash(book.serialize()),hash(bytes));
  inspect(book,reference,'Sheet1!$B$3');
  schema.push(['original',text(pkg[page]),true]);
  function round(label,first,second){
    inspect(book,first,second);
    for(const mode of ['incremental','full']){
      const saved=book.compile({mode}).bytes,parts=unzipSync(saved);
      verify(parts);
      const again=open('Reopen.xlsx',saved,{preview:false});
      try{inspect(again,first,second)}finally{again.close()}
      const hashes={};
      for(const key of [task,taskLinks,app]){
        assert.deepEqual(parts[key],pkg[key]);hashes[key]=hash(parts[key]);
      }
      schema.push([label+' '+mode,text(parts[page]),true]);
      result.roundTrips.push({label,mode,first,second,sha256:hash(saved),hashes});
    }
  }
  book.apply({kind:'sheet.setTypedCell',sheetId,cell:'Z20',content:{kind:'number',value:11}});
  round('cell',reference,'Sheet1!$B$3');
  book.apply({kind:'sheet.insertRows',sheetId,beforeRow:3,count:1});
  round('rows','Sheet1!$D$5:$F$9','Sheet1!$B$4');
  book.apply({kind:'workbook.renameSheet',sheetId,name:'Data'});
  round('rename',"'Data'!$D$5:$F$9","'Data'!$B$4");
});
test('S-G042 ref-nospace-expression and malformed binding inputs',()=>{
  for(const formula of ['Sheet1!C2','Sheet1!A:C','DefinedName','Table2[Amount]','Sheet1!A1,Sheet1!C3',
    'Sheet1!A1:B3 Sheet1!A2:B2','OFFSET(Sheet1!A1,1,1)','#REF!']){
    const pkg=fixture();replace(pkg,page,reference,formula);verify(pkg);result.accepted.push(formula);
  }
  for(const [label,key,from,to,xsd] of [
    ['empty',page,row+alt,'',true],['bad local',page,row,'<w:other/>',true],['no appRef',page,'appRef="Item_x0020_A"','',true],
    ['wrong case',page,'appRef=','appref=',true],['no formula',page,'<m:f>'+reference+'</m:f>','',true],
    ['two formulas',page,'</m:f>','</m:f><m:f>Sheet1!A1</m:f>',true],
    ['unexpected text',page,row,'surplus'+row,true],['extra attribute',page,'<m:f>','<m:f extra="1">',true],
    ['child XML',page,reference,'<m:f>'+reference+'</m:f>',true],['wrong URI',page,uri,'urn:invalid'],
    ['duplicate key',page,'Item B','Item A'],['dangling key',page,'Item B','Missing'],
    ['duplicate binding',app,binding,binding+binding],['wrong root',app,web,'urn:fake'],
    ['wrong appref case',app,'appref=','appRef='],['missing type',app,'type="matrix"',''],
    ['unreferenced pane',task,'r:id="app"','r:id="missing"'],['wrong role',taskLinks,role,'urn:fake'],
    ['wrong MIME','[Content_Types].xml',typed+'+xml','application/xml'],
    ['external',taskLinks,'Target="offline.xml"','TargetMode="External" Target="https://example.invalid/never"'],
    ...['A1','A1:B2','!A1','!Name','Sheet1:Sheet2!A1','Sheet1!A1+1','SUM(Sheet1!A1)','OFFSET(A1,1,0)',
      'Sheet1!A1,B3','=Sheet1!A1',''].map(f=>['invalid '+f,page,reference,f])
  ]){
    const pkg=fixture();replace(pkg,key,from,to);
    assert.throws(()=>verify(pkg),error=>{result.rejected.push({label,reason:error.message});return true},label);
    if(xsd)schema.push([label,text(pkg[page]),false]);
  }
});

test('S-G042 independent §5.3 declarations and §5.1 xm:f',()=>{
  const code=String.raw`
import re,json,hashlib,sys
from pathlib import Path
from lxml import etree as et
base=Path(sys.argv[1])
data=(base/'ms-xlsx.txt').read_bytes()
source=data.decode()
assert '[MS-XLSX] - v20261118' in source
ms=re.sub(r'\f\d+ / 437\s+\[MS-XLSX\] - v20261118\s+Excel .*?Release: November 18, 2026\s+', '',source,flags=re.S)
prefix='http://schemas.microsoft.com/office/'
x15=prefix+'spreadsheetml/2010/11/main'
xm=prefix+'excel/2006/main'
xs='http://www.w3.org/2001/XMLSchema'
x='http://schemas.openxmlformats.org/spreadsheetml/2006/main'
def subset(ns,names,imports):
 body=re.search(r'<xsd:schema\b[^>]*targetNamespace="'+re.escape(ns)+r'"[^>]*>.*?</xsd:schema>',ms,re.S).group()
 root=et.fromstring(body.encode())
 for child in list(root):
  if child.get('name') not in names:root.remove(child)
 assert len(root)==len(names)
 for uri in imports:root.insert(0,et.Element('{'+xs+'}import',namespace=uri,schemaLocation=uri))
 return et.tostring(root)
legacy=et.parse(str(base/'schema4'/'sml.xsd')).getroot()
for item in et.parse(str(base/'schema4'/'shared-commonSimpleTypes.xsd')).getroot():
 if item.get('name')=='ST_Xstring':legacy.append(item)
deps={x:et.tostring(legacy),xm:subset(xm,['f'],[x])}
class Resolve(et.Resolver):
 def resolve(self,url,public,ctx):
  if url in deps:return self.resolve_string(deps[url],ctx)
  assert url.endswith('.xsd')
  return self.resolve_string((base/'schema4'/Path(url).name).read_bytes(),ctx)
parser=et.XMLParser(resolve_entities=False,no_network=True)
parser.resolvers.add(Resolve())
root=subset(x15,['webExtensions','CT_WebExtensions','CT_WebExtension'],[x,xm])
validator=et.XMLSchema(et.fromstring(root,parser))
results={}
for label,raw,expect in json.load(sys.stdin):
 item,=et.fromstring(raw.encode()).iter('{'+x15+'}webExtensions')
 actual=validator.validate(item)
 assert actual==expect,(label,validator.error_log)
 results[label]=actual
print(json.dumps(dict(msSha256=hashlib.sha256(data).hexdigest(),schemaSha256=hashlib.sha256(root).hexdigest(),results=results)))
`;
  const checked=spawnSync(process.env.MOKREW_XMLSCHEMA_PYTHON??'python3',['-c',code,runFiles.schema],
    {input:JSON.stringify(schema),encoding:'utf8'});
  assert.equal(checked.status,0,checked.stderr);
  result.xsd=JSON.parse(checked.stdout);
  assert.ok(schema.length>=14);
});

test('S-G042 a drawing-owned add-in needs a matching content reference on that drawing',t=>{
  const pkg=fixture(),drawing='xl/drawings/extension.xml';
  delete pkg[task];delete pkg[taskLinks];
  replace(pkg,'[Content_Types].xml','<Override PartName="/'+task+'" ContentType="'+typed+'taskpanes+xml"/>',
    '<Override PartName="/'+drawing+'" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>');
  replace(pkg,'_rels/.rels','<Relationship Id="tasks" Type="'+role+'taskpanes" Target="'+task+'"/>','');
  replace(pkg,page,'<extLst>','<drawing xmlns:r="'+r+'" r:id="content"/><extLst>');
  pkg['xl/worksheets/_rels/sheet1.xml.rels']=xml('<Relationships xmlns="'+rel+'">'+
    '<Relationship Id="content" Type="'+r+'/drawing" Target="../drawings/extension.xml"/></Relationships>');
  pkg['xl/drawings/_rels/extension.xml.rels']=xml('<Relationships xmlns="'+rel+'">'+
    '<Relationship Id="app" Type="'+role+'" Target="../webextensions/offline.xml"/></Relationships>');
  const dml='http://schemas.openxmlformats.org/drawingml/2006/';
  pkg[drawing]=xml('<wsDr xmlns="'+dml+'spreadsheetDrawing" xmlns:r="'+r+'" xmlns:a="'+dml+'main">'+
    '<absoluteAnchor><pos x="0" y="0"/><ext cx="940000" cy="430000"/><graphicFrame>'+
    '<nvGraphicFramePr><cNvPr id="1" name="Offline"/><cNvGraphicFramePr/></nvGraphicFramePr>'+
    '<xfrm><a:off x="0" y="0"/><a:ext cx="940000" cy="430000"/></xfrm>'+
    '<a:graphic><a:graphicData uri="'+web+'"><we:webextensionref xmlns:we="'+web+'" r:id="app"/>'+
    '</a:graphicData></a:graphic></graphicFrame><clientData/></absoluteAnchor></wsDr>');
  verify(pkg);
  const book=open('Content.xlsx',zipSync(pkg),{preview:false});t.after(()=>book.close());
  inspect(book,reference,'Sheet1!$B$3');
  book.apply({kind:'sheet.setTypedCell',sheetId,cell:'A22',content:{kind:'number',value:9}});
  result.drawing=[];
  for(const mode of ['incremental','full']){
    const saved=book.compile({mode}).bytes,parts=unzipSync(saved);
    verify(parts);
    const again=open('Saved.xlsx',saved,{preview:false});
    try{inspect(again,reference,'Sheet1!$B$3')}finally{again.close()}
    for(const part of [drawing,'xl/drawings/_rels/extension.xml.rels',app])assert.deepEqual(parts[part],pkg[part]);
    result.drawing.push({mode,sha256:hash(saved),drawing:hash(parts[drawing]),binding:hash(parts[app])});
  }
  replace(pkg,drawing,'r:id="app"','r:id="unrelated"');
  assert.throws(()=>verify(pkg),/appRef|drawing|relationship/iu);
});
