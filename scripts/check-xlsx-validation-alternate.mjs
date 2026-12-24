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
import {join,resolve} from 'node:path';
import {readFileSync,writeFileSync} from 'node:fs';
import {createHash} from 'node:crypto';
import {pathToFileURL} from 'node:url';
import {strFromU8 as text,strToU8 as xml,unzipSync,zipSync} from 'fflate';

const tree=resolve(process.env.MOKREW_DOCUMENT_TREE??'dist/tree','node_modules/@mokrew/growth.document.xlsx/dist/engine/xlsxRuntime');
const load=path=>import(pathToFileURL(join(tree,path+'.js')));
const {createXlsxDocumentSession:open}=await load('session');
const {validateXlsxPackageForSave:validate}=await load('spreadsheet/validation');
const home=process.argv[2]??process.env.MOKREW_XLSX_FIXTURES;

const results={samples:[],roundTrips:[],rejections:[]}, inputs=[];
const sheetId='workbook:sheet:1', page='xl/worksheets/sheet1.xml';
const hash=data=>createHash('sha256').update(data).digest('hex');
const source=readFileSync(join(home,'tdf104310-2.xlsx')), control=readFileSync(join(home,'tdf104310.xlsx'));
assert.equal(hash(source),'425fbcace63421af0bc2979ee99a3967e76b7357774899f6d53c346163e719f1');
assert.equal(hash(control),'7de82e63fcca72b43e976b58fb92281d35808875a3d94c1e3a43260f4cf1aba1');
for(const [name,raw] of [['tdf104310-2.xlsx',source],['tdf104310.xlsx',control]]){
  results.samples.push({name,sha256:hash(raw),producer:text(unzipSync(raw)['docProps/app.xml']).match(/<Application>(.*?)<\/Application>/u)?.[1]});
}
after(()=>{if(process.argv[3])writeFileSync(process.argv[3],JSON.stringify(results,null,2)+'\n')});
const rule=book=>book.ast().worksheets.get(sheetId).dataValidations[0];
const read=book=>book.readWorkbookView({view:'xlsx-agent-ast',selector:{scope:'object',sheetId,query:rule(book).id}}).xlsx;
const begin=(t,raw=source)=>{
  const book=open('Sample.xlsx',raw,{preview:false});
  t.after(()=>book.close());
  assert.deepEqual(book.ast().parseDiagnostics,[]);
  assert.equal(hash(book.serialize()),hash(raw));
  return book;
};
const edit=(book,fields)=>book.apply({...rule(book),kind:'sheet.setDataValidation',sheetId,validationId:rule(book).id,...fields});
const check=(book,cell,expected,listText,operator='equal')=>{
  const item=read(book);
  assert.equal(item.rule.source,'base');
  assert.equal(item.rule.type,'list');
  assert.equal(item.rule.operator,operator);
  assert.deepEqual(item.items,[cell]);
  assert.equal(item.rule.listText,listText);
  assert.equal(item.rule.formula1,undefined);
  assert.deepEqual(book.readWorkbookView({view:'validationOptions',sheet:sheetId,cell}).options,expected);
};
function round(book,label,cell,expected,listText,legacy){
  check(book,cell,expected,listText);
  for(const mode of ['incremental','full']){
    const saved=book.compile({mode}).bytes,pkg=unzipSync(saved);
    validate(new Map(Object.entries(pkg)));
    const again=open('Saved.xlsx',saved,{preview:false});
    try{
      check(again,cell,expected,listText);
      assert.equal(rule(again).id,rule(book).id);
      inputs.push([label+' '+mode,text(pkg[page]),legacy]);
      results.roundTrips.push({label,mode,sha256:hash(saved),cell,expected,listText,legacy,id:rule(book).id});
    }finally{again.close()}
  }
}
const original='1,"2,3",4',choices=['1','2,3','4'],fallback='"1,2,3,4"';
test('S-G066 public Excel regression file, two MCE branches, independent x14 control',t=>{
  const before=text(unzipSync(source)[page]);
  inputs.push(['original',before,fallback]);
  const book=begin(t);
  check(book,'A1',choices,original);
  book.apply({kind:'sheet.setTypedCell',sheetId,cell:'Z9',content:{kind:'number',value:7}});
  round(book,'unrelated','A1',choices,original,fallback);
  book.apply({kind:'sheet.insertRows',sheetId,beforeRow:1,count:2});
  round(book,'rows','A3',choices,original,fallback);
  const other=begin(t,control);
  assert.equal(rule(other).source,'x14');
  assert.equal(rule(other).formula1,'Sheet1!$A$1:$A$5');
  assert.equal(rule(other).listText,undefined);
});
test('S-G066 edit via AST with literal underscore, embedded quotes and commas, then delete',t=>{
  const book=begin(t),id=read(book).id;
  const listText='"One","x, ""quoted""","_x0041_"';
  edit(book,{listText});
  assert.equal(read(book).id,id);
  round(book,'revised','A1',['One','x, "quoted"','_x0041_'],listText,'"One,x, ""quoted"",_x005F_x0041_"');
  book.apply({kind:'sheet.deleteDataValidation',sheetId,validationId:id});
  assert.equal(rule(book),undefined);
  for(const mode of ['incremental','full']){
    const saved=book.compile({mode}).bytes,pkg=unzipSync(saved);
    validate(new Map(Object.entries(pkg)));
    assert.doesNotMatch(text(pkg[page]),/AlternateContent|dataValidation|x12ac/u);
    const again=open('Empty.xlsx',saved,{preview:false});
    try{assert.equal(rule(again),undefined)}finally{again.close()}
  }
  book.apply({kind:'sheet.setDataValidation',sheetId,source:'base',type:'list',ranges:['B2'],listText:original,operator:'equal'});
  round(book,'authored','B2',choices,original,fallback);
});
test('S-G066 author through the extension API and validate both reader branches',t=>{
  const book=begin(t,source);
  book.apply({kind:'sheet.deleteDataValidation',sheetId,validationId:rule(book).id});
  const create={kind:'sheet.setDataValidation',sheetId,source:'x14',type:'list',operator:'equal',
    ranges:['B2'],listText:original};
  book.apply(create);
  const {id,uid}=rule(book);
  assert.equal(book.ast().validationEdits.at(-1).edit.source,'base');
  round(book,'extension create','B2',choices,original,fallback);
  book.apply({...create,validationId:id,listText:'"a, b","c""d"'});
  assert.equal(rule(book).uid,uid);
  assert.ok(book.undo());check(book,'B2',choices,original);
  assert.ok(book.redo());assert.equal(rule(book).id,id);
  round(book,'extension change','B2',['a, b','c"d'],'"a, b","c""d"','"a, b,c""d"');
});
const variant=(from,to)=>{
  const pkg=unzipSync(source),before=text(pkg[page]);
  pkg[page]=xml(before.replace(from,to));
  assert.notEqual(text(pkg[page]),before);
  return pkg;
};
test('S-G066 change an extension source to quoted choices through native alternate content',t=>{
  const doc=begin(t,control),old=rule(doc);
  assert.equal(old.source,'x14');
  const listText='"North, East","South"';
  doc.apply({kind:'sheet.setDataValidation',sheetId,source:'base',type:'list',validationId:old.id,
    operator:'equal',ranges:old.ranges,listText});
  assert.equal(rule(doc).source,'base');
  assert.equal(rule(doc).listText,listText);
  assert.ok(doc.undo());assert.equal(rule(doc).source,'x14');assert.equal(rule(doc).formula1,old.formula1);
  assert.ok(doc.redo());
  results.migrated=[];
  for(const mode of ['incremental','full']){
    const saved=doc.compile({mode}).bytes,pkg=unzipSync(saved);
    validate(new Map(Object.entries(pkg)));
    const serialized=text(pkg[page]);
    assert.doesNotMatch(serialized,/<x14:dataValidation\b/u);
    const reopened=open('Reopened.xlsx',saved,{preview:false});
    try{
      const model=read(reopened);
      assert.equal(model.rule.source,'base');
      assert.equal(model.rule.listText,listText);
      assert.deepEqual(model.items,old.ranges);
      assert.deepEqual(reopened.readWorkbookView({view:'validationOptions',sheet:sheetId,cell:'C3'}).options,['North, East','South']);
      const issues=reopened.readWorkbookView({view:'xlsx-agent-ast',selector:{scope:'diagnostics',sheetId}}).xlsx.items;
      assert.ok(!issues.some(v=>v.code==='XLSX_VALIDATION_LIST_HOST'));
      inputs.push(['replaced '+mode,serialized,'"North, East,South"']);
      results.migrated.push({mode,hash:hash(saved),listText,ranges:model.items});
    }finally{reopened.close()}
  }
});
test('S-G066 changing the range preserves a producer-specific fallback and a non-default prefix',t=>{
  const custom='"enable,disable"';
  const pkg=variant(fallback,custom);
  pkg[page]=xml(text(pkg[page]).replaceAll('x12ac','quotedItems'));
  const book=begin(t,zipSync(pkg));
  edit(book,{ranges:['E4']});
  round(book,'original alternative','E4',choices,original,custom);
  assert.match(text(unzipSync(book.serialize())[page]),/quotedItems:list/u);
});
test('S-G066 invalid structure, mixed sources and malformed escaped quotes are rejected',t=>{
  const book=begin(t);
  for(const [label,from,to] of [
    ['literal under base',/<mc:AlternateContent.*?<\/mc:AlternateContent>/u,
      '<x12ac:list xmlns:x12ac="http://schemas.microsoft.com/office/spreadsheetml/2011/1/ac">1,"2,3",4</x12ac:list>'],
    ['mixed formula','</x12ac:list>','</x12ac:list><formula1>1</formula1>'],
    ['child XML',original,'<x12ac:list>'+original+'</x12ac:list>'],
    ['bad quotes',original,'1,"2,3'],
  ]){
    const pkg=variant(from,to);
    assert.throws(()=>validate(new Map(Object.entries(pkg))),error=>{
      assert.match(error.message,/validation|x12ac/iu);
      results.rejections.push({label,reason:error.message});
      return true;
    });
  }
  for(const patch of [{listText:'1,"2,3'},{formula1:'A4'},{listText:'A2:A3'},{type:'decimal'}]){
    assert.throws(()=>edit(book,patch),error=>{results.rejections.push({patch,reason:error.message});return true});
    assert.equal(hash(book.serialize()),hash(source));
    check(book,'A1',choices,original);
  }
});


if(process.env.XLSX_TEST_CHROME)test('S-G066 dialog edits a base quoted choice without splitting commas',async()=>{
  const {checkDialogs}=await import('./xlsx-sheet-dialog.mjs');
  await checkDialogs('sheet-validation',async function check(){
    try{
      let popup,command;
      const anchor=document.createElement('button');document.body.append(anchor);
      const app={language:'zh-CN',tr:key=>key==='confirm'?'确认':'取消',popups:{
        open:(_,node)=>{popup=node;document.body.append(node)},close:()=>popup.remove(),
      }};
      const rule={id:'sample',type:'list',source:'base',operator:'equal',ranges:['A1'],listText:'1,"2,3",4'};
      tools.openSheetDataValidation(app,anchor,'workbook:sheet:1','A1',rule,async item=>{command=item},()=>{},true);
      const choices=popup.querySelectorAll('.sheet-quick-option');
      if(choices.length!==3||choices[1].textContent!=='2,3')throw Error('lost choice');
      choices[1].click();
      popup.querySelector('.sheet-quick-toolbar button:last-child').click();
      const input=choices[1].querySelector('input');
      if(input.value!=='2,3')throw Error('wrong selection');
      input.value='One, "Two"';
      input.dispatchEvent(new Event('input',{bubbles:true}));
      input.dispatchEvent(new KeyboardEvent('keydown',{key:'Enter',bubbles:true,cancelable:true}));
      popup.querySelector('[type="submit"]').click();await Promise.resolve();
      if(command?.source!=='base'||command.listText!=='"1","One, ""Two""","4"'||command.formula1!==undefined)
        throw Error('replaced quoted source '+JSON.stringify(command));
      document.body.innerText='UI_OK';
    }catch(error){document.body.innerText='UI_ERROR '+error.stack}
  });
  results.browser={widths:[360,1200],edited:true};
});

if(process.env.MOKREW_XLSX_SCHEMA_ROOT)test('S-G066 validate selected x12ac:list and fallback worksheet separately',()=>{
  const code=String.raw`
import sys,re,hashlib,json
from pathlib import Path
from lxml import etree as et
base=Path(sys.argv[1])
data=(base/'ms-xlsx.txt').read_bytes()
ms=data.decode()
assert '[MS-XLSX] - v20261118' in ms
ms=re.sub(r'\f\d+ / 437\s+\[MS-XLSX\] - v20261118\s+Excel .*?Release: November 18, 2026\s+', '',ms,flags=re.S)
x='http://schemas.openxmlformats.org/spreadsheetml/2006/main'
mc='http://schemas.openxmlformats.org/markup-compatibility/2006'
x12='http://schemas.microsoft.com/office/spreadsheetml/2011/1/ac'
section=re.search(r'<xsd:schema\b[^>]*targetNamespace="'+re.escape(x12)+r'"[^>]*>.*?</xsd:schema>',ms,re.S).group().encode()
st=et.Element('{http://www.w3.org/2001/XMLSchema}schema',targetNamespace=x,nsmap={'xsd':'http://www.w3.org/2001/XMLSchema'})
for item in et.parse(str(base/'schema4'/'shared-commonSimpleTypes.xsd')).getroot():
 if item.get('name')=='ST_Xstring':st.append(item)
class Resolver(et.Resolver):
 def resolve(self,url,public,ctx):
  if url=='xlbasictypes.xsd':return self.resolve_string(et.tostring(st),ctx)
  assert url=='orel.xsd'
  return self.resolve_string((base/'schema4'/'shared-relationshipReference.xsd').read_bytes(),ctx)
parser=et.XMLParser(resolve_entities=False,no_network=True)
parser.resolvers.add(Resolver())
selected=et.XMLSchema(et.fromstring(section,parser))
legacy=et.XMLSchema(et.parse(str(base/'schema4'/'sml.xsd')))
tested=[]
for label,xml,value in json.load(sys.stdin):
 root=et.fromstring(xml.encode())
 rule=root.find('{%s}dataValidations/{%s}dataValidation'%(x,x))
 alt=rule.find('{%s}AlternateContent'%mc)
 assert [el.tag for el in alt]==['{%s}Choice'%mc,'{%s}Fallback'%mc]
 assert alt[0].nsmap[alt[0].get('Requires')]==x12
 assert len(alt[0])==1 and alt[0][0].tag=='{%s}list'%x12
 selected.assertValid(alt[0][0])
 assert len(alt[1])==1 and alt[1][0].tag=='{%s}formula1'%x and alt[1][0].text==value
 # Check the legacy reader's MCE projection, not a drop-list workaround for x14.
 rule.replace(alt,alt[1][0])
 ignore={root.nsmap[p] for p in root.get('{%s}Ignorable'%mc,'').split()}
 for el in root.iter():
  for attr in list(el.attrib):
   if et.QName(attr).namespace in ignore or attr=='{%s}Ignorable'%mc:del el.attrib[attr]
 legacy.assertValid(root)
 tested.append(label)
assert not selected.validate(et.fromstring(('<list xmlns="'+x12+'"><value/></list>').encode()))
print(json.dumps(dict(msSha256=hashlib.sha256(data).hexdigest(),listSchemaSha256=hashlib.sha256(section).hexdigest(),selectedAndLegacy=tested)))
`;
  const result=spawnSync(process.env.MOKREW_XMLSCHEMA_PYTHON??'python3',['-c',code,process.env.MOKREW_XLSX_SCHEMA_ROOT],
    {input:JSON.stringify(inputs),encoding:'utf8'});
  assert.equal(result.status,0,result.stderr);
  results.xsd=JSON.parse(result.stdout);
  assert.equal(inputs.length,17);
});
