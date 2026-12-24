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
import {readFileSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {test} from 'node:test';
import {strToU8,strFromU8,zipSync,unzipSync} from 'fflate';
import {documentCheck} from '../document-check.mjs';
import {createXlsxDocumentSession as open,xlsxPart} from '../xlsx-session.mjs';

import {make,replacements,sheet,id,cell,linked,resource,rels} from '../xlsx-opaque-fixtures.mjs';

const {output}=documentCheck('xlsx','opaque-payloads');
const change=(cell,value)=>({kind:'sheet.setCell',sheet:id,cell,value});
const query=(book,cell)=>book.readWorkbookView({view:'xlsx-agent-ast',selector:{scope:'cell',sheetId:id,cell}}).xlsx.cell;
const rejected={code:'XLSX_OPAQUE_CELL_CONTENT'};
for(const [type,replacement] of Object.entries(replacements)) {
  test('preserves unknown cell '+type+' content across adjacent changes and rejects destructive edits',t=>{
    const bytes=make(replacement);
    const path=join(output,type+'.xlsx');
    writeFileSync(path,bytes);
    const book=open(path,bytes,{preview:false});
    t.after(()=>book.close());
    const initial=book.ast();
    assert.equal(String(query(book,'A1').value),'417');
    assert.equal(query(book,'A1').valueEditBlocked,'opaque-content');
    assert.deepEqual(Buffer.from(book.serialize()),bytes);
    assert.throws(()=>book.apply(change('A1',1209)),rejected);
    assert.throws(()=>book.apply({kind:'document.batch',commands:[change('D4',8),change('A1',null)]}),rejected);
    assert.equal(book.ast(),initial);
    assert.equal(book.undo(),false);
    book.apply(change('D4',1209));
    assert.equal(book.undo(),true);
    assert.equal(book.redo(),true);
    const saved=book.serialize();
    const parts=unzipSync(saved);
    assert.equal(strFromU8(parts[sheet]).split('unique-payload').length,2);
    for(const key of [resource,rels])if(parts[key] || unzipSync(bytes)[key])assert.deepEqual(parts[key],unzipSync(bytes)[key]);
    assert.deepEqual(readFileSync(path),bytes);
    writeFileSync(path,saved);
    const reopened=open(path,readFileSync(path),{preview:false});
    t.after(()=>reopened.close());
    assert.equal(query(reopened,'D4').value,1209);
    assert.throws(()=>reopened.apply(change('A1',9)),rejected);
    reopened.apply(change('E4',1210));
    assert.equal(query(reopened,'E4').value,1210);
  });
}

test('an extension beside the replaced value stays editable and keeps the original relationship',t=>{
  const input=make(cell.replace('</c>','<extLst><ext uri="{5ABAB842-4430-42EE-911E-5329460B650C}">'+linked+'</ext></extLst></c>'));
  const book=open('extension.xlsx',input,{preview:false});
  t.after(()=>book.close());
  book.apply(change('A1',18));
  const result=unzipSync(book.serialize());
  assert.equal(strFromU8(result[sheet]).split('unique-payload').length,2);
  assert.deepEqual(result[resource],unzipSync(input)[resource]);
  assert.deepEqual(result[rels],unzipSync(input)[rels]);
});

test('the compiler refuses dropped, duplicated, reassigned and detached opaque payloads',async t=>{
  const {checkOpaqueValues}=await xlsxPart('compiler/saveChecks.js');
  const input=make(replacements.rich);
  const book=open('payload.xlsx',input,{preview:false});
  t.after(()=>book.close());
  const before=new Map(Object.entries(unzipSync(input)));
  const xml=strFromU8(before.get(sheet));
  for(const altered of [xml.replace(linked,''),xml.replace(linked,linked+linked),xml.replace('uData','other')]){
    const output=new Map(before).set(sheet,strToU8(altered));
    assert.throws(()=>checkOpaqueValues(book.ast(),before,output,[sheet]),rejected);
  }
  const output=new Map(before);
  output.delete(resource);
  assert.throws(()=>checkOpaqueValues(book.ast(),before,output,[resource]),rejected);
  output.delete(rels);
  assert.throws(()=>checkOpaqueValues(book.ast(),before,output,[rels]),rejected);
});

test('opaque payloads own the content type, targets with a fragment and nested resources',async t=>{
  const {checkOpaqueValues}=await xlsxPart('compiler/saveChecks.js');
  const parts=unzipSync(make(replacements.rich));
  const more='custom/_rels/unknown.xml.rels',child='custom/child.xml';
  const rel=(id,resource)=>'<Relationship Id="'+id+'" Type="urn:example:private" Target="'+resource+'"/>';
  parts[more]=strToU8('<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'+
    rel('nested','child.xml')+'</Relationships>');
  parts[child]=strToU8('<nested/>');
  parts[rels]=strToU8(strFromU8(parts[rels]).replace(resource,resource+'#note'));
  const bytes=zipSync(parts);
  const book=open('dependent.xlsx',bytes,{preview:false});
  t.after(()=>book.close());
  const opened=book.ast(),before=new Map(Object.entries(parts));
  book.apply(change('D4',1213));
  const saved=unzipSync(book.serialize());
  for(const path of [rels,resource,more,child])assert.deepEqual(saved[path],parts[path]);
  const manifest='[Content_Types].xml';
  for(const [file,body] of [
    [resource,'<different/>'],[child,'<different/>'],
    [more,strFromU8(parts[more]).replace('nested','other')],
    [manifest,strFromU8(parts[manifest]).replace('</Types>','<Override PartName="/'+resource+'" ContentType="application/x-data"/></Types>')],
  ]){
    const after=new Map(before).set(file,strToU8(body));
    assert.throws(()=>checkOpaqueValues(opened,before,after,[file]),rejected,file);
  }
});

for(const variant of ['entry','element','extension']){
  test('opaque chain '+variant+' survives scalar history and rejects destructive edits',t=>{
    const name='arch07-X417-reversed-a7fdf9b94fab.xlsx';
    const original=readFileSync(join(process.env.MOKREW_TEST1_DIR,'__echoink_document_fixtures__/xlsx',name));
    const parts=unzipSync(original);
    const path='xl/calcChain.xml',source=strFromU8(parts[path]);
    const ns='xmlns:u="urn:unrecognized:calculation" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" mc:Ignorable="u"';
    const withScope=source.replace('<calcChain ','<calcChain '+ns+' ');
    const xml=variant==='entry'?withScope.replace('r="B1"','r="B1" u:ticket="E-417"'):
      variant==='element'?withScope.replace('</calcChain>','<u:ref id="E-417"/></calcChain>'):
      source.replace('</calcChain>','<extLst><ext uri="{5ABAB842-4430-42EE-911E-5329460B650C}"><u:id xmlns:u="urn:unrecognized:calculation">E-417</u:id></ext></extLst></calcChain>');
    assert.ok(xml.includes('E-417'));
    const bytes=zipSync({...parts,[path]:strToU8(xml)});
    const opts={preview:false,calculateOnOpen:false};
    const doc=open(name,bytes,opts);
    t.after(()=>doc.close());
    const refused={code:'XLSX_OPAQUE_CALCULATION_CHAIN'};
    assert.ok(doc.ast().workbook.calculationChain.opaquePayload);
    assert.throws(()=>doc.apply({kind:'document.batch',commands:[change('D4',17),change('B1',88)]}),refused);
    assert.throws(()=>doc.apply(change('C1',null)),refused);
    assert.throws(()=>doc.apply({kind:'workbook.rebuildCalculationChain'}),refused);
    assert.throws(()=>doc.apply({kind:'workbook.deleteCalculationChain'}),refused);
    assert.equal(doc.undo(),false);
    doc.apply(change('D4',1209));
    doc.apply({kind:'sheet.setTypedCell',sheetId:id,cell:'F4',content:{kind:'number',value:1210}});
    assert.equal(doc.undo(),true);
    assert.equal(doc.redo(),true);
    const saved=doc.serialize(),after=unzipSync(saved);
    assert.deepEqual(after[path],strToU8(xml));
    const cold=open(name,saved,opts);
    t.after(()=>cold.close());
    assert.equal(query(cold,'D4').value,1209);
    assert.equal(query(cold,'F4').value,1210);
    assert.throws(()=>cold.apply(change('B1',8)),refused);
  });
}

function referenceLoop() {
  const parts=unzipSync(make(cell));
  const relation=(id,to)=>'<Relationship Id="'+id+'" Type="urn:example:private" Target="'+to+'"/>';
  const wrap=xml=>strToU8('<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'+xml+'</Relationships>');
  const root='_rels/.rels';
  parts[root]=strToU8(strFromU8(parts[root]).replace('</Relationships>',relation('a','data/left.xml')+'</Relationships>'));
  for(const [name,to] of [['left','right'],['right','left']]) {
    parts['data/'+name+'.xml']=strToU8('<x xmlns="urn:example:unread">'+name+'</x>');
    parts['data/_rels/'+name+'.xml.rels']=wrap(relation('b',to+'.xml'));
  }
  return parts;
}

test('an isolated package attachment can retain a private reference loop across an unrelated edit',t=>{
  const input=referenceLoop();
  const book=open('loop.xlsx',zipSync(input),{preview:false});
  t.after(()=>book.close());
  book.apply(change('D4',1212));
  assert.equal(book.undo(),true);
  assert.equal(book.redo(),true);
  for(const saved of [book.serialize(),book.compile({mode:'incremental'}).bytes,book.compile({mode:'full'}).bytes]){
    const parts=unzipSync(saved);
    for(const key of Object.keys(input).filter(k=>k.startsWith('data/')))assert.deepEqual(parts[key],input[key]);
    const reopened=open('loop.xlsx',saved,{preview:false});
    t.after(()=>reopened.close());
    assert.equal(query(reopened,'D4').value,1212);
  }
});

test('new, connected and altered cycles remain save errors, including in conversions',async()=>{
  const {validateXlsxPackageForSave}=await xlsxPart('spreadsheet/validation.js');
  const parts=referenceLoop();
  const source=new Map(Object.entries(parts));
  assert.throws(()=>validateXlsxPackageForSave(source),/cycle/u);
  const replace=(path,from,to)=>{
    const text=strFromU8(parts[path]);
    assert.ok(text.includes(from));
    return new Map(source).set(path,strToU8(text.replace(from,to)));
  };
  const close='</Relationships>';
  const link=target=>'<Relationship Id="extra" Type="urn:example:ref" Target="'+target+'"/>'+close;
  const rel='data/_rels/left.xml.rels';
  for(const changed of [
    replace('data/left.xml','>left<','>changed<'),
    replace('_rels/.rels','Id="a"','Id="rebound"'),
    replace(rel,'Id="b"','Id="new"'),
    replace('[Content_Types].xml','</Types>','<Override PartName="/data/left.xml" ContentType="application/vnd.example.dat+xml"/></Types>'),
  ])assert.throws(()=>validateXlsxPackageForSave(changed,source),/cycle/u);
  assert.throws(()=>validateXlsxPackageForSave(source,new Map(source).set(rel,strToU8(strFromU8(parts[rel]).replace('right.xml','left.xml')))),/cycle/u);
  for(const linked of [
    replace('xl/_rels/workbook.xml.rels',close,link('../data/left.xml')),
    replace(rel,close,link('../xl/workbook.xml')),
  ])assert.throws(()=>validateXlsxPackageForSave(linked,linked),/cycle/u);
  const dangling=replace(rel,close,link('missing.xml'));
  assert.throws(()=>validateXlsxPackageForSave(dangling,dangling),/dangling/u);
});
