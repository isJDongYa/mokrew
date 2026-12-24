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
import { documentCheck, installed } from '../document-check.mjs';
import assert from 'node:assert/strict';
import {test} from 'node:test';
import {readFileSync,readdirSync} from 'node:fs';
import {join} from 'node:path';
import {strFromU8,strToU8,unzipSync,zipSync} from 'fflate';
import { createEmptyXlsxDocumentSession as blank, createXlsxDocumentSession as session } from '../xlsx-session.mjs';

const checkFiles = documentCheck('xlsx', 'volatile-dependencies');
const { validateOoxmlSchema } = await installed('document/dist/opc/ooxml/schemaValidation.js');

const dir=checkFiles.fixtures;
const role='http://schemas.openxmlformats.org/officeDocument/2006/relationships/volatileDependencies';
const mime='application/vnd.openxmlformats-officedocument.spreadsheetml.volatileDependencies+xml';
const ns='http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const types='[Content_Types].xml',rels='xl/_rels/workbook.xml.rels',book='xl/workbook.xml',part='xl/cache/volatile.xml';
const first='workbook:sheet:1',other='workbook:sheet:7';
const open=bytes=>session('copy.xlsx',bytes instanceof Uint8Array?bytes:zipSync(bytes),{preview:false});
const cache=doc=>doc.ast().workbook.volatileDependencies;
const inspect=doc=>doc.inspectPackage({view:'workbook-package',section:'data-sources',query:'volatile'}).rows
  .filter(x=>x.kind==='volatile');
const set=(doc,sheet,cell,value)=>doc.apply({kind:'sheet.setCell',sheet,cell,value});
const apply=(doc,edit)=>doc.apply({sheetId:first,...edit});
const snapshot=doc=>cache(doc)?.topics.map(t=>t.dependencies.map(r=>[r.sheetId,r.reference]));
function round(doc,check) {
  for(const mode of ['incremental','full']){
    const {bytes,report}=doc.compile({mode});
    if(mode==='incremental') assert.deepEqual(report.unplanned,[]);
    const copy=open(bytes);
    try {check(copy,unzipSync(bytes))} finally {copy.close()}
  }
}
function replace(parts,path,from,to) {
  const input=strFromU8(parts[path]);
  const out=input.replace(from,to);
  assert.notEqual(input,out,path);
  return {...parts,[path]:strToU8(out)};
}
function schema(parts,path,family,valid=true) {
  const report=validateOoxmlSchema(new Map(Object.entries(parts)),[{path,contentType:mime}],family);
  assert.equal(report.checkedParts,1);
  assert.equal(report.invalidParts,valid?0:1,JSON.stringify(report.issues));
}
const xml='<volTypes xmlns="'+ns+'"><volType type="realTimeData"><main first="Offline_x0009_Server">'
  +'<tp><v>0</v><stp/><stp>A_x000A_B</stp><tr s="1" r="B2"/><tr s="7" r="A1"/></tp>'
  +'<tp t="s"><v>_x005F_x0041_</v><tr s="1" r="A1"/></tp>'
  +'</main><main first="Local"><tp t="b"><v>0</v><tr s="1" r="D4"/></tp></main></volType>'
  +'<volType type="olapFunctions"><main first="Warehouse"><tp t="e"><v>#N/A</v><stp>1</stp>'
  +'<tr s="1" r="A1"/><tr s="1" r="C3"/></tp></main></volType></volTypes>';
const link='<Relationship Id="rCache" Type="'+role+'" Target="cache/volatile.xml"/>';
function seed(text=xml) {
  const doc=blank('seed.xlsx',{preview:false});
  doc.apply({kind:'workbook.addSheet',name:'Other'});
  set(doc,first,'A1',8);set(doc,first,'B2',0);set(doc,first,'C3',7);set(doc,first,'D4',false);
  set(doc,'workbook:sheet:2','A1',12);
  const parts=unzipSync(doc.serialize());
  doc.close();
  parts[part]=strToU8(text);
  return replace(replace(replace(parts,book,'sheetId="2"','sheetId="7"'),rels,'</Relationships>',link+'</Relationships>'),
    types,'</Types>','<Override PartName="/'+part+'" ContentType="'+mime+'"/></Types>');
}

test('S-P22 all real volatile caches survive unrelated AST edits and both compilers byte for byte',()=>{
  const ids=[];
  let total=0;
  for(const name of readdirSync(dir).filter(n=>n.endsWith('.xlsx')).sort()){
    const bytes=readFileSync(join(dir,name));
    if(!Buffer.from(bytes).includes('volatile-readings.xml')) continue;
    const parts=unzipSync(bytes), path='xl/volatile-readings.xml';
    const doc=open(bytes);
    const expected=name.match(/^xlsx-(70|77|87|94)-/u)?2:1;
    ids.push(Number(name.split('-')[1]));
    const entries=inspect(doc);
    assert.equal(entries.length,expected);
    total+=expected;
    assert.equal(cache(doc).partPath,path);
    assert.equal(cache(doc).relationshipId,'rVolatileReadings');
    assert.deepEqual(entries.map(t=>[t.title,t.dataType,t.valueType,t.value,t.detail,t.dependencies]),[
      ['EchoInk.SampleSoundings','realTimeData','n','14',['North gate'],[{sheetId:first,reference:'B5'}]],
      ['EchoInk.SampleSoundings','realTimeData','s','North gauge checked at 06:20',['Witness date and time'],
        [{sheetId:first,reference:'A11'}]],
    ].slice(0,expected));
    schema(parts,path,'transitional');
    set(doc,first,'Z42',101);
    round(doc,(copy,out)=>{
      assert.deepEqual(inspect(copy),entries);
      assert.deepEqual(cache(copy),cache(doc));
      assert.deepEqual(out[path],parts[path]);
      for(const item of entries) for(const {sheetId,reference} of item.dependencies) {
        assert.ok(copy.ast().worksheets.get(sheetId).cells.some(c=>c.reference===reference));
      }
    });
    doc.close();
  }
  assert.deepEqual(ids.sort((a,b)=>a-b),[62,67,70,73,77,81,87,94,101]);
  assert.equal(total,13);
});

test('S-P22 CT_Vol* ST_Vol* · ordered arguments, empty slots, defaults and escaped strings in both families',()=>{
  const doc=open(seed());
  const expected=[
    ['Offline\tServer','realTimeData','n','0',['','A\nB'],'1:B2 · 7:A1'],
    ['Offline\tServer','realTimeData','s','_x0041_',[],'1:A1'],
    ['Local','realTimeData','b','0',[],'1:D4'],
    ['Warehouse','olapFunctions','e','#N/A',['1'],'1:A1 · 1:C3'],
  ];
  const check=copy=>assert.deepEqual(inspect(copy).map(t=>[t.title,t.dataType,t.valueType,t.value,t.detail,t.reference]),expected);
  check(doc);
  assert.equal(doc.ast().worksheets.get(other).name,'Other');
  for(const conformance of ['strict','transitional']){
    doc.apply({kind:'document.setConformance',conformance});
    check(doc);
    round(doc,(copy,out)=>{
      schema(out,part,conformance);
      check(copy);
      assert.ok(strFromU8(out[part]).includes('_x005F_x0041_'));
      assert.ok(!strFromU8(out[part]).includes('t="n"'));
      assert.deepEqual(cache(copy),cache(doc));
    });
  }
  doc.close();
});

test('S-P22 dependent references follow axis and band edits, history and worksheet removal',()=>{
  const doc=open(seed());
  const begin=doc.ast();
  apply(doc,{kind:'sheet.insertRows',beforeRow:2,count:2});
  assert.deepEqual(snapshot(doc),[[[first,'B4'],[other,'A1']],[[first,'A1']],[[first,'D6']],[[first,'A1'],[first,'C5']]]);
  assert.ok(doc.undo());assert.equal(doc.ast(),begin);assert.ok(doc.redo());
  apply(doc,{kind:'sheet.insertCells',direction:'right',range:'B4'});
  assert.deepEqual(snapshot(doc)[0],[[first,'C4'],[other,'A1']]);
  apply(doc,{kind:'sheet.deleteRows',startRow:1,count:1});
  assert.deepEqual(snapshot(doc),[[[first,'C3'],[other,'A1']],[[first,'D5']],[[first,'C4']]]);
  doc.apply({kind:'workbook.deleteSheet',sheetId:other});
  assert.deepEqual(snapshot(doc),[[[first,'C3']],[[first,'D5']],[[first,'C4']]]);
  round(doc,(copy,out)=>{
    assert.deepEqual(cache(copy),cache(doc));
    schema(out,part,'transitional');
  });
  apply(doc,{kind:'sheet.deleteColumns',startColumn:3,count:2});
  assert.equal(cache(doc),undefined);
  round(doc,(copy,out)=>{
    assert.equal(cache(copy),undefined);
    assert.equal(out[part],undefined);
    for(const path of [rels,types]) assert.ok(!strFromU8(out[path]).includes('volatile.xml'));
  });
  doc.close();
});

test('S-P22 invalid owners, references, target declarations, multiplicities, enums and order are rejected',()=>{
  const data=seed();
  const bad=(files,pattern)=>{
    let doc;
    try {assert.throws(()=>{doc=open(files);doc.compile({mode:'full'})},pattern)} finally {doc?.close()}
  };
  const strict=open(data);
  strict.apply({kind:'document.setConformance',conformance:'strict'});
  const migrated=unzipSync(strict.serialize());
  strict.close();
  for(const [family,base] of [['strict',migrated],['transitional',data]]){
    for(const [old,next,issue] of [
      ['type="realTimeData"','','volType/@type'],['type="realTimeData"','type="other"','volType/@type'],
      ['first="Local"','','main/@first'],[' t="b"',' t="z"','tp/@t'],['<v>0</v>','','tp/v'],
      ['<tr s="1" r="D4"/>','','tp/tr'],['s="7"','','tr/@s'],['r="B2"','','tr/@r'],
      ['<main first="Local"><tp t="b"><v>0</v><tr s="1" r="D4"/></tp></main>','<main first="Local"/>','tp'],
      ['<v>0</v><stp/>','<stp/><v>0</v>','volatile.xml'],
    ]){
      const broken=replace(base,part,old,next);
      schema(broken,part,family,false);
      bad(broken,new RegExp(issue,'u'));
    }
    for(const [from,to,issue] of [['s="7"','s="2"',/tr\/@s/u],['r="C3"','r="XFE1"',/tr\/@r/u]]){
      const broken=replace(base,part,from,to);
      schema(broken,part,family);
      bad(broken,issue);
    }
    for(const body of ['','<volType type="realTimeData"/>']){
      const broken=replace(base,part,/<volType .+<\/volType>/u,body);
      schema(broken,part,family,false);
      bad(broken,body?/main/u:/volType/u);
    }
  }
  bad(replace(data,rels,link,link+link.replace('rCache','rCache2')),/multiple volatileDependencies/u);
  bad(replace(data,rels,link,''),/unreferenced data source/u);
  bad(replace(data,types,mime,'application/xml'),/content type/u);
  bad(replace(data,rels,link,link.replace('Target=','TargetMode="External" Target=')),/internal/u);
  bad({...data,[part]:strToU8('<wrong xmlns="'+ns+'"/>')},/volTypes root/u);
  const relationships=rel=>strToU8('<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'+rel+'</Relationships>');
  const wrongOwner=replace(data,rels,link,'');
  wrongOwner['xl/worksheets/_rels/sheet1.xml.rels']=relationships(link.replace('cache/volatile.xml','../cache/volatile.xml'));
  bad(wrongOwner,/owner must be the workbook/u);
  const outgoing={...data,'xl/cache/_rels/volatile.xml.rels':relationships(
    '<Relationship Id="rBad" Type="'+role.replace('volatileDependencies','hyperlink')+'" TargetMode="External" Target="https://example.invalid/"/>')};
  bad(outgoing,/Unexpected outgoing/u);
  bad(replace(data,rels,'Target="cache/volatile.xml"','Target="cache/absent.xml"'),/existing internal part/u);

});
test('S-P22 retain extensions on shift and roll back removal if the last topic has an extension owner',()=>{
  const extra='<extLst><ext uri="{65C062D0-7082-41CA-B4A0-010203040506}"><v:keep xmlns:v="urn:test">saved</v:keep></ext></extLst>';
  const doc=open(seed(xml.replace('</volTypes>',extra+'</volTypes>')));
  apply(doc,{kind:'sheet.insertColumns',beforeColumn:1,count:1});
  assert.deepEqual(snapshot(doc)[0],[[first,'C2'],[other,'A1']]);
  doc.apply({kind:'workbook.deleteSheet',sheetId:other});
  const before=doc.ast();
  assert.throws(()=>apply(doc,{kind:'sheet.deleteRows',startRow:1,count:4}),{code:'XLSX_BOUND_OBJECT'});
  assert.equal(doc.ast(),before);
  round(doc,(copy,out)=>{
    schema(out,part,'transitional');
    assert.deepEqual(cache(copy),cache(doc));
    assert.ok(strFromU8(out[part]).includes('>saved</v:keep>'));
  });
  doc.close();
});

test('S-P22 nonconsecutive sheet IDs stay stable across reordering and removal of the last dependent sheet',()=>{
  const single='<volTypes xmlns="'+ns+'"><volType type="realTimeData"><main first="Offline">'
    +'<tp t="s"><v/><stp/><tr s="7" r="A1"/></tp></main></volType></volTypes>';
  const doc=open(seed(single));
  const [topic]=inspect(doc);
  assert.deepEqual([topic.value,topic.detail,topic.dependencies],['',[''],[{sheetId:other,reference:'A1'}]]);
  doc.apply({kind:'workbook.moveSheet',sheetId:other,position:0});
  assert.equal(doc.ast().workbook.sheets[0].id,other);
  round(doc,(copy,out)=>{
    assert.deepEqual(inspect(copy),[topic]);
    assert.equal(strFromU8(out[part]),single);
  });
  doc.apply({kind:'workbook.deleteSheet',sheetId:other});
  round(doc,(copy,out)=>{
    assert.deepEqual(inspect(copy),[]);
    assert.equal(cache(copy),undefined);
    assert.equal(out[part],undefined);
    assert.ok(!strFromU8(out[rels]).includes('rCache'));
    assert.ok(!strFromU8(out[types]).includes(mime));
  });
  doc.close();
});
