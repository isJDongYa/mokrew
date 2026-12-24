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
import {readFileSync} from 'node:fs';
import {resolve,join} from 'node:path';
import {test} from 'node:test';
import {strFromU8,strToU8,unzipSync,zipSync} from 'fflate';
import {blank,open,read,set,sheet as sheetId} from '../xlsx-function-roundtrip.mjs';

import { documentCheck } from '../document-check.mjs';
import { xlsxReference } from '../xlsx-session.mjs';
const {fixtures}=documentCheck('xlsx', 'break-links');
const samples=xlsxReference('consolidation');
const file=resolve(fixtures,'xlsx-10-formula-auditing.xlsx');
const input=readFileSync(file);
const rel='xl/externalLinks/_rels/externalLink1.xml.rels',part='xl/externalLinks/externalLink1.xml',sheet='xl/worksheets/sheet1.xml';
const normal='http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLinkPath';
const missing='http://schemas.microsoft.com/office/2006/relationships/xlExternalLinkPath/xlPathMissing';
const rows=doc=>doc.inspectPackage({view:'workbook-package',section:'data-sources'}).rows.filter(x=>x.kind==='external-book');
const command={kind:'workbook.removeExternalReference',part,externalReferenceId:'workbook:external-reference:0',keepValues:true};
function variant(...changes){
  const pkg=unzipSync(input);
  for(const [name,find,replacement] of changes){
    const prev=strFromU8(pkg[name]);
    const next=prev.replace(find,replacement);
    assert.notEqual(next,prev);
    pkg[name]=strToU8(next);
  }
  return zipSync(pkg);
}
function both(s,check){
  for(const mode of ['incremental','full']){
    const bytes=s.compile({mode}).bytes;
    const other=open(file,bytes,{preview:false});
    try{check(other,unzipSync(bytes))}finally{other.close()}
  }
}
function refused(doc,edit,expected){
  const original=doc.serialize(),history=doc.historyInfo();
  assert.throws(()=>doc.apply(edit),expected);
  assert.deepEqual(doc.historyInfo(),history);
  assert.deepEqual(doc.serialize(),original);
}
test('U-G46 a missing location has no resolvable target, requires a new explicit source',()=>{
  const data=variant([rel,normal,missing],[rel,'file:///fixture/remote-readings.xlsx','Remote']);
  const doc=open(file,data,{preview:false});
  try{
    const [book]=rows(doc);
    assert.equal(book.title,'Remote');
    assert.equal(book.pathMissing,true);
    assert.equal(book.target,undefined);
    assert.equal(book.externalReferenceId,command.externalReferenceId);
    const ext=doc.readWorkbookView({view:'xlsx-agent-ast',selector:{scope:'extensions',limit:100}}).xlsx.items;
    assert.equal(ext.find(row=>row.kind==='external-reference').pathMissing,true);
    const path=resolve(file,'..','replacement.xlsx');
    const upstream=variant(['xl/workbook.xml',/name="Reference audit"/u,'name="Remote"']);
    const change={part,path,base64:Buffer.from(upstream).toString('base64')};
    refused(doc,{kind:'workbook.refreshLinkedWorkbook',...change},/replacement/u);
    doc.apply(set('H14','Local edit'));
    both(doc,(copy,pkg)=>{
      assert.equal(rows(copy)[0].pathMissing,true);
      assert.equal(read(copy,'H14').value,'Local edit');
      assert.deepEqual(pkg[rel],unzipSync(data)[rel]);
    });
    doc.apply({kind:'workbook.replaceLinkedWorkbook',...change});
    both(doc,(copy,pkg)=>{
      assert.equal(rows(copy)[0].title,'replacement.xlsx');
      assert.ok(!rows(copy)[0].pathMissing);
      assert.ok(strFromU8(pkg[rel]).includes(normal));
    });
    assert.ok(doc.undo());
    assert.equal(rows(doc)[0].pathMissing,true);
  }finally{doc.close()}
});
test('U-G46 relationship vocabulary and external target mode are checked exactly',()=>{
  for(const changes of [[[rel,normal,missing+'2']],[[rel,normal,missing],[rel,'TargetMode="External"','TargetMode="Internal"']]]){
    assert.throws(()=>open(file,variant(...changes),{preview:false}),/external|relationship|target|missing/iu);
  }
});
test('U-G46 break link keeps typed values and same-sheet dependencies, undo restores the formula',()=>{
  const bytes=variant([sheet,'<c r="B14">','<c r="B14" s="0">'],
    [sheet,'<c r="C14" t="n"><v>52</v></c>',`<c r="C14"><f>B14+1</f><v>53</v></c>`]);
  const doc=open(file,bytes,{preview:false});
  try{
    assert.equal(rows(doc)[0].externalReferenceId,command.externalReferenceId);
    assert.equal(read(doc,'B14').formula.text,'[1]Remote!$B$4');
    refused(doc,{...command,part:'xl/other.xml'},/changed/u);
    doc.apply(command);
    const verify=(copy,pkg)=>{
      assert.deepEqual(rows(copy),[]);
      assert.equal(read(copy,'B14').value,52);
      assert.equal(read(copy,'B14').formula,undefined);
      assert.equal(read(copy,'B14').styleIndex,0);
      assert.equal(read(copy,'C14').formula.text,'B14+1');
      assert.equal(read(copy,'C14').value,53);
      assert.equal(pkg[part],undefined);assert.equal(pkg[rel],undefined);
    };
    both(doc,verify);
    assert.ok(doc.undo());
    assert.equal(read(doc,'B14').formula.text,'[1]Remote!$B$4');
    assert.ok(doc.redo());both(doc,verify);
  }finally{doc.close()}
});
test('U-G46 broken links refuse missing caches, protected cells, grouped formulas and non-cell hosts atomically',()=>{
  for(const [change,why] of [
    [[sheet,'$B$4</f><v>52</v>','$B$4</f>'],/Missing saved/u],
    [[sheet,'</sheetData>','</sheetData><sheetProtection sheet="1"/>'],/protect/iu],
    [[sheet,'<f>[1]Remote','<f t="array" ref="B14">[1]Remote'],/group/u],
  ]){
    const doc=open(file,variant(change),{preview:false});
    try{refused(doc,command,why)}finally{doc.close()}
  }
  const doc=open(file,input,{preview:false});
  try{
    doc.apply({kind:'workbook.upsertDefinedName',name:'Feed',formula:"'[1]Remote'!$B$4"});
    refused(doc,command,/outside ordinary/u);
  }finally{doc.close()}
});
test('U-G46 refresh updates a quoted remote cell, dependents and cached results in one revision',()=>{
  const source=blank('source.xlsx',{preview:false});
  const path=resolve(file,'..','source.xlsx');
  const doc=open(file,variant([sheet,'<c r="C14" t="n"><v>52</v></c>',
    '<c r="C14"><f>B14*2</f><v>104</v></c>'],[sheet,"[1]Remote!$B$4","'[1]Remote'!$B$4"]),{preview:false});
  try{
    source.apply({kind:'workbook.renameSheet',sheetId:sheetId,name:'Remote'});
    source.apply(set('B4',73));
    const change={part,path,base64:Buffer.from(source.serialize()).toString('base64')};
    doc.apply({kind:'workbook.replaceLinkedWorkbook',...change});
    assert.equal(read(doc,'B14').value,52);
    const refresh={kind:'workbook.refreshLinkedWorkbook',...change};
    doc.apply(refresh);
    function refreshed(copy){
      assert.equal(read(copy,'B14').value,73);
      assert.equal(read(copy,'B14').formula.text,"'[1]Remote'!$B$4");
      assert.equal(read(copy,'C14').value,146);
      assert.equal(read(copy,'C14').formula.text,'B14*2');
    }
    refreshed(doc);
    assert.ok(doc.undo());
    assert.equal(read(doc,'B14').value,52);
    assert.equal(read(doc,'C14').value,104);
    assert.ok(doc.redo());
    both(doc,refreshed);
    doc.apply({kind:'workbook.recalculate'});
    refreshed(doc);
    doc.apply(command);
    both(doc,copy=>{
      assert.equal(read(copy,'B14').value,73);
      assert.equal(read(copy,'B14').formula,undefined);
      assert.equal(read(copy,'C14').value,146);
    });
  }finally{doc.close();source.close()}
});
for(const name of ['single','pair','labels']){
  test('U-G25 External missing source marker survives local edit and both compilers · '+name,()=>{
    const path=join(samples,name+'.xlsx');
    const bytes=readFileSync(path),doc=open(path,bytes,{preview:false});
    try{
      const [book]=rows(doc);
      assert.equal(book.title,'Trend');assert.equal(book.pathMissing,true);assert.equal(book.target,undefined);
      assert.equal(book.cacheState,'unavailable');
      const j5=name==='single'?14:25;
      assert.equal(read(doc,'J5').value,j5);
      doc.apply(set('N21','After External'));
      both(doc,(copy,pkg)=>{
        assert.equal(read(copy,'J5').value,j5);
        assert.equal(read(copy,'N21').value,'After External');
        if(name==='labels')assert.equal(read(copy,'K13').value,28);
        assert.deepEqual(rows(copy),[book]);
        const before=unzipSync(bytes);
        // The full serializer normalizes XML line endings in OPC relationships.
        assert.equal(strFromU8(pkg[rel]).replaceAll('\r\n','\n'),strFromU8(before[rel]).replaceAll('\r\n','\n'));
        for(const name of [part,'xl/xmlMaps.xml','customXml/itemProps1.xml','customXml/itemProps2.xml']){
          assert.ok(before[name],name);
          assert.deepEqual(pkg[name],before[name],name);
        }
      });
    }finally{doc.close()}
  });
}

test('U-G25 External compatibility is limited to known bindings and GUID spelling',()=>{
  const path=join(samples,'pair.xlsx'),bytes=readFileSync(path);
  const props='customXml/itemProps2.xml',app='docProps/app.xml',maps='xl/xmlMaps.xml';
  function reject(part,find,replacement,reason){
    const pkg=unzipSync(bytes);
    const xml=strFromU8(pkg[part]),next=xml.replace(find,replacement);
    assert.notEqual(next,xml);
    pkg[part]=strToU8(next);
    assert.throws(()=>{
      const doc=open(path,zipSync(pkg),{preview:false});
      try{doc.apply(set('N21','No repair'));doc.compile({mode:'full'})}
      finally{doc.close()}
    },reason);
  }
  reject(props,'157d6a46','157z6a46',/invalid custom XML itemID/u);
  reject(props,/\{[a-f0-9-]+\}/u,'{c2cc5861-836b-404b-b41f-7f1f190eb855}',/Duplicate custom XML itemID/u);
  reject(maps,'DataBindingLoadMode="1"','DataBindingLoadMode="2"',/xmlMaps\.xml/u);
  reject(maps,'ConnectionID="1"','ConnectionID="88"',/connection/iu);
  reject(app,/<Application>[^<]+<\/Application>/u,'<Application>Other writer</Application>',/xmlMaps\.xml|invalid custom XML itemID/u);
});
