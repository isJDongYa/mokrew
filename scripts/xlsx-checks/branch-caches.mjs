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
import { documentCheck } from '../document-check.mjs';
import assert from 'node:assert/strict';
import {test} from 'node:test';
import { join } from 'node:path';
import {readFileSync} from 'node:fs';
import {strFromU8 as text,strToU8 as bytes,unzipSync,zipSync} from 'fflate';
import { xlsxPart, createXlsxDocumentSession as open } from '../xlsx-session.mjs';

const checkFiles = documentCheck('xlsx', 'branch-caches');

const home=checkFiles.fixtures;
const {validateXlsxPackageForSave:validate}=await xlsxPart('spreadsheet/validation.js');
const {recalculateXlsxWorkbook:recalculate}=await xlsxPart('spreadsheet/calculationEditor.js');
const page='xl/worksheets/ledger.xml',locked='xl/worksheets/locked.xml',sheetId='workbook:sheet:2';
const mc='http://schemas.openxmlformats.org/markup-compatibility/2006';
const openBook=raw=>open('Cached.xlsx',raw,{preview:false});
const f='<x:f>SUM(B4:B5)</x:f>',v='<x:v>23</x:v>',otherF='<x:f>13+11</x:f>',otherV='<x:v>24</x:v>';
const alt=(active,inactive,fallback=false)=>'<mc:AlternateContent><mc:Choice Requires="'+(fallback?'unknown':'x')+'">'+
  (fallback?inactive:active)+'</mc:Choice><mc:Fallback>'+(fallback?active:inactive)+'</mc:Fallback></mc:AlternateContent>';
const value=(book,cell)=>book.readWorkbookView({view:'xlsx-agent-ast',selector:{scope:'cell',sheetId,cell}}).xlsx.cell.value;
const change={kind:'sheet.setCell',sheet:sheetId,cell:'B4',value:9};

for(const family of ['strict','transitional']){
  const raw=readFileSync(join(home,'xlsx-39-'+family+'-calibration-schema.xlsx'));
  const original=unzipSync(raw),input=text(original[page]),namespace=input.match(/xmlns:x="([^"]+)"/u)[1];
  const make=(markup,outer=true)=>{
    const pkg=unzipSync(raw);
    const source=input.replace('<x:worksheet ','<x:worksheet xmlns:mc="'+mc+'" xmlns:unknown="urn:unrecognized" '+
      'mc:Ignorable="unknown" mc:ProcessContent="unknown:materialize" ').replace(f+v,markup);
    pkg[page]=bytes(outer?source.replace(/<x:sheetData>[\s\S]*?<\/x:sheetData>/u,grid=>alt(grid,'<x:sheetData/>')):source);
    return zipSync(pkg);
  };
  for(const [label,markup,dormant,outer=true] of [
    ['choice formula and value',alt(f+v,otherF+otherV),otherF+otherV],
    ['fallback formula and value',alt(f+v,otherF+otherV,true),otherF+otherV],
    ['choice formula only',alt(f,otherF)+v,otherF],
    ['fallback value only',f+alt(v,otherV,true),otherV],
    ['separate scopes',alt(f,otherF,true)+alt(v,otherV),otherF],
    ['nested branches',alt(alt(f+v,otherV,true),otherF+otherV),otherF+otherV],
    ['direct grid',alt(f+v,otherV),otherV,false],
    ['process content','<unknown:materialize>'+f+v+'</unknown:materialize>','<unknown:materialize>'],
    ['prefix and comment',f+alt('<a:v xmlns:a="'+namespace+'"><!--retain-->23</a:v>',otherV),'<!--retain-->'],
    ['missing cache',alt(f,otherF+otherV),otherF+otherV],
    ['shadowed prefix','<mc:AlternateContent xmlns:g="'+namespace+'"><mc:Choice Requires="g" xmlns:x="urn:other">'+
      '<g:f>SUM(B4:B5)</g:f></mc:Choice><mc:Fallback>'+otherV+'</mc:Fallback></mc:AlternateContent>',otherV],
  ])test(family+' formula cache uses the selected physical node · '+label,t=>{
    const src=make(markup,outer),book=openBook(src);
    t.after(()=>book.close());
    assert.deepEqual(book.ast().parseDiagnostics,[]);
    assert.deepEqual(Buffer.from(book.serialize()),Buffer.from(src));
    book.apply(change);
    const verify=target=>{
      assert.equal(value(target,'B4'),9);
      assert.equal(value(target,'B6'),27);
      assert.equal(target.ast().worksheets.get(sheetId).cells.find(c=>c.reference==='B6').content.value,27);
    };
    verify(book);
    for(const mode of ['incremental','full']){
      const saved=book.compile({mode}),pkg=unzipSync(saved.bytes);
      if(mode==='incremental')assert.deepEqual(saved.report.unplanned,[]);
      assert.deepEqual(pkg[locked],original[locked]);
      const xml=text(pkg[page]);
      assert.ok(xml.includes(dormant),xml);
      assert.ok(!xml.includes('<x:v>23</x:v>'));
      validate(new Map(Object.entries(pkg)));
      const again=openBook(saved.bytes);
      try{verify(again)}finally{again.close()}
    }
    book.undo();assert.equal(value(book,'B4'),5);
    book.redo();verify(book);
  });
  test(family+' explicit package recalculation preserves unselected values and updates selected CDATA',()=>{
    const pkg=unzipSync(make(alt(f+'<x:v><![CDATA[1000]]></x:v>',otherF+otherV,true)));
    const entries=new Map(Object.entries(pkg));
    recalculate(entries);
    const xml=text(entries.get(page));
    assert.ok(xml.includes(otherF+otherV)&&xml.includes(f+v),xml);
    validate(entries);
    const saved=openBook(zipSync(Object.fromEntries(entries)));
    try{assert.equal(value(saved,'B6'),23)}finally{saved.close()}
  });
}
