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
import {readFileSync} from 'node:fs';
import {join} from 'node:path';
import {test} from 'node:test';
import {unzipSync,zipSync} from 'fflate';
import { createEmptyXlsxDocumentSession as blank, createXlsxDocumentSession as open } from '../xlsx-session.mjs';

const checkFiles = documentCheck('xlsx', 'derived-output');

const fixture=checkFiles.fixtures;
const png=readFileSync(join(fixture,'xlsx-97-new-floating.png'));
const sheetId='workbook:sheet:1',file='same-revision.xlsx';
const set=(cell,value)=>({kind:'sheet.setCell',sheet:sheetId,cell,value});
const rows=[
  ['0012','He said "OK"','A,B;C\tD',null],
  ['行一\n行二','=1+1','safe',21],
  ['third','next','last',null],
  ...Array.from({length:5},(_,i)=>['line '+(i+4),'next','last',i-2]),
];
function seed(s){
  s.apply({kind:'sheet.setRange',sheet:sheetId,startCell:'A1',values:rows});
  s.apply({...set('D3',null),formula:{kind:'normal',text:'D2*2'}});
  s.apply({kind:'sheet.addImage',sheetId,name:'split',anchor:{kind:'oneCell',from:{row:3,column:2},width:110,height:65},
    mimeType:'image/png',dataBase64:png.toString('base64')});
  s.apply({kind:'sheet.setPrintSettings',sheetId,pageSetup:{paperSize:9},
    rowBreaks:[{id:3,manual:true}],columnBreaks:[{id:2,manual:true}]});
}
const read=(s,request)=>s.readWorkbookView({view:'print',sheet:sheetId,page:1,...request});
const exportText=(s,request)=>s.exportDelimited({sheetId,range:'A1:D8',...request});
const pin=s=>s.readWorkbookView({view:'xlsx-agent-ast',pinAst:true,selector:{scope:'sheet',sheetId}}).astStamp;
const status=s=>({state:s.state(),history:s.historyInfo(),audit:s.auditTrail(),stamp:pin(s)});
const expectedText=delimiter=>[
  ['"0012"','"He said ""OK"""','"A,B;C\tD"','""'],
  ['"行一\n行二"','"\'=1+1"','"safe"','"21"'],
  ['"third"','"next"','"last"','"42"'],
  ...Array.from({length:5},(_,i)=>['"line '+(i+4)+'"','"next"','"last"','"'+(i-2)+'"']),
].map(row=>row.join(delimiter)).join('\r\n')+'\r\n';

function unchanged(s,fn){
  const bytes=s.serialize(),ast=s.ast(),before=status(s);
  fn(before.state);
  assert.equal(s.ast(),ast);
  assert.deepEqual(status(s),before);
  assert.deepEqual(s.serialize(),bytes);
}
function verify(s){
  unchanged(s,expected=>{
    for(const delimiter of [',',';','\t']){
      const out=exportText(s,{delimiter,expected,formatted:true});
      assert.deepEqual(out.bytes,Buffer.from(expectedText(delimiter)));
      assert.deepEqual([out.rows,out.columns],[8,4]);
      assert.deepEqual(out.revision,s.state());
      assert.equal(out.losses.find(i=>i.kind==='values-only').formulas,1);
      assert.equal(out.losses.find(i=>i.kind==='guarded-text').count,1);
    }
    const pages=Array.from({length:4},(_,i)=>read(s,{page:i+1,expected}));
    const clips=[[0,0,61,20],[0,20,61,45],[61,0,49,20],[61,20,49,45]];
    const found=new Map();
    for(const [index,page] of pages.entries()){
      assert.equal(page.count,4);
      assert.deepEqual(page.columns.map(col=>col.index),index<2?[1,2]:[3,4]);
      assert.deepEqual(page.rows.map(row=>row.index),index%2?[4,5,6,7,8]:[1,2,3]);
      assert.equal(page.objects.length,1);
      const [obj]=page.objects;
      const image=s.readPreviewResource(obj.resourceId);
      assert.equal(image.mimeType,'image/png');assert.deepEqual(image.bytes,png);
      assert.throws(()=>s.readPreviewResource('xl/workbook.xml'),/not found/u);
      assert.deepEqual([obj.sourceWidth,obj.sourceHeight,obj.name],[110,65,'split']);
      assert.deepEqual([obj.clipX,obj.clipY,obj.width,obj.height],clips[index]);
      assert.equal(obj.id,pages[0].objects[0].id);
      for(const c of page.cells.flatMap(row=>row.cells)){
        if(!c.occupied)continue;
        assert.ok(!found.has(c.ref),c.ref);
        found.set(c.ref,String(c.value));
      }
    }
    assert.equal(found.size,31);
    for(const [index,row] of rows.entries())for(const [column,raw] of row.entries()){
      const id='ABCD'[column]+(index+1);
      assert.equal(found.get(id),id==='D3'?'42':raw===null?undefined:String(raw),id);
    }
    assert.deepEqual(read(s,{page:1,expected}),pages[0]);
  });
}

for(const preview of [true,false])test('C-113 text and clipped print pages from one pinned revision, preview='+preview,()=>{
  const s=blank(file,{preview});
  try{
    seed(s);
    s.apply(set('C8','undone'));assert.ok(s.undo());
    assert.ok(s.state().dirty&&s.state().canRedo);
    verify(s);
    for(const mode of ['incremental','full']){
      const copy=open(file,s.compile({mode}).bytes,{preview});
      try{
        assert.ok(!copy.state().dirty);
        verify(copy);
        assert.equal(!!copy.ast().preview.deferred,!preview);
        if(!preview)assert.throws(()=>copy.preview(),{code:'XLSX_PREVIEW_DISABLED'});
      }finally{copy.close()}
    }
    const expected=s.state();
    assert.ok(s.redo());
    unchanged(s,()=>{
      for(const derive of [read,exportText])assert.throws(()=>derive(s,{expected}),{code:'XLSX_STALE_REVISION'});
      const cells=read(s,{page:4}).cells.flatMap(r=>r.cells);
      assert.equal(cells.find(c=>c.ref==='C8').value,'undone');
      assert.match(exportText(s,{}).bytes.toString(),/undone/);
    });
  }finally{s.close()}
});

test('C-113 early and in-progress cancellation preserve bytes, AST, dirty flag, undo and redo',()=>{
  const s=blank(file,{preview:false});
  try{
    seed(s);
    const copy=open(file,s.serialize(),{preview:false});
    try{
      s.apply(set('A1','pending'));assert.ok(s.undo());
      for(const doc of [s,copy])for(const [derive,limit] of [[read,2],[read,3],[exportText,4]]){
        unchanged(doc,expected=>{
          assert.throws(()=>derive(doc,{expected,signal:AbortSignal.abort()}),{name:'AbortError'});
          const controller=new AbortController(),{signal}=controller;
          let rounds=0;
          signal.throwIfAborted=()=>{
            if(++rounds===limit)controller.abort();
            AbortSignal.prototype.throwIfAborted.call(signal);
          };
          assert.throws(()=>derive(doc,{expected,signal}),{name:'AbortError'});
          assert.equal(rounds,limit);
        });
      }
      assert.ok(s.redo());assert.match(exportText(s,{}).bytes.toString(),/pending/);
      assert.ok(s.undo());verify(s);verify(copy);
    }finally{copy.close()}
  }finally{s.close()}
});

test('C-113 deferred indexed sheets print current rows without promoting the workbook',()=>{
  const base=blank(file);
  const parts=unzipSync(base.serialize());base.close();
  const body=Array.from({length:3400},(_,i)=>'<row r="'+(i+1)+'"><c r="A'+(i+1)+'"><v>'+(i+1)+'</v></c></row>').join('');
  parts['xl/worksheets/sheet1.xml']=Buffer.from('<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>'+body+'</sheetData></worksheet>');
  const s=open(file,Buffer.from(zipSync(parts)),{preview:false,paged:true,maxPromotionCells:10});
  try{
    assert.equal(s.ast().paged,true);
    s.apply(set('A3399',-7));
    unchanged(s,expected=>{
      const page=read(s,{reference:'A3399',expected});
      assert.ok(page.count>1);
      assert.equal(page.cells.flatMap(r=>r.cells).find(c=>c.ref==='A3399').value,'-7');
      assert.equal(exportText(s,{range:'A3399',expected}).bytes.toString(),'"-7"\r\n');
    });
    assert.equal(s.ast().paged,true);assert.equal(s.ast().preview.deferred,true);
  }finally{s.close()}
});
