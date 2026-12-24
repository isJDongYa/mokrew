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
import {join} from 'node:path';
import {readFileSync} from 'node:fs';
import {unzipSync,zipSync,strToU8} from 'fflate';
import { createEmptyXlsxDocumentSession as blank,createXlsxDocumentSession as open } from '../xlsx-session.mjs';

const check=documentCheck('xlsx', 'command-feedback');
const sheetId='workbook:sheet:1', opts={preview:false};
const edit=(cell,value)=>({kind:'sheet.setCell',cell,value,sheet:sheetId});
const typed=(cell,content)=>({kind:'sheet.setTypedCell',cell,content,sheetId});
const read=(s,selector,expected)=>s.readWorkbookView({view:'xlsx-agent-ast',selector,expected}).xlsx;
const cell=(s,cell)=>read(s,{scope:'cell',sheetId,cell}).cell;
const batch=(...commands)=>({kind:'document.batch',commands});
const availability=(s,{kind,sheet,sheetId:id,...parameters},expected)=>
  read(s,{scope:'availability',commandKind:kind,sheetId:sheet??id,parameters},expected);
test('C-032 same generation, scalar errors and merge conflicts agree across query, prepare, apply and batch',()=>{
  const s=blank('check.xlsx',opts);
  s.apply({kind:'sheet.mergeCells',sheetId,range:'A1:B2'});
  const baseline=s.state(), before=s.serialize();
  for (const [command,field,code] of [
    [edit('E1',{}),'value'],[edit('D2',Infinity),'value'],[edit('XFE1',2),'cell'],
    [typed('A1048577',{kind:'number',value:2}),'cell'],
    [typed('C2',{kind:'number',value:Infinity}),'content'],
    [edit('B2',8),'cell','XLSX_MERGED_CELL'],[typed('B1',{kind:'number',value:2}),'cell','XLSX_MERGED_CELL'],
  ]) {
    const response=availability(s,command,baseline);
    const expected={sheetId,cell:command.cell,field,code:code??'XLSX_INVALID_ARGUMENT',retryable:false,
      ...(code==='XLSX_MERGED_CELL'?{range:'A1:B2',anchor:'A1'}:{})};
    assert.notEqual(response.status,'available');
    assert.equal(response.precondition,undefined);
    for (const [key,value] of Object.entries(expected)) assert.equal(response[key],value,command.cell+' '+key);
    for(const op of ['prepare','apply']) {
      assert.throws(()=>s[op](command,baseline),{...expected,commandIndex:0});
      assert.throws(()=>s[op](batch(edit('Z1',123),command),baseline),{...expected,commandIndex:1});
      assert.deepEqual(s.state(),baseline);
      assert.deepEqual(s.serialize(),before);
    }
  }
  s.close();
});

test('C-032 successful edits publish once, stale generations require reread, stale plans require re-prepare',()=>{
  for(const path of ['direct','batch','prepared']) {
    const s=blank('check.xlsx',opts);
    const first=s.state(), command=edit('B1',3),group=batch(edit('A1',1),command);
    assert.equal(availability(s,command,first).status,'available');
    const plan=s.prepare(command,first);
    assert.equal(cell(s,'B1').present,false);
    if(path==='prepared') s.commit(plan.token);
    else s.apply(path==='direct'?command:group,first);
    const after=s.state();
    assert.equal(after.generation,first.generation+1);
    assert.equal(cell(s,'B1').value,3);
    const stale={code:'XLSX_STALE_REVISION',retryable:true,currentGeneration:after.generation};
    for (const fn of [()=>availability(s,command,first),()=>s.prepare(command,first),()=>s.apply(command,first),()=>s.apply(group,first)])
      assert.throws(fn,stale);
    assert.throws(()=>s.commit(plan.token),{code:'XLSX_STALE_PLAN',retryable:true});
    assert.deepEqual(s.state(),after);
    s.undo();
    assert.equal(cell(s,'B1').present,false);
    assert.equal(cell(s,'A1').present,false);
    s.close();
  }
});

test('C-033 invalid coordinates stay local, healthy sheets remain readable, unsafe full rewrites fail',()=>{
  const s=blank('input.xlsx',opts);
  s.apply({kind:'workbook.addSheet',name:'Invalid'});
  s.apply(edit('B1','intact'));
  const parts=unzipSync(s.serialize());
  const {id:other,partPath:path}=s.ast().workbook.sheets.find(sheet=>sheet.name==='Invalid');
  assert.ok(parts[path]);
  s.close();
  parts[path]=strToU8('<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>'
    +'<row r="3"><c r="A2"><v>4</v></c></row></sheetData></worksheet>');
  parts['xl/opaque.xml']=strToU8('<private xmlns="urn:example">untouched</private>');
  const input=Buffer.from(zipSync(parts));
  const damaged=open('broken.xlsx',input,opts);
  assert.equal(cell(damaged,'B1').value,'intact');
  assert.ok(read(damaged,{scope:'diagnostics',sheetId:other}).items.some(d=>d.partPath===path && d.message?.includes('A2')));
  assert.throws(()=>read(damaged,{scope:'cell',sheetId:other,cell:'A2'}),/无法解析/u);
  assert.throws(()=>damaged.compile({mode:'full'}));
  assert.deepEqual(damaged.serialize(),input);
  damaged.close();
});

test('C-033 drawing diagnostics stay tied to the source part, over-budget inspection is read-only',()=>{
  const file='xlsx-136-unavailable-drawing-resources.xlsx';
  const original=readFileSync(join(check.fixtures,file));
  const s=open(file,original,opts);
  const owner=s.ast().workbook.sheets.find(sheet=>sheet.name==='Image inventory').id;
  const issues=read(s,{scope:'diagnostics'}).items;
  for(const code of ['unsupported-image-type','missing-relationship']) {
    const entry=issues.find(item=>item.code===code);
    assert.ok(entry?.sourceNodeId && entry.partPath,code);
  }
  const before=s.state();
  assert.throws(()=>read(s,{scope:'precedents',sheetId:owner,cell:'A1',scanLimit:1}),{code:'XLSX_READ_BUDGET'});
  assert.deepEqual(s.state(),before);
  assert.deepEqual(s.serialize(),original);
  s.apply({...edit('C3','updated'),sheet:owner});
  const out=s.serialize(), saved=unzipSync(out), initial=unzipSync(original);
  for(const path of ['xl/media/station-reference-legacy.emf','xl/drawings/survey-images.xml']) {
    assert.ok(saved[path]?.length);
    assert.deepEqual(saved[path],initial[path]);
  }
  const copy=open(file,out,opts);
  assert.equal(read(copy,{scope:'cell',sheetId:owner,cell:'C3'}).cell.value,'updated');
  copy.close();
  s.close();
});
