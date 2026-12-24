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
import { readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { test } from 'node:test';
import { unzipSync } from 'fflate';
import { createXlsxDocumentSession } from '../xlsx-session.mjs';

const checkFiles = documentCheck('xlsx', 'solver');

const filename='xlsx-123-native-solver.xlsx';
const path=resolve(checkFiles.fixtures,filename);
const output=checkFiles.output;
const bytes=readFileSync(path);
const open=(source=bytes)=>createXlsxDocumentSession(path,source);
const id='workbook:sheet:1';
const constraints=[{left:'D9:D10',op:'le',right:"'Input limits'!B3:B4"},{left:'B4:C4',op:'ge',right:'B5:C5'}];
const read=(book,options={})=>book.readWorkbookView({view:'solver',sheetId:id,objective:'D8',mode:'max',variables:'$B$4,$C$4',constraints,...options});
const after=plan=>plan.values.map(value=>value.after);
const worksheet=book=>book.ast().worksheets.get(id);
const value=(book,reference)=>worksheet(book).cells.find(cell=>cell.reference===reference);
const approx=(a,b)=>assert.ok(Math.abs(a-b)<1e-6,`${a} != ${b}`);

test('XLSX-E178 computes maximum, minimum and explicit value with worksheet ranges and verifiable mixed-integer variables',()=>{
  const book=open();
  const continuous=read(book);
  assert.equal(continuous.status,'optimal');
  after(continuous).forEach((value,index)=>approx(value,[4.5,5.5][index]));
  approx(continuous.original,10);
  approx(continuous.optimum,34.5);
  assert.deepEqual(continuous.constraints[0].map(rule=>rule.right),[10,14.5]);
  approx(continuous.constraints[0][1].value,14.5);
  assert.deepEqual(after(read(book,{mode:'min'})),[1,2]);
  const goal=read(book,{mode:'value',value:'23'});
  assert.equal(goal.status,'optimal');
  approx(goal.optimum,23);
  const integer=read(book,{constraints:[...constraints,{left:'B4',op:'integer'}]});
  assert.deepEqual(after(integer),[4,6]);
  assert.equal(integer.optimum,34);
  const binary=read(book,{constraints:[{left:'B4:C4',op:'binary'},{left:'B4:C4',op:'different'}]});
  assert.deepEqual(after(binary),[1,0]);
  const free=read(book,{mode:'min',nonnegative:false,constraints:[{left:'B4:C4',op:'ge',right:'-2'}]});
  assert.deepEqual(after(free),[-2,-2]);
  assert.equal(free.optimum,-14);
  assert.equal(read(book,{constraints:[{left:'B4',op:'le',right:'-1'}]}).status,'infeasible');
  assert.equal(read(book,{constraints:[]}).status,'unbounded');
  assert.throws(()=>read(book,{objective:'D11'}),/cannot multiply/u);
  assert.throws(()=>read(book,{variables:'D9'}),/editable number or blank/u);
  assert.throws(()=>read(book,{constraints:[{left:'D9',op:'integer'}]}),/require changing cells/u);
  const average=read(book,{objective:'D12',constraints:[{left:'B4',op:'eq',right:'3'},{left:'C4',op:'eq',right:'5'}]});
  assert.equal(average.status,'optimal');
  assert.equal(average.optimum,4);
  assert.deepEqual(book.serialize(),bytes);
});

test('XLSX-E179 applies an explicitly chosen solution as one native edit, then reopens numeric cells and original formulas',async()=>{
  const book=open();
  const selected=read(book,{constraints:[...constraints,{left:'B4',op:'integer'}]});
  assert.equal(selected.status,'optimal');
  assert.deepEqual(selected.commands.map(command=>[command.kind,command.cell,command.content.value]),[['sheet.setTypedCell','B4',4],['sheet.setTypedCell','C4',6]]);
  assert.equal(value(book,'B4').content.value,1);
  assert.equal(value(book,'C4').content.value,2);
  const update=book.apply({kind:'document.batch',commands:selected.commands});
  assert.equal(update.revision,1);
  book.undo();
  assert.equal(value(book,'B4').content.value,1);
  book.redo();
  const saved=book.save();
  const reopened=open(saved);
  assert.deepEqual(['B4','C4','D8'].map(ref=>value(reopened,ref).content.value),[4,6,34]);
  assert.equal(value(reopened,'D8').formula.text,'SUMPRODUCT(B4:C4,B7:C7)');
  assert.equal(value(reopened,'D9').formula.text,'SUM(B4:C4)');
  const sheetPart=book.ast().workbook.sheets[0].partPath;
  const original=unzipSync(bytes);
  const rewritten=unzipSync(saved);
  const xml=Buffer.from(rewritten[sheetPart]).toString();
  assert.match(xml,/<(?:\w+:)?c\b[^>]*r="B4"[^>]*><(?:\w+:)?v>4<\/(?:\w+:)?v>/u);
  assert.match(xml,/<(?:\w+:)?c\b[^>]*r="C4"[^>]*><(?:\w+:)?v>6<\/(?:\w+:)?v>/u);
  assert.match(xml,/<(?:\w+:)?f>SUMPRODUCT\(B4:C4,B7:C7\)<\/(?:\w+:)?f><(?:\w+:)?v>34<\/(?:\w+:)?v>/u);
  assert.deepEqual(rewritten[book.ast().workbook.sheets[1].partPath],original[book.ast().workbook.sheets[1].partPath]);
  const schema=await reopened.validateSchema({part:sheetPart});
  assert.equal(schema.checkedParts,1);
  assert.equal(schema.invalidParts,0,JSON.stringify(schema.issues));

  writeFileSync(join(output,'xlsx123-native-solver-reopened.xlsx'),saved);
});
