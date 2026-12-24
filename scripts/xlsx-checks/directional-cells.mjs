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
import {resolve,join} from 'node:path';
import {test} from 'node:test';
import {unzipSync} from 'fflate';
import { createXlsxDocumentSession } from '../xlsx-session.mjs';

const checkFiles = documentCheck('xlsx', 'directional-cells');

const file=resolve(checkFiles.fixtures,'xlsx-103-native-directional-cells.xlsx');
const output=checkFiles.output;
const original=readFileSync(file);
const open=(bytes=original)=>createXlsxDocumentSession(file,bytes);
const horizontal='workbook:sheet:1';
const vertical='workbook:sheet:2';
const checks='workbook:sheet:3';
const move=(session,kind,sheetId,range,direction)=>session.apply({kind:'sheet.'+kind+'Cells',sheetId,range,direction});
const cells=(session,sheet)=>Object.fromEntries(session.readWorkbookView({view:'grid',sheet,rowStart:1,columnStart:1,rowCount:13,columnCount:9})
  .rows.flatMap(row=>row.cells.map(cell=>[cell.ref,cell])));

test('XLSX-E121/E122 shift typed cells in all four directions and write native recalculated formulas',()=>{
  const session=open();
  move(session,'insert',horizontal,'B3:C3','right');
  let contents=cells(session,horizontal);
  assert.ok(!contents.B3?.occupied && !contents.C3?.occupied);
  assert.equal(contents.D3.value,'10.0 kPa');
  assert.equal(contents.D3.style.backgroundColor.toLowerCase(),'#dbefcf');
  assert.equal(contents.E3.value,'20');
  assert.equal(contents.B4.value,'100');
  assert.equal(contents.G3.formula,'SUM(D3:F3)');
  assert.equal(contents.G3.value,'60');
  assert.equal(cells(session,checks).B2.formula,"'Horizontal shifts'!$E$3");
  move(session,'delete',horizontal,'E3','left');
  contents=cells(session,horizontal);
  assert.equal(contents.E3.value,'30');
  assert.equal(contents.F3.formula,'SUM(D3:E3)');
  assert.equal(contents.F3.value,'40');
  assert.equal(contents.G3.formula,'#REF!');
  assert.equal(contents.G3.value,'#REF!');
  assert.equal(cells(session,checks).A2.formula,"'Horizontal shifts'!$D$3");
  assert.equal(cells(session,checks).B2.formula,'#REF!');

  move(session,'insert',vertical,'B4:B5','down');
  contents=cells(session,vertical);
  assert.ok(!contents.B4?.occupied && !contents.B5?.occupied);
  assert.equal(contents.B6.value,'4');
  assert.equal(contents.B7.value,'6.00 m');
  assert.equal(contents.C5.value,'300');
  assert.equal(contents.B8.formula,'SUM(B3:B7)');
  assert.equal(contents.B8.value,'12');
  assert.equal(contents.D3.formula,'SUM((B3:B7,C3:C5))');
  assert.equal(contents.D3.value,'612');
  assert.equal(cells(session,checks).C2.formula,"SUM(('Vertical shifts'!B3:B7,'Vertical shifts'!C3:C5))");
  move(session,'delete',vertical,'B3:B4','up');
  contents=cells(session,vertical);
  assert.ok(!contents.B3?.occupied);
  assert.equal(contents.B4.value,'4');
  assert.equal(contents.B5.value,'6.00 m');
  assert.equal(contents.B5.style.backgroundColor.toLowerCase(),'#f4dcac');
  assert.equal(contents.B6.formula,'SUM(B3:B5)');
  assert.equal(contents.B6.value,'10');
  assert.equal(contents.D3.value,'610');
  assert.equal(cells(session,checks).C2.value,'610');
  assert.equal(session.state().revision,4);
  session.undo();
  assert.equal(cells(session,vertical).B8.value,'12');
  session.redo();
  const saved=session.save();
  const parts=unzipSync(saved);
  assert.match(Buffer.from(parts['xl/worksheets/sheet1.xml']).toString(),/r="F3"[^>]*>\s*<(?:\w+:)?f>SUM\(D3:E3\)<\//u);
  assert.match(Buffer.from(parts['xl/worksheets/sheet2.xml']).toString(),/r="B6"[^>]*>\s*<(?:\w+:)?f>SUM\(B3:B5\)<\//u);
  const reopened=open(saved);
  assert.equal(cells(reopened,horizontal).F3.value,'40');
  assert.equal(cells(reopened,vertical).B5.value,'6.00 m');
  assert.equal(cells(reopened,checks).C2.value,'610');

  writeFileSync(join(output,'xlsx103-native-directional-cells-reopened.xlsx'),saved);
});

test('invalid direction, bounding limits and sheet protection leave independent native revisions intact',()=>{
  const session=open();
  assert.throws(()=>move(session,'insert',horizontal,'B3','left'),/移位方向/u);
  assert.deepEqual(session.serialize(),original);
  session.apply({kind:'sheet.setTypedCell',sheetId:horizontal,cell:'XFD3',content:{kind:'number',value:999}});
  const before=session.serialize();
  assert.throws(()=>move(session,'insert',horizontal,'B3','right'),/工作表边界/u);
  assert.deepEqual(session.serialize(),before);
  session.apply({kind:'sheet.setProtection',sheetId:vertical,protection:{sheet:true}});
  const protectedBytes=session.serialize();
  assert.throws(()=>move(session,'delete',vertical,'B3','up'),/受保护/u);
  assert.deepEqual(session.serialize(),protectedBytes);
});
