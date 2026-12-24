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
import { join } from 'node:path';
import {test} from 'node:test';
import { createXlsxDocumentSession } from '../xlsx-session.mjs';

const checkFiles = documentCheck('xlsx', 'smart-fill');

const fixtures=checkFiles.fixtures;
const output=checkFiles.output;
const file=join(fixtures,'xlsx-75-native-smart-fill-examples.xlsx');
const bytes=readFileSync(file);
const sheet='workbook:sheet:1';
const plan=(session,range)=>session.readWorkbookView({view:'selection-smart-fill',sheet,range});
const commands=preview=>preview.proposals.map(({cell,value})=>({kind:'sheet.setCell',sheet,cell,value}));

test('XLSX-E075 smart fill preview learns extraction or joining, declines ambiguity, and only writes on acceptance',()=>{
  const session=createXlsxDocumentSession(file,bytes);
  const extraction=plan(session,'B2:B5');
  assert.deepEqual(extraction,{status:'ready',examples:2,proposals:[{cell:'B4',value:'Kiran'},{cell:'B5',value:'Riley'}]});
  const joinery=plan(session,'E2:E5');
  assert.deepEqual(joinery,{status:'ready',examples:2,proposals:[{cell:'E4',value:'West - E11'},{cell:'E5',value:'East - F12'}]});
  assert.deepEqual(plan(session,'B8:B10'),{status:'ambiguous',proposals:[]});
  assert.deepEqual(plan(session,'B4:B5'),{status:'examples',proposals:[]});
  assert.deepEqual(session.serialize(),bytes);
  session.apply({kind:'document.batch',commands:[...commands(extraction),...commands(joinery)]});
  const saved=session.save();
  const reopened=createXlsxDocumentSession(file,saved);
  const table=Object.fromEntries(reopened.readWorkbookView({view:'grid',sheet,rowStart:1,columnStart:1,rowCount:11,columnCount:5}).rows
    .flatMap(row=>row.cells.map(cell=>[cell.ref,cell])));
  assert.equal(table.B4.value,'Kiran');
  assert.equal(table.B5.value,'Riley');
  assert.equal(table.B5.style.backgroundColor.toLowerCase(),'#ddefd8');
  assert.equal(table.E5.value,'East - F12');
  assert.equal(table.E3.value,'South - D10');
  assert.ok(!table.B9?.occupied);

  writeFileSync(join(output,'xlsx-75-accepted-smart-fill-reopened.xlsx'),saved);
});
