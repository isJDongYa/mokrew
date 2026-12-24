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
import {strFromU8,unzipSync} from 'fflate';
import { createXlsxDocumentSession as open } from '../xlsx-session.mjs';

const checkFiles = documentCheck('xlsx', 'names');

const fixtures=checkFiles.fixtures;
const output=checkFiles.output;
const file=join(fixtures,'xlsx-98-name-scopes-and-autosum.xlsx');
const src=readFileSync(file);

test('native AutoSum and defined name editing update only valid destinations and consumers',()=>{
  const book=open(file,src);
  const id='workbook:sheet:1', review='workbook:sheet:2';
  const edit=(kind,arguments_)=>book.apply({kind,...arguments_});
  assert.throws(()=>edit('sheet.autoSumSelection',{sheetId:id,range:'B4'}),/覆盖/u);
  assert.equal(book.state().revision,0);
  edit('sheet.autoSumSelection',{sheetId:id,range:'B3:C6'});
  edit('workbook.upsertDefinedName',{name:'TrialScope',formula:"'Schedule'!$B$3:$B$5"});
  edit('workbook.moveDefinedNameScope',{name:'MoveScope',destinationScopeSheetId:id});
  edit('workbook.deleteDefinedName',{name:'RetiredScope'});
  const bytes=book.save();
  const reopened=open(file,bytes);
  const from=(sheet,ref)=>reopened.ast().worksheets.get(sheet).cells.find(cell=>cell.reference===ref);
  assert.deepEqual(['B6','C6'].map(ref=>[from(id,ref).formula.text,from(id,ref).content.value]),[
    ['SUM(B3:B5)',60],['SUM(C3:C5)',14]]);
  assert.equal(from(id,'E3').content.value,60);
  assert.equal(from(id,'F3').content.value,14);
  assert.equal(from(id,'G3').content.code,'#NAME?');
  assert.equal(from(review,'E3').content.value,60);
  assert.equal(from(review,'F3').content.code,'#NAME?');
  assert.equal(from(review,'G3').content.code,'#NAME?');
  assert.equal(from(id,'D7').content.value,915);
  assert.equal(from(review,'D7').content.value,816);
  assert.match(strFromU8(unzipSync(bytes)['xl/workbook.xml']),/name="MoveScope" comment="Preserve the authored source comment" localSheetId="0"/u);

  writeFileSync(join(output,'xlsx-98-native-name-scope-reopened.xlsx'),bytes);
  reopened.close();
  book.close();
});
