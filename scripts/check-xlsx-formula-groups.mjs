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
import {mkdirSync,readFileSync,writeFileSync} from 'node:fs';
import {join,resolve} from 'node:path';
import {pathToFileURL} from 'node:url';
import {test} from 'node:test';
import {strFromU8,unzipSync} from 'fflate';

export const formulaGroupFixture='xlsx-109-shared-and-array-formula-editing.xlsx';
export const formulaGroupSheet='workbook:sheet:2';
export const sharedExpression='$A3*$B$2+D$2';
export const sharedResults={D3:13,E3:14,D4:21,E4:22,D5:37,E5:38};
export const arrayExpression='TRANSPOSE(A8:C9)';
export const arrayResults={H3:1,I3:3,H4:2,I4:4,H5:5,I5:6};
export function verifyFormulaGroups(book,bytes) {
  const sheet=book.ast().worksheets.get(formulaGroupSheet);
  const cell=ref=>sheet.cells.find(value=>value.reference===ref);
  assert.equal(cell('D3').formula.role,'master');
  assert.equal(cell('D3').formula.text,sharedExpression);
  assert.equal(cell('D3').formula.range.reference,'D3:E5');
  assert.equal(cell('D3').formula.sharedIndex,4);
  assert.equal(cell('E5').formula.role,'follower');
  assert.equal(cell('E5').formula.masterCell,'D3');
  assert.equal(cell('E5').formula.sharedIndex,4);
  assert.equal(cell('H3').formula.kind,'array');
  assert.equal(cell('H3').formula.range.reference,'H3:I5');
  assert.equal(cell('H3').formula.text,arrayExpression);
  assert.equal(cell('H3').formula.alwaysCalculateArray,true);
  assert.equal(cell('I5').formulaMembership.masterCell,'H3');
  for(const [ref,value] of Object.entries({...sharedResults,...arrayResults})) assert.equal(cell(ref).content.value,value,ref);
  assert.equal(cell('I6').content.value,911);
  const xml=strFromU8(unzipSync(bytes)['xl/worksheets/sheet2.xml']);
  assert.equal((xml.match(/t="shared" si="4"/gu)??[]).length,6);
  assert.match(xml,/<x:f t="array" ref="H3:I5" aca="1">TRANSPOSE\(A8:C9\)<\/x:f>/u);
}
if (process.argv[1] && import.meta.url===pathToFileURL(resolve(process.argv[1])).href) {
  const tree=resolve(process.env.MOKREW_DOCUMENT_TREE??'dist/tree');
  const fixtures=resolve(process.argv[2]??'../../test_echo_code/test1/__echoink_document_fixtures__/xlsx');
  const out=resolve(process.argv[3]??'dist/test-results/xlsx-formula-groups');
  const {createXlsxDocumentSession:open}=await import(pathToFileURL(join(tree,'node_modules/@mokrew/growth.document.xlsx/dist/engine/xlsxRuntime/session.js')).href);
  const file=join(fixtures,formulaGroupFixture);
  const bytes=readFileSync(file);
  const change=(book,groupKind,master,expression,range)=>book.apply({kind:'sheet.editFormulaGroup',
    sheetId:formulaGroupSheet,groupKind,master,expression,range});
  test('shared source redraws the entire matrix and resized native array keeps its anchor and exact new values',()=>{
    const book=open(file,bytes);
    assert.deepEqual(book.readWorkbookView({view:'formula-group',sheet:formulaGroupSheet,cell:'E5'}),
      {kind:'shared',master:'D3',expression:'A3+10',range:'D3:E5'});
    assert.throws(()=>change(book,'array','H3',arrayExpression,'H3:I6'),/覆盖/u);
    assert.equal(book.state().revision,0);
    change(book,'shared','D3',sharedExpression,'D3:E5');
    change(book,'array','H3',arrayExpression,'H3:I5');
    const final=book.save();
    const reopen=open(file,final);
    verifyFormulaGroups(reopen,final);
    mkdirSync(out,{recursive:true});
    writeFileSync(join(out,'xlsx-109-native-formula-groups-reopened.xlsx'),final);
    change(reopen,'array','H3','TRANSPOSE(A8:B9)','H3:I4');
    const reduced=open(file,reopen.save());
    const sheet=reduced.ast().worksheets.get(formulaGroupSheet);
    assert.equal(sheet.cells.find(cell=>cell.reference==='H3').formula.range.reference,'H3:I4');
    assert.ok(!sheet.cells.find(cell=>cell.reference==='H5')?.content);
    assert.ok(!sheet.cells.find(cell=>cell.reference==='I5')?.content);
    assert.equal(sheet.cells.find(cell=>cell.reference==='I6').content.value,911);
    reduced.close();
    reopen.close();
    book.close();
  });
}
