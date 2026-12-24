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

export const formulaStepsFixture='xlsx-105-formula-branches-and-iteration.xlsx';
export const stepSheet='workbook:sheet:2';
export const expectedSteps=[['A3','5'],['4','4'],['A3>4','TRUE'],['A3','5'],['2','2'],['SUM(A3,2)','7'],
  ['IF(A3>4,SUM(A3,2),1/0)','7']];
export const expectedCycles={E3:9.84375,F3:2.625,G3:3.28125};
export function verifyIteration(session,bytes) {
  const calculation=session.ast().workbook.calculation;
  assert.equal(calculation.iterate,true);
  assert.equal(calculation.iterationCount,6);
  assert.equal(calculation.iterationDelta,.000001);
  const grid=session.ast().worksheets.get(stepSheet).cells;
  for(const [address,result] of Object.entries(expectedCycles))
    assert.equal(grid.find(cell=>cell.reference===address).content.value,result,address);
  assert.equal(grid.find(cell=>cell.reference==='B6').content.value,901);
  const book=strFromU8(unzipSync(bytes)['xl/workbook.xml']);
  assert.match(book,/<x:calcPr[^>]*iterate="1"[^>]*iterateCount="6"[^>]*iterateDelta="0\.000001"/u);
}
if (process.argv[1] && import.meta.url===pathToFileURL(resolve(process.argv[1])).href) {
  const app=resolve(process.env.MOKREW_DOCUMENT_TREE??'dist/tree');
  const fixtures=resolve(process.argv[2]??'../../test_echo_code/test1/__echoink_document_fixtures__/xlsx');
  const output=resolve(process.argv[3]??'dist/test-results/xlsx-formula-steps');
  const {createXlsxDocumentSession:open}=await import(pathToFileURL(join(app,'node_modules/@mokrew/growth.document.xlsx/dist/engine/xlsxRuntime/session.js')).href);
  const file=join(fixtures,formulaStepsFixture);
  test('steps come from actual short-circuit evaluation and the configured iteration count applies to native caches',()=>{
    const book=open(file,readFileSync(file));
    const read=()=>book.readWorkbookView({view:'formula-steps',sheet:stepSheet,cell:'B3'});
    const trace=read();
    assert.deepEqual(trace.steps.map(step=>[step.expression,step.result]),expectedSteps);
    assert.ok(trace.steps.some(step=>step.depth===2));
    assert.equal(book.state().revision,0);
    book.apply({kind:'workbook.setCalculation',iterate:true,iterationCount:6,iterationDelta:.000001});
    const bytes=book.save();
    const reopened=open(file,bytes);
    verifyIteration(reopened,bytes);
    assert.deepEqual(reopened.readWorkbookView({view:'formula-steps',sheet:stepSheet,cell:'B3'}).steps,trace.steps);
    mkdirSync(output,{recursive:true});
    writeFileSync(join(output,'xlsx-105-native-iteration-reopened.xlsx'),bytes);
    reopened.close();
    book.close();
  });
}
