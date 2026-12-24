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
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { installed } from '../scripts/document-check.mjs';

const { createPdfFile } = await installed('document/dist/pdf/document/pdfIncrementalUpdate.js');
const { pdfRef, pdfDict, pdfName } = await installed('document/dist/pdf/syntax/pdfObjectValues.js');
const { labelPrintedPdf } = await installed('document/dist/pdf/printed-pages.js');
const { parsePrintedPages } = await installed('document/dist/pdf/document/printLayout.js');

function printJob() {
  const entries = [
    { Type: pdfName('Catalog'), Pages: pdfRef(2) },
    { Type: pdfName('Pages'), Kids: [pdfRef(3), pdfRef(4)], Count: 2, MediaBox: [0, 0, 612, 792] },
    { Type: pdfName('Page'), Parent: pdfRef(2) },
    { Type: pdfName('Page'), Parent: pdfRef(2), MediaBox: [0, 0, 792, 612] },
  ];
  return createPdfFile(entries.map((value, i) => ({ ref: pdfRef(i + 1), value: pdfDict(value) })), pdfRef(1));
}
const sheets = [
  { label: '1', width: 816, height: 1056 },
  { label: '2', width: 1056, height: 816 },
];

test('a fresh print job uses the effective cross-reference entries and inherited paper size', () => {
  const input = printJob();
  const { xref, pages } = parsePrintedPages(input);
  assert.equal(xref.entries.get('3 0').source.revisionIndex, 0);
  assert.equal(pages.length, 2);
  assert.deepEqual(pages[0].mediaBox, [0, 0, 612, 792]);
  assert.equal(labelPrintedPdf(input, sheets), input);
  assert.throws(() => labelPrintedPdf(input, sheets.slice(1)), /page count/);
  assert.throws(() => labelPrintedPdf(input, sheets.toReversed()), /paper size/);
});

test('printing updates the catalog and explicit properties once, leaving the source revision intact', () => {
  const input = printJob();
  const plan = [
    { ...sheets[0], label: 'Intro', wordOutline: [{ level: 1, title: 'First', top: .5 }],
      wordProperties: { author: 'Editor', title: 'Overview', custom: 'must not appear' } },
    { ...sheets[1], wordOutline: [{ level: 3, title: 'Nested', top: .25 }] },
  ];
  const output = labelPrintedPdf(input, plan);
  assert.ok(output.subarray(0, input.length).equals(input));
  const update = output.toString('latin1', input.length);
  for (const value of ['/PageLabels', '/Outlines', '(First)', '(Nested)', '(Editor)', '(Overview)', '/Prev'])
    assert.ok(update.includes(value), value);
  assert.ok(!update.includes('must not appear'));
  assert.throws(() => labelPrintedPdf(output, plan), /fresh unprotected/);
  for (const key of ['Encrypt', 'Prev', 'XRefStm']) {
    const modified = Buffer.from(input.toString('latin1').replace('/Root', '/' + key + ' 1 /Root'), 'latin1');
    assert.throws(() => labelPrintedPdf(modified, plan), /fresh unprotected/);
  }
  assert.throws(() => labelPrintedPdf(input.subarray(0, 40), plan), /cross-reference/);
});
