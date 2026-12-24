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
// Recheck closed files after a child workbook write failure. The returning
// application removed the workbook; cached points must still be editable.
import assert from 'node:assert/strict';
import { readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { test } from 'node:test';
import { buildId, documentCheck } from '../document-check.mjs';
import { changedParts, sha256 } from '../pptx-external-agent-roundtrip.mjs';
import { applyWithHistory, archiveModes, writeCopy } from './support/native-edits.mjs';
import { open } from './support/declaration-imports.mjs';

const folder = resolve(process.argv[2]);
const retry = readFileSync(process.argv[3]);
const records = JSON.parse(readFileSync(join(folder, 'retry.json')));
const { output } = documentCheck('pptx', 'chart-retry-stages');
const values = (b4, c3) => [[137,83,b4], [40,c3,46]];
assert.ok(records.length);
assert.equal(new Set(records.map(r => r.receipt)).size, records.length);

function inspect(doc, b4, c3) {
  const slide = doc.ast().presentation.slides[1];
  const item = slide.elements.find(shape => shape.type === 'chart');
  const target = { slideId:slide.id, shapeId:item.id };
  assert.equal(item.editableData, true);
  assert.deepEqual(item.series.map(s => s.name), ['QA readings','Prior period']);
  assert.deepEqual(item.series.map(s => s.values), values(b4, c3));
  const book = item.workbookAst;
  if (c3 === 35) {
    assert.equal(item.sourceWorkbook.kind, 'embedded');
    for (const [col, series] of values(b4, c3).entries()) {
      for (const [i, v] of series.entries()) assert.equal(book.sheets[0].cells['BC'[col] + (i+2)].value, v);
    }
  } else {
    assert.equal(item.sourceWorkbook, undefined);
    assert.equal(book, undefined);
  }
  for (const [seriesIndex, pointIndex, expected] of [[1,1,c3], [0,2,b4]]) {
    const selector = { ...target, scope:'chart', seriesIndex, pointIndex };
    const result = doc.preview({ view:'pptx-agent-ast', selector });
    assert.equal(result.pptx.chart.series.selectedPoint.value, expected);
  }
  return { target, part:item.partPath, workbook:item.sourceWorkbook?.partPath ?? null };
}

function checkClosed(input, b4, c3) {
  const doc = open('closed.pptx', input);
  try {
    const state = inspect(doc, b4, c3);
    assert.equal(doc.undo(), false);
    assert.deepEqual(doc.serialize(), input);
    return state;
  } finally { doc.close(); }
}

for (const { receipt, sourceBuild, stages } of records) test('V013 retry and edit returned chart ' + receipt, () => {
  assert.match(receipt, /^[a-f0-9]{64}$/u);
  const record = readFileSync(join(folder, receipt + '.json'));
  assert.equal(sha256(record), receipt);
  const proof = JSON.parse(record);
  assert.equal(proof.build, sourceBuild);
  assert.ok(proof.application?.trim() && proof.interface?.trim());
  assert.deepEqual(proof.transcript, [35,67,67].map(v => [[137,40], [83,v], [50,46]]));
  assert.deepEqual(proof.generations.map(g => g.sha256), stages);
  assert.deepEqual(proof.generations.map(g => g.series), [values(50,35), values(50,67), values(65,67)]);
  assert.deepEqual(proof.limitations, ['external-writer-removed-embedded-workbook']);
  assert.equal(stages.length, 3);
  assert.equal(new Set(stages).size, 3);
  const [source, edited, saved] = stages.map(hash => {
    assert.match(hash, /^[a-f0-9]{64}$/u);
    const input = readFileSync(join(folder, hash + '.pptx'));
    assert.equal(sha256(input), hash);
    return input;
  });
  assert.deepEqual(retry, source);
  const before = checkClosed(source, 50, 35);
  const reference = checkClosed(saved, 65, 67);
  const doc = open('returned.pptx', edited);
  try {
    const returned = inspect(doc, 50, 67);
    assert.deepEqual(returned, reference);
    const actual = [before, returned, reference].map(({target, part, workbook}) => [target, part, workbook]);
    assert.deepEqual(proof.generations.map(({slideId, shapeId, chart, source}) =>
      [{slideId, shapeId}, chart, source]), actual);
    const parts = [returned.part];
    assert.deepEqual(changedParts(edited, saved), parts);
    const series = values(65, 67).map((points, index) => ({index, values:points}));
    const result = applyWithHistory(doc, { kind:'presentation.setChartData', ...returned.target, series });
    assert.deepEqual(result.changedParts, parts);
    assert.deepEqual(inspect(doc, 65, 67), reference);
    const writes = archiveModes.map(mode => {
      const file = receipt + '-' + mode + '.pptx';
      const bytes = writeCopy(doc, join(output, file), mode);
      assert.deepEqual(changedParts(edited, bytes), parts);
      assert.deepEqual(changedParts(saved, bytes), []);
      if (mode === 'full') assert.deepEqual(bytes, saved);
      assert.deepEqual(checkClosed(bytes, 65, 67), reference);
      return { file, sha256:sha256(bytes) };
    });
    writeFileSync(join(output, receipt + '.json'), JSON.stringify({
      build:buildId(), receipt, stages, before, returned, writes, limitations:['missing-returned-workbook'],
    }));
  } finally { doc.close(); }
});
