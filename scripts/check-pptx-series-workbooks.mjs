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
import { test } from 'node:test';
import { readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync } from 'fflate';
import { installed } from './document-check.mjs';

const { createPptxDocumentSession: open } = await installed('growth.document.pptx/dist/engine/pptxRuntime/session.js');
const { parseChartWorkbookAst, editChartWorkbookAst, writeChartWorkbook } = await installed('document/dist/drawing/chartWorkbook.js');
const [fixtures, output] = process.argv.slice(2);
const individual = 'pptx-31-native-chart-workbooks-and-series-ranges.pptx';
const shared = 'regressions/chart-ownership/pptx-07-shared-chart-workbook.pptx';

for (const file of [individual, shared]) test('embedded cell edits preserve the input workbook in ' + file, () => {
  const parts = unzipSync(readFileSync(join(fixtures,file)));
  const path = Object.keys(parts).find(p=>p.endsWith('.xlsx'));
  assert.ok(path);
  const source = parts[path], original = source.slice();
  for (let value = 71; value < 103; value++) {
    const book = parseChartWorkbookAst(source);
    const sheet = book.sheets[0], before = sheet.cells.B3.value;
    assert.ok(!book.signed && !sheet.protected);
    assert.notEqual(value, before);
    const child = editChartWorkbookAst(book, { [sheet.name.toLowerCase()+'!B3']:value });
    assert.deepEqual(child.changes, [{sheet:sheet.name,cell:'B3',value}]);
    const result = writeChartWorkbook(source, child.changes, {hostFormat:'pptx',simpleText:true});
    assert.equal(parseChartWorkbookAst(result).sheets[0].cells.B3.value, value);
    assert.equal(sheet.cells.B3.value, before);
    if (value === 102) writeFileSync(join(output, file === shared ? 'shared.xlsx' : 'single.xlsx'), result);
  }
  assert.deepEqual(source, original);
});

for (const scope of ['shared', 'individual', 'selected']) test('series and embedded cells agree for ' + scope, () => {
  const owners = scope !== 'individual', propagate = scope === 'shared';
  const name = owners ? shared : individual;
  const bytes = readFileSync(join(fixtures,name));
  const target = {shapeId:owners ? '5' : '6',slideId:'257'};
  const original = owners ? 38 : 39;
  const chart = (doc,page) => doc.ast().presentation.slides[page].elements.find(s=>s.id===target.shapeId);
  const command = (doc,value) => ({kind:'presentation.setChartData',...target,
    ...(propagate ? {dataScope:'shared'} : {}),
    series:chart(doc,1).series.map(({index,values})=>({index,
      values:index ? values : values.map((v,i)=>i===1 ? value : v)}))});
  const check = (doc,value) => {
    const expected = owners ? [value,propagate ? value : original] : [value];
    expected.forEach((n,i) => {
      const item = chart(doc,i+1);
      assert.equal(item.series[0].values[1],n);
      assert.equal(item.workbookAst.sheets[0].cells.B3.value,n);
    });
  };
  function probe(doc, value, changed, mode='preflight') {
    const ast = doc.ast(), state = doc.state();
    const result = doc[mode](command(doc,value),{baseRevision:state.revision});
    assert.equal(result.changed,changed);
    assert.equal(doc.ast(),ast);
    assert.deepEqual(doc.state(),state);
  }
  const doc = open(name,bytes);
  try {
    for (let i=0;i<64;i++) {
      probe(doc,71+i,true);
      probe(doc,original,false);
    }
    probe(doc,original,false,'apply');
    let prefix;
    for (const value of [71,original]) {
      const before = doc.state().revision;
      const result = doc.apply(command(doc,value),{baseRevision:before});
      assert.ok(result.changed);
      assert.equal(result.revision,before+1);
      const parts = result.transactionId.split('/');
      prefix ??= parts[0];
      assert.match(prefix,/^pptx:[a-f0-9]{32}$/u);
      assert.deepEqual(parts,[prefix,String(result.revision)]);
      probe(doc,value,false,'apply');
      check(doc,value);
      const path = join(output,scope+'-'+value+'.pptx');
      writeFileSync(path,doc.serialize());
      const reopened = open(path,readFileSync(path));
      try {
        check(reopened,value);
        probe(reopened,value,false,'apply');
      } finally {reopened.close()}
    }
    assert.ok(doc.undo()); check(doc,71);
    assert.ok(doc.undo()); check(doc,original);
    assert.ok(!doc.undo());
    assert.ok(doc.redo()); check(doc,71);
    assert.ok(doc.redo()); check(doc,original);
  } finally {doc.close()}
});
