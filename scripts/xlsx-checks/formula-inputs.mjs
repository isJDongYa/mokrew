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
import { readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { test } from 'node:test';
import { documentCheck } from '../document-check.mjs';
import { createXlsxDocumentSession as open } from '../xlsx-session.mjs';
import { set, formula, run, bytes, options, saveJson, seed } from '../xlsx-formula-fixture.mjs';
import { cases } from '../xlsx-third-round-cases.mjs';
import expressions from '../xlsx-k2-expressions.json' with {type:'json'};

const extra=[
 ['V2','TRANSPOSE(B3:C5)'],['V8','IF(A1,TRANSPOSE(B3:C5),0)'],
 ['V14','TRANSPOSE({1,5;2,7;3,8})'],['V20','IF(A1,TRANSPOSE({1,5;2,7;3,8}),0)'],
 ['V26','MUNIT(3)'],['V32','IF(A1,MUNIT(3),0)'],
 ['V38','SUM(TRANSPOSE(B3:C5))'],['V39','SUM(IF(A1,TRANSPOSE(B3:C5),0))'],
 ['V40','AGGREGATE(13,0,H2:H5)'],['V41','AGGREGATE(13,0,{1;2;2;3})'],
 ['V42','IF(A1,AGGREGATE(13,0,{1;2;2;3}),0)'],
 ['V43','MAXA({TRUE;"ABC"})'],['V44','MAXA(M2:M3)'],['V45','MAXA(TRUE,"ABC")'],
 ['X48','RMB(-1234.565,2)'],['X49','DOLLAR(-1234.565,2)'],['X50','USDOLLAR(-1234.565,2)'],
 ['X51','RMB(B3/2,0)'],['X52','RMB(-25,-1)'],['X53','DOLLAR(B3/2,0)'],['X54','USDOLLAR(B3/2,0)'],
 ['X55','RANK.AVG(-1,{-2;-1;-1;3},1)'],['X56','RANK.EQ(-1,{-2;-1;-1;3},1)'],
 ['X57','RANK.AVG(77,H2:H7,0)'],['X58','RANK.EQ(2,H2:H7,1)'],
 ['X59','ERFC((AVERAGE(H2:H7)-2)*SQRT(COUNT(H2:H7)/2))/2'],
 ['X60','ERFC((AVERAGE(H2:H7)-2)*SQRT(COUNT(H2:H7)/2)/STDEV(H2:H7))/2'],
 ['X61','PHONETIC(B3)'],['X62','PHONETIC(B2)'],['X63','PHONETIC(M3)'],
 ['X64','MIDB("A中B",2,1)'],['X65','RIGHTB("中A",2)'],['X66','MIDB("😀A",1,2)'],
 ['X67','EXACT(IMSQRT(-4),"2i")'],['X68','LEN(IMSQRT("-4j"))'],['X69','IMREAL(IMSQRT(-4))'],
 ['X70','FORMULATEXT(E2)&"!"'],['X71','EXACT(PROPER("éCOLE"),"École")'],
 ['X72','_xlfn.GROUPBY(H2:H7,G2:G7,SUM)'],['X82','_xlfn.PIVOTBY(H2:H7,I2:I7,G2:G7,SUM)'],
 ['X92','_xlfn.TRIMRANGE(B2:D7)']
];

test('Recalculate pasted, nested, range and literal-array expressions after a dependency edit', () => {
  // Map the stored function spelling back to the human input spelling.
  const pasted = cases.map(([name], i) => ['T' + (i + 2), expressions[name].replaceAll('_xlfn.', '')]);
  assert.equal(pasted.length, 72);
  const inputs = [...pasted, ...extra];
  const keys = inputs.map(([cell]) => cell);
  assert.equal(new Set(keys).size, keys.length);
  const { output } = documentCheck('xlsx', 'formula-inputs');
  const book = seed();
  try {
    run(book, set('A1', 0), ...inputs.map(([key, expression]) => formula(key, expression)));
    const source = join(output, 'input.xlsx');
    writeFileSync(source, bytes(book));
    const initial = saveJson(book, keys);
    assert.equal(initial.find(item => item.address === 'V8').value, 0);
    book.apply(set('A1', 1));
    const edited = saveJson(book, keys);
    assert.ok(book.undo());
    assert.deepEqual(saveJson(book, keys), initial);
    assert.ok(book.redo());
    assert.deepEqual(saveJson(book, keys), edited);
    book.apply({kind: 'workbook.recalculate'});
    const computed = saveJson(book, keys);
    for (const [address, expected] of [['V8', 1], ['V40', 2], ['V41', 2], ['V42', 2], ['V44', 1]]) {
      assert.equal(computed.find(item => item.address === address).value, expected, address);
    }
    for (const mode of ['incremental','full']) {
      const saved = join(output, mode + '.xlsx');
      writeFileSync(saved, bytes(book, mode));
      const again = open('check.xlsx', readFileSync(saved), options);
      try {
        again.apply({kind: 'workbook.recalculate'});
        assert.deepEqual(saveJson(again, keys), computed, mode);
      } finally { again.close(); }
    }
    writeFileSync(join(output, 'inputs.json'), JSON.stringify({pasted, extra, initial, computed}, null, 2) + '\n');
  } finally { book.close(); }
});
