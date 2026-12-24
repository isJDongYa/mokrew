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
import { documentCheck, installed } from '../document-check.mjs';
import assert from 'node:assert/strict';
import { readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { test } from 'node:test';
import { fieldPaginationFixtures } from '../docx-field-pagination-cases.mjs';

const checkFiles = documentCheck('docx', 'field-pagination');
const { createDocxDocumentSession: open } = await installed('growth.document.docx/dist/engine/docxRuntime/session.js');
const { settleWordPagination } = await installed('growth.document.docx/dist/ui/word/render/word-field-pagination.js');

const [name] = fieldPaginationFixtures;
const fixtures = checkFiles.fixtures;
const original = readFileSync(join(fixtures, name));
const position = (page, count) => ({ label: String(page + 7), section: 1, sectionPages: count, physical: page });

test('DOCX-R059 bounded calculation returns the stable layout and terminates on oscillation after four projections', async () => {
  const initial = { count: 1, paragraphs: { initial: position(1, 1), 'old-toc': position(1, 1) }, fields: {} };
  const predicted = { count: 2, paragraphs: { initial: position(2, 2), 'new-toc-2': position(1, 2) }, fields: {} };
  let passes = 0;
  const stable = await settleWordPagination({ kind: 'word.updateHeadingContents' }, initial, new Set(['old-toc']), [], async () => {
    passes++;
    return predicted;
  });
  assert.equal(passes, 2);
  assert.equal(stable.pagination.paragraphs.initial.label, '9');
  passes = 0;
  const cycling = await settleWordPagination({}, initial, new Set(), [], async () => ++passes % 2 ? predicted : initial);
  assert.equal(cycling, undefined);
  assert.equal(passes, 4);
});

test('DOCX-V110 previews candidate native TOC layouts without mutating the source and writes only the final label on commit', async () => {
  const session = open(name, original);
  const word = session.ast().word;
  const [table] = word.contentsTables;
  const headingIds = word.blocks.filter(block => block.outlineLevel === 0).map(block => block.id);
  const command = { kind: 'word.updateHeadingContents', tableId: table.id, scope: 'all' };
  const initial = { count: 3, paragraphs: Object.fromEntries(headingIds.map(id => [id, position(1, 3)])), fields: {} };
  const changed = { count: 4, paragraphs: Object.fromEntries(headingIds.map(id => [id, position(2, 4)])), fields: {} };
  const first = session.previewWordFieldLayout({ ...command, pagination: initial });
  assert.ok(first.word.blocks.some(block => block.text === '01 · Intake readings\t8'));
  const next = session.previewWordFieldLayout({ ...command, pagination: changed });
  assert.ok(next.word.blocks.some(block => block.text === '01 · Intake readings\t9'));
  assert.throws(() => session.previewWordFieldLayout({ kind: 'word.replaceText' }), /pagination field/u);
  assert.equal(session.state().revision, 0);
  assert.equal(session.state().dirty, false);
  assert.deepEqual(session.serialize(), original);
  session.apply({ ...command, pagination: changed });
  assert.equal(session.state().revision, 1);
  const saved = session.save();
  const restored = open(name, saved);
  const reopened = restored.ast().word;
  assert.ok(reopened.blocks.some(block => block.text === '01 · Intake readings\t9'));
  assert.ok(!reopened.blocks.some(block => block.text === '01 · Intake readings\t8'));
  assert.ok(reopened.fields.some(field => /^PAGEREF _Toc/u.test(field.instruction) && field.result === '9'));
  assert.equal((await restored.validateSchema()).issueCount, 0);
  writeFileSync(join(checkFiles.output, 'docx-79-native-final-field-page-labels.docx'), saved);
});

test('DOCX-K-138 page 9 to 10, oscillation, fragment-only changes and a bounded nonrepeating run',async()=>{
  const projection=(count,offset=11)=>{
    const pos=position(count,count);
    return {count,paragraphs:{body:pos},fields:{page:pos},fragments:{body:[
      {...position(count-1,count),start:0,end:offset},{...pos,start:offset,end:22}
    ]}};
  };
  const reports=[];
  const start=projection(9);
  const run=async select=>{
    let n=0;
    return settleWordPagination({kind:'word.updateHeadingContents'},start,new Set(),['page'],
      async()=>select(++n),report=>reports.push(report));
  };
  const stable=await run(()=>projection(10));
  assert.equal(stable.pagination.count,10);
  assert.equal(reports[0].status,'stable');
  assert.deepEqual(reports[0].passes.map(({fromPages,toPages})=>[fromPages,toPages]),[[9,10],[10,10]]);
  assert.equal(reports[0].passes.at(-1).paragraphCount,0);
  assert.equal(reports[0].passes.at(-1).fieldCount,0);
  assert.equal(await run(i=>projection(i%2?10:9)),undefined);
  assert.equal(reports[1].status,'cycle');
  assert.equal(reports[1].cycleLength,2);
  assert.equal(reports[1].passes.length,4);
  for(const pass of reports[1].passes){
    assert.deepEqual(pass.paragraphs,['body']);
    assert.deepEqual(pass.fields,['page']);
  }
  assert.equal(await run(i=>projection(9,i%2?12:11)),undefined);
  assert.equal(reports[2].status,'cycle');
  assert.deepEqual(reports[2].passes[0].paragraphs,['body']);
  assert.deepEqual(reports[2].passes[0].fields,[]);
  assert.equal(await run(i=>projection(9+i)),undefined);
  assert.equal(reports[3].status,'limit');
  assert.equal(reports[3].passes.at(-1).round,4);
  const transient=await run(i=>projection(i===1?10:9));
  assert.equal(transient.pagination.count,9);
  assert.equal(reports[4].status,'stable');
  assert.equal(reports[4].passes.length,3);
  assert.deepEqual(start,projection(9));
  writeFileSync(join(checkFiles.output,'field-pagination-passes.json'),JSON.stringify(reports,null,2));
});
