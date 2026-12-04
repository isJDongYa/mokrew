import assert from 'node:assert/strict';
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { test } from 'node:test';
import { fieldPaginationFixtures } from './docx-field-pagination-cases.mjs';
import { createDocxDocumentSession as open } from '../dist/tree/node_modules/@mokrew/growth.document.docx/dist/engine/docxRuntime/session.js';
import { settleWordPagination } from '../dist/tree/node_modules/@mokrew/growth.web/dist/ui/word/render/word-field-pagination.js';

const [name] = fieldPaginationFixtures;
const fixtures = join(resolve(process.argv[2] ?? '../../test_echo_code/test1'), '__echoink_document_fixtures__', 'docx');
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
  assert.equal(session.state().legacyFallbackCount, 0);
  const saved = session.save();
  const restored = open(name, saved);
  const reopened = restored.ast().word;
  assert.ok(reopened.blocks.some(block => block.text === '01 · Intake readings\t9'));
  assert.ok(!reopened.blocks.some(block => block.text === '01 · Intake readings\t8'));
  assert.ok(reopened.fields.some(field => /^PAGEREF _Toc/u.test(field.instruction) && field.result === '9'));
  assert.equal((await restored.validateSchema()).issueCount, 0);
  if (process.argv[3]) {
    mkdirSync(process.argv[3], { recursive: true });
    writeFileSync(join(process.argv[3], 'docx-79-native-final-field-page-labels.docx'), saved);
  }
});
