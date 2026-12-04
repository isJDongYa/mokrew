import assert from 'node:assert/strict';
import { readFileSync, writeFileSync, mkdirSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { pathToFileURL } from 'node:url';
import { test } from 'node:test';
import { unzipSync } from 'fflate';

const dir = resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/docx');
const output = resolve(process.argv[3] ?? 'dist/test-results/docx-reviewers');
const library = resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree', 'node_modules/@mokrew/growth.document.docx/dist/engine/docxRuntime');
const { createDocxDocumentSession: open } = await import(pathToFileURL(join(library, 'session.js')));
const { inspectWordDocument } = await import(pathToFileURL(join(library, 'wordInspection.js')));
const fixture = 'docx-91-reviewer-presence-register.docx';
const original = readFileSync(join(dir, fixture));
const part = 'word/review/panel-people.xml';
const expected = {
  partPath: part,
  records: [{ author: 'Nora Lew', presence: { providerId: 'AD', userId: 'S-1-5-21-91-91-91-1104' } }, { author: 'Inez Ramos' }],
};

test('DOCX-P237 preserves separately stored native reviewer identities across a comment edit', async () => {
  const source = open(fixture, original);
  const before = source.preview();
  assert.deepEqual(before.word.people, expected);
  const report = inspectWordDocument(before);
  assert.equal(report.people.reviewers[0].comments, 0);
  assert.ok(report.people.reviewers[0].changes >= 5);
  assert.deepEqual(report.people.reviewers[1], { author: 'Inez Ramos', comments: 1, changes: 0 });

  assert.ok(source.apply({ kind: 'word.setCommentResolved', commentId: '0', resolved: true }).changed);
  assert.equal(source.state().legacyFallbackCount, 0);
  mkdirSync(output, { recursive: true });
  const path = join(output, 'resolved-' + fixture);
  writeFileSync(path, source.save());
  const saved = readFileSync(path);
  const after = open(path, saved);
  assert.deepEqual(after.preview().word.people, before.word.people);
  assert.deepEqual(unzipSync(saved)[part], unzipSync(original)[part]);
  assert.deepEqual(after.preview().word.revisions.map(({ id, author }) => [id, author]),
    before.word.revisions.map(({ id, author }) => [id, author]));
  assert.deepEqual(after.preview().word.comments.map(({ id, author, resolved }) => [id, author, resolved]), [['0', 'Inez Ramos', true]]);
  assert.deepEqual((await after.validateSchema()).issues, []);
});
