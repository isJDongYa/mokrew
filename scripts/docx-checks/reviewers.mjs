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
import { unzipSync } from 'fflate';

const checkFiles = documentCheck('docx', 'reviewers');

const dir = checkFiles.fixtures;
const output = checkFiles.output;
const { createDocxDocumentSession: open } = await installed('growth.document.docx/dist/engine/docxRuntime/session.js');
const { inspectWordDocument } = await installed('growth.document.docx/dist/engine/docxRuntime/wordInspection.js');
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
