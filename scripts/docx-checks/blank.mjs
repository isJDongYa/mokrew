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
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { test } from 'node:test';
import { unzipSync } from 'fflate';

const checkFiles = documentCheck('docx', 'blank');
const { createBlankDocx } = await installed('growth.document.docx/dist/blank.js');
const { createDocxDocumentSession } = await installed('growth.document.docx/dist/engine/docxRuntime/session.js');

const root = checkFiles.root;
const name = 'docx-86-empty-paper.docx';

test('DOCX-E030 creates a minimal valid editable Word package and saves and reopens its first real paragraph', () => {
  const bytes = createBlankDocx();
  assert.deepEqual(unzipSync(bytes), unzipSync(readFileSync(join(root, '__echoink_document_fixtures__', 'docx', name))));
  const initial = createDocxDocumentSession(name, bytes);
  assert.equal(initial.ast().word.blocks[0].text, '');
  assert.equal(initial.ast().word.sections.length, 1);
  const initialParagraph = initial.ast().word.blocks[0].id;
  const state = initial.apply({ kind: 'word.setParagraph', paragraphId: initialParagraph, runs: [{ text: 'River verification' }] });
  assert.ok(state.changed);
  const result = createDocxDocumentSession(name, initial.serialize());
  assert.ok(result.ast().word.blocks.some(block => block.text === 'River verification'));
});
