import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { test } from 'node:test';
import { createBlankDocx } from '../dist/tree/node_modules/@mokrew/growth.document.docx/dist/blank.js';
import { createDocxDocumentSession } from '../dist/tree/node_modules/@mokrew/growth.document.docx/dist/engine/docxRuntime/session.js';
import { unzipSync } from 'fflate';

const root = resolve(process.argv[2] ?? '../../test_echo_code/test1');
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
  assert.equal(initial.state().legacyFallbackCount, 0);
  const result = createDocxDocumentSession(name, initial.serialize());
  assert.ok(result.ast().word.blocks.some(block => block.text === 'River verification'));
});
