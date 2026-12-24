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
import { tree } from './document-check.mjs';
import assert from 'node:assert/strict';
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { pathToFileURL } from 'node:url';
import { test } from 'node:test';
import { strFromU8, unzipSync } from 'fflate';

const path = resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/pptx/regressions/pptx-94-native-notes-paragraph-navigation.pptx');
const output = resolve(process.argv[3] ?? 'dist/test-results/pptx-slide-notes');
const { createPptxDocumentSession } = await import(pathToFileURL(join(tree, 'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime/session.js')));
const part = 'ppt/notesSlides/notesSlide4.xml';
const repeated = 'Use the station identifier to confirm the handoff.';
const first = 'Speaker note 4 / Report the observation.\nRetain the sensor offset on its own line.';
const authored = [first, '', repeated, repeated];
const changed = 'Confirm the revised handoff on channel fourteen.\nWait for the acknowledgment.';
const nativeParagraphs = xml => xml.match(/<a:p(?:\s[^>]*)?>.*?<\/a:p>/gsu);
const noteBody = slide => slide.notes.elements.find(shape => shape.placeholder?.type === 'body').textBody.paragraphs;

test('PPTX-R007/E035 preserves native paragraph identities across note drafts, insertion and cold save', async () => {
  const original = readFileSync(path);
  const source = unzipSync(original);
  const beforeXml = nativeParagraphs(strFromU8(source[part]));
  const session = createPptxDocumentSession(path, original);
  try {
    const base = session.ast();
    const slide = base.presentation.slides[3];
    assert.deepEqual(noteBody(slide).map(item => item.text), authored);
    assert.equal(noteBody(slide)[0].runs.filter(run => run.break).length, 1);
    const firstEdit = [first, '', repeated, changed];
    const receipt = session.apply({ kind: 'presentation.setNotesText', slideId: slide.id,
      expectedParagraphTexts: authored, paragraphTexts: firstEdit });
    assert.strictEqual(session.ast().source, base.source);
    assert.deepEqual(receipt.changedNodeIds, [`pptx:slide:${slide.id}`]);
    const current = session.ast();
    assert.equal(current.presentation.slides[3].notes.text, firstEdit.join('\n'));
    assert.strictEqual(current.presentation.slides[1].notes, base.presentation.slides[1].notes);
    assert.throws(() => session.apply({ kind: 'presentation.setNotesText', slideId: slide.id,
      expectedParagraphTexts: authored, paragraphTexts: [first, '', repeated, 'stale overwrite'] }), /speaker notes changed/u);
    assert.strictEqual(session.ast(), current);
    assert.deepEqual(session.preview({ view: 'pptx-agent-ast', selector: { scope: 'notes', slideId: slide.id } }).pptx.notes.lines.items.map(item => item.text),
      firstEdit.join('\n').split('\n'));
    const next = ['Add a short lead paragraph.', ...firstEdit];
    session.apply({ kind: 'presentation.setNotesText', slideId: slide.id, expectedParagraphTexts: firstEdit, paragraphTexts: next });
    assert.equal(session.undo(), true);
    assert.equal(session.ast().presentation.slides[3].notes.text, firstEdit.join('\n'));
    assert.equal(session.redo(), true);
    const saved = session.save();
    const archive = unzipSync(saved);
    assert.deepEqual(Object.keys(archive).sort(), Object.keys(source).sort());
    assert.deepEqual(Object.keys(source).filter(part => Buffer.compare(source[part], archive[part]) !== 0), [part]);
    const fixed = nativeParagraphs(strFromU8(archive[part]));
    assert.deepEqual(fixed.slice(1, 4), beforeXml.slice(0, 3));
    assert.match(fixed[4], /<a:br\/>/u);
    const cold = createPptxDocumentSession(path, saved);
    try {
      assert.deepEqual(noteBody(cold.ast().presentation.slides[3]).map(item => item.text), next);
      assert.equal(cold.ast().presentation.slides[1].notes.text, base.presentation.slides[1].notes.text);
      const schema = await cold.validateSchema({});
      assert.ok(schema.checkedParts > 0);
      assert.equal(schema.invalidParts, 0);
    } finally { cold.close() }
    assert.deepEqual(readFileSync(path), original);
    mkdirSync(output, { recursive: true });
    writeFileSync(join(output, 'pptx-94-speaker-notes-native-reopened.pptx'), saved);
  } finally { session.close() }
});
