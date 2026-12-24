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
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { test } from 'node:test';
import { pathToFileURL } from 'node:url';
import { unzipSync } from 'fflate';

const runtime = resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree');
const fixtures = resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/pptx');
const artifacts = resolve(process.argv[3] ?? 'dist/test-results/pptx-editor-controls');
const native = pathToFileURL(join(runtime, 'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime/session.js'));
const { createPptxDocumentSession } = await import(native);
const file = 'pptx-06-embedded-pictures-and-links.pptx';
const source = 'Embedded artwork and links';
const edited = 'Embedded artwork and navigable links 复核通过';

test('PPTX native workbench text and picture transactions retain shape identity, resources and exact untouched parts', () => {
  const original = readFileSync(join(fixtures, file));
  const opened = createPptxDocumentSession(file, original);
  try {
    const firstSlide = opened.ast().presentation.slides[0];
    const secondSlide = opened.ast().presentation.slides[1];
    const heading = firstSlide.elements.find(item => item.text === source);
    const texts = heading.textBody.paragraphs.map((paragraph, index) => index ? paragraph
      : { ...paragraph, runs: [{ ...paragraph.runs[0], text: edited }] });
    assert.ok(opened.apply({ kind: 'presentation.setShapeText', slideId: firstSlide.id, shapeId: heading.id, paragraphs: texts }).changed);
    const image = secondSlide.elements.find(item => item.type === 'image');
    const contents = opened.preview({ view: 'shape-clipboard', slideId: secondSlide.id, shapeIds: [image.id] });
    assert.equal(contents.count, 1);
    const pasted = opened.apply({ kind: 'presentation.pasteShapes', slideId: secondSlide.id, sameDocument: true, dataBase64: contents.dataBase64 });
    assert.equal(pasted.changed, true);
    const elements = opened.ast().presentation.slides[1].elements;
    const generated = elements.find(item => !secondSlide.elements.some(old => old.id === item.id));
    assert.equal(generated.type, 'image');
    assert.notEqual(generated.id, image.id);
    assert.ok(opened.undo());
    assert.equal(opened.preview().presentation.slides[1].elements.find(item => item.id === generated.id), undefined);
    assert.ok(opened.redo());
    assert.ok(opened.preview().presentation.slides[1].elements.some(item => item.id === generated.id));
    const result = opened.save();
    const after = unzipSync(result);
    const before = unzipSync(original);
    const changed = new Set(['[Content_Types].xml', 'ppt/slides/slide1.xml', 'ppt/slides/slide2.xml', 'ppt/slides/_rels/slide2.xml.rels']);
    for (const item of Object.keys(before)) if (!changed.has(item)) assert.deepEqual(after[item], before[item], item);
    const reopened = createPptxDocumentSession(file, result);
    try {
      const [first, second] = reopened.preview().presentation.slides;
      assert.equal(first.elements.find(item => item.id === heading.id).text, edited);
      assert.equal(second.elements.find(item => item.id === generated.id).type, 'image');
      const picture = second.elements.find(item => item.id === image.id).resourceId;
      const newPicture = second.elements.find(item => item.id === generated.id).resourceId;
      assert.ok(picture && newPicture && picture !== newPicture);
      assert.deepEqual(reopened.readPart(picture), reopened.readPart(newPicture));
    } finally { reopened.close(); }
    mkdirSync(artifacts, { recursive: true });
    writeFileSync(join(artifacts, 'pptx-06-native-editor-commands-reopened.pptx'), result);
  } finally { opened.close(); }
});
