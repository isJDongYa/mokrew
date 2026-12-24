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
import { test } from 'node:test';
import { pathToFileURL } from 'node:url';

const fixtures = resolve(process.argv[2]);
const output = resolve(process.argv[3]);
const load = path => import(pathToFileURL(join(tree, 'node_modules/@mokrew', path)));
const { createPptxDocumentSession } = await load('growth.document.pptx/dist/engine/pptxRuntime/session.js');
const { readOoxmlArchive, readArchiveText } = await load('document/dist/opc/opc/package.js');
const source = 'pptx-20-object-painters-and-drawing.pptx';
const notes = 'Power isolation status';
const bounds = (x, y, width, height) => ({ x, y, width, height });

test('PPTX-E125/E126/E168/E174 insert editable drawings directly into the current native AST', async () => {
  const bytes = readFileSync(join(fixtures, source));
  const session = createPptxDocumentSession(source, bytes);
  try {
    const original = session.ast();
    const slideId = original.presentation.slides[1].id;
    const slide = target => target.ast().presentation.slides.find(item => item.id === slideId);
    const drawing = (id, target = session) => slide(target).elements.find(shape => shape.id === id);
    const command = (kind, fields) => ({ kind: `presentation.${kind}`, slideId, ...fields });
    const apply = (kind, fields) => assert.equal(session.apply(command(kind, fields)).changed, true);
    apply('addTextShape', { shapeId: '130', name: notes, bounds: bounds(400000, 3800000, 2900000, 640000),
      paragraphs: [{ runs: [{ text: 'Dispatch ' }, { text: 'verified', bold: true }] }] });
    apply('addShape', { shapeId: '131', name: 'Native release marker', preset: 'ellipse', bounds: bounds(4100000, 1800000, 2000000, 900000),
      fill: { color: '#426873' } });
    apply('addConnector', { shapeId: '132', name: 'Native return path', preset: 'straightConnector1',
      bounds: bounds(1200000, 2600000, 2000000, 900000), flipHorizontal: true,
      startConnection: { shapeId: '131', index: 2 }, endConnection: { shapeId: '130', index: 0 } });
    apply('addTextShape', { shapeId: '133', name: 'Native warped text', text: 'RELEASE',
      bounds: bounds(6300000, 3500000, 3000000, 1200000), textWarp: { preset: 'textArchUp' } });
    assert.equal(session.ast().source, original.source);
    assert.equal(session.ast().presentation.slides[0], original.presentation.slides[0]);
    for (const id of ['130','131','132','133']) {
      assert.equal(drawing(id).meta.dirtyState, 'created');
      assert.equal(slide(session).directElements.find(item => item.id === id), drawing(id));
    }
    assert.equal(drawing('130').textBox, true);
    assert.deepEqual(drawing('130').textBody.paragraphs[0].runs.map(run => [run.text, run.bold]), [['Dispatch ', undefined], ['verified', true]]);
    assert.equal(drawing('131').geometry.preset, 'ellipse');
    assert.equal(drawing('132').flipHorizontal, true);
    assert.deepEqual(drawing('132').endConnection, { shapeId: '130', index: 0 });
    assert.equal(drawing('133').textBody.properties.textWarp.preset, 'textArchUp');

    apply('formatTextRange', { shapeId: '130', style: { italic: true } });
    apply('formatTextRange', { shapeId: '133', style: { color: '#9A4317' } });
    apply('reorderShape', { shapeId: '131', position: 0 });
    assert.equal(session.ast().source, original.source);
    assert.equal(drawing('130').textBody.paragraphs[0].runs[0].italic, true);
    assert.equal(drawing('133').textBody.paragraphs[0].runs[0].color, '#9A4317');
    const selected = session.preview({ view: 'pptx-agent-ast', selector: { scope: 'text', slideId, shapeId: '130' } }).pptx;
    assert.equal(selected.shape.nodeId, drawing('130').meta.nodeId);
    assert.equal(selected.shape.text, 'Dispatch verified');
    assert.equal(selected.paragraphs.items[0].runs.items[0].italic, true);
    assert.deepEqual(readFileSync(join(fixtures, source)), bytes);

    const result = session.serialize();
    const old = readOoxmlArchive(bytes);
    const saved = readOoxmlArchive(result);
    assert.deepEqual([...saved.keys()].sort(), [...old.keys()].sort());
    assert.deepEqual([...saved.keys()].filter(part => !Buffer.from(saved.get(part)).equals(Buffer.from(old.get(part)))), [slide(session).partPath]);
    const markup = readArchiveText(saved, slide(session).partPath);
    assert.match(markup, /<p:cNvSpPr txBox="1"/u);
    assert.match(markup, /<a:prstGeom prst="ellipse"/u);
    assert.match(markup, /<a:stCxn id="131" idx="2"/u);
    assert.match(markup, /<a:prstTxWarp prst="textArchUp"/u);
    const reopened = createPptxDocumentSession(source, result);
    try {
      assert.equal((await reopened.validateSchema({})).invalidParts, 0);
      assert.equal(slide(reopened).elements[0].id, '131');
      assert.deepEqual(drawing('130', reopened).textBody, drawing('130').textBody);
      assert.deepEqual(drawing('132', reopened).startConnection, drawing('132').startConnection);
      assert.deepEqual(drawing('133', reopened).textBody, drawing('133').textBody);
    } finally { reopened.close(); }
    mkdirSync(output, { recursive: true });
    writeFileSync(join(output, 'pptx-20-native-drawing-insertions-reopened.pptx'), result);
  } finally { session.close(); }
});
