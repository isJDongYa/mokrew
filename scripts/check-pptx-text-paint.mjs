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
import { unzipSync } from 'fflate';

const fixtures = resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/pptx');
const output = resolve(process.argv[3] ?? 'dist/test-results/pptx-text-paint');
const packages = join(tree, 'node_modules/@mokrew');
const { createPptxDocumentSession } = await import(pathToFileURL(join(packages,
  'growth.document.pptx/dist/engine/pptxRuntime/session.js')).href);
const { validateOoxmlSchema } = await import(pathToFileURL(join(packages,
  'document/dist/opc/ooxml/schemaValidation.js')).href);
const fixture = join(fixtures, 'pptx-76-native-character-paint.pptx');
const original = readFileSync(fixture), entries = unzipSync(original);
const shape = (session, page) => session.ast().presentation.slides[page - 1].elements[0];
const runs = (session, page) => shape(session, page).textBody.paragraphs[0].runs;
const open = bytes => createPptxDocumentSession(fixture, bytes);
const theme = '#293B57';
const images = 'ppt/media/textureWitness.png';
const media = Buffer.from(entries[images]);

function change(session, page, style, range) {
  const target = session.ast().presentation.slides[page - 1];
  const result = session.apply({ kind: 'presentation.formatTextRange', slideId: target.id, shapeId: target.elements[0].id,
    style, ...(range ? { range } : {}) });
  assert.equal(result.changed, true);
  return result;
}

function checkSchema(bytes, pages) {
  const files = unzipSync(bytes);
  const parts = pages.map(number => ({ path: 'ppt/slides/slide' + number + '.xml', contentType: 'application/xml' }));
  const schema = validateOoxmlSchema(new Map(Object.entries(files)), parts, 'transitional');
  assert.equal(schema.checkedParts, pages.length);
  assert.equal(schema.invalidParts, 0, JSON.stringify(schema.issues));
  return files;
}

test('PPTX-E149 stages an image in the live text AST, preserves source parts, and discards the unused asset', () => {
  const session = open(original);
  try {
    const originalAst = session.ast();
    const slide = originalAst.presentation.slides[2];
    const shapeId = slide.elements[0].id;
    const input = { kind: 'image', mimeType: 'image/png', dataBase64: media.toString('base64') };
    const command = { kind: 'presentation.formatTextRange', slideId: slide.id, shapeId, style: { textPaint: input } };
    assert.throws(() => session.apply({ kind: 'document.batch', commands: [command, {
      ...command, range: { start: -1, end: 1 },
    }] }), /selection is out of range/u);
    assert.equal(session.ast(), originalAst);
    assert.deepEqual(session.serialize(), original);

    const result = session.apply(command);
    assert.equal(session.ast().source, originalAst.source);
    assert.equal(session.ast().presentation.slides[0], originalAst.presentation.slides[0]);
    assert.equal(result.changedNodeIds[0], 'pptx:shape:' + slide.id + ':' + shapeId);
    const fill = runs(session, 3)[0].textPaint;
    assert.ok(result.changedParts.includes(fill.partPath));
    assert.ok(result.changedParts.includes('ppt/slides/_rels/slide3.xml.rels'));
    assert.ok(!originalAst.source.parts.some(part => part.partPath === fill.partPath));
    assert.deepEqual(session.readPreviewResource(fill.resourceId).bytes, media);
    const selected = session.preview({ view: 'pptx-agent-ast', selector: { scope: 'text', slideId: slide.id, shapeId } });
    assert.equal(selected.pptx.paragraphs.items[0].runs.items[0].textPaint.resourceId, fill.resourceId);
    assert.equal(session.apply(command).changed, false);

    const authored = shape(session, 3).textBody.paragraphs;
    session.apply({ kind: 'presentation.setShapeText', slideId: slide.id, shapeId,
      paragraphs: authored.map(paragraph => ({ ...paragraph, runs: paragraph.runs.map(run => ({ ...run, text: 'TRANSFER 86' })) })),
    });
    const reopened = open(session.serialize());
    try {
      assert.equal(runs(reopened, 3)[0].text, 'TRANSFER 86');
      assert.equal(runs(reopened, 3)[0].textPaint.resourceId, fill.resourceId);
      assert.deepEqual(reopened.readPreviewResource(fill.resourceId).bytes, media);
    } finally { reopened.close(); }
    const cleared = session.apply({ ...command, style: { color: '#293B57' } });
    assert.ok(cleared.changedParts.includes(fill.partPath));
    assert.throws(() => session.readPreviewResource(fill.resourceId), /preview resource was not found/u);
    assert.equal(unzipSync(session.serialize())[fill.partPath], undefined);
    assert.deepEqual(Buffer.from(unzipSync(session.serialize())[images]), media);
  } finally { session.close(); }
});

test('PPTX-E147/E148/E149/E150 amend only native DrawingML character styling with durable embedded resources', () => {
  const session = open(original);
  let bytes, part;
  try {
    change(session, 1, { textPaint: { kind: 'gradient', angle: 0, stops: [
      { color: '#9F1D49', position: 0 }, { color: '#9F1D49', position: 32 },
      { color: '#174F9E', position: 68 }, { color: '#174F9E', position: 100 },
    ] } }, { start: 0, end: 10 });
    change(session, 2, { textPaint: { kind: 'pattern', preset: 'cross', foreground: { color: '#286354' }, background: { color: '#F8CB65' } } });
    const image = change(session, 3, { textPaint: { kind: 'image', mimeType: 'image/png', dataBase64: media.toString('base64') } });
    part = runs(session, 3)[0].textPaint.partPath;
    assert.ok(part !== images && image.changedParts.includes(part));
    assert.ok(image.changedParts.includes('ppt/slides/_rels/slide3.xml.rels'));
    change(session, 4, { textOutline: { kind: 'solid', color: '#7D1928', width: 3.5 } });
    bytes = session.serialize();
  } finally { session.close(); }
  const files = checkSchema(bytes, [1,2,3,4]);
  assert.deepEqual(Buffer.from(files[part]), media);
  assert.match(Buffer.from(files['ppt/slides/slide3.xml']).toString(), /<a:blip[^>]+r:embed="rIdMokrewText[0-9a-f]{24}"/u);
  const reopened = open(bytes);
  try {
    const painted = runs(reopened, 1);
    assert.deepEqual(painted.map(run => run.text), ['TERMINAL 7', ' / OUTBOUND']);
    assert.deepEqual(painted.map(run => run.textPaint.kind), ['gradient', 'solid']);
    assert.equal(painted[1].color, theme);
    assert.deepEqual(painted[0].textPaint.stops.map(({ color }) => color), ['#9F1D49','#9F1D49','#174F9E','#174F9E']);
    assert.equal(runs(reopened, 2)[0].textPaint.preset, 'cross');
    assert.equal(runs(reopened, 3)[0].textPaint.resourceId, part);
    assert.deepEqual(runs(reopened, 4).map(run => [run.color, run.textOutline.color, run.textOutline.width]), [[theme,'#7D1928',3.5]]);
    const imgShape = shape(reopened, 3);
    assert.equal(reopened.apply({ kind: 'presentation.setShapeText', slideId: reopened.ast().presentation.slides[2].id, shapeId: imgShape.id,
      paragraphs: imgShape.textBody.paragraphs.map(paragraph => ({ ...paragraph, runs: paragraph.runs.map(run => ({ ...run, text: 'TRANSFER 86' })) }))
    }).changed, true);
    assert.equal(runs(reopened, 3)[0].textPaint.resourceId, part);
    const removed = change(reopened, 3, { color: '#293B57' });
    assert.ok(removed.changedParts.includes(part));
    const newFiles = checkSchema(reopened.serialize(), [3]);
    assert.equal(newFiles[part], undefined);
    assert.deepEqual(Buffer.from(newFiles[images]), media);
  } finally { reopened.close(); }
  mkdirSync(output, { recursive: true });
  writeFileSync(join(output, 'pptx-76-native-character-paint-reopened.pptx'), bytes);
});

test('PPTX-E150 preserves missing, zero and explicit character stroke widths through ordinary edits', () => {
  for (const width of [undefined, 0, .75, 2]) {
    const outline = { kind: 'solid', color: '#7030A0', ...(width === undefined ? {} : { width }) };
    const session = open(original);
    let bytes;
    try {
      change(session, 4, { textOutline: outline });
      const line = () => runs(session, 4)[0].textOutline;
      assert.equal(line().width, width);
      change(session, 4, { italic: !runs(session, 4)[0].italic });
      assert.equal(line().width, width);
      session.undo();
      assert.equal(line().width, width);
      session.redo();
      bytes = session.serialize();
    } finally { session.close(); }
    const page = Buffer.from(checkSchema(bytes, [4])['ppt/slides/slide4.xml']).toString();
    const tag = page.match(/<a:rPr[^>]*><a:ln\b([^>]*)>/u)?.[1];
    assert.ok(tag !== undefined);
    assert.equal(tag.match(/\bw="(\d+)"/u)?.[1], width === undefined ? undefined : String(width * 12700));
    const reopened = open(bytes);
    try {
      const line = runs(reopened, 4)[0].textOutline;
      assert.equal(line.width, width);
      assert.equal(Object.hasOwn(line, 'width'), width !== undefined);
      assert.equal(line.color, outline.color);
    } finally { reopened.close(); }
  }
});
