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
const output = resolve(process.argv[3] ?? 'dist/test-results/pptx-backgrounds');
const { createPptxDocumentSession } = await import(pathToFileURL(join(tree,
  'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime/session.js')).href);
const { parsePptxDocument } = await import(pathToFileURL(join(tree,
  'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime/parser/document.js')).href);
const { applyPptxTransaction } = await import(pathToFileURL(join(tree,
  'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime/editor/transaction.js')).href);

const filename = join(fixtures, 'pptx-56-native-background-picture-and-pattern.pptx');
const raw = readFileSync(filename);
const original = unzipSync(raw);
const alt = original['ppt/media/alternate-background.png'];
const colorWall = 'ppt/media/background-quadrants.png';
const tileWall = 'ppt/media/background-tile.png';
const slideXml = (bytes, index) => Buffer.from(bytes['ppt/slides/slide' + index + '.xml']).toString();
const open = bytes => createPptxDocumentSession(filename, bytes);
const fill = (session, index) => session.ast().presentation.slides[index - 1].background.fill;
const slideId = (session, index) => session.ast().presentation.slides[index - 1].id;
const changePicture = (session, index, background) => session.apply({
  kind: 'presentation.setSlideBackgroundImage', slideId: slideId(session, index), background,
});

test('PPTX-E084–E087 read all fill sources and save picture, texture and pattern as native slide AST', async () => {
  const source = open(raw);
  let saved, picturePart;
  try {
    assert.equal(fill(source, 1).mode, 'stretch');
    assert.equal(fill(source, 1).partPath, colorWall);
    assert.equal(fill(source, 2).mode, 'tile');
    assert.equal(fill(source, 2).partPath, tileWall);
    assert.equal(fill(source, 3).preset, 'cross');
    assert.equal(fill(source, 4).resourceId, colorWall);
    assert.equal(source.ast().presentation.slides[3].backgroundOrigin, 'layout');

    const first = { mimeType: 'image/png', dataBase64: Buffer.from(alt).toString('base64'), mode: 'stretch' };
    assert.throws(() => changePicture(source, 1, { ...first, dataBase64: 'AAAA' }), /cannot be decoded/u);
    assert.equal(fill(source, 1).partPath, colorWall);
    assert.equal(changePicture(source, 1, first).changed, true);
    picturePart = fill(source, 1).partPath;
    assert.notEqual(picturePart, colorWall);
    assert.deepEqual(source.readPreviewResource(picturePart).bytes, Buffer.from(alt));
    const preview = source.preview({ view: 'pptx-agent-ast', selector: { scope: 'slide', page: 1 } }).pptx.slide;
    assert.equal(preview.authoredBackground.fill.partPath, picturePart);
    assert.equal(preview.backgroundOrigin, 'slide');
    assert.equal(changePicture(source, 2, { mode: 'tile', tile: { scaleX: 200, scaleY: 175,
      offsetX: 25_400, offsetY: -12_700, alignment: 'ctr', flip: 'x' } }).changed, true);
    assert.equal(fill(source, 2).partPath, tileWall);
    assert.equal(source.apply({ kind: 'presentation.setSlideBackground', slideId: slideId(source, 3), background: {
      kind: 'pattern', preset: 'ltDnDiag', foreground: { color: '#7A1943' }, background: { color: '#E0F3EA' },
    } }).changed, true);
    saved = source.serialize();
  } finally { source.close(); }
  const archive = unzipSync(saved);
  assert.equal(archive[picturePart].toString(), alt.toString());
  assert.deepEqual(archive[colorWall], original[colorWall], 'the inherited background still uses the original asset');
  assert.deepEqual(archive[tileWall], original[tileWall]);
  assert.match(slideXml(archive, 1), /<a:stretch><a:fillRect\s*\/>/u);
  assert.match(slideXml(archive, 1), /<p:bgPr\b[^>]*\bshadeToTitle="0"[^>]*>.*<a:effectLst\s*\/>/su);
  assert.match(slideXml(archive, 2), /<a:tile sx="200000" sy="175000" tx="25400" ty="-12700" algn="ctr" flip="x"/u);
  assert.match(slideXml(archive, 3), /<a:pattFill prst="ltDnDiag"><a:fgClr><a:srgbClr val="7A1943"\s*\/><\/a:fgClr><a:bgClr><a:srgbClr val="E0F3EA"/u);

  const reopened = open(saved);
  try {
    assert.equal(fill(reopened, 1).partPath, picturePart);
    assert.deepEqual(fill(reopened, 2).tile, { scaleX: 200, scaleY: 175, offsetX: 25400, offsetY: -12700, alignment: 'ctr', flip: 'x' });
    assert.equal(fill(reopened, 3).foreground.color, '#7A1943');
    assert.equal(fill(reopened, 4).partPath, colorWall);
    assert.equal((await reopened.validateSchema({})).invalidParts, 0);
    assert.equal(changePicture(reopened, 1, null).changed, true);
    assert.equal(fill(reopened, 1).kind, 'solid');
    assert.equal(reopened.ast().presentation.slides[0].backgroundOrigin, 'layout');
    assert.equal(changePicture(reopened, 1, null).changed, false);
    const result = reopened.serialize();
    const removed = unzipSync(result);
    assert.doesNotMatch(slideXml(removed, 1), /<p:bg>/u);
    assert.equal(removed[picturePart], undefined);
    assert.deepEqual(removed[colorWall], original[colorWall]);
    const final = open(result);
    try {
      assert.equal(fill(final, 1).kind, 'solid');
      assert.equal(fill(final, 2).mode, 'tile');
      assert.equal(fill(final, 3).preset, 'ltDnDiag');
      assert.equal((await final.validateSchema({})).invalidParts, 0);
    } finally { final.close(); }
    mkdirSync(output, { recursive: true });
    writeFileSync(join(output, 'pptx-56-native-backgrounds-reopened.pptx'), saved);
    writeFileSync(join(output, 'pptx-56-native-background-removed-reopened.pptx'), result);
  } finally { reopened.close(); }
});

test('Staged background bytes follow a dirty duplicated slide through source deletion and native cold reopen', async () => {
  const parsed = parsePptxDocument(raw);
  const source = open(raw);
  const background = { mimeType: 'image/png', dataBase64: Buffer.from(alt).toString('base64'), mode: 'stretch' };
  try {
    const authoredId = slideId(source, 1);
    const command = { kind: 'presentation.setSlideBackgroundImage', slideId: authoredId, background };
    const before = [...parsed.entries];
    const applied = applyPptxTransaction({ ast: parsed.ast, sourceEntries: parsed.entries, revision: 0 }, command);
    assert.equal(applied.sourceEntries, parsed.entries);
    assert.deepEqual([...applied.sourceEntries], before);
    const nextPart = applied.ast.presentation.slides[0].directBackground.fill.partPath;
    assert.equal(applied.ast.pictureFillAssets[nextPart].dataBase64, background.dataBase64);
    assert.equal(parsed.entries.has(nextPart), false);
    source.apply(command);
    source.apply({ kind: 'presentation.duplicateSlide', slideId: authoredId, position: 1 });
    const copyId = slideId(source, 2);
    assert.notEqual(copyId, authoredId);
    source.apply({ kind: 'presentation.deleteSlide', slideId: authoredId });
    assert.equal(slideId(source, 1), copyId);
    assert.equal(fill(source, 1).partPath, nextPart);
    assert.deepEqual(source.readPreviewResource(nextPart).bytes, Buffer.from(alt));
    const saved = source.serialize();
    const reopened = open(saved);
    try {
      assert.equal(fill(reopened, 1).partPath, nextPart);
      assert.equal((await reopened.validateSchema({})).invalidParts, 0);
      assert.deepEqual(reopened.readPreviewResource(nextPart).bytes, Buffer.from(alt));
      mkdirSync(output, { recursive: true });
      writeFileSync(join(output, 'pptx-56-background-dirty-copy-reopened.pptx'), saved);
    } finally { reopened.close(); }
  } finally { source.close(); }
});
