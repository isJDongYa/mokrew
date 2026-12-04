import assert from 'node:assert/strict';
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { pathToFileURL } from 'node:url';
import { test } from 'node:test';
import { unzipSync } from 'fflate';

const fixtures = resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/pptx');
const output = resolve(process.argv[3] ?? 'dist/test-results/pptx-backgrounds');
const tree = resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree');
const { createPptxDocumentSession } = await import(pathToFileURL(join(tree,
  'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime/session.js')).href);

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

test('PPTX-E084–E087 read all fill sources and save picture, texture and pattern as native slide AST', () => {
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
    assert.equal(changePicture(source, 2, { mode: 'tile', tile: { scaleX: 200, scaleY: 175,
      offsetX: 25_400, offsetY: -12_700, alignment: 'ctr', flip: 'x' } }).changed, true);
    assert.equal(fill(source, 2).partPath, tileWall);
    assert.equal(source.apply({ kind: 'presentation.setSlideBackground', slideId: slideId(source, 3), background: {
      kind: 'pattern', preset: 'ltDnDiag', foreground: { color: '#7A1943' }, background: { color: '#E0F3EA' },
    } }).changed, true);
    assert.equal(source.state().legacyFallbackCount, 0);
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
    } finally { final.close(); }
    mkdirSync(output, { recursive: true });
    writeFileSync(join(output, 'pptx-56-native-backgrounds-reopened.pptx'), saved);
    writeFileSync(join(output, 'pptx-56-native-background-removed-reopened.pptx'), result);
  } finally { reopened.close(); }
});
