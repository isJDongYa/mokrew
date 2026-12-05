import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { pathToFileURL } from 'node:url';
import { test } from 'node:test';
import { createCanvas, loadImage } from '@napi-rs/canvas';
import { unzipSync } from 'fflate';

const fixtures = resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/pptx');
const output = resolve(process.argv[3] ?? 'dist/test-results/pptx-picture-batch');
const tree = resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree');
const engine = join(tree, 'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime');
const { createPptxDocumentSession } = await import(pathToFileURL(join(engine, 'session.js')));
const { parsePptxDocument } = await import(pathToFileURL(join(engine, 'parser/document.js')));
const { applyPptxTransaction } = await import(pathToFileURL(join(engine, 'editor/transaction.js')));
const path = join(fixtures, 'pptx-34-native-picture-batch-and-export.pptx');
const raw = readFileSync(path);
const initial = unzipSync(raw);
const open = source => createPptxDocumentSession(path, source ?? raw);
const pictures = (session, page = 0) => session.ast().presentation.slides[page].elements.filter(item => item.type === 'image');
const selector = { slideId: '256', shapeIds: ['4', '5'] };
const edit = (mode, fields) => ({ kind: 'presentation.processPictures', ...selector, mode, ...fields });
const sha = bytes => createHash('sha256').update(bytes).digest('hex');
const rgba = (canvas, x, y) => [...canvas.getImageData(x, y, 1, 1).data];
const raster = async bytes => {
  const image = await loadImage(Buffer.from(bytes));
  const context = createCanvas(image.width, image.height).getContext('2d');
  context.drawImage(image, 0, 0);
  return context;
};
const bitmap = (session, part) => session.readPreviewResource(part).bytes;
const history = session => ({ revision: session.state().revision, value: sha(session.serialize()) });

for (const [code, command] of [
  ['E248', edit('rotate', { degrees: -270 })],
  ['E249', edit('deskew', { degrees: -7 })],
  ['E250', edit('watermark', { text: 'QA 17B', opacity: 70 })],
  ['E251', edit('stitch', { direction: 'horizontal', name: 'Pump pair panorama' })],
]) {
  test('PPTX-' + code + ' applies a native semantic picture command, saves and cold-reopens', async () => {
    const parsed = parsePptxDocument(raw);
    const state = applyPptxTransaction({ ast: parsed.ast, sourceEntries: parsed.entries, revision: 0 }, command, {}, 0);
    assert.equal(state.sourceEntries, parsed.entries);
    assert.equal(state.legacyFallbackCount, 0);
    assert.equal(state.result.changed, true);
    const document = open();
    try {
      const before = pictures(document);
      assert.equal(document.apply(command).changed, true);
      assert.equal(document.state().legacyFallbackCount, 0);
      const live = pictures(document);
      assert.deepEqual(live.slice(0, 3).map(item => item.bounds), before.map(item => item.bounds));
      assert.equal(live[2].resourceId, before[2].resourceId);
      assert.ok(document.undo());
      assert.deepEqual(document.serialize(), raw);
      assert.ok(document.redo());
      const binary = document.serialize();
      const after = unzipSync(binary);
      for (const part of [before[0].resourceId, 'ppt/slides/slide2.xml', 'ppt/slides/_rels/slide2.xml.rels']) {
        assert.deepEqual(after[part], initial[part]);
      }
      const cold = open(binary);
      try {
        assert.equal((await cold.validateSchema({})).invalidParts, 0);
        const reopened = pictures(cold);
        assert.deepEqual(reopened.map(item => item.resourceId), live.map(item => item.resourceId));
        assert.deepEqual(reopened.map(item => item.id), live.map(item => item.id));
        if (code === 'E248') {
          assert.deepEqual(reopened.map(item => item.rotation ?? 0), [90, 90, 0]);
          assert.deepEqual(Object.keys(after).filter(part => sha(after[part]) !== sha(initial[part])), ['ppt/slides/slide1.xml']);
        } else if (code === 'E251') {
          assert.equal(reopened[3].name, 'Pump pair panorama');
          const panorama = await raster(bitmap(cold, reopened[3].resourceId));
          const a = await raster(initial[before[0].resourceId]), b = await raster(initial[before[1].resourceId]);
          assert.deepEqual([panorama.canvas.width, panorama.canvas.height], [680, 235]);
          assert.deepEqual(rgba(panorama, 260, 115), rgba(a, 260, 115));
          assert.deepEqual(rgba(panorama, 510, 115), rgba(b, 150, 115));
        } else for (const [i, first] of before.slice(0, 2).entries()) {
          const part = reopened[i].resourceId;
          assert.notEqual(part, first.resourceId);
          assert.deepEqual(bitmap(cold, part), bitmap(document, part));
          const image = await raster(bitmap(cold, part));
          if (code === 'E249') assert.equal(rgba(image, 1, 1)[3], 0);
          else {
            const source = await raster(initial[first.resourceId]);
            assert.deepEqual(rgba(image, 10, 10), rgba(source, 10, 10));
            const mark = rgba(image, image.canvas.width - 16, image.canvas.height - 20);
            assert.ok(mark[0] < 130 && mark[1] < 140 && mark[3] === 255);
          }
        }
        mkdirSync(output, { recursive: true });
        writeFileSync(join(output, 'pptx-34-' + code.toLowerCase() + '-native-cold.pptx'), binary);
      } finally { cold.close(); }
    } finally { document.close(); }
  });
}

test('PPTX-E249 and E250 process pictures imported into the current unsaved AST and rollback invalid selection', async () => {
  const session = open();
  try {
    session.apply({ kind: 'presentation.importSlides', slideNumbers: [1], position: 2, theme: 'destination', dataBase64: raw.toString('base64') });
    const slide = session.ast().presentation.slides[2];
    const [a, b] = pictures(session, 2);
    const bytes = bitmap(session, a.resourceId);
    assert.equal(bytes.length, 5888);
    assert.ok(session.ast().importedSlideAssets[a.resourceId]);
    const rejected = { ...edit('deskew', { degrees: -7 }), slideId: slide.id, shapeIds: [a.id, '99999'] };
    const before = history(session);
    assert.throws(() => session.apply(rejected), /picture was not found/u);
    assert.deepEqual(history(session), before);
    const result = session.apply({ ...rejected, shapeIds: [a.id, b.id] });
    assert.equal(result.changed, true);
    const deskewed = pictures(session, 2);
    assert.notEqual(deskewed[0].resourceId, a.resourceId);
    assert.equal(session.apply({ ...edit('watermark', { text: 'Imported', opacity: 64 }),
      slideId: slide.id, shapeIds: [a.id, b.id] }).changed, true);
    assert.equal(session.state().legacyFallbackCount, 0);
    const live = pictures(session, 2);
    assert.notEqual(live[0].resourceId, deskewed[0].resourceId);
    const coldBytes = session.serialize();
    const cold = open(coldBytes);
    try {
      assert.deepEqual(bitmap(cold, live[0].resourceId), bitmap(session, live[0].resourceId));
      assert.equal((await cold.validateSchema({})).invalidParts, 0);
    } finally { cold.close(); }
    mkdirSync(output, { recursive: true });
    writeFileSync(join(output, 'pptx-34-imported-picture-batch-native-cold.pptx'), coldBytes);
  } finally { session.close(); }
});

test('PPTX-E252–E255 export current ordered picture bytes and convert PNG/JPEG/WebP without editing the AST', async () => {
  const session = open();
  try {
    session.apply(edit('deskew', { degrees: -7 }));
    const before = history(session);
    const [a, b] = pictures(session);
    const request = { view: 'presentation-export-pictures', ...selector };
    const same = session.preview(request);
    assert.equal(same.mime, 'application/zip');
    assert.deepEqual(same.members.map(item => item.shapeId), selector.shapeIds);
    const unpacked = unzipSync(Buffer.from(same.base64, 'base64'));
    assert.deepEqual(Buffer.from(unpacked[same.members[0].filename]), bitmap(session, a.resourceId));
    assert.deepEqual(Buffer.from(unpacked[same.members[1].filename]), bitmap(session, b.resourceId));
    const converted = session.preview({ ...request, format: 'image/webp', names: 'numbered', prefix: 'Audit 17B' });
    assert.deepEqual(converted.members.map(item => item.filename), ['Audit 17B-01.webp', 'Audit 17B-02.webp']);
    const jpeg = session.preview({ ...request, format: 'image/jpeg', shapeIds: [a.id] });
    const jpg = await raster(Buffer.from(jpeg.base64, 'base64'));
    assert.deepEqual(rgba(jpg, 1, 1), [255, 255, 255, 255]);
    const png = session.preview({ ...request, format: 'image/png', shapeIds: [a.id] });
    assert.equal(rgba(await raster(Buffer.from(png.base64, 'base64')), 1, 1)[3], 0);
    assert.deepEqual(history(session), before);
  } finally { session.close(); }
});
