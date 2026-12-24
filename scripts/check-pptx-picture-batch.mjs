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
import { createHash } from 'node:crypto';
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { pathToFileURL } from 'node:url';
import { test } from 'node:test';
import { createCanvas, loadImage } from '@napi-rs/canvas';
import { unzipSync } from 'fflate';

const fixtures = resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/pptx');
const output = resolve(process.argv[3] ?? 'dist/test-results/pptx-picture-batch');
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
    assert.equal(state.result.changed, true);
    const document = open();
    try {
      const before = pictures(document);
      assert.equal(document.apply(command).changed, true);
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

const stamp = { text: 'Local proof', size: 11, angle: -18, x: 45, y: 53, opacity: 75, gap: 8, tile: true };
const graphic = createCanvas(25, 25);
const brush = graphic.getContext('2d');
brush.fillStyle = '#f0126a';
brush.fillRect(0, 0, 25, 25);
const image = { mime: 'image/png', dataBase64: graphic.encodeSync('png').toString('base64') };
for (const [name, adjustment] of Object.entries({
  sharpen: { mode: 'sharpen', amount: 100 },
  crop: { mode:'crop', width:460, height:249, radius:24, x:75, y:100 },
  aspect: { mode:'crop', width:4, height:3, ratio:true },
  ...Object.fromEntries(['left','right','horizontal','vertical'].map(turn=>[turn,{mode:'turn',turn}])),
  resize: { mode: 'resize', width: 180, height: 180, lock: true },
  stretch: { mode: 'resize', width: 120, height: 85, lock: false },
  label: { ...stamp, mode: 'stamp', angle: 0, tile: false, opacity: 100, color: '#ff0000' },
  tiled: { ...stamp, mode: 'stamp' },
  graphic: { ...stamp, mode: 'stamp', image, opacity: 100, x: 50, y: 50 },
  cutout: { mode: 'background', tolerance: 16 },
  fill: { mode: 'background', tolerance: 16, color: '#abcdef' },
  backdrop: { mode: 'background', tolerance: 16, image },
})) {
  test('PPTX adjusted picture ' + name + ' preview matches export and reversible native transaction', async () => {
    const session = open();
    try {
      const before = history(session);
      const originals = pictures(session);
      const request = { view: 'presentation-export-pictures', ...selector, adjustment, format: 'image/png' };
      const preview = session.preview({ ...request, shapeIds: ['4'] });
      const all = session.preview(request);
      const zip = unzipSync(Buffer.from(all.base64, 'base64'));
      const first = zip[all.members[0].filename];
      assert.deepEqual(Buffer.from(first), Buffer.from(preview.base64, 'base64'));
      assert.deepEqual(history(session), before);
      const ctx = await raster(first);
      const source = await raster(bitmap(session, originals[0].resourceId));
      if (name === 'resize') assert.deepEqual([ctx.canvas.width, ctx.canvas.height], [180, 118]);
      else if (name === 'stretch') assert.deepEqual([ctx.canvas.width, ctx.canvas.height], [120, 85]);
      else if (name === 'crop') {
        assert.deepEqual([ctx.canvas.width,ctx.canvas.height],[460,249]);
        assert.equal(rgba(ctx,0,0)[3],0);
        assert.equal(rgba(ctx,230,124)[3],255);
      } else if (name === 'aspect') assert.deepEqual([ctx.canvas.width,ctx.canvas.height],[313,235]);
      else if (adjustment.mode === 'turn') {
        const { width:w, height:h }=source.canvas;
        const forward = {
          left:(x,y)=>[y,w-x-1], right:(x,y)=>[h-y-1,x],
          horizontal:(x,y)=>[w-x-1,y], vertical:(x,y)=>[x,h-y-1],
        }[name];
        for(let x=0;x<w;x+=7) for(let y=0;y<h;y+=7) assert.deepEqual(rgba(ctx,...forward(x,y)),rgba(source,x,y));
      }
      else if (name === 'cutout') assert.equal(rgba(ctx, 0, 0)[3], 0);
      else if (name === 'fill') assert.deepEqual(rgba(ctx, 0, 0), [171,205,239,255]);
      else if (name === 'backdrop') assert.deepEqual(rgba(ctx, 0, 0), [240,18,106,255]);
      else {
        const pixels = context => context.getImageData(0,0,context.canvas.width,context.canvas.height).data;
        assert.notEqual(sha(pixels(ctx)), sha(pixels(source)));
        if (name === 'graphic') assert.deepEqual(rgba(ctx, 180, 118), [240,18,106,255]);
        if (name === 'sharpen') {
          const a = pixels(source), b = pixels(ctx);
          assert.deepEqual(a.filter((_,i) => i%4 === 3), b.filter((_,i) => i%4 === 3));
          assert.ok(a.some((v,i) => v > 128 && b[i] > v));
          assert.ok(a.some((v,i) => v < 128 && b[i] < v));
        }
      }
      assert.equal(session.apply(edit(adjustment.mode, adjustment)).changed, true);
      assert.ok(session.undo());
      assert.deepEqual(session.serialize(), raw);
      assert.ok(session.redo());
      const bytes = session.serialize();
      const cold = open(bytes);
      try {
        assert.equal((await cold.validateSchema({})).invalidParts, 0);
        const after = pictures(cold);
        for (const [i, member] of all.members.entries()) {
          assert.deepEqual(bitmap(cold, after[i].resourceId), Buffer.from(zip[member.filename]));
        }
        assert.equal(after[2].resourceId, originals[2].resourceId);
        assert.deepEqual(unzipSync(bytes)[originals[2].resourceId], initial[originals[2].resourceId]);
      } finally { cold.close() }
    } finally { session.close() }
  });
}

test('Automatic deskew estimates opposite angles separately and leaves a blank unchanged', async () => {
  const { pictureCorrection } = await import(pathToFileURL(join(tree, 'node_modules/@mokrew/document/dist/drawing/picture-effects.js')));
  for (const angle of [-14, -6.4, 0, 3.7, 18, null]) {
    const ctx = createCanvas(600, 420).getContext('2d');
    ctx.fillStyle = 'white'; ctx.fillRect(0,0,600,420);
    if (angle !== null) {
      ctx.translate(300,210); ctx.rotate(angle*Math.PI/180); ctx.fillStyle = '#252525';
      for (let y = -110; y <= 110; y += 22) for (let x = -225; x < 200; x += 62) ctx.fillRect(x,y,48,8);
    }
    const correction = pictureCorrection(ctx.getImageData(0,0,600,420));
    assert.ok(Math.abs(correction + Number(angle)) < .21, JSON.stringify({ angle, correction }));
  }
});

test('Invalid adjustments and oversized inputs leave the picture transaction untouched', () => {
  const session = open();
  try {
    const before = history(session);
    for (const fields of [{ mode:'resize', width:4097, height:120 }, {mode:'crop',width:0,height:120},
      {mode:'crop',width:20,height:40,radius:11},{mode:'turn',turn:'flipAll'}, { mode:'stamp', ...stamp, color:'red' },
      { mode:'stamp', ...stamp, image:{ mime:'image/png', dataBase64:'not an image' } }, { mode:'sharpen', amount:-5 }]) {
      assert.throws(() => session.apply(edit(fields.mode, fields)));
      assert.deepEqual(history(session), before);
    }
  } finally { session.close() }
});
