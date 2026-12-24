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
// Run with node --expose-gc so a closed session can be tested for retained ASTs.
import assert from 'node:assert/strict';
import { after, test } from 'node:test';
import { writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { setImmediate } from 'node:timers/promises';
import { createCanvas } from '@napi-rs/canvas';
import { unzipSync, zipSync } from 'fflate';
import { installed } from '../document-check.mjs';
import { derive } from '../pptx-derive-performance.mjs';
import { changedParts, sha256 } from '../pptx-external-agent-roundtrip.mjs';
import { slideSamples } from './support/slide-samples.mjs';
import { decks, session } from './support/deck.mjs';
import { writeCopy } from './support/native-edits.mjs';
import { largeInputs } from './support/large-inputs.mjs';

const { build, read, output } = decks('render-boundaries');
const { createPptxDocumentSession:open } = await session();
const { renderPage } = await installed('growth.document.pptx/dist/engine/pptxRuntime/render/pageRaster.js');
const frame = (d, page, width, extra) => d.preview({view:'pptx-agent-page', selector:{page, width, ...extra}});
const stamp = new Date(2026, 11, 16, 10, 23, 14);
const report = {build, pages:[], paths:[], png:[], copies:[]};
after(() => writeFileSync(join(output, 'report.json'), JSON.stringify(report, null, 2) + '\n'));

for (const file of [slideSamples.P115, slideSamples.P127]) {
  test(file + ' | sampled pages and exact path command limits preserve the next page', t => {
    const input = read(file), doc = open(file, input);
    t.after(() => doc.close());
    const slides = doc.ast().presentation.slides;
    for (const page of [1, Math.floor(slides.length / 2), slides.length]) {
      const {metadata} = frame(doc, page, 640);
      assert.equal(metadata.slideId, slides[page-1].id);
      report.pages.push({file, page, id:metadata.slideId, errors:metadata.failureCount});
    }
    if (file !== slideSamples.P115) {
      const snapshot = {ast:doc.ast(), entries:doc.entries(), snapshot:'paths'};
      const first = slides[0];
      for (const count of [1000, 10000, 250000, 250001]) {
        const path = {d:'M0 0 ' + 'L1 1 '.repeat(count-1)};
        const shape = {...first.elements[0], geometry:{paths:[path]}};
        const paint = () => renderPage(snapshot, {...first, inheritedElements:[], elements:[shape]}, {width:240});
        const {metadata, ctx} = paint();
        const digest = context => sha256(context.getImageData(0,0,context.canvas.width,context.canvas.height).data);
        const pixels = digest(ctx);
        if (count >= 250000) {
          for (let turn = 0; turn < 3; turn++) {
            const next = paint();
            assert.deepEqual(next.metadata, metadata);
            assert.equal(digest(next.ctx), pixels);
          }
        }
        assert.equal(metadata.incomplete, count > 250000);
        if (metadata.incomplete) assert.equal(metadata.failures[0].reason, 'geometry-budget');
        report.paths.push({count, pixels, layout:metadata.layoutHash, failures:metadata.failures});
      }
    }
    const page = doc.preview({view:'pptx-agent-ast', selector:{scope:'slide', page:2}});
    assert.equal(page.pptx.slide.slideId, slides[1].id);
    assert.equal(sha256(doc.serialize()), sha256(input));
  });
}

test('PNG | the first over-limit encoded width is isolated without truncating the source', () => {
  const parts = unzipSync(read(slideSamples.P051));
  for (const width of [1024, 2048, 4096, 4097]) {
    parts['ppt/media/image.png'] = createCanvas(width, 256).toBuffer('image/png');
    const input = zipSync(parts, {level:1, mtime:stamp}), doc = open('image.pptx', input);
    try {
      const {metadata} = frame(doc, 1, 480);
      assert.equal(metadata.incomplete, width > 4096);
      if (metadata.incomplete) assert.equal(metadata.failures[0].reason, 'image-budget');
      assert.equal(frame(doc, 2, 480).metadata.incomplete, false);
      assert.equal(sha256(doc.serialize()), sha256(input));
      report.png.push({width, failures:metadata.failures});
    } finally { doc.close() }
  }
});

const generated = [30,100,300].map(count => ({
  label:'B'+count, expected:count, load:() => derive(count, read(slideSamples.P101), stamp),
}));
for (const {label,expected,load} of [...generated,...largeInputs()]) {
  test(label + ' | thumbnails reuse layout and edits preserve every untouched page', () => {
    const input = load(), name = label + '.pptx';
    const doc = open(name, input);
    try {
      const {slides} = doc.ast().presentation;
      const count = slides.length;
      if (expected) {
        assert.equal(count,expected);
        assert.ok(slides.at(-1).elements.some(s => s.type === 'video'));
      } else assert.ok(count >= 100);
      const first = doc.preview({view:'pptx-agent-ast', selector:{scope:'slide', page:1}});
      assert.equal(first.pptx.slide.slideId, slides[0].id);
      doc.clearPageCache({fonts:true});
      const full = frame(doc, 1, 960);
      assert.equal(full.metadata.incomplete, false);
      assert.ok(Object.keys(full.metadata.resources).every(k => !/\.(mp4|wav)$/iu.test(k)));
      const writable = s => s.type === 'shape' && !s.locks?.noSelect && s.name !== 'Bench';
      const slide = slides.find(p => p.elements.some(writable));
      const edit = {kind:'presentation.setShapeName', slideId:slide.id, shapeId:slide.elements.find(writable).id, name:'Bench'};
      assert.equal(doc.preflight(edit).changed, true);
      assert.deepEqual(frame(doc, 1, 960).bytes, full.bytes);
      assert.equal(doc.pageCacheStats().hits, 1);
      assert.equal(frame(doc, 1, 240, {output:'thumbnail'}).metadata.layoutHash, full.metadata.layoutHash);
      doc.apply(edit);
      const reused = slides.filter((s,i) => doc.ast().presentation.slides[i] === s).length;
      assert.equal(reused, count-1);
      const written = expected ? writeCopy(doc, join(output, name), 'incremental', slide.partPath)
        : doc.serialize({archiveMode:'incremental'});
      assert.notEqual(sha256(written), sha256(input));
      assert.deepEqual(changedParts(input, written), [slide.partPath]);
      for (let i=1; i<20; i++) doc.apply({...edit, name:'Bench ' + i});
      for (let i=0; i<20; i++) assert.ok(doc.undo());
      assert.equal(sha256(doc.serialize()), sha256(input));
      report.copies.push({label,count,reused,input:sha256(input),output:sha256(written),
        ...(expected ? {onlyPart:slide.partPath} : {})});
    } finally { doc.close() }
    assert.ok(Object.values(doc.retainedState()).every(n => n === 0));
  });
}

test('Closed sessions | no AST survives undo, close and a later collection', async () => {
  assert.equal(typeof global.gc, 'function', 'Use node --expose-gc');
  const input = read('pptx-07-tables-and-charts.pptx');
  const retained = [], snapshots = [];
  function cycle(count) {
    const doc = open('history.pptx', input);
    snapshots.push(new WeakRef(doc.ast()));
    for (let i=0; i<count; i++) doc.apply({kind:'presentation.setShapeName', slideId:'256', shapeId:'2', name:'Title ' + i});
    frame(doc, 1, 360);
    for (let i=0; i<count; i++) assert.ok(doc.undo());
    assert.deepEqual(doc.serialize(), input);
    snapshots.push(new WeakRef(doc.ast()));
    doc.close();
    retained.push(doc);
    assert.ok(Object.values(doc.retainedState()).every(n => n === 0));
    assert.throws(() => frame(doc, 1, 360), /closed/u);
    assert.throws(() => doc.serialize(), /closed/u);
  }
  for (let i=0; i<20; i++) {
    cycle(i === 0 ? 100 : 1);
    await setImmediate();
    global.gc();
  }
  await setImmediate();
  global.gc();
  assert.equal(snapshots.filter(ref => ref.deref() !== undefined).length, 0);
  report.released = retained.length;
});
