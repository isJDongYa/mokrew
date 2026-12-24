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
import * as processes from 'node:child_process';
import * as files from 'node:fs';
import { join } from 'node:path';
import test from 'node:test';
import { installed, packageFile } from '../document-check.mjs';
import { gaugeInputs, geometryDigest, views } from './support/gauge-model.mjs';
import { checkModelViews } from './support/model-file.mjs';
import { canvas } from './support/raster.mjs';
import { compile, engine, parse, save, sha } from './support/runtime.mjs';

const { create } = await installed('growth.document.pdf/dist/format.js');
const { readPdfInitialModelSource: payload } = await engine('document/pdfSpecialAnnotationStructure');
const object = (model, key) => model.objects.get(key.replace(':', ' ')).value;
const color = (r, g, b) => {
  const [red, green, blue] = [r, g, b].map(value => Math.round(value * 255));
  return (x, y, z) => Math.abs(red - x) <= 2 && Math.abs(green - y) <= 2 && Math.abs(blue - z) <= 2;
};
const cap = color(.92, .58, .18), edge = color(.72, .16, .24), cross = color(.96, .72, .23);
const alpha = (_r, _g, _b, a) => a > 0 && a < 255;
const clipped = (r, g, b) => b > 98 && g > 78 && r >= 46;

async function pixels(path, png) {
  files.writeFileSync(path, png);
  const image = await canvas.loadImage(png);
  const surface = canvas.createCanvas(image.width, image.height).getContext('2d');
  surface.drawImage(image, 0, 0);
  const data = surface.getImageData(0, 0, image.width, image.height).data;
  return {
    at(x, y) {
      const offset = (y * image.width + x) * 4;
      return [...data.subarray(offset, offset + 4)];
    },
    count(predicate) {
      let n = 0;
      for (let i = 0; i < data.length; i += 4) if (predicate(data[i], data[i + 1], data[i + 2], data[i + 3])) n++;
      return n;
    },
  };
}

function inspectViews(images) {
  const counts = {
    capped: images.capped.count(cap), open: images.cut.count(cap), overlay: images.baseline.count(cross),
    illustration: images.outline.count(color(.42, .74, .59)), edges: images.outline.count(edge), soft: images.crease.count(edge),
    node: images.node.count(alpha), transparent: images.transparent.count(alpha),
    clipped: images.clipped.count(clipped) - images.capped.count(clipped),
  };
  const report = JSON.stringify(counts);
  assert.ok(counts.capped > 400 && counts.open === 0 && counts.clipped > 600, report);
  assert.ok(counts.overlay > 140 && cross(...images.baseline.at(320, 166)), report);
  assert.ok(counts.illustration > 1500 && counts.edges > counts.soft + 40, report);
  assert.ok(counts.node > 3000 && counts.transparent > 3000, report);
  assert.deepEqual(images.node.at(0, 0), [0, 0, 0, 0]);
  assert.equal(images.baseline.at(0, 0)[3], 255);
  return counts;
}

async function check(driver, path, manifest, output, id, script) {
  const bytes = files.readFileSync(path), ast = parse(bytes), { model } = ast;
  assert.equal(model.header.version, '2.0');
  assert.deepEqual(compile(ast), bytes);
  processes.execFileSync(packageFile('sand.process/qpdf/bin/qpdf'), ['--check', path], { timeout: 15000 });
  assert.equal(object(model, manifest.assetRef).dict.entries.ColorSpace.value, 'DeviceRGB');
  assert.deepEqual(object(model, manifest.initRef).data, script);
  const signal = AbortSignal.timeout(30000);
  await driver.open({ id, name: manifest.filename, path, bytes, history: [], cursor: 0, cleanCursor: 0 });
  const { annotationIndex } = await driver.project(id, { page: 1 }, signal);
  assert.equal(annotationIndex.length, views.length);
  const images = {}, snapshots = {};
  const savePixels = (name, png) => pixels(join(output, id + '-' + name + '.png'), png);
  for (const view of views) {
    const annotationId = 'annot:' + manifest.cases[view.id].annotation;
    const { specialized } = annotationIndex.find(item => item.id === annotationId);
    const { initial } = specialized;
    assert.equal(initial.name, view.label);
    assert.equal(initial.resetNodes, true);
    assert.equal(initial.overlayRef, view.id === 'baseline' ? manifest.overlayRef : undefined);
    assert.equal(specialized.artworkColorSpace, 'DeviceRGB');
    assert.deepEqual(specialized.resources, [{ name: 'Inspection reference', ref: manifest.resourceRef }]);
    assert.deepEqual(specialized.initializationScript, { ref: manifest.initRef, storageBytes: script.length });
    assert.equal(specialized.controls.transparent, view.transparent);
    if (view.cut) assert.deepEqual(initial.cuts.map(c => [c.showClipped, c.capSection]), [view.cut]);
    if (view.crease) assert.equal(initial.renderMode.crease, view.crease);
    if (view.node) assert.deepEqual(initial.nodes[0].renderMode,
      { type: 'TransparentWireframe', edgeColor: [.72, .16, .24], opacity: .4 });
    assert.equal(sha(payload(model, annotationId, manifest.assetRef).bytes), geometryDigest);
    const result = await driver.project(id, { view: 'model-preview', annotationId, assetRef: manifest.assetRef }, signal);
    const png = Buffer.from(result.image, 'base64');
    images[view.id] = await savePixels(view.id, png);
    snapshots[view.id] = { sha: sha(png), primitives: result.renderedPrimitives, sections: result.sectionCount };
  }
  const native = Buffer.from((await driver.render(id, 1, signal)).bytes);
  const reference = processes.execFileSync(process.env.MOKREW_TEST_PDFTOPPM ?? 'pdftoppm',
    ['-r', '72', '-singlefile', '-png', path], { timeout: 15000 });
  for (const [key, bytes] of [['native', native], ['poppler', reference]]) {
    const page = await savePixels(key, bytes);
    assert.ok(page.count(color(.88, .93, .95)) > 57000);
  }
  return { model, stats: { snapshots, counts: inspectViews(images) }, native: sha(native), reference: sha(reference) };
}

test('Eight embedded U3D presentations preserve their cuts, transparent surfaces, edges and overlay after a move', async () => {
  const inputs = gaugeInputs();
  assert.deepEqual(inputs[0].manifest.cases, inputs[1].manifest.cases);
  await checkModelViews(inputs, 20, async (path, bytes, manifest, output) => {
    const driver = create({ context: async () => canvas }, files, processes);
    const original = manifest === inputs[0].manifest;
    const script = object(parse(bytes).model, manifest.initRef).data;
    assert.match(script.toString(), /^\/\* [^\r\n]+ passive-document fixture \*\/\nvar gaugePresentationFixture = true;\n$/u);
    try {
      const before = await check(driver, path, manifest, output, 'before', script);
      const target = manifest.cases.baseline.annotation;
      assert.equal(driver.apply('before', { operation: 'moveAnnotation', pageNumber: 1, annotationId: 'annot:' + target,
        x: 34, y: 528 }).changed, true);
      assert.equal(driver.undo('before'), true);
      assert.equal(driver.redo('before'), true);
      const saved = Buffer.from(await driver.serialize('before', false));
      assert.deepEqual(saved.subarray(0, bytes.length), bytes);
      const file = join(output, 'saved.pdf');
      files.writeFileSync(file, saved, { flag: 'wx' });
      const after = await check(driver, file, manifest, output, 'after', script);
      for (const { view } of Object.values(manifest.cases))
        assert.deepEqual(object(after.model, view), object(before.model, view));
      assert.deepEqual(object(after.model, manifest.assetRef), object(before.model, manifest.assetRef));
      assert.deepEqual(object(after.model, target).entries.Rect, [34, 528, 234, 632]);
      assert.deepEqual(after.stats, before.stats);
      assert.notEqual(after.native, before.native);
      assert.notEqual(after.reference, before.reference);
      save(original ? 'archive' : 'generated', { source: sha(bytes), saved: sha(saved), ...after.stats });
    } finally { await driver.release() }
  });
});
