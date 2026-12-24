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
import { installed } from '../document-check.mjs';
import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { writeFileSync } from 'node:fs';
import { join } from 'node:path';
import test from 'node:test';
import { packageFile } from '../document-check.mjs';
import { compareFileEdit } from './support/compare-render.mjs';
import { inputs } from './support/crane-fixtures.mjs';
import { checkedEdit } from './support/history.mjs';
import { canvas } from './support/raster.mjs';
import { engine, out, save, sha } from './support/runtime.mjs';

const { effectivePdfVersion } = await installed('document/dist/pdf/document/pdfVersion.js');
const { readPdfInitialModelSource, snapshotPdfSpecialAnnotation } = await engine('document/pdfSpecialAnnotationStructure');
const { renderPdfInitialModelView } = await engine('model3d/pdfModelPreview');

function scene(model, i, manifest) {
  const ref = model.resolve(model.getPages()[0].dict.entries.Annots)[i];
  const annotationId = 'annot:' + ref.objectNumber + ':' + ref.generationNumber;
  const { assets } = snapshotPdfSpecialAnnotation(model, ref, 'RichMedia');
  const selected = readPdfInitialModelSource(model, annotationId, assets[0].ref);
  assert.equal(sha(selected.bytes), manifest.assetSha256);
  return { selected, annotationId };
}

function geometry(buffer) {
  assert.equal(buffer.toString('ascii', 0, 4), 'glTF');
  assert.equal(buffer.readUInt32LE(4), 2);
  assert.equal(buffer.readUInt32LE(8), buffer.length);
  const end = 20 + buffer.readUInt32LE(12);
  const data = JSON.parse(buffer.toString('utf8', 20, end));
  assert.match(data.asset.generator, /^(?:Echo Ink|mokrew) authored crane demonstration$/u);
  delete data.asset.generator;
  return { data, binary: sha(buffer.subarray(end)) };
}

async function position(label, selected, elapsed) {
  const { image, animation } = await renderPdfInitialModelView(selected, { context: async () => canvas },
    AbortSignal.timeout(10000), elapsed);
  const png = Buffer.from(image, 'base64');
  writeFileSync(join(out, label + '.png'), png);
  const bitmap = await canvas.loadImage(png);
  const { width, height } = bitmap;
  const ctx = canvas.createCanvas(width, height).getContext('2d');
  ctx.drawImage(bitmap, 0, 0);
  const pixels = ctx.getImageData(0, 0, width, height).data;
  const count = [0, 0], x = [0, 0];
  for (let i = 0; i < pixels.length; i += 4) {
    const r = pixels[i], g = pixels[i + 1], b = pixels[i + 2];
    const target = r > 145 && r > g + 70 && r > b + 70 ? 0 : b > 145 && b > r + 70 && b > g + 70 ? 1 : -1;
    if (target < 0) continue;
    count[target]++;
    x[target] += i / 4 % width;
  }
  assert.ok(count.every(value => value > 100));
  return { animation, sha: sha(png), redX: x[0] / count[0], blueX: x[1] / count[1], red: count[0], blue: count[1] };
}

async function trajectory(label, manifest, before, after) {
  const [linear, wave, still] = [0, 1, 2].map(i => scene(before, i, manifest).selected);
  const frames = {};
  for (const [name, time] of [['start', 0], ['moving', .25], ['middle', .5], ['repeat', 1.25], ['finish', 2]])
    frames[name] = await position(label + '-' + name, linear, time);
  const { start, moving, middle, repeat, finish } = frames;
  assert.equal(start.animation.index, 1);
  assert.equal(start.animation.duration, 2);
  assert.deepEqual([start, moving, middle, finish].map(frame => frame.animation.modelTime), [0, .5, 1, 2]);
  assert.equal(finish.animation.finished, true);
  assert.equal(moving.sha, repeat.sha);
  assert.ok(start.redX + 35 < moving.redX && moving.redX + 35 < middle.redX && middle.redX + 55 < finish.redX);
  assert.ok(moving.red > start.red * 1.25 && middle.red > moving.red * 1.25);
  assert.equal(moving.blueX, start.blueX);
  assert.notEqual(middle.blueX, moving.blueX);
  frames.turn = await position(label + '-turn', wave, Math.PI / 2);
  frames.return = await position(label + '-return', wave, Math.PI);
  assert.equal(frames.turn.animation.modelTime, 2);
  assert.equal(frames.return.animation.modelTime, 0);
  assert.equal(frames.turn.sha, finish.sha);
  assert.equal(frames.return.sha, start.sha);
  frames.static = await position(label + '-static', still, 3.5);
  assert.equal(frames.static.animation, undefined);
  assert.equal(frames.static.sha, start.sha);
  const slow = await position(label + '-saved', scene(after, 0, manifest).selected, .5);
  assert.equal(slow.animation.speed, .5);
  assert.equal(slow.animation.duration, 8);
  assert.equal(slow.animation.modelTime, .25);
  assert.ok(slow.redX > start.redX + 15 && slow.redX < moving.redX - 15);
  assert.deepEqual(await position(label + '-saved-return', scene(after, 1, manifest).selected, Math.PI), frames.return);
  assert.deepEqual(await position(label + '-saved-static', scene(after, 2, manifest).selected, 3.5), frames.static);
  return { geometry: geometry(linear.bytes), frames: { ...frames, slow } };
}

function plate({ model, native, reference }, manifest) {
  const resources = model.getPages()[0].resources.entries;
  const form = model.resolve(model.resolve(resources.XObject).entries.PlateRoute);
  const { Subtype, Subtype2, FormType, BBox, Matrix, PS } = form.dict.entries;
  assert.deepEqual([Subtype.value, Subtype2.value, FormType], ['Form', 'PS', 1]);
  assert.deepEqual(BBox, [0, 0, 0, 0]);
  assert.deepEqual(Matrix, [1, 0, 0, 1, 0, 0]);
  assert.equal(PS.kind, 'ref');
  assert.equal(form.data.length, 0);
  assert.equal(sha(model.resolve(PS).data), manifest.assetSha256);
  for (const surface of [native, reference]) {
    const pixel = x => [...surface.getContext('2d').getImageData(x, surface.height - 120, 1, 1).data].slice(0, 3);
    assert.ok(pixel(93).every(value => value > 235));
    const [r, g, b] = pixel(410);
    assert.ok(g > r + 85 && b > r + 65);
  }
}

function shadow({ model }) {
  const { Applied, Cleared } = model.getPages()[0].resources.entries.ExtGState.entries;
  const value = ref => model.resolve(ref).entries['AAPL:ST'];
  assert.equal(value(Cleared).value, 'None');
  const fields = value(Applied).entries;
  assert.equal(fields.Subtype.value, 'Shadow');
  assert.equal(fields.Radius, 10);
  assert.deepEqual(fields.Offset, [12, -14]);
  assert.deepEqual(fields.Color, [.04, .1, .33, .8]);
}

for (const kind of ['motion', 'print', 'shadow']) test('Preserve the authored page and ' + kind + ' resources through a save', async () => {
  const checks = [];
  for (const { source, bytes, manifest, label } of inputs(kind)) {
    const name = kind + '-' + label;
    const { before, after, output } = await compareFileEdit({
      file: manifest.filename, path: source, input: bytes, label: name,
      edit(doc) {
        const edit = kind === 'motion'
          ? { operation: 'setModelAnimationSpeed', pageNumber: 1, speed: .5, annotationId: scene(doc.ast().model, 0, manifest).annotationId }
          : { operation: 'setMetadata', values: { Title: 'Verified ' + kind + ' resources' } };
        checkedEdit(doc, edit);
      },
    });
    for (const path of [source, output])
      execFileSync(packageFile('sand.process/qpdf/bin/qpdf'), ['--check', path], { timeout: 15000 });
    assert.deepEqual(after.rendered, before.rendered);
    for (const frame of [before, after]) {
      assert.equal(effectivePdfVersion(frame.model), manifest.version);
      if (kind === 'print') plate(frame, manifest);
      if (kind === 'shadow') shadow(frame);
    }
    const motion = kind === 'motion' && await trajectory(name, manifest, before.model, after.model);
    save(name, { manifest, rendered: after.rendered, motion });
    checks.push({ rendered: after.rendered, motion });
  }
  assert.deepEqual(checks[0], checks[1]);
});
