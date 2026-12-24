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
import { compareEdit, comparePage } from './support/compare-render.mjs';
import { blue, green, labels, navigation, tagged, title, unused } from './support/embedded-fixtures.mjs';
import { canvas } from './support/raster.mjs';
import { compile, engine, fixtures, out, parse, sample, save, sha } from './support/runtime.mjs';

const { create } = await installed('growth.document.pdf/dist/format.js');
const { extractPdfLogicalStructure } = await engine('document/pdfLogicalStructure');
const idOf = ref => 'annot:' + ref.objectNumber + ':' + ref.generationNumber;
const open = (driver, id, name, bytes) => driver.open({ id, name, bytes, history: [], cursor: 0, cleanCursor: 0 });

function driverFor(t) {
  const driver = create({ context: async () => canvas }, files, processes);
  t.after(() => driver.release());
  return driver;
}

async function image(bytes, name) {
  files.writeFileSync(join(out, name + '.png'), bytes);
  const picture = await canvas.loadImage(bytes);
  const surface = canvas.createCanvas(picture.width, picture.height);
  surface.getContext('2d').drawImage(picture, 0, 0);
  return surface;
}

function corner(surface) {
  const x = Math.round(surface.width * .92), y = Math.round(surface.height * .09);
  return [...surface.getContext('2d').getImageData(x, y, 1, 1).data].slice(0, 3);
}

test('Page index and named GoToE select the same nested page before and after moving a link', async t => {
  const folder = 'arlington-authored-embedded-navigation/';
  const manifest = JSON.parse(sample(folder + 'manifest.json'));
  const file = folder + manifest.name, input = sample(file);
  const { root, leaf, middle } = navigation();
  assert.deepEqual(root, input);
  assert.deepEqual(leaf, sample(folder + 'calibration-source.bin'));
  const current = { name: manifest.name, sha256: sha(root), calibrationSha256: sha(leaf), labels };
  assert.deepEqual(current, manifest);
  save('manifest', current);
  for (const [name, bytes] of [[manifest.name, root], ['survey-volume.pdf', middle], ['calibration-source.bin', leaf]]) {
    const path = join(out, name);
    files.writeFileSync(path, bytes);
    assert.deepEqual(compile(parse(bytes)), bytes);
    processes.execFileSync(packageFile('sand.process/qpdf/bin/qpdf'), ['--check', path], { timeout: 30000 });
  }
  const calibration = await comparePage(join(out, 'calibration-source.bin'), parse(leaf), 'calibration', undefined, 2);
  for (const surface of [calibration.native, calibration.reference]) assert.deepEqual(corner(surface), blue);
  const driver = driverFor(t);
  const source = parse(root), refs = source.model.getPages()[0].dict.entries.Annots;
  assert.equal(refs.length, 3);
  async function routes(id, bytes) {
    await open(driver, id, manifest.name, bytes);
    const results = [];
    for (const [i, ref] of refs.entries()) {
      const target = await driver.project(id, { view: 'embedded-link', page: 1, annotationId: idOf(ref) });
      assert.deepEqual([target.page, target.total], [2, 2]);
      const png = Buffer.from(target.image, 'base64');
      const surface = await image(png, id + '-link-' + i);
      assert.deepEqual(corner(surface), i < 2 ? blue : green);
      results.push({ name: target.name, page: target.page, sha256: sha(png) });
    }
    assert.equal(results[0].name, 'calibration.pdf');
    assert.deepEqual(results[0], results[1]);
    assert.notEqual(results[0].sha256, results[2].sha256);
    return results;
  }
  const initial = await routes('initial', input);
  const { before, after, output } = await compareEdit(file, 'links', () => ({
    operation: 'moveAnnotation', pageNumber: 1, annotationId: idOf(refs[0]), x: 34, y: 106,
  }));
  const saved = files.readFileSync(output);
  assert.deepEqual(await routes('reopened', saved), initial);
  for (const ref of refs) assert.deepEqual(after.model.resolve(ref).entries.A, before.model.resolve(ref).entries.A);
  assert.deepEqual(after.model.resolve(refs[0]).entries.Rect, [34, 106, 295, 127]);
  const parent = await comparePage(output, parse(saved), 'return', undefined, 2);
  for (const surface of [parent.native, parent.reference]) assert.deepEqual(corner(surface), green);
  save('routes', initial);
});

function figure(model, refs, expected) {
  const target = extractPdfLogicalStructure(model).elements.find(item => item.type === 'Figure');
  assert.equal(target.alternateDescription, expected);
  const stored = model.resolve(refs.form);
  assert.equal(stored.dict.entries.FDecodeParms.entries.Predictor, 12);
  assert.deepEqual(stored.dict.entries.F, refs.filespec);
  assert.deepEqual(model.resolve(refs.filespec).entries.EF.entries.F, refs.resource);
  assert.equal(stored.data.toString(), unused);
  const tree = model.resolve(model.catalog.entries.StructTreeRoot).entries;
  const [key, owner] = model.resolve(tree.ParentTree).entries.Nums;
  assert.equal(key, stored.dict.entries.StructParent);
  assert.deepEqual(owner, refs.figure);
  assert.deepEqual(model.resolve(owner).entries.K.entries.Obj, refs.form);
  return target.id;
}

function pixels(surface) {
  const scale = surface.width / 340;
  assert.equal(surface.height, scale * 205);
  const ink = surface.getContext('2d');
  return [[95, 65], [130, 105], [166, 86], [247, 100]].map(([x, y]) => [...ink.getImageData(x * scale, y * scale, 1, 1).data]);
}

test('Tagged Form resolves embedded operators and retains OBJR through a Figure alt-text edit', async t => {
  const folder = 'arlington-tagged-form-storage/', name = 'pdf20-tagged-form-from-embedded-stream.pdf';
  const file = folder + name, path = join(fixtures, file), input = sample(file);
  const manifest = JSON.parse(sample(folder + 'form-source.json'));
  const { bytes, refs } = tagged();
  assert.deepEqual(bytes, input);
  const rebuilt = { sha256: sha(bytes), ...refs, source: manifest.source };
  assert.deepEqual(rebuilt, manifest);
  save('form-source', rebuilt);
  files.writeFileSync(join(out, name), bytes);
  const driver = driverFor(t);
  async function inspect(id, path, data, label) {
    const ast = parse(data);
    assert.deepEqual(compile(ast), data);
    const elementId = figure(ast.model, refs, label);
    processes.execFileSync(packageFile('sand.process/qpdf/bin/qpdf'), ['--check', path], { timeout: 30000 });
    await open(driver, id, name, data);
    const raster = await driver.render(id, 1, AbortSignal.timeout(8000));
    const page = await image(raster.bytes, id + '-first');
    // Only the independent reference uses the inline equivalent on page 2.
    const reference = await comparePage(path, ast, id + '-inline', undefined, 2);
    const expected = pixels(reference.reference);
    assert.deepEqual(pixels(page), expected);
    assert.deepEqual(pixels(reference.native), expected);
    assert.equal(new Set(expected.map(rgba => rgba.join(','))).size, 4);
    return { elementId, model: ast.model, render: { first: sha(raster.bytes), inline: reference.rendered, expected } };
  }
  const id = 'tagged', label = 'Harbor calibration, verified blue and orange channels';
  const before = await inspect(id, path, input, title);
  assert.equal(driver.apply(id, {
    operation: 'setStructureElement', elementId: before.elementId, alternateDescription: label,
  }).changed, true);
  assert.equal(driver.undo(id), true);
  assert.equal(driver.redo(id), true);
  const saved = Buffer.from(await driver.serialize(id, false)), output = join(out, 'tagged-saved.pdf');
  assert.deepEqual(saved.subarray(0, input.length), input);
  files.writeFileSync(output, saved);
  const after = await inspect('tagged-saved', output, files.readFileSync(output), label);
  assert.deepEqual(after.render, before.render);
  for (const pointer of [refs.form, refs.filespec, refs.resource]) {
    assert.deepEqual(after.model.resolve(pointer), before.model.resolve(pointer));
  }
  assert.deepEqual(files.readFileSync(path), input);
  save('figure', { original: sha(input), saved: sha(saved), before: before.render, after: after.render });
});
