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
import * as fs from 'node:fs';
import { join } from 'node:path';
import test from 'node:test';
import { installed, packageFile } from '../document-check.mjs';
import { fontBook, metrics, offsets, panose, proportional } from './support/font-book.mjs';
import { dict as d } from './support/model-file.mjs';
import { canvas } from './support/raster.mjs';
import { compile, engine, fixtures, out, parse, sample, save, sha } from './support/runtime.mjs';

const { create } = await installed('growth.document.pdf/dist/format.js');
const { applyPdfDocumentAstMutation: mutate } = await engine('document/pdfDocumentAst');
const { extractPdfFontStructures } = await engine('document/pdfFontStructure');
const qpdf = packageFile('sand.process/qpdf/bin/qpdf');
const dir = 'arlington-v002-font-atlas/';
const Title = 'Embedded font atlas revision';

function inspect(model) {
  const faces = extractPdfFontStructures(model).filter(font => font.resourceName === 'F');
  assert.deepEqual(faces.map(item => [item.subtype, item.embeddedFont.kind]), [
    ['TrueType', 'FontFile3'], ['Type0', 'FontFile2'], ['Type0', 'FontFile3'], ['Type1', 'FontFile'], ['Type0', 'FontFile2'],
  ]);
  const [simple, tt, cff, classic, japan] = faces;
  assert.equal(simple.descriptorMetrics.Leading, 125);
  assert.equal(tt.cidDescriptor.language, 'en');
  assert.equal(tt.descriptorMetrics.StemH, 72);
  assert.equal(classic.descriptorMetrics.Leading, 118);
  assert.deepEqual(cff.cidDescriptor, { language: 'en', panose });
  for (const [key, value] of Object.entries(metrics)) assert.equal(cff.descriptorMetrics[key], value);
  assert.equal(cff.writingMode, 1);
  assert.equal(cff.verticalWidthCount, 2);
  assert.equal(japan.cidSystemInfo.ordering, 'Japan1');
  const values = japan.cidDescriptor.glyphClassMetrics.Proportional;
  for (const [key, value] of Object.entries(proportional)) assert.equal(values[key], value);
  return faces;
}

async function ink(bytes, page) {
  const image = await canvas.loadImage(bytes);
  const ctx = canvas.createCanvas(image.width, image.height).getContext('2d');
  ctx.drawImage(image, 0, 0);
  const y = Math.round(image.height * .19);
  const pixels = ctx.getImageData(0, y, image.width, image.height - y).data;
  let count = 0;
  for (let i = 0; i < pixels.length; i += 4) {
    const r = pixels[i], g = pixels[i + 1], b = pixels[i + 2];
    if (pixels[i + 3] === 255 && (page === 3 ? r < 60 && g > 65 && b > 140 : Math.max(r, g, b) < 75)) count++;
  }
  assert.ok(count > 35, JSON.stringify({ page, count }));
  return count;
}

async function check(driver, id, path, expectedTitle) {
  const bytes = fs.readFileSync(path), ast = parse(bytes);
  assert.equal(ast.source.effectiveVersion, '2.0');
  assert.equal(ast.pages.length, 5);
  assert.deepEqual(compile(ast), bytes);
  const { model } = ast;
  assert.equal(model.resolve(model.trailer.entries.Info).entries.Title, expectedTitle);
  processes.execFileSync(qpdf, ['--check', path], { timeout: 15000 });
  await driver.open({ id, path, bytes, name: id + '.pdf', history: [], cursor: 0, cleanCursor: 0 });
  const images = [];
  for (let page = 1; page <= 5; page++) {
    const native = Buffer.from((await driver.render(id, page, AbortSignal.timeout(20000))).bytes);
    const n = String(page);
    const reference = processes.execFileSync(process.env.MOKREW_TEST_PDFTOPPM ?? 'pdftoppm', [
      '-r', '72', '-f', n, '-l', n, '-singlefile', '-png', path,
    ], { timeout: 15000 });
    const frame = {};
    for (const [key, image] of Object.entries({ native, reference })) {
      fs.writeFileSync(join(out, id + '-' + n + '-' + key + '.png'), image);
      frame[key] = { sha: sha(image), pixels: await ink(image, page) };
    }
    images.push(frame);
  }
  return { ast, fonts: inspect(model), images };
}

test('Embedded fonts preserve glyph classes and respond to vertical CID offsets on the CFF page only', async () => {
  const manifest = JSON.parse(sample(dir + 'manifest.json'));
  const file = dir + manifest.file, bytes = sample(file);
  assert.equal(sha(bytes), manifest.sha256);
  const { pdf, inputs, cid } = fontBook();
  assert.deepEqual(inputs, manifest.inputHashes);
  assert.deepEqual([cid.objectNumber, panose, offsets, metrics], [manifest.cffFont, manifest.panose, manifest.cffVertical, manifest.metrics]);
  assert.deepEqual(pdf, bytes);
  fs.writeFileSync(join(out, 'generated.pdf'), pdf);
  const driver = create({ context: async () => canvas }, fs, processes);
  try {
    const path = join(fixtures, file), original = 'Embedded font coverage atlas';
    const before = await check(driver, 'original', path, original);
    const font = before.ast.model.resolve(cid).entries;
    assert.deepEqual(font.W2, offsets);
    const W2 = [100, [-1000, 650, 550, -1000, 550, 550]];
    const variant = compile(mutate(before.ast, { objects: [{ ref: cid, value: d({ ...font, W2 }) }] }));
    assert.deepEqual(variant.subarray(0, bytes.length), bytes);
    const shifted = join(out, 'shifted.pdf');
    fs.writeFileSync(shifted, variant);
    const control = await check(driver, 'shifted', shifted, original);
    assert.deepEqual(control.ast.model.resolve(cid).entries.W2, W2);
    for (const [i, page] of before.images.entries()) {
      if (i !== 2) assert.deepEqual(control.images[i], page);
      else for (const key of Object.keys(page)) assert.notEqual(control.images[i][key].sha, page[key].sha);
    }
    assert.equal(driver.apply('original', { operation: 'setMetadata', values: { Title } }).changed, true);
    assert.equal(driver.undo('original'), true);
    assert.equal(driver.redo('original'), true);
    const saved = Buffer.from(await driver.serialize('original', false));
    assert.deepEqual(saved.subarray(0, bytes.length), bytes);
    const output = join(out, 'saved.pdf');
    fs.writeFileSync(output, saved);
    const after = await check(driver, 'saved', output, Title);
    assert.deepEqual(after.ast.model.resolve(cid).entries.W2, offsets);
    assert.deepEqual(after.fonts, before.fonts);
    assert.deepEqual(after.images, before.images);
    assert.deepEqual(fs.readFileSync(path), bytes);
    save('font-book', { inputs, original: sha(bytes), shifted: sha(variant), saved: sha(saved), fonts: after.fonts,
      before: before.images, control: control.images, after: after.images });
  } finally { await driver.release() }
});
