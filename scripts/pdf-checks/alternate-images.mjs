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
import { fileURLToPath } from 'node:url';
import { installed } from '../document-check.mjs';
import { canvas } from './support/raster.mjs';
import { fixtures, out, sample, save, sha, verifier, parse } from './support/runtime.mjs';

const { create } = await installed('growth.document.pdf/dist/format.js');
const { renderPdfPageToCanvas: paint } = await installed('document/dist/canvas/pdfCanvasDevice.js');
const { replacePdfImageUrls } = await installed('document/dist/canvas/images.js');
const { createCanvas, DOMMatrix, Image } = canvas;
const browserRuntime = { window: { DOMMatrix, Image, DOMException }, document: { createElement: () => createCanvas(1, 1) } };
const expand = fileURLToPath(new URL('./support/alternate-references.py', import.meta.url));

async function external(path, n, label, inspect) {
  const png = processes.execFileSync(process.env.MOKREW_TEST_PDFTOPPM ?? 'pdftoppm',
    ['-r', '72', '-singlefile', '-f', String(n), '-l', String(n), '-png', path], { timeout: 30000 });
  files.writeFileSync(join(out, label + '-poppler.png'), png);
  const image = await canvas.loadImage(png);
  const surface = createCanvas(image.width, image.height);
  surface.getContext('2d').drawImage(image, 0, 0);
  return inspect(surface);
}

async function exercise(t, file, kind, inspect) {
  const driver = create({ context: async () => canvas }, files, processes);
  t.after(() => driver.release());
  const label = file.split('/').at(-1).slice(0, -4);
  const source = join(fixtures, file), output = join(out, label + '-saved.pdf');
  const bytes = sample(file);
  const open = (id, data) => driver.open({ id, name: file, bytes: data, history: [], cursor: 0, cleanCursor: 0 });
  await open('source', bytes);
  const initial = await driver.project('source', { view: 'workbench', page: 1 });
  const observations = {};
  async function draw(stage, page = 1, mode = 'view') {
    const id = stage === 'saved' ? 'saved' : 'source';
    const view = await driver.project(id, { view: 'workbench', page, print: mode === 'print' });
    const prepared = await replacePdfImageUrls(view.pages[0], async key => {
      const resource = await driver.asset(id, key);
      assert.equal(resource.mimeType, 'image/png');
      return 'data:image/png;base64,' + Buffer.from(resource.bytes).toString('base64');
    });
    const surface = createCanvas(1, 1);
    await paint({ canvas: surface, page: prepared, renderResources: view.renderResources, scale: 1, browserRuntime });
    if (kind === 'images') {
      const ctx = surface.getContext('2d');
      ctx.globalCompositeOperation = 'destination-over';
      ctx.fillStyle = '#fff';
      ctx.fillRect(0, 0, surface.width, surface.height);
    }
    const name = label + '-' + stage + '-' + mode;
    files.writeFileSync(join(out, name + '-native.png'), surface.toBuffer('image/png'));
    const values = inspect(surface);
    observations[name] = { native: values };
    return values;
  }

  async function verify(stage, page, check) {
    const path = stage === 'saved' ? output : source;
    for (const mode of ['view', 'print']) {
      const name = label + '-' + stage + '-' + mode;
      const expected = join(out, name + '-reference.pdf');
      processes.execFileSync(verifier, [expand, path, expected, kind, String(page), stage, mode], { timeout: 30000 });
      check(await draw(stage, page, mode), mode);
      const independent = await external(expected, page, name + '-reference', inspect);
      check(independent, mode);
      observations[name].explicit = independent;
    }
    if (kind === 'images') {
      observations[stage + '-direct'] = await external(path, page, label + '-' + stage + '-direct', inspect);
    }
    assert.deepEqual(files.readFileSync(source), bytes);
    save(label, { file, source: sha(bytes), saved: stage === 'saved' ? sha(files.readFileSync(output)) : undefined, observations });
  }
  async function reopen() {
    const saved = Buffer.from(await driver.serialize('source', false));
    assert.deepEqual(saved.subarray(0, bytes.length), bytes);
    files.writeFileSync(output, saved);
    const input = files.readFileSync(output);
    await open('saved', input);
    return parse(input);
  }
  const toggle = groupId => driver.apply('source', { operation: 'setOptionalContentGroupVisibility', groupId, visible: false });
  return { driver, groups: initial.optionalContent.groups, draw, verify, reopen, toggle };
}

const colors = { blue: [28, 89, 144], green: [17, 141, 84], yellow: [231, 162, 21], red: [194, 39, 66], blank: [255, 255, 255] };
const layer = 'ocg:13:0';
const expectedImages = (version, saved, print) => {
  const chosen = saved ? colors.yellow : colors.green;
  const first = print ? colors.red : version === '2.0' ? chosen : colors.blue;
  return [first, version === '2.0' ? colors.blank : chosen, colors.blue, colors.blue];
};

function samples(surface) {
  assert.deepEqual([surface.width, surface.height], [262, 82]);
  const ctx = surface.getContext('2d');
  return [36, 99, 161, 225].map(x => [...ctx.getImageData(x, 38, 1, 1).data].slice(0, 3));
}

for (const version of ['2.0', '1.7']) {
  test('PDF ' + version + ' alternate image choice follows viewing, printing and layer state', async t => {
    const file = 'arlington-alternate-image-selection/pdf' + version.replace('.', '') + '-alternate-image-selection.pdf';
    const { driver, groups, draw, verify, reopen, toggle } = await exercise(t, file, 'images', samples);
    assert.ok(groups.some(item => item.id === layer && item.name === 'Green survey overlay'));
    const check = saved => (actual, mode) => assert.deepEqual(actual, expectedImages(version, saved, mode === 'print'));
    await verify('source', 1, check(false));
    toggle(layer);
    check(true)(await draw('edited'), 'view');
    assert.equal(driver.undo('source'), true);
    check(false)(await draw('undone'), 'view');
    assert.equal(driver.redo('source'), true);
    const { model } = await reopen();
    assert.equal(model.header.version, version);
    const objects = model.resolve(model.getPages()[0].resources.entries.XObject);
    assert.equal(model.resolve(objects.entries.A).dict.entries.Alternates.objectNumber, 16);
    assert.equal(model.resolve(objects.entries.B).dict.entries.OC.objectNumber, 15);
    await verify('saved', 1, check(true));
  });
}

const left = [191, 64, 32], right = [32, 128, 191], paper = [230, 230, 230];
const base = [1, 0, 1, 0], upper = [1, 1, 0, 0], lower = [0, 0, 1, 1], diagonals = [1, 0, 0, 1];

function stencilPixels(surface) {
  assert.deepEqual([surface.width, surface.height], [195, 110]);
  const ctx = surface.getContext('2d');
  return [12, 105].map(start => [[18, 31], [54, 31], [18, 66], [54, 66]].map(([x, y]) => {
    const pixel = [...ctx.getImageData(start + x, y, 1, 1).data];
    assert.equal(pixel[3], 255);
    return pixel.slice(0, 3);
  }));
}

function coverage(pattern) {
  return (samples, mode = 'view') => {
    const target = mode === 'print' ? diagonals : pattern;
    for (const [i, ink] of [left, right].entries()) {
      assert.equal(samples[i].length, target.length);
      for (const [j, active] of target.entries()) {
        const expected = active ? ink : paper, actual = samples[i][j];
        assert.ok(actual.every((channel, k) => Math.abs(channel - expected[k]) <= 2), JSON.stringify({ i, j, actual, expected }));
      }
    }
  };
}

test('Stencil alternates retain both ink colors and their mask when the layer changes and the page moves', async t => {
  const file = 'arlington-stencil-alternates/pdf20-stencil-alternates.pdf';
  const { driver, groups, draw, verify, reopen, toggle } = await exercise(t, file, 'stencil', stencilPixels);
  assert.deepEqual(groups.map(group => group.id), ['ocg:10:0', 'ocg:11:0']);
  await verify('source', 1, coverage(upper));
  toggle(groups[0].id);
  coverage(lower)(await draw('first-off'));
  toggle(groups[1].id);
  coverage(base)(await draw('both-off'));
  coverage(diagonals)(await draw('both-off', 1, 'print'));
  assert.equal(driver.undo('source'), true);
  coverage(lower)(await draw('undone'));
  driver.apply('source', { operation: 'movePage', pageNumber: 1, position: 2 });
  coverage(lower)(await draw('moved', 2));
  const { model, pages } = await reopen();
  assert.equal(model.header.version, '2.0');
  assert.deepEqual(pages.map(page => page.pageRef.objectNumber), [12, 3]);
  const config = model.resolve(model.resolve(model.catalog.entries.OCProperties).entries.D);
  assert.deepEqual(config.entries.OFF.map(group => group.objectNumber), [10]);
  await verify('saved', 2, coverage(lower));
});
