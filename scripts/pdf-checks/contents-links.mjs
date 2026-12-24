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
import { canvas, environmentBonds } from './support/raster.mjs';
import { compile, engine, fixtures, out, parse, sample, save, sha, verifier } from './support/runtime.mjs';

const { create } = await installed('growth.document.pdf/dist/format.js');
const { createPdf2DocumentSession: open } = await engine('editing/pdfDocumentSession');
const { readPdfAstContentStream: content } = await engine('document/pdfDocumentAst');
const check = fileURLToPath(new URL('./support/contents-links.py', import.meta.url));
const file = 'pdf-91-linked-contents-pages.pdf';
const title = '巡检目录';

function inspectEdit(bytes, edit) {
  const doc = open(file, bytes, { environmentBonds });
  try {
    const old = doc.ast();
    const change = doc.apply(edit), ast = doc.ast();
    assert.equal(change.changed, true);
    assert.equal(ast.pages.length, 6);
    const changed = new Set(change.changedNodeIds);
    const glyphs = new Set();
    for (const page of ast.pages.slice(0, 2)) {
      const ref = page.dict.entries.Contents;
      const operations = content(ast, ref).nodes;
      assert.ok(operations.some(node => node.operator === 'Tj' && changed.has(node.meta.nodeId)));
      assert.equal(ast.model.resolve(ref).data.length, 0);
      const fonts = ast.model.resolve(page.resources.entries.Font).entries;
      for (const value of Object.values(fonts)) {
        const font = ast.model.resolve(value).entries;
        assert.equal(font.Subtype.value, 'Type3');
        for (const pointer of Object.values(font.CharProcs.entries)) {
          const nodes = content(ast, pointer).nodes;
          assert.equal(nodes[0].operator, 'd1');
          assert.ok(nodes.every(node => changed.has(node.meta.nodeId)));
          assert.equal(ast.model.resolve(pointer).data.length, 0);
          glyphs.add(pointer.objectNumber);
        }
      }
    }
    assert.ok(glyphs.size > 0);
    assert.equal(doc.undo(), true);
    assert.strictEqual(doc.ast(), old);
    assert.equal(doc.redo(), true);
    assert.strictEqual(doc.ast(), ast);
    assert.deepEqual(doc.serialize(), compile(ast));
    return { glyphs: glyphs.size, changed: changed.size };
  } finally { doc.close() }
}

async function bluePixels(bytes) {
  const image = await canvas.loadImage(bytes);
  const ctx = canvas.createCanvas(image.width, image.height).getContext('2d');
  ctx.drawImage(image, 0, 0);
  const pixels = ctx.getImageData(0, 0, image.width, image.height).data;
  let count = 0;
  for (let i = 0; i < pixels.length; i += 4) {
    if (pixels[i + 3] > 128 && pixels[i + 2] > pixels[i] + 25 && pixels[i] < 70) count++;
  }
  assert.ok(count > 1000, 'Expected visible blue link glyphs');
  return count;
}

test('Two Chinese contents pages preserve 35 internal links and selectable Type 3 text', async t => {
  const driver = create({ context: async () => canvas }, files, processes);
  t.after(() => driver.release());
  const load = (id, bytes) => driver.open({ id, name: file, bytes, history: [], cursor: 0, cleanCursor: 0 });
  const page = (id, number) => driver.project(id, { view: 'workbench', page: number, pageOffset: number - 1, pageLimit: 1 });
  const render = async (id, number) => Buffer.from((await driver.render(id, number, AbortSignal.timeout(10000))).bytes);
  const input = sample(file), path = join(fixtures, file), output = join(out, 'contents.pdf');
  await load('source', input);
  await driver.editable('source');
  const original = await render('source', 4);
  const plan = await driver.project('source', { view: 'contents-plan', title, position: 1 });
  assert.deepEqual([plan.count, plan.rows], [2, 35]);
  assert.equal(plan.edit.operation, 'batch');
  const summary = inspectEdit(input, plan.edit);
  assert.equal(driver.apply('source', plan.edit).changed, true);
  assert.equal((await page('source', 1)).pageCount, 6);
  const before = [await render('source', 1), await render('source', 2)];
  assert.equal(driver.undo('source'), true);
  assert.equal((await page('source', 1)).pageCount, 4);
  assert.equal(driver.redo('source'), true);
  files.writeFileSync(output, await driver.serialize('source', false));
  const bytes = files.readFileSync(output);
  assert.deepEqual(bytes.subarray(0, input.length), input);
  assert.deepEqual(compile(parse(bytes)), bytes);
  await load('reopened', bytes);
  assert.deepEqual(await render('reopened', 6), original);
  const report = JSON.parse(processes.execFileSync(verifier, [check, path, output], { encoding: 'utf8', timeout: 15000 }));
  const counts = [];
  for (const n of [1, 2]) {
    const view = (await page('reopened', n)).pages[0];
    assert.equal(view.textItems[0].text, title);
    if (n === 1) assert.equal(view.textItems[1].text, '港口巡检');
    else assert.equal(view.annotations.at(-1).destination.name, 'Calibration target');
    const links = view.annotations.map(item => item.destination.pageNumber);
    assert.equal(links.length, n === 1 ? 27 : 8);
    assert.deepEqual(links, report.destinations[n - 1]);
    const rendered = await render('reopened', n);
    assert.deepEqual(rendered, before[n - 1]);
    files.writeFileSync(join(out, 'page-' + n + '.png'), rendered);
    counts.push(await bluePixels(rendered));
  }
  assert.deepEqual(report.destinations[0].slice(0, 5), [3, 4, 5, 6, 3]);
  assert.equal(report.destinations[1].at(-1), 6);
  assert.deepEqual(files.readFileSync(path), input);
  save('links', { source: sha(input), saved: sha(bytes), ...report, ...summary, bluePixels: counts });
});
