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
const { readPdfDocumentModel: inspect } = await engine('pdfEngine');
const check = fileURLToPath(new URL('./support/form-print.py', import.meta.url));

function independent(path, label) {
  const report = JSON.parse(processes.execFileSync(verifier, [check, path], { encoding: 'utf8', timeout: 30000 }));
  save(label + '-independent', report);
  return report;
}

async function session(t, name, label) {
  const path = join(fixtures, name), input = sample(name);
  const driver = create({ context: async () => canvas }, files, processes);
  t.after(async () => {
    await driver.release();
    assert.deepEqual(files.readFileSync(path), input);
  });
  const load = (id, bytes) => driver.open({ id, name, bytes, history: [], cursor: 0, cleanCursor: 0 });
  await load(label, input);
  const view = (id = label, page = 1) => driver.project(id, { page });
  const apply = edit => {
    assert.equal(driver.apply(label, edit).changed, true);
    assert.equal(driver.undo(label), true);
    assert.equal(driver.redo(label), true);
  };
  async function persist(id) {
    const bytes = Buffer.from(await driver.serialize(label, false)), path = join(out, id + '.pdf');
    assert.deepEqual(bytes.subarray(0, input.length), input);
    files.writeFileSync(path, bytes);
    const saved = files.readFileSync(path);
    assert.deepEqual(compile(parse(saved)), saved);
    await load(id, saved);
    return { path, verified: independent(path, id) };
  }
  async function paint(id = label, page = 1) {
    const { bytes } = await driver.render(id, page, AbortSignal.timeout(10000));
    files.writeFileSync(join(out, id + '.png'), bytes);
    const image = await canvas.loadImage(bytes);
    const ctx = canvas.createCanvas(image.width, image.height).getContext('2d');
    ctx.drawImage(image, 0, 0);
    return { hash: sha(bytes), pixel: (x, y) => [...ctx.getImageData(x, y, 1, 1).data] };
  }
  return { path, original: independent(path, label), view, apply, persist, paint };
}

function stored(view, quantity, rate) {
  const fields = Object.fromEntries(view.formFields.map(row => [row.name, row.value]));
  assert.deepEqual(fields, { quantity, rate, cachedTotal: '18.30' });
  const { calculations, calculationOrder } = view.acroForm;
  assert.equal(calculations.length, 1);
  const [item] = calculations;
  assert.deepEqual(calculationOrder, [item.id]);
  assert.deepEqual(item, { id: item.id, name: 'cachedTotal', value: '18.30', status: 'stored', action: 'JavaScript' });
  assert.notEqual(Number(item.value), Number(quantity) * Number(rate));
  return { item, fields };
}

test('FDF then XFDF update the two inputs and preserve the stored result and calculation action', async t => {
  const doc = await session(t, 'pdf-73-saved-calculated-fields.pdf', 'fields');
  const { item } = stored(await doc.view(), '3', '7.25');
  const original = await doc.paint();
  for (const [format, quantity, rate] of [['fdf', '7', '8.10'], ['xfdf', '11', '9.25']]) {
    const input = sample('form-73-harbor-exchange.' + format);
    doc.apply({ operation: 'importFormData', dataBase64: input.toString('base64') });
    const live = stored(await doc.view(), quantity, rate);
    const { verified } = await doc.persist(format);
    assert.deepEqual(verified.fields, live.fields);
    assert.deepEqual(verified.calculation, doc.original.calculation);
    assert.deepEqual(stored(await doc.view(format), quantity, rate), live);
    assert.deepEqual(live.item, item);
    const saved = await doc.paint(format);
    assert.notEqual(saved.hash, original.hash);
    assert.deepEqual(saved.pixel(84, 150), original.pixel(84, 150));
  }
});

for (const [kind, file, mode, packets, line] of [
  ['static', 'comparison-73-xfa-static-fallback.pdf', 'packets', ['preamble', 'template', 'datasets', 'postamble'],
    'Native static XFA fallback page'],
  ['dynamic', 'comparison-73-xfa-dynamic-shell.pdf', 'xdp', ['XDP'], 'This page is a static compatibility notice'],
]) test(kind + ' XFA keeps the exact packets and page fallback after a catalog language edit', async t => {
  const doc = await session(t, file, kind), view = await doc.view();
  const { xfa } = view.acroForm;
  assert.equal(xfa.mode, mode);
  assert.deepEqual(xfa.packets.map(item => item.name), packets);
  assert.ok(xfa.packets.every(item => item.ref && item.storageByteLength > 0));
  assert.equal(xfa.needsRendering, kind === 'dynamic');
  assert.deepEqual(xfa.staticPages, kind === 'static' ? [1] : []);
  assert.ok(view.pages[0].textItems.some(item => item.text.includes(line)));
  const original = await doc.paint();
  assert.deepEqual(original.pixel(84, 140), [20, 69, 102, 255]);
  doc.apply({ operation: 'setCatalogMetadata', language: 'en-GB' });
  const id = kind + '-saved', { verified } = await doc.persist(id);
  assert.deepEqual(verified, { ...doc.original, language: 'en-GB' });
  assert.deepEqual((await doc.view(id)).acroForm.xfa, xfa);
  assert.equal((await doc.paint(id)).hash, original.hash);
});

function links({ documentParts: tree }, report) {
  assert.deepEqual(tree.issues, []);
  assert.ok(tree.pageLinks.every(link => link.verified));
  assert.deepEqual(tree.pageLinks.map(link => [link.pageNumber, link.pageRef, link.partRef]), report.links);
  const records = tree.nodes.filter(node => node.depth === tree.recordLevel);
  const leaves = tree.nodes.filter(node => typeof node.pageStart === 'number');
  assert.deepEqual(leaves.map(node => [node.ref, node.pageStart, node.pageEnd]), report.leaves);
  assert.deepEqual(records.map(node => [node.ref, node.pageCoverage.first, node.pageCoverage.last]), report.records);
  return leaves;
}

function pageImage(path, label, page) {
  const png = processes.execFileSync(process.env.MOKREW_TEST_PDFTOPPM ?? 'pdftoppm',
    ['-r', '40', '-f', String(page), '-l', String(page), '-singlefile', '-png', path], { timeout: 30000 });
  files.writeFileSync(join(out, label + '-page-' + page + '.png'), png);
  return png;
}

test('The Cal Poly PDF/VT-1 sample retains 130 physical page links and ten computed records', async () => {
  const file = 'comparison-45-cal-poly-cerebellum-10-pdfvt1.pdf', path = join(fixtures, file), input = sample(file);
  assert.equal(sha(input), '9eec72f4f87be26a3efa11d8d701daec859c91bcc1b802043b04d6742a305405');
  const expected = independent(path, 'cal-poly');
  assert.equal(expected.links.length, 130);
  assert.equal(expected.records.length, 10);
  assert.deepEqual(expected.headers, [true, true]);
  const ast = parse(input);
  for (const number of [1, 14, 130]) {
    const view = await inspect(path, ast.model, { environmentBonds, pageLimit: 1, pageOffset: number - 1, textGeometry: true });
    assert.ok(view.profileDeclarations.some(item => item.label === 'PDF/VT-1'));
    const page = view.pages[0];
    assert.equal(page.pageNumber, number);
    assert.ok(page.renderOps.length > 100);
    if (number !== 130) {
      const greeting = number === 1 ? 'SEE YOU SOON AT CEREBELLUM' : 'WELCOME BACK TO CEREBELLUM';
      assert.ok(page.text.replace(/\s+/gu, ' ').includes(greeting));
      const headline = page.textItems.find(row => row.text === 'CEREBELLUM');
      assert.equal(headline.advances.length, 10);
      assert.equal(headline.glyphOutlineStatus, 'rendered');
    }
    links(view, expected);
    assert.ok(pageImage(path, 'cal-poly', number).length > 4000);
  }
  assert.deepEqual(files.readFileSync(path), input);
});

test('Changing the print record boundary repairs page links and preserves nested job classifications', async t => {
  const doc = await session(t, 'pdf-45-harbor-variable-print-parts.pdf', 'parts');
  const initial = links(await doc.view(), doc.original);
  const metadata = initial.map(node => node.metadata);
  assert.deepEqual(metadata, [
    { Batch: 'North Pier', Copies: 18, Spec: { Paper: 'Coated', Check: true }, Marks: ['Blue', 'Teal'] },
    { Batch: 'South Pier', Copies: 22 },
  ]);
  const baseline = await doc.paint('parts', 2);
  doc.apply({ operation: 'setDocumentPartRanges', ranges: [
    { id: initial[0].id, start: 1, end: 2 }, { id: initial[1].id, start: 3, end: 3 },
  ] });
  const { path, verified } = await doc.persist('parts-saved');
  assert.deepEqual(verified.records, [['10:0', 1, 2], ['11:0', 3, 3]]);
  assert.deepEqual(verified.printClasses, doc.original.printClasses);
  assert.deepEqual(verified.pageClasses, ['North Pier', 'North Pier', 'South Pier']);
  const saved = links(await doc.view('parts-saved', 2), verified);
  assert.deepEqual(saved.map(node => node.metadata), metadata);
  assert.equal((await doc.paint('parts-saved', 2)).hash, baseline.hash);
  for (const page of [1, 2, 3]) assert.deepEqual(pageImage(path, 'saved', page), pageImage(doc.path, 'input', page));
});
