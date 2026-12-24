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
import { execFileSync } from 'node:child_process';
import { readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import test from 'node:test';
import { installed, packageFile } from '../document-check.mjs';
import { checkedEdit } from './support/history.mjs';
import { overlays, traps, externalPlates, plates } from './support/press-fixtures.mjs';
import { canvas, environmentBonds } from './support/raster.mjs';
import { compile, engine, out, parse, sample, save, sha } from './support/runtime.mjs';

const { createPdf2DocumentSession: open } = await engine('editing/pdfDocumentSession');
const { createPdfPreviewDocumentSourceFromAst: reader } = await engine('pdfEngine');
const { decodePdfStream: decode } = await engine('content/pdfStreamContexts');
const { renderPdfPageToCanvas: paint } = await installed('document/dist/canvas/pdfCanvasDevice.js');
const { createCanvas, Image, DOMMatrix } = canvas;
const browserRuntime = { window: { Image, DOMMatrix, DOMException }, document: { createElement: () => createCanvas(1, 1) } };
const overlay = 'arlington-print-overlays';
const external = 'arlington-press-stream-storage';
const annotations = JSON.parse(sample(overlay + '/manifest.json'));
const sidecars = JSON.parse(sample(external + '/press-stream-storage-source.json'));
const id = number => 'annot:' + number + ':0';
const move = (number, x, y) => ({ operation: 'moveAnnotation', annotationId: id(number), pageNumber: 1, x, y });
const rgb = (surface, x, y) => [...surface.getContext('2d').getImageData(x, surface.height - y, 1, 1).data].slice(0, 3);

function sampleAt(surface, x, y, expected, tolerance = 4) {
  const pixel = rgb(surface, x, y);
  assert.ok(pixel.every((v, i) => Math.abs(v - expected[i]) <= tolerance), JSON.stringify({ x, y, pixel, expected }));
}

async function frames(path, ast, stage, proofPage) {
  execFileSync(packageFile('sand.process/qpdf/bin/qpdf'), ['--check', path], { timeout: 15000 });
  const hashes = {};
  function record(label, png) {
    hashes[label] = sha(png);
    writeFileSync(join(out, stage + '-' + label + '.png'), png);
  }
  async function native(label, number, layers) {
    const view = reader(path, ast, { environmentBonds, layers });
    const snapshot = await view.createPreviewSnapshot(() => '', { pageOffset: number - 1, pageLimit: 1 });
    const surface = createCanvas(1, 1), page = snapshot.pages[0];
    await paint({ canvas: surface, page, renderResources: snapshot.renderResources, scale: 1, browserRuntime });
    record(label, surface.toBuffer('image/png'));
    return { surface, page };
  }
  const number = String(proofPage);
  const png = execFileSync(process.env.MOKREW_TEST_PDFTOPPM ?? 'pdftoppm',
    ['-cropbox', '-f', number, '-l', number, '-singlefile', '-r', '72', '-png', path], { timeout: 15000 });
  const bitmap = await canvas.loadImage(png);
  const reference = createCanvas(bitmap.width, bitmap.height);
  reference.getContext('2d').drawImage(bitmap, 0, 0);
  record('poppler', png);
  const first = await native('native', 1, proofPage === 2 ? { usage: 'Print' } : undefined);
  return { ...first, reference, hashes, native, model: ast.model, at: number => ast.model.objects.get(number + ' 0').value };
}

async function roundtrip(label, bytes, row, edit, verify) {
  const input = join(out, label + '.pdf'), output = join(out, label + '-saved.pdf');
  writeFileSync(input, bytes, { flag: 'wx' });
  const proof = row.refs ? 2 : 1;
  const doc = open(input, bytes, { environmentBonds });
  let before, saved;
  try {
    before = await frames(input, doc.ast(), label, proof);
    edit(doc);
    saved = Buffer.from(doc.serialize());
    assert.deepEqual(saved, compile(doc.ast()));
  } finally { doc.close() }
  assert.deepEqual(saved.subarray(0, bytes.length), bytes);
  writeFileSync(output, saved, { flag: 'wx' });
  const ast = parse(readFileSync(output));
  assert.deepEqual(compile(ast), saved);
  const after = await frames(output, ast, label + '-saved', proof);
  for (const frame of [before, after]) assert.equal(frame.model.header.version, row.version);
  await verify(row, before, after);
  assert.deepEqual(readFileSync(input), bytes);
  const images = { before: before.hashes, after: after.hashes };
  save(label, { row, input: sha(bytes), saved: sha(saved), images });
  return images;
}

function body(data) {
  const source = data.toString('latin1'), end = source.lastIndexOf('\nxref\n');
  assert.ok(end > 0);
  return source.slice(0, end);
}

async function archive(label, row, build, edit, verify) {
  const file = row.refs ? join(external, row.filename) : join(overlay, row.file);
  const original = sample(file), generated = build();
  assert.equal(sha(original), row.sha256);
  if (row.refs) assert.deepEqual(generated, original);
  else {
    // A private producer key changed between the archived and current authors.
    assert.equal(sha(body(generated)), sha(body(original).replace('/EchoInkPress ', '/MokrewPress ')));
  }
  const reference = await roundtrip(label + '-archive', original, row, edit, verify);
  const current = await roundtrip(label + '-new', generated, row, edit, verify);
  assert.deepEqual(current, reference);
  assert.deepEqual(sample(file), original);
}

test('PDF 2.0 moving a fixed stamp on a cropped page preserves its rotated sibling and plate layers', () => {
  const row = annotations.find(item => item.version === '2.0');
  return archive('stamp', row, overlays, doc => checkedEdit(doc, move(row.watermark, 270, 173)), async (row, before, after) => {
    const blue = [37, 69, 112], cyan = [28, 158, 173], paper = [240, 243, 246];
    const stamp = before.page.annotations.find(item => item.id === id(row.watermark));
    assert.deepEqual(stamp.rect.map(Math.round), [244, 213, 312, 235]);
    const rollover = await before.native('rollover', 1, { annotationAppearance: { id: id(row.marks), phase: 'R' } });
    for (const frame of [before, after]) {
      sampleAt(frame.surface, 75, 219, blue);
      sampleAt(frame.reference, 75, 219, blue);
      sampleAt((await frame.native('rotated', 2)).surface, 169, 241, cyan);
    }
    sampleAt(rollover.surface, 75, 219, blue);
    sampleAt(before.surface, 224, 181, cyan);
    const art = before.model.resolve(before.model.catalog.entries.OCProperties).entries.OCGs[2];
    const hidden = await before.native('hidden', 1, { visibility: { ['ocg:' + art.objectNumber + ':0']: false } });
    sampleAt(hidden.surface, 75, 219, paper);
    sampleAt(hidden.surface, 224, 181, cyan);
    sampleAt(after.surface, 250, 141, cyan);
    sampleAt(after.surface, 224, 181, paper);
    const changed = after.at(row.watermark).entries;
    const fixed = after.model.resolve(changed.FixedPrint).entries;
    assert.deepEqual(fixed.Matrix.map(Math.round), [1, 0, 0, 1, 40, -27]);
    assert.deepEqual([fixed.H, fixed.V], [.55, .6]);
    assert.deepEqual(after.model.resolve(changed.AP), before.model.resolve(before.at(row.watermark).entries.AP));
    for (const key of ['otherWatermark', 'pressForm', 'csv']) assert.deepEqual(after.at(row[key]), before.at(row[key]));
    assert.equal(after.hashes.rotated, before.hashes.rotated);
  });
});

const trap = annotations.find(item => item.version === '1.7');

async function trapColors(frame) {
  const print = await frame.native('print', 1, { usage: 'Print' });
  const down = await frame.native('down', 1, { annotationAppearance: { id: id(trap.trap), phase: 'D' } });
  const dark = rgb(print.surface, 159, 90);
  assert.ok(Math.max(...dark) < 150);
  assert.deepEqual(rgb(down.surface, 159, 90), dark);
  assert.ok(Math.max(...rgb(frame.reference, 159, 90)) < 150);
}

test('Read-only PDF 1.7 trapping rejects a move and survives an independent metadata edit', () => {
  return archive('trap', trap, traps, doc => {
    const initial = doc.ast();
    assert.throws(() => doc.apply(move(trap.trap, 48, 52)), /批注为只读/u);
    assert.strictEqual(doc.ast(), initial);
    checkedEdit(doc, { operation: 'setMetadata', values: { Subject: 'Trapping reviewed' } });
  }, async (row, before, after) => {
    assert.equal(before.at(row.trap).entries.F, 68);
    for (const frame of [before, after]) await trapColors(frame);
    assert.deepEqual(after.at(row.trap), before.at(row.trap));
    assert.deepEqual(after.at(row.trapForm), before.at(row.trapForm));
    assert.deepEqual(after.hashes, before.hashes);
  });
});

test('Writable trapping retains the dark normal separation at the new position', () => {
  // Change only the producer's flag. Keep all other annotation settings and drawing operators.
  const data = traps(false);
  const expected = body(traps()).replace('/F 68 ', '/F 4 ');
  assert.equal(sha(body(data)), sha(expected));
  return roundtrip('trap-writable', data, trap, doc => checkedEdit(doc, move(trap.trap, 48, 52)), async (row, before, after) => {
    assert.equal(before.at(row.trap).entries.F, 4);
    await trapColors(before);
    for (const surface of [after.surface, after.reference]) {
      assert.ok(Math.max(...rgb(surface, 159, 66)) < 150);
      assert.ok(Math.min(...rgb(surface, 159, 90)) > 240);
    }
    assert.deepEqual(after.at(row.trap).entries.Rect, [48, 52, 269, 80]);
    assert.deepEqual(after.at(row.trap).entries.AP, before.at(row.trap).entries.AP);
    assert.deepEqual(after.at(row.trapForm), before.at(row.trapForm));
  });
});

test('External print marks follow their embedded data and ignore inline decoys through both moves', () => {
  const shift = 36;
  assert.equal(sidecars.refs.length, plates.length);
  const edits = sidecars.refs.map(({ annot }, i) => move(annot, plates[i].x + shift, plates[i].y));
  return archive('external', sidecars, externalPlates, doc => {
    for (const edit of edits) checkedEdit(doc, edit);
  }, ({ refs }, before, after) => {
    for (const [i, { form, file, embedded, annot, subtype }] of refs.entries()) {
      const { x, y, width, name, data, file: filename } = plates[i];
      assert.equal(name, subtype);
      for (const [frame, dx] of [[before, 0], [after, shift]]) {
        const mark = frame.at(annot).entries;
        assert.equal(mark.Subtype.value, name);
        assert.equal(mark.AP.entries.N.objectNumber, form);
        assert.deepEqual(mark.Rect, [x + dx, y, x + width + dx, y + 28]);
        const appearance = frame.at(form);
        const fields = appearance.dict.entries;
        assert.equal(fields.F.objectNumber, file);
        assert.equal(fields.FFilter.value, 'FlateDecode');
        assert.deepEqual(fields.FDecodeParms.entries, { Predictor: 12, Colors: 1, BitsPerComponent: 8, Columns: 52 });
        assert.equal(frame.at(file).entries.F, filename);
        assert.equal(frame.at(file).entries.EF.entries.F.objectNumber, embedded);
        assert.equal(frame.at(embedded).dict.entries.Type.value, 'EmbeddedFile');
        const body = decode(appearance, frame.model.objects);
        assert.equal(body.length, fields.DL);
        assert.equal(body.toString('latin1'), data.padEnd(Math.ceil(data.length / 52) * 52));
        assert.notEqual(appearance.data.toString('latin1').trim(), data.trim());
      }
      for (const object of [form, file, embedded]) assert.deepEqual(after.at(object), before.at(object));
    }
    const blue = [41, 85, 151], white = [255, 255, 255], paper = [241, 246, 246];
    for (const [x, y, pixel] of [
      [42, 143, blue], [52, 142, white], [121, 142, blue], [151, 142, white],
      [42, 61, [209, 95, 49]], [107, 65, [31, 42, 48]], [152, 64, [32, 143, 167]],
    ]) {
      sampleAt(before.surface, x, y, pixel, 1);
      sampleAt(before.reference, x, y, pixel, 1);
      sampleAt(after.surface, x + shift, y, pixel, 1);
    }
    sampleAt(after.surface, 42, 143, paper, 1);
    sampleAt(after.surface, 42, 61, paper, 1);
    assert.equal(after.hashes.poppler, before.hashes.poppler);
  });
});
