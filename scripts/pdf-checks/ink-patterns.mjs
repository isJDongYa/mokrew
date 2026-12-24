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
import { inflateSync } from 'node:zlib';
import { installed, packageFile } from '../document-check.mjs';
import { compareEdit, comparePage } from './support/compare-render.mjs';
import { canvas, environmentBonds } from './support/raster.mjs';
import { compile, engine, fixtures, out, parse, sample, save, sha } from './support/runtime.mjs';

const { applyPdfDocumentAstMutation: mutate } = await engine('document/pdfDocumentAst');
const { readPdfDocumentBuffer: inspect, createPdfPreviewDocumentSourceFromAst: reader } = await engine('pdfEngine');
const { renderPdfPageToCanvas: paint } = await installed('document/dist/canvas/pdfCanvasDevice.js');
const folder = 'arlington-graphics-next/';
const { records } = JSON.parse(sample(folder + 'graphics-source.json'));
const { createCanvas, Image, DOMMatrix } = canvas;
const browserRuntime = { window: { Image, DOMMatrix, DOMException }, document: { createElement: () => createCanvas(1, 1) } };
const point = (surface, x, y) => [...surface.getContext('2d').getImageData(x, surface.height - y, 1, 1).data].slice(0, 3);
const near = (pixel, expected, limit = 8) => pixel.every((v, i) => Math.abs(v - expected[i]) <= limit);
const resource = (model, page, category, key) => model.resolve(model.getPages()[page - 1].resources.entries[category]).entries[key];
const check = path => execFileSync(packageFile('sand.process/qpdf/bin/qpdf'), ['--check', path], { timeout: 15000 });

async function layerFrame(path, ast, stage, layers) {
  const source = reader(path, ast, { environmentBonds, layers });
  const { pages: [page], renderResources } = await source.createPreviewSnapshot(() => '', { pageLimit: 1 });
  const surface = createCanvas(1, 1);
  await paint({ canvas: surface, page, renderResources, browserRuntime, scale: 1 });
  const png = surface.toBuffer('image/png');
  writeFileSync(join(out, stage + '.png'), png);
  return { surface, page, digest: sha(png) };
}

function thresholds(model, pages) {
  const rows = [
    [6, [31, 111, 175, 239]],
    [10, [31, 79, 127, 177, 229]],
    [16, [1, 0x2000, 0x3800, 0x5000]],
    [16, [1, 0x2000, 0x3800, 0x5000, 0x7000, 0x9000, 0xb000, 0xf000]],
  ];
  const table = i => model.resolve(model.resolve(resource(model, i + 1, 'ExtGState', 'Screen')).entries.HT);
  for (const [i, [type, expected]] of rows.entries()) {
    const threshold = table(i), bytes = inflateSync(threshold.data), fields = threshold.dict.entries;
    assert.equal(fields.HalftoneType, type);
    assert.equal(fields.HalftoneName, 'PressThreshold' + type);
    assert.equal(fields.DL, i === 3 ? undefined : bytes.length);
    assert.equal(fields.TransferFunction?.value, type === 6 ? 'Identity' : undefined);
    assert.equal(bytes.length, expected.length * (type === 16 ? 2 : 1));
    assert.deepEqual(type === 16 ? expected.map((_, j) => bytes.readUInt16BE(2 * j)) : [...bytes], expected);
  }
  const mixed = table(4).entries;
  assert.equal(mixed.HalftoneType, 5);
  for (const [name, type] of [['Default', 6], ['Cyan', 10], ['Gray', 16]]) {
    const fields = model.resolve(mixed[name]).dict.entries;
    assert.equal(fields.HalftoneType, type);
    assert.equal(fields.TransferFunction.value, 'Identity');
  }
  assert.deepEqual(pages.map(page => page.renderOps.find(op => op.type === 'setHalftone').halftone.halftoneType),
    [6, 10, 16, 16, 5]);
}

function inkMix(model) {
  const [kind, channels, alternate, tint, info] = model.resolve(resource(model, 1, 'ColorSpace', 'Press'));
  assert.deepEqual([kind.value, alternate.value, info.entries.Subtype.value], ['DeviceN', 'DeviceRGB', 'NChannel']);
  assert.equal(model.resolve(tint).dict.entries.FunctionType, 4);
  const { PrintingOrder, Solidities, DotGain } = info.entries.MixingHints.entries;
  for (const names of [channels, PrintingOrder]) assert.deepEqual(names.map(n => n.value), ['Cyan', 'LagoonOrange']);
  assert.deepEqual(Solidities.entries, { Default: .14, Cyan: .28, LagoonOrange: .87 });
  assert.deepEqual([DotGain.entries.Default.entries.N, DotGain.entries.LagoonOrange.entries.N], [1, 1.15]);
}

function plates(model) {
  const pages = model.getPages();
  assert.equal(pages.length, 2);
  for (const [i, page] of pages.entries()) {
    const { Pages, DeviceColorant, ColorSpace } = page.dict.entries.SeparationInfo.entries;
    assert.deepEqual(Pages, pages.map(value => value.pageRef));
    assert.equal(DeviceColorant.value, i ? 'LagoonOrange' : 'Cyan');
    assert.deepEqual(ColorSpace.slice(0, 2).map(value => value.value), ['Separation', DeviceColorant.value]);
  }
}

function mark(model, page) {
  const { AS, AP, Subtype } = model.resolve(model.getPages()[0].dict.entries.Annots[0]).entries;
  assert.equal(Subtype.value, 'PrinterMark');
  assert.equal(AS.value, 'Pass');
  for (const key of ['N', 'R', 'D']) {
    const { Pass, Rejected } = AP.entries[key].entries;
    assert.equal(Pass.kind, 'ref');
    assert.equal(Rejected.kind, 'ref');
    assert.notEqual(Pass.objectNumber, Rejected.objectNumber);
  }
  const { specialized } = page.annotations.find(annotation => annotation.subtype === 'PrinterMark');
  assert.equal(specialized.markName, 'RegistrationTarget');
  assert.equal(specialized.appearanceRef, AP.entries.N.entries.Pass.objectNumber + ':0');
}

const definitions = {
  'pattern-shadings-v13': {
    graph(model, { pages }) {
      const { Type, PatternType, Shading } = model.resolve(resource(model, 1, 'Pattern', 'DockRamp')).entries;
      assert.deepEqual([Type.value, PatternType], ['Pattern', 2]);
      assert.deepEqual(model.resolve(Shading).entries.Coords, [56, 0, 432, 0]);
      assert.equal(pages[0].renderOps.find(op => op.type === 'setFillShading').shading.kind, 'axial');
    },
    pixels(surface) {
      const [left, mid, right] = [80, 244, 400].map(x => point(surface, x, 104));
      assert.ok(left[2] > left[0] + 55 && right[0] > right[2] + 60);
      assert.ok(mid[0] > left[0] + 50 && mid[0] < right[0] - 50);
    },
  },
  'pattern-coordinate-state-v14': {
    graph(model, { pages }) {
      const { Matrix, ExtGState } = model.resolve(resource(model, 1, 'Pattern', 'DockRamp')).entries;
      assert.deepEqual(Matrix, [1, 0, 0, 1, 125, 0]);
      assert.equal(ExtGState.entries.ca, .6);
      const op = pages[0].renderOps.find(item => item.type === 'setFillShading');
      assert.deepEqual(op.shading.patternPaint, { ctm: Matrix, alpha: .6 });
    },
    pixels(surface, page, independent) {
      const [margin, left, right, solid] = [103, 150, 339, 433].map(x => point(surface, x, 106));
      assert.ok(near(margin, [235, 235, 235], 5));
      const transparent = near(left, [117, 156, 198]) && near(right, [214, 150, 128]);
      const opaque = near(left, [39, 103, 173]) && near(right, [200, 93, 57]);
      assert.ok(transparent || (page === 1 && independent && opaque));
      assert.ok(near(solid, [178, 36, 56], 5));
      return { left, right, opaque };
    },
  },
  'devicen-different-ink-mixes-v16': {
    graph: inkMix,
    pixels(surface) {
      const [cyan, orange, mixed] = [90, 237, 389].map(x => point(surface, x, 104));
      assert.ok(cyan[0] < 90 && cyan[1] > 130 && cyan[2] > 180);
      assert.ok(orange[0] > 155 && orange[2] < 100 && orange[1] < orange[0] - 30);
      assert.ok(mixed[0] < 150 && mixed[2] < 150 && mixed[1] < cyan[1] - 35);
    },
  },
  'preseparated-color-plates-v13': {
    graph: plates,
    pixels(surface, page) { assert.ok(near(point(surface, 110, 108), Array(3).fill(page === 1 ? 64 : 196), 5)) },
  },
  'printer-mark-appearance-states-v14': {
    layers: { usage: 'Print' },
    graph(model, { pages }) { mark(model, pages[0]) },
    pixels(surface) {
      const chosen = point(surface, 245, 114), outside = point(surface, 270, 130);
      assert.ok(chosen[1] > chosen[0] + 80 && chosen[1] > chosen[2] + 45);
      assert.ok(outside[0] > 220 && outside[1] > 225);
    },
  },
  'optional-review-header-v15': {
    async graph(model, preview, path, ast, stage) {
      const group = preview.optionalContent.groups[0];
      assert.equal(group.name, 'Reviewer header');
      assert.deepEqual(group.usage.user, { type: 'Org', names: ['Harbor survey team', 'Inspection unit'] });
      assert.deepEqual(group.usage.pageElement, { subtype: 'HF' });
      assert.ok(preview.pages[0].text.includes('Harbor review crew'));
      const hidden = await layerFrame(path, ast, stage + '-hidden', { visibility: { [group.id]: false } });
      assert.ok(!hidden.page.textItems.some(item => item.text.includes('Harbor review crew')));
      assert.ok(point(hidden.surface, 370, 135)[0] > 220);
      return hidden.digest;
    },
    pixels(surface) {
      const header = point(surface, 370, 135);
      assert.ok(header[0] < 80 && header[2] > 150 && point(surface, 370, 111)[0] > 220);
    },
  },
  'press-threshold-halftones-v15': {
    graph(model, { pages }) { thresholds(model, pages) },
    pixels(surface) {
      for (const [i, x] of [90, 192, 300, 404].entries())
        assert.ok(near(point(surface, x, 105), Array(3).fill([41, 87, 150, 212][i]), 5));
    },
  },
};

const tiles = {
  graph(model, { pages }) {
    const pattern = model.resolve(resource(model, 1, 'Pattern', 'SquareTile'));
    const fields = pattern.dict.entries;
    assert.equal(fields.PatternType, 1);
    assert.deepEqual(fields.Matrix, [1, 0, 0, 1, 3, 4]);
    if (model.header.version === '1.2') assert.deepEqual(fields.XUID, [1000000, 15, 72]);
    else {
      assert.equal(fields.Filter.value, 'FlateDecode');
      assert.equal(fields.DecodeParms.entries.Predictor, 1);
      assert.equal(inflateSync(pattern.data).length, fields.DL);
    }
    assert.equal(pages[0].renderOps.find(op => op.type === 'setFillTilingPattern').pattern.tilingType, 1);
  },
  pixels(surface) {
    const pixels = surface.getContext('2d').getImageData(53, 130, 376, 44).data;
    let blue = 0, white = 0;
    for (let i = 0; i < pixels.length; i += 4) {
      if (pixels[i] < 80 && pixels[i + 1] > 95 && pixels[i + 2] > 140) blue++;
      if (pixels[i] > 245 && pixels[i + 1] > 245 && pixels[i + 2] > 245) white++;
    }
    assert.ok(blue > 2500 && white > 7000, JSON.stringify({ blue, white }));
    return { blue, white };
  },
};
definitions['tiling-pattern-v12'] = definitions['tiling-pattern-v15'] = tiles;

async function movePattern(path, ast, frames) {
  const ref = resource(ast.model, 1, 'Pattern', 'DockRamp');
  const original = ast.model.resolve(ref);
  const Matrix = [1, 0, 0, 1, 170, 0];
  const value = { ...original, entries: { ...original.entries, Matrix } };
  const bytes = compile(mutate(ast, { objects: [{ ref, value }] }));
  const input = readFileSync(path);
  assert.deepEqual(bytes.subarray(0, input.length), input);
  const output = join(out, 'shifted-ramp.pdf');
  writeFileSync(output, bytes);
  check(output);
  const reopened = parse(readFileSync(output));
  assert.deepEqual(compile(reopened), bytes);
  assert.equal(reopened.model.header.version, ast.model.header.version);
  assert.deepEqual(reopened.model.resolve(ref), value);
  assert.deepEqual(ast.model.resolve(ref).entries.Matrix, [1, 0, 0, 1, 125, 0]);
  // The second page paints the same opacity directly with sh and gs.
  for (const x of [103, 150, 339, 433]) assert.ok(near(point(frames[0].native, x, 106), point(frames[1].reference, x, 106)));
  const background = [235, 235, 235];
  assert.ok(!near(point(frames[0].native, 150, 106), background));
  const result = await comparePage(output, reopened, 'shifted-ramp');
  for (const surface of [result.native, result.reference]) {
    assert.ok(near(point(surface, 150, 106), background, 5));
    assert.ok(!near(point(surface, 192, 106), background, 12));
  }
  return { original: original.entries.Matrix, Matrix, sha: sha(bytes), rendered: result.rendered };
}

assert.deepEqual(records.map(row => row.filename.slice(4, -4)).sort(), Object.keys(definitions).sort());
for (const record of records) test(record.title, async () => {
  const key = record.filename.slice(4, -4), verify = definitions[key];
  const file = folder + record.filename, path = join(fixtures, file), source = sample(file);
  assert.equal(sha(source), record.sha256);
  const Title = 'Verified - ' + record.title;
  const { before, after, output } = await compareEdit(file, key, () => ({ operation: 'setMetadata', values: { Title } }));
  check(output);
  const saved = readFileSync(output);
  const initial = parse(source), reopened = parse(saved);
  const info = initial.model.trailer.entries.Info;
  for (const [object, entry] of initial.model.objects) {
    if (object !== info.objectNumber + ' ' + info.generationNumber)
      assert.deepEqual(reopened.model.objects.get(object).value, entry.value);
  }
  const observations = [];
  for (const [first, location, bytes, ast, title, phase] of [
    [before, path, source, initial, record.title, 'source'], [after, output, saved, reopened, Title, 'saved'],
  ]) {
    const stage = key + '-' + phase;
    const { model } = ast;
    assert.equal(model.header.version, record.version);
    assert.equal(model.resolve(model.trailer.entries.Info).entries.Title, title);
    const preview = await inspect(location, bytes, { environmentBonds, layers: verify.layers });
    assert.equal(preview.pages.length, record.pages.length);
    const hidden = await verify.graph(model, preview, location, ast, stage);
    const pages = [], frames = [];
    for (const { page } of record.pages) {
      const frame = page === 1 ? first : await comparePage(location, ast, stage + '-' + page, undefined, page);
      const print = verify.layers && await layerFrame(location, ast, stage + '-print', verify.layers);
      const native = verify.pixels(print ? print.surface : frame.native, page, false);
      const reference = verify.pixels(frame.reference, page, true);
      pages.push({ page, rendered: frame.rendered, print: print?.digest, native, reference });
      frames.push(frame);
    }
    observations.push({ pages, hidden, operations: preview.pages.map(page => page.renderOps) });
    if (key === 'pattern-coordinate-state-v14' && phase === 'saved') save('matrix', await movePattern(location, ast, frames));
  }
  assert.deepEqual(observations[1], observations[0]);
  save(key, { file, source: sha(source), saved: sha(saved), version: record.version,
    schemas: record.pages.flatMap(row => row.renderWitnesses), pages: observations[1].pages, hidden: observations[1].hidden });
});
