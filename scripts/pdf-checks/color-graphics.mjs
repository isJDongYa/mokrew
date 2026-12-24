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
import { readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import test from 'node:test';
import * as color from '../pdf-color-shading-fixture.mjs';
import * as icc from '../pdf-icc-intent-fixture.mjs';
import * as transparency from '../pdf-transparency-fixture.mjs';
import * as annex from '../pdf-annex-q-fixture.mjs';
import { compareEdit, comparePage } from './support/compare-render.mjs';
import { compile, engine, fixtures, out, parse, sample, save, sha } from './support/runtime.mjs';

const { pdfRef: ref } = await installed('document/dist/pdf/syntax/pdfObjectValues.js');
const { createPdfColorContext } = await engine('content/pdfStreamContexts');
const { resolvePdfPaintingColorSpace } = await engine('color/pdfColorspaces');
const { evaluatePdfFunctionValue } = await engine('functions/pdfFunctions');
const { inspectSelectedPdfProfile } = await engine('document/pdfSelectedProfileInspection');
const { createPdfPreviewDocumentSourceFromAst: reader, readPdfDocumentBuffer: inspect } = await engine('pdfEngine');
const operations = (page, type) => page.renderOps.filter(op => op.type === type);
const at = surface => (x, y) => [...surface.getContext('2d').getImageData(x, y, 1, 1).data];

function atlas({ label, fixture, file, build, unchanged, stamp, check }) {
  test(label, async () => {
    const bytes = sample(file), ast = parse(bytes), [x, y, fontSize, text] = stamp;
    if (build) assert.deepEqual(bytes, build(n => ast.model.resolve(ref(n)).data));
    else assert.equal(sha(bytes), '54efe824e1637baa4bac610c6b60ffefaa3c679c271348bce99fd83bee81cf81');
    const { before, after, output } = await compareEdit(file, label, () => ({
      operation: 'appendText', pageNumber: 1, x, y, fontSize, text,
    }));
    if (unchanged) for (let n = unchanged[0]; n <= unchanged[1]; n++) {
      assert.deepEqual(after.model.resolve(ref(n)), before.model.resolve(ref(n)));
    }
    const verify = async (stage, path, first) => {
      const input = readFileSync(path), tree = parse(input);
      const results = [], frames = [];
      for (let n = 1; n <= tree.pages.length; n++) {
        const frame = n === 1 ? first : await comparePage(path, tree, label + '-' + stage + '-p' + n, undefined, n);
        for (const image of [frame.native, frame.reference]) {
          assert.deepEqual([image.width, image.height], [fixture.width, fixture.height]);
        }
        results.push(frame.rendered);
        frames.push({ page: frame.page, native: at(frame.native), reference: at(frame.reference) });
      }
      if (stage === 'saved') assert.ok(reader(path, tree).readTextPages(text).some(row => row.page === 1));
      const details = await check({ path, input, tree, frames, stage });
      save(label + '-' + stage, { file, results, details });
      return { details, unchangedPages: results.slice(1) };
    };
    const original = await verify('source', join(fixtures, file), before);
    assert.deepEqual(await verify('saved', output, after), original);
  });
}

function colorSpaces(model) {
  const context = createPdfColorContext(model.objects);
  const { resources } = model.getPages()[0];
  const space = name => resolvePdfPaintingColorSpace(context, resources, name);
  assert.deepEqual(space('Grey'), { kind: 'CalGray', whitePoint: [.95047, 1, 1.08883], blackPoint: [0, 0, 0], gamma: 2 });
  assert.deepEqual(space('Cal').gamma, [2, 2, 2]);
  assert.equal(space('Cal').matrix.length, 9);
  assert.deepEqual(space('LabA').range, [-24, 24, -30, 30]);
  const profile = space('Profile');
  assert.equal(profile.components, 3);
  assert.deepEqual(profile.range, [0, 1, 0, 1, 0, 1]);
  assert.deepEqual([profile.profile.colorSpace, profile.profile.connectionSpace, profile.profile.byteLength], ['RGB', 'XYZ', 588]);
  assert.deepEqual(profile.alternate, { kind: 'DeviceRGB' });
  assert.deepEqual(space('Palette').lookup, model.resolve(ref(9)).data);
  assert.equal(space('Palette').highValue, 3);
  assert.equal(space('Harbor').colorantName, 'HarborGreen');
  assert.deepEqual(space('Harbor').tintTransform, ref(10));
  assert.deepEqual(space('InkMix').colorantNames, ['InkGreen', 'InkRuby']);
  assert.equal(space('InkMix').attributes.entries.Subtype.value, 'DeviceN');
  assert.equal(space('DeviceGray').gamma, 1);
  for (const [n, input, expected] of [
    [33, [-1], [.1, .2, .3]], [33, [1.4], [.2, .6, .5]],
    [34, [-2], [.1]], [34, [.5], [.25]], [34, [2], [.5]],
    [35, [.25], [.25, 0, 0]], [35, [.5], [0, .5, 0]], [35, [.75], [0, .25, 0]],
    [36, [.25], [.0625]], [36, [.75], [.25]], [32, [-.5, 1], [.25, .75, .25]],
  ]) {
    const actual = evaluatePdfFunctionValue(context, ref(n), input);
    assert.equal(actual.length, expected.length);
    assert.ok(actual.every((value, i) => Math.abs(value - expected[i]) < .006), JSON.stringify({ n, input, actual, expected }));
  }
}

function paintingState([painting, shading]) {
  const ops = type => operations(painting, type);
  assert.deepEqual(ops('setRenderingIntent').map(op => op.intent), ['Perceptual', 'Saturation']);
  assert.deepEqual(ops('setOverprint'), [
    { type: 'setOverprint', stroke: true, fill: false, mode: 1 },
    { type: 'setOverprint', stroke: false, fill: false, mode: 0 },
  ]);
  assert.deepEqual(ops('setHalftone')[0].halftone,
    { kind: 'screen', halftoneType: 1, frequency: 64, angle: 15, spotFunction: 'Round' });
  const { pattern } = ops('setFillTilingPattern')[0];
  assert.equal(pattern.paintType, 2);
  assert.equal(pattern.baseColor.length, 3);
  assert.ok(pattern.baseColor.every((channel, i) => Math.abs(channel - [.18, .58, .72][i]) < .0001));
  assert.equal(ops('setTransferFunction')[0].transferFunction.source, '29:0');
  assert.equal(ops('setBlackGeneration')[0].blackGeneration.source, '30:0');
  const undercolor = ops('setUndercolorRemoval')[0].undercolorRemoval;
  assert.equal(undercolor.source, '31:0');
  assert.equal(undercolor.samples[0], -.5);
  const shades = operations(shading, 'paintShading').map(op => op.shading);
  assert.equal(shades.find(item => item.kind === 'radial').coords.length, 6);
  const functional = shades.find(item => item.kind === 'function');
  assert.deepEqual(functional.domain, [-1, 1, -2, 2]);
  assert.deepEqual(functional.matrix, [46, 0, 0, 16, 65, 43]);
  assert.deepEqual(shades.filter(item => item.kind === 'mesh').map(item => item.meshType),
    ['free-form-gouraud-triangle', 'lattice-gouraud-triangle', 'coons-patch', 'tensor-product-patch']);
}

atlas({
  label: 'color-shading', file: color.colorFixture, fixture: color, build: get => color.buildColorFixture(get(8)),
  unchanged: [5, 41], stamp: [25, 319, 7, 'Color atlas native verified'],
  async check({ path, input, tree, frames, stage }) {
    const { pages } = await inspect(path, input);
    assert.ok(pages.flatMap(page => page.diagnostics).every(item => item.source !== 'pdf-content'));
    colorSpaces(tree.model);
    paintingState(pages);
    for (const [i, { native, reference }] of frames.entries()) {
      color.assertColorPixels(native, i + 1, 'native ' + stage);
      color.assertColorPixels(reference, i + 1, 'Poppler ' + stage, false);
    }
  },
});

atlas({
  label: 'icc-intents', file: icc.iccFixture, fixture: icc,
  build: get => icc.buildIccFixture({ intents: get(6), matrix: get(7) }),
  unchanged: [4, 10], stamp: [20, 296, 7, 'ICC colors verified'],
  check({ frames: [{ page, native, reference }], stage }) {
    icc.assertIccPixels(native, 'native ' + stage);
    icc.assertIccPixels(reference, 'Poppler ' + stage, 8, true);
    const intents = operations(page, 'setRenderingIntent').map(op => op.intent);
    assert.ok(intents.includes('Saturation'));
    assert.ok(intents.includes('AbsoluteColorimetric'));
    assert.equal(page.images.find(image => image.name === 'Patch').renderingIntent, 'Saturation');
    return intents;
  },
});

atlas({
  label: 'compositing', file: transparency.transparencyFixture, fixture: transparency,
  // The archived source is the malformed stream tested below.
  unchanged: [5, 26], stamp: [24, 357, 6, 'Native transparency verified'],
  async check({ path, input, frames: [{ native, reference }], stage }) {
    transparency.assertTransparencyPixels(native, 'native ' + stage);
    transparency.assertTransparencyPixels(reference, 'Poppler ' + stage, false);
    const { pages } = await inspect(path, input), ops = type => operations(pages[0], type);
    assert.equal(ops('setGraphicsBlendMode')[0].mode, 'Multiply');
    assert.deepEqual(ops('beginTransparencyGroup').map(({ group }) => [group.isolated, group.knockout]),
      [[true, false], [false, false], [true, true], [true, true], [false, true], [true, false]]);
    assert.deepEqual(ops('setAlphaSource').map(op => op.enabled), [false, true, false, false, false, false]);
    const masks = ops('setSoftMask').map(op => op.softMask).filter(Boolean);
    assert.deepEqual(masks.map(mask => [mask.subtype, mask.group.ref]),
      [['Alpha', '20:0'], ['Luminosity', '21:0'], ['Alpha', '20:0'], ['Alpha', '20:0']]);
    assert.deepEqual(masks[1].backdropColor, [.25, .25, .25]);
    assert.equal(masks[2].transferFunction.kind, 'lookup');
    assert.equal(masks[2].transferFunction.samples[0], 1);
    assert.equal(masks[2].transferFunction.samples.at(-1), 0);
    assert.equal(operations(pages[1], 'setGraphicsBlendMode').length, 0);
    return pages.slice(1).map(page => page.diagnostics);
  },
});

atlas({
  label: 'annex-q', file: annex.annexQFixture, fixture: annex, build: () => annex.buildAnnexQFixture(),
  stamp: [24, 17, 7, 'Annex Q original witness'],
  async check({ tree, frames }) {
    const report = await inspectSelectedPdfProfile(tree.model, 'PDF/A-4');
    assert.deepEqual(report.transparencyPages.map(row => [row.containsTransparency, row.reasons]),
      annex.expectations.map(([qualifies, reasons]) => [qualifies, reasons]));
    const code = 'pdfa4-transparency-blending-space';
    assert.deepEqual(report.checks.find(check => check.code === code),
      { code, passed: false, objects: ['2', '4', '5', '6', '7', '8', '9', '10'] });
    assert.equal(frames.length, annex.expectations.length);
    const samples = frames.map(({ native, reference }, i) => {
      const expected = annex.expectations[i][2], actual = native(109, 80), external = reference(109, 80);
      const matches = (pixel, color) => pixel[3] === 255 && color.every((value, j) => Math.abs(value - pixel[j]) <= 12);
      assert.ok(matches(actual, expected), JSON.stringify({ i, actual, expected }));
      // Some readers skip the PDF 2.0 annotation blend mode on the eighth page.
      assert.ok(matches(external, expected) || (i === 7 && matches(external, [66, 127, 191])),
        JSON.stringify({ i, external, expected }));
      return { actual, external };
    });
    return { pages: report.transparencyPages, samples };
  },
});

// The archive joins the first fill and the next color component in stream 23.
// Exercise a separate valid program without changing the archived negative case.
test('A valid shared stream paints both rectangles without activating an unused blend state', async () => {
  const { applyPdfDocumentAstMutation, replacePdfContentStreamAstNodes, readPdfAstContentStream } =
    await engine('document/pdfDocumentAst');
  const ast = parse(sample(transparency.transparencyFixture)), target = ref(23);
  const damaged = readPdfAstContentStream(ast, target);
  assert.deepEqual(damaged.diagnostics.map(item => [item.code, item.operator]), [
    ['pdf-content.unsupported-operator', 'f0.11764705882352941'], ['pdf-content.operand-count', 'rg'],
  ]);
  const fill = (rgb, bounds) => [
    { operator: 'rg', operands: rgb.map(value => value / 255) },
    { operator: 're', operands: bounds }, { operator: 'f', operands: [] },
  ];
  const blue = [30, 90, 190];
  const valid = replacePdfContentStreamAstNodes(damaged, [
    ...fill([255, 255, 255], [0, 0, transparency.width, transparency.height]), ...fill(blue, [12, 12, 76, 23]),
  ]);
  const positive = applyPdfDocumentAstMutation(ast, { contentStreams: [{ ref: target, ast: valid }] });
  const path = join(out, 'valid-shared-stream.pdf');
  writeFileSync(path, compile(positive));
  const reopened = parse(readFileSync(path));
  assert.deepEqual(readPdfAstContentStream(reopened, target).diagnostics, []);
  const authored = transparency.buildTransparencyFixture();
  const clean = parse(authored);
  const originalPage = ast.pages[0].dict.entries.Contents;
  assert.deepEqual(clean.model.resolve(originalPage), ast.model.resolve(originalPage));
  const expected = readPdfAstContentStream(clean, target);
  assert.deepEqual(expected.diagnostics, []);
  const commands = stream => stream.nodes.map(({ operator, operands }) => ({ operator, operands }));
  assert.deepEqual(commands(expected), commands(readPdfAstContentStream(reopened, target)));
  const source = join(out, 'authored-shared-stream.pdf');
  writeFileSync(source, authored);
  for (const n of [2, 3]) {
    assert.deepEqual(reopened.pages[n - 1].dict.entries.Contents, target);
    const frame = await comparePage(path, reopened, 'valid-shared-stream-p' + n, undefined, n);
    const generated = await comparePage(source, clean, 'authored-shared-stream-p' + n, undefined, n);
    for (const route of ['native', 'reference']) assert.deepEqual(frame[route].toBuffer('image/png'), generated[route].toBuffer('image/png'));
    const blends = operations(frame.page, 'setGraphicsBlendMode');
    assert.equal(blends.length, n === 2 ? 0 : 1);
    if (n === 3) assert.equal(blends[0].mode, 'Multiply');
    for (const surface of [frame.native, frame.reference]) {
      const pixel = at(surface)(40, surface.height - 22);
      assert.ok(pixel[3] === 255 && blue.every((value, i) => Math.abs(value - pixel[i]) <= 1), JSON.stringify(pixel));
      assert.deepEqual(at(surface)(120, surface.height - 22), [255, 255, 255, 255]);
    }
  }
});
