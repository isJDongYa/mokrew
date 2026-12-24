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
import { readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import test from 'node:test';
import { installed } from '../document-check.mjs';
import * as atlas from '../pdf-graphics-operator-fixture.mjs';
import * as image from '../pdf-image-codec-fixture.mjs';
import { compareEdit, compareFileEdit, comparePage } from './support/compare-render.mjs';
import { checkedEdit } from './support/history.mjs';
import { environmentBonds } from './support/raster.mjs';
import { engine, fixtures, out, parse, sample, save } from './support/runtime.mjs';

const { createPdfPreviewDocumentSourceFromAst: reader, readPdfDocumentBuffer: inspect } = await engine('pdfEngine');
const { pdfRef: ref } = await installed('document/dist/pdf/syntax/pdfObjectValues.js');
const { readPdfAstContentStream: content } = await engine('document/pdfDocumentAst');
const { validatePdfContentStreamAst } = await engine('content/pdfContentStream');
const { flattenPdfCubic } = await installed('document/dist/canvas/pdfCanvasPath.js');
const { createPdf2DocumentSession: open } = await engine('editing/pdfDocumentSession');
const { inspectPdfResourceCleanup: plan, createPdfResourceCleanupCopy: clean } = await engine('editing/pdfResourceCleanup');

function unchanged({ before, after }, start, end) {
  for (let i = start; i <= end; i++) assert.deepEqual(after.model.resolve(ref(i)), before.model.resolve(ref(i)));
}

function pixels(surface, width, height) {
  assert.deepEqual([surface.width, surface.height], [width, height]);
  const context = surface.getContext('2d');
  return (x, y) => [...context.getImageData(x, y, 1, 1).data];
}

function imageResources({ images, renderOps }) {
  const byName = Object.fromEntries(images.map(value => [value.name, value]));
  const { Decode, Jpeg, Jpeg2000, Key, Explicit, Soft, Fax, BiLevel } = byName;
  assert.deepEqual([Decode.intrinsicWidth, Decode.intrinsicHeight, Decode.bitsPerComponent], [4, 2, 8]);
  assert.deepEqual(Decode.decode, [1, 0]);
  assert.equal(Decode.renderingIntent, 'AbsoluteColorimetric');
  assert.equal(Decode.interpolate, false);
  assert.equal(Jpeg2000.interpolate, true);
  assert.equal(Jpeg2000.bitsPerComponent, 8);
  assert.equal(Jpeg2000.colorSpace, 'DeviceRGB');
  assert.deepEqual(Key.mask, { kind: 'color-key', ranges: [255, 255, 0, 0, 0, 0] });
  assert.deepEqual(Explicit.mask.decode, [1, 0]);
  assert.equal(Explicit.mask.ref, '19:0');
  assert.equal(Soft.softMask.ref, '17:0');
  assert.deepEqual(Jpeg.filters, ['DCTDecode']);
  assert.deepEqual(Jpeg2000.filters, ['ASCIIHexDecode', 'JPXDecode']);
  assert.deepEqual(Fax.filters, ['CCITTFaxDecode']);
  assert.deepEqual(BiLevel.filters, ['JBIG2Decode']);
  assert.equal(BiLevel.jbig2Globals.ref, '10:0');
  assert.ok(BiLevel.jbig2Globals.byteLength > 280);
  const masks = renderOps.filter(op => op.type === 'drawImageMask');
  assert.deepEqual(masks.map(op => [op.width, op.height, op.opaqueBit]), [[5, 3, 0], [5, 3, 1]]);
  return byName;
}

test('Changing JPEG placement keeps native image streams, masks and JBIG2 globals intact', async () => {
  const file = image.imageFixture, input = sample(file), ast = parse(input);
  const programs = { jpeg: 6, jpxWrapped: 7, fax: 8, jbig2: 9, globalsDeflated: 10 };
  const codecs = Object.fromEntries(Object.entries(programs).map(([key, n]) => [key, ast.model.resolve(ref(n)).data]));
  assert.deepEqual(input, image.buildImageFixture(codecs));
  let placement;
  const formats = [];
  const result = await compareFileEdit({ file, path: join(fixtures, file), input, label: 'image-placement',
    inspectImage(resource) { formats.push(resource.mimeType) },
    async edit(doc, before) {
      const source = reader(file, doc.ast(), { environmentBonds });
      const { Jpeg, Jpeg2000 } = imageResources(before.page);
      const original = async item => (await source.readOriginalImageResourceBuffer(item.resourceId)).buffer;
      assert.deepEqual(await original(Jpeg), codecs.jpeg);
      assert.deepEqual(await original(Jpeg2000), Buffer.from(codecs.jpxWrapped.toString().slice(0, -1), 'hex'));
      const current = Jpeg.editablePlacement;
      placement = { ...current, x: current.x + 2, width: current.width - 2 };
      checkedEdit(doc, { operation: 'setImagePlacement', pageNumber: 1, imageName: Jpeg.name, target: Jpeg.editTarget, ...placement });
    },
  });
  unchanged(result, 5, 21);
  const resources = result.before.page.images.length + result.after.page.images.length;
  assert.deepEqual(formats, Array(resources).fill('image/png'));
  assert.deepEqual(imageResources(result.after.page).Jpeg.editablePlacement, placement);
  for (const stage of ['before', 'after']) for (const key of ['native', 'reference']) {
    image.assertImagePixels(pixels(result[stage][key], image.width, image.height), stage + ' ' + key);
  }
});

function distance([x, y], [ax, ay], [bx, by]) {
  const u = bx - ax, v = by - ay;
  const lengthSquared = u * u + v * v;
  const t = lengthSquared === 0 ? 0 : Math.max(0, Math.min(1, ((x - ax) * u + (y - ay) * v) / lengthSquared));
  return Math.hypot(x - ax - t * u, y - ay - t * v);
}

function flatness(renderOps) {
  const curve = renderOps.find(op => op.type === 'curveTo' && op.x1 === 30 && op.y1 === 63);
  assert.deepEqual(curve.start, [15, 20]);
  const control = [curve.start, [curve.x1, curve.y1], [curve.x2, curve.y2], [curve.x3, curve.y3]];
  const matrix = { a: 2.1, b: .4, c: .17, d: 2.9 };
  const device = ([x, y]) => [matrix.a * x + matrix.c * y, matrix.b * x + matrix.d * y];
  for (const tolerance of [.05, .1, .4]) {
    const endpoints = flattenPdfCubic(control, matrix, tolerance);
    assert.ok(endpoints.length > 4);
    const vertices = [control[0], ...endpoints].map(device);
    for (let i = 0; i <= 512; ++i) {
      const t = i / 512, u = 1 - t, weights = [u ** 3, 3 * t * u * u, 3 * t * t * u, t ** 3];
      const point = device([0, 1].map(axis => weights.reduce((sum, weight, k) => sum + weight * control[k][axis], 0)));
      assert.ok(vertices.some((v, k) => k && distance(point, vertices[k - 1], v) <= tolerance),
        JSON.stringify({ tolerance, t, point }));
    }
  }
}

function graphicsState({ operations, renderOps }) {
  const ops = name => operations.filter(item => item.operator === name);
  const operands = name => ops(name).map(item => item.operands);
  const unique = name => [...new Set(operands(name).map(args => args[0]))];
  assert.deepEqual(operands('cm').find(args => args[0] === 2), [2, 0, 0, 1, 0, 0]);
  assert.ok(unique('w').includes(12));
  assert.deepEqual(unique('J'), [0, 1, 2]);
  assert.deepEqual(unique('j'), [0, 1]);
  assert.deepEqual(operands('M'), [[10], [1]]);
  assert.deepEqual(operands('d'), [[[12, 8], 4]]);
  assert.deepEqual(operands('v'), [[76, 74, 95, 20]]);
  assert.deepEqual(operands('y'), [[35, 74, 95, 20]]);
  assert.deepEqual(operands('c').at(-1), [30, 63, 80, 63, 95, 20]);
  assert.deepEqual(operands('h')[0], []);
  assert.ok(operands('re').some(args => args[2] === -50));
  assert.ok(renderOps.some((op, i) => op.type === 'stroke' && renderOps[i + 1]?.type === 'clip' && renderOps[i + 1].rule === 'nonzero'));
  assert.ok(renderOps.some((op, i) => op.type === 'clip' && op.rule === 'evenodd' && renderOps[i + 1]?.type === 'endPath'));
  const curves = renderOps.filter(op => op.type === 'curveTo');
  assert.ok(curves.some(op => op.x1 === 15 && op.y1 === 20 && op.x2 === 76 && op.x3 === 95));
  assert.ok(curves.some(op => op.x1 === 35 && op.x2 === 95 && op.y2 === 20 && op.x3 === 95));
  assert.deepEqual(operands('gs'), [['/Half']]);
  assert.ok(renderOps.some(op => op.type === 'setGraphicsAlpha' && op.fillAlpha === .5 && op.strokeAlpha === .7));
  assert.deepEqual(renderOps.filter(op => op.type === 'setFlatnessTolerance').map(op => op.flatness), [1, 18]);
  assert.deepEqual(renderOps.filter(op => op.type === 'setRenderingIntent').map(op => op.intent),
    ['RelativeColorimetric', 'AbsoluteColorimetric']);
  flatness(renderOps);
}

function graphicsSources(ast, { operations, diagnostics, renderOps }) {
  assert.deepEqual(diagnostics, []);
  const raw = ast.model.resolve(ref(4)).data.toString('latin1'), stream = content(ast, ref(4));
  const { nodes } = stream;
  assert.ok(nodes.length > 390);
  assert.deepEqual(validatePdfContentStreamAst(stream), []);
  const scope = operations.filter(item => item.scope.contentReference?.[0] === 4);
  assert.deepEqual(scope.map(item => item.operator), nodes.map(item => item.operator));
  assert.ok(scope.every((item, i) => !i || item.sourceSpan.start >= scope[i - 1].sourceSpan.end));
  const ops = name => operations.filter(item => item.operator === name);
  for (const [n, box, matrix] of [[6, [0, 0, 39, 42], [1, 0, 0, 1, 2, 4]], [7, [0, 0, 34, 30], [1, 0, 0, 1, 0, 2]]]) {
    const { BBox, Matrix, Resources } = ast.model.resolve(ref(n)).dict.entries;
    assert.deepEqual(BBox, box);
    assert.deepEqual(Matrix, matrix);
    assert.equal(Resources.kind, 'dict');
  }
  assert.equal(ops('Do').filter(row => row.operands[0] === '/Panel').length, 2);
  assert.equal(ops('Do').filter(row => row.operands[0] === '/Patch' && row.scope.resources[0]?.name === 'Panel'
    && row.scope.resources[0]?.objectNumber === 6).length, 2);
  const fills = ops('f').map(item => item.scope.resources.at(-1));
  assert.equal(fills.filter(scope => scope?.objectNumber === 7).length, 2);
  assert.equal(fills.filter(scope => scope?.objectNumber === 8).length, 1);
  assert.equal(fills.filter(scope => scope?.kind === 'tiling-pattern').length, 2);
  assert.equal(ast.model.resolve(ref(9)).data.toString(), '% native PostScript compatibility payload\n');
  const slice = ({ start, end }) => raw.slice(start, end);
  const node = nodes.find(item => item.inlineImage), { inlineImage } = node;
  assert.deepEqual(Object.keys(inlineImage.dict.entries), ['Width', 'Height', 'BitsPerComponent', 'ColorSpace']);
  assert.deepEqual([...inlineImage.data], [20, 32, 69, 73, 32, 200, 220, 245]);
  assert.equal(slice(node.sourceSpan).slice(0, 2), 'BI');
  assert.equal(slice(inlineImage.spans.id), 'ID');
  assert.equal(slice(inlineImage.spans.ei), 'EI');
  assert.equal(slice(inlineImage.spans.data).length, 8);
  assert.match(slice(inlineImage.spans.dictionary), /^\/W 8 \/H 1 /u);
  assert.equal(ops('BI')[0].inlineImage.dataLength, 8);
  assert.ok(renderOps.some(op => op.type === 'drawInlineImage'));
  const marks = nodes.filter(item => item.category === 'marked-content');
  assert.deepEqual(marks.map(item => item.operator), ['MP', 'DP', 'BMC', 'EMC', 'BDC', 'EMC']);
  assert.equal(marks[1].operands[1].value, 'Metrics');
  assert.deepEqual(marks[4].operands[1].entries, { MCID: 17, Lang: 'en' });
  assert.deepEqual(ops('DP')[0].markedContent,{
    tag:'Point',propertyName:'Metrics',properties:{MCID:4,Lang:'en-US'},
    initialStyle:{fillColor:[0,0,0],horizontal:1,vertical:1},
  });
  // The preceding BMC paints blue. EMC ends marked content without restoring graphics state.
  assert.deepEqual(ops('BDC')[0].markedContent,{
    tag:'Span',properties:{MCID:17,Lang:'en'},
    initialStyle:{fillColor:[0.16,0.32,0.72],horizontal:1,vertical:1},
  });
  for (const name of ['TidalPaint', 'FutureNested', 'ReportState']) {
    assert.equal(ops(name).length, 1);
    assert.equal(ops(name)[0].ignoredInCompatibility, true);
    assert.ok(slice(ops(name)[0].sourceSpan).endsWith(name));
  }
}

test('Path operators, inline bytes and scoped forms retain their identity and device-space geometry', async () => {
  const file = atlas.graphicsFixture, bytes = sample(file), text = 'ATLAS VERIFIED';
  assert.deepEqual(bytes, atlas.graphicsAtlasBytes());
  const page = (await inspect(file, bytes)).pages[0];
  graphicsState(page);
  graphicsSources(parse(bytes), page);
  const result = await compareEdit(file, 'graphics', () => ({
    operation: 'appendText', pageNumber: 1, x: 444, y: 15, fontSize: 9, text,
  }));
  unchanged(result, 4, 12);
  assert.ok((await inspect(result.output, readFileSync(result.output))).pages[0].text.includes(text));
  for (const stage of ['before', 'after']) {
    const frame = result[stage];
    atlas.assertGraphicsAtlasPixels(pixels(frame.native, atlas.atlasWidth, atlas.atlasHeight), 'native ' + stage);
    atlas.assertGraphicsAtlasPixels(pixels(frame.reference, atlas.atlasWidth, atlas.atlasHeight), 'Poppler ' + stage, 14);
  }
});

test('Across stream boundaries BX suppresses only enclosed unknown operations and preserves other diagnostics', async t => {
  const file = atlas.graphicsDiagnosticFixture, bytes = sample(file);
  assert.deepEqual(bytes, atlas.graphicsDiagnosticBytes());
  const doc = open(file, bytes);
  t.after(() => doc.close());
  const initial = (await inspect(file, bytes)).pages[0];
  assert.deepEqual(initial.diagnostics.map(row => [row.code, row.operator]), [
    ['pdf-content.operand-type', 'w'], ['pdf-content.operand-count', 'cm'], ['pdf-content.unsupported-operator', 'KeelOutside'],
  ]);
  const compatible = page => page.operations.find(item => item.operator === 'KeelCompat');
  const operation = compatible(initial);
  assert.equal(operation.ignoredInCompatibility, true);
  assert.deepEqual(operation.scope.contentReference, [5, 0]);
  const { start, end } = operation.sourceSpan;
  assert.equal(doc.ast().pages[0].contents[1].data.subarray(start, end).toString(), '41 KeelCompat');
  assert.ok(!initial.renderOps.some(op => op.type === 'setLineWidth'));
  const text = 'DIAGNOSTIC VERIFIED';
  checkedEdit(doc, { operation: 'appendText', pageNumber: 1, x: 78, y: 84, fontSize: 9, text });
  const saved = Buffer.from(doc.serialize());
  assert.deepEqual(saved.subarray(0, bytes.length), bytes);
  const path = join(out, 'graphics-diagnostic.pdf');
  writeFileSync(path, saved);
  const reopened = (await inspect(path, readFileSync(path))).pages[0];
  assert.ok(reopened.text.includes(text));
  assert.deepEqual(reopened.diagnostics, initial.diagnostics);
  assert.deepEqual(compatible(reopened), operation);
  assert.deepEqual(readFileSync(join(fixtures, file)), bytes);
  save('graphics-diagnostics', reopened.diagnostics);
});

test('A cleanup copy removes only confirmed dead resources and renders every page identically', async t => {
  const file = 'pdf-72-unused-resource-witness.pdf', bytes = sample(file), path = join(fixtures, file);
  const ast = parse(bytes), review = plan(ast);
  const expected = ['DeadFont', 'DeadForm', 'DeadGraphics', 'DeadSpace', 'DeadPattern', 'DeadShade',
    'DeadProps', 'UnusedFormFont', 'UnusedAPGraphics'];
  assert.deepEqual(review.removals.map(item => item.name), expected);
  assert.deepEqual(review.removals.map(item => item.pages), [...Array.from({ length: 7 }, () => [1, 2]), [2], [2]]);
  assert.equal(new Set(review.removals.map(item => item.category)).size, 7);
  assert.equal(review.skipped, 1);
  assert.equal(review.scopes, 6);
  const result = clean(ast), saved = join(out, 'resource-cleaned.pdf');
  assert.equal(result.removed, expected.length);
  const data = Buffer.from(result.base64, 'base64');
  writeFileSync(saved, data);
  for (const resource of expected) assert.equal(data.includes(Buffer.from('/' + resource + ' ')), false, resource);
  assert.doesNotMatch(data.toString('latin1'), /SYNTHETIC DEAD (?:FORM|PATTERN) PROGRAM/u);
  assert.match(data.toString('latin1'), /\/UnverifiedFont\s/u);
  const doc = open(saved, readFileSync(saved));
  t.after(() => doc.close());
  const copy = doc.ast(), { model } = copy;
  assert.equal(model.xref.revisions.length, 1);
  assert.equal(model.objectReferences.unresolved.length, 0);
  assert.ok(model.objects.size < ast.model.objects.size);
  const next = plan(copy);
  assert.equal(next.skipped, 1);
  assert.deepEqual(next.removals, []);
  assert.throws(() => clean(copy), /没有可清理/u);
  const { pages } = await inspect(saved, data);
  assert.equal(pages.length, 3);
  assert.ok(pages.every(page => page.renderOps.length > 5));
  assert.match(JSON.stringify(pages[1]), /Retained form type/u);
  for (const n of [1, 2, 3]) {
    const before = await comparePage(path, ast, 'cleanup-source-p' + n, undefined, n);
    const after = await comparePage(saved, copy, 'cleanup-copy-p' + n, undefined, n);
    assert.deepEqual(after.rendered, before.rendered);
  }
  assert.deepEqual(readFileSync(path), bytes);
  save('cleanup-plan', review);
});
