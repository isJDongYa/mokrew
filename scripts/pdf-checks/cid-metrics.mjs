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
import { assertCidPixels, buildCidFixture, cidFixture, height, width } from '../pdf-cid-font-fixture.mjs';
import { compareEdit, comparePage } from './support/compare-render.mjs';
import { engine, fixtures, out, parse, sample, save, sha } from './support/runtime.mjs';

const { createPdfPreviewDocumentSourceFromAst: reader, readPdfDocumentBuffer: inspect } = await engine('pdfEngine');
const { pdfDict: dict, pdfName: name, pdfRef: ref, pdfStream } = await installed('document/dist/pdf/syntax/pdfObjectValues.js');
const { parsePdfToUnicodeCMap } = await engine('font/pdfToUnicodeCmap');
const { readPdfSfntTables, pdfSfntTableSlice } = await engine('font/pdfTruetypeReader');
const { decodePdfEmbeddedStreamData: decode } = await engine('filters/pdfEmbeddedStreamData');
const { createPdfFile } = await installed('document/dist/pdf/document/pdfIncrementalUpdate.js');
const metricsFile = 'arlington-cid-metrics/pdf17-cid-truetype-opentype-metrics.pdf';

function checkResources(resources) {
  const { H, V, OpenType, TypeOne } = Object.fromEntries(resources.map(font => [font.resourceName, font]));
  assert.deepEqual([H, V, OpenType, TypeOne].map(font => [font.subtype, font.writingMode]),
    [['Type0', 0], ['Type0', 1], ['Type1', 0], ['Type1', 0]]);
  assert.deepEqual(H.encodingCMap.codeSpaceRanges, [
    { bytes: 1, min: 0, max: 127 }, { bytes: 2, min: 33024, max: 33279 }, { bytes: 2, min: 33280, max: 33535 },
  ]);
  assert.equal(H.cidWidthCount, 4);
  assert.deepEqual(V.verticalDefaultWidth, [930, -1300]);
  assert.equal(V.verticalWidthCount, 3);
  assert.deepEqual(H.cidToGidMap, { kind: 'stream', entries: 104 });
  assert.equal(OpenType.embeddedFont.subtype, 'OpenType');
  assert.equal(TypeOne.embeddedFont.subtype, 'Type1C');
  assert.equal(OpenType.encoding, 'WinAnsiEncoding');
  assert.deepEqual(TypeOne.simpleEncoding,
    { base: 'MacRomanEncoding', differences: [{ code: 65, glyph: 'B' }, { code: 66, glyph: 'A' }] });
  assert.deepEqual(H.subset, { prefix: 'CIDAAA', baseName: 'EchoAtlasFixture-Regular' });
  assert.deepEqual(OpenType.subset, { prefix: 'CFFAAA', baseName: 'EchoCffFixture-Regular' });
  assert.equal(TypeOne.subset.prefix, 'CFFBBB');
  const keys = ['FontBBox', 'Ascent', 'Descent', 'CapHeight', 'XHeight', 'StemV', 'ItalicAngle', 'MissingWidth'];
  assert.deepEqual(keys.map(key => H.descriptorMetrics[key]), [[0, -200, 600, 800], 800, -200, 650, 510, 70, 0, 599]);
}

function checkGlyphs(page) {
  const embedded = page.textItems.filter(item => item.fontSource === 'embedded').sort((a, b) =>
    a.contentSource.operatorIndex - b.contentSource.operatorIndex || a.contentSource.textOperandIndex - b.contentSource.textOperandIndex);
  assert.deepEqual(embedded.map(item => item.text), ['Ω字🚀�', 'Ω字', '🚀', '�', 'AB', 'BA']);
  assert.ok(embedded.every(item => item.glyphOutlineStatus === 'rendered'));
  assert.deepEqual(embedded[0].sourceCodes.map(code => [code.hex, code.cid, code.unicodeMapped]), [
    ['41', 100, true], ['8101', 101, true], ['8102', 102, true], ['8200', 103, false],
  ]);
  assert.deepEqual(embedded.filter(run => run.writingMode === 1).map(run => [run.x, run.y]),
    [[276, 268], [276, 159], [276, 102]]);
  const vertical = page.renderOps.filter(op => op.type === 'showGlyphRun' && op.glyphs[1] === .05);
  const origins = vertical.flatMap(({ glyphs }) =>
    Array.from({ length: glyphs.length / 7 }, (_, index) => glyphs.slice(index * 7 + 5, index * 7 + 7)));
  assert.deepEqual(origins, [[260, 232], [259, 183], [261, 119], [262.25, 55.5]]);
}

test('CID codes, vertical origins, CFF encodings and original font programs survive a text insertion', async () => {
  const bytes = sample(cidFixture), ast = parse(bytes), resolve = n => ast.model.resolve(ref(n));
  const fonts = { ttf: resolve(13).data, otf: resolve(17).data, cff: resolve(20).data };
  assert.deepEqual(bytes, buildCidFixture(fonts));
  const cmap = parsePdfToUnicodeCMap(resolve(14));
  assert.deepEqual(['41', '8101', '8102', '70', '71', '72', '8200'].map(hex => cmap.get(hex)),
    ['Ω', '字', '🚀', 'a', 'b', 'c', undefined]);
  const resource = await reader(cidFixture, ast).readFontResourceBuffer('pdf-font:15:0:OpenType');
  assert.deepEqual(resource.buffer, fonts.otf);
  const text = 'CID atlas saved';
  const { before, after, output } = await compareEdit(cidFixture, 'cid', () => ({
    operation: 'appendText', pageNumber: 1, x: 20, y: 21, fontSize: 8, text,
  }));
  for (let i = 4; i <= 20; ++i) assert.deepEqual(after.model.resolve(ref(i)), resolve(i));
  for (const [stage, frame, path] of [['source', before, join(fixtures, cidFixture)], ['reopened', after, output]]) {
    const view = await inspect(path, readFileSync(path));
    checkResources(view.fontResources);
    checkGlyphs(view.pages[0]);
    if (stage === 'reopened') assert.ok(view.pages[0].text.includes(text));
    for (const renderer of ['native', 'reference']) {
      const surface = frame[renderer], context = surface.getContext('2d');
      assert.deepEqual([surface.width, surface.height], [width, height]);
      assertCidPixels((x, y) => [...context.getImageData(x, y, 1, 1).data], renderer + ' ' + stage);
    }
  }
});

function metrics(program) {
  const tables = readPdfSfntTables(program), table = tag => pdfSfntTableSlice(program, tables, tag);
  const units = table('head').readUInt16BE(18), os = table('OS/2'), hhea = table('hhea');
  const scale = value => Math.round(value * 1000 / units);
  return {
    Leading: scale(hhea.readInt16BE(8)), AvgWidth: scale(os.readInt16BE(2)), MaxWidth: scale(hhea.readUInt16BE(10)),
    Style: dict({ Panose: { kind: 'hex-bytes', data: os.subarray(30, 42) } }),
  };
}

function buildOpenType(model) {
  const { FontFile2, ...descriptor } = model.resolve(ref(11)).entries;
  const program = decode(model.objects, model.resolve(FontFile2));
  const objects = [...model.objects.values()].map(({ objectNumber, generationNumber, value }) => {
    if (objectNumber === 11) value = dict({ ...descriptor, ...metrics(program), FontFile3: FontFile2 });
    if (objectNumber === FontFile2.objectNumber) value = pdfStream(program, { Subtype: name('OpenType') });
    return { ref: { kind: 'ref', objectNumber, generationNumber }, value };
  });
  return createPdfFile(objects, model.trailer.entries.Root, model.trailer.entries.Info, '1.7');
}

function verifyProgram(model) {
  const descriptor = model.resolve(ref(11)).entries;
  assert.equal(descriptor.FontFile2, undefined);
  const stream = model.resolve(descriptor.FontFile3);
  assert.equal(stream.dict.entries.Subtype.value, 'OpenType');
  const program = decode(model.objects, stream), expected = metrics(program);
  assert.equal(descriptor.Style.entries.Panose, expected.Style.entries.Panose.data.toString('latin1'));
  for (const key of ['Leading', 'AvgWidth', 'MaxWidth']) assert.equal(descriptor[key], expected[key]);
  return sha(program);
}

function glyphPixels({ native, reference }) {
  return [native, reference].map(surface => {
    const ctx = surface.getContext('2d');
    for (const [x, y] of [[39, 261], [60, 258], [112, 258], [273, 245], [275, 137]]) {
      const [r, g, b, a] = ctx.getImageData(x, surface.height - y, 1, 1).data;
      assert.ok(a > 245 && Math.max(r, g, b) < 85, JSON.stringify({ x, y, r, g, b, a }));
    }
    return sha(ctx.getImageData(28, surface.height - 268, 260, 135).data);
  });
}

test('OpenType metrics agree with the tables and preserve the TrueType reference glyphs', async () => {
  const ast = parse(sample(cidFixture));
  const generated = buildOpenType(ast.model);
  writeFileSync(join(out, 'generated-metrics.pdf'), generated);
  assert.deepEqual(Buffer.from(generated), sample(metricsFile));
  const original = await comparePage(join(fixtures, cidFixture), ast, 'truetype');
  const heading = 'Included CFF';
  const { before, after } = await compareEdit(metricsFile, 'metrics', ({ page }) => {
    const { editTarget: target } = page.textItems.find(item => item.text === 'OpenType CFF');
    assert.ok(target);
    return { operation: 'replaceText', pageNumber: 1, target, text: heading };
  });
  const program = verifyProgram(before.model);
  assert.equal(verifyProgram(after.model), program);
  assert.deepEqual(after.model.resolve(ref(11)), before.model.resolve(ref(11)));
  const glyphs = glyphPixels(original);
  assert.deepEqual(glyphPixels(before), glyphs);
  assert.deepEqual(glyphPixels(after), glyphs);
  assert.ok(after.page.textItems.some(item => item.text === heading));
  assert.notEqual(after.rendered.reference, before.rendered.reference);
  save('metrics-check', { program, glyphs, source: sha(generated), heading });
});
