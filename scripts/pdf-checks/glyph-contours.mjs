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
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import test from 'node:test';
import { installed } from '../document-check.mjs';
import * as fallback from '../pdf-font-fallback-fixture.mjs';
import * as hits from '../pdf-glyph-hit-fixture.mjs';
import * as atlas from '../pdf-text-operator-fixture.mjs';
import { compareEdit, compareFileEdit, comparePage } from './support/compare-render.mjs';
import { checkedEdit } from './support/history.mjs';
import { canvas, environmentBonds } from './support/raster.mjs';
import { engine, fixtures, out, parse, sample, save, sha, verifier } from './support/runtime.mjs';

const { createPdfPreviewDocumentSourceFromAst: reader, readPdfDocumentBuffer: inspect } = await engine('pdfEngine');
const { pdfRef: ref } = await installed('document/dist/pdf/syntax/pdfObjectValues.js');
const { pdfGlyphAt, pdfGlyphHitGeometry } = await installed('growth.document.pdf/dist/ui/pdf-glyph-hit.js');
const replace = (target, text) => ({ operation: 'replaceText', pageNumber: 1, target, text });

function unchanged({ before, after }, from, to) {
  for (let i = from; i <= to; ++i) assert.deepEqual(after.model.resolve(ref(i)), before.model.resolve(ref(i)));
}

function forEachImage({ native, reference }, { width, height }, check) {
  for (const image of [native, reference]) {
    assert.deepEqual([image.width, image.height], [width, height]);
    check(image.getContext('2d'), image === native);
  }
}

function ink(ctx, [x, y, right, top], eligible) {
  const { data } = ctx.getImageData(x, fallback.height - top, right - x, top - y);
  let count = 0;
  for (let i = 0; i < data.length; i += 4) if (eligible(data[i], data[i + 1], data[i + 2], data[i + 3])) count++;
  return count;
}

test('The substitute stays searchable, visibly skewed and distinct from standard fonts after an edit', async () => {
  const file = fallback.fallbackFixture, input = sample(file), text = 'MISSING TOOT';
  assert.deepEqual(input, fallback.buildFallbackFixture());
  async function verify(ast, frame, expected) {
    const source = reader(file, ast, { environmentBonds });
    const view = await source.createPreviewSnapshot(), items = view.pages[0].textItems;
    const item = items.find(row => row.text === expected);
    assert.equal(item.fontSource, 'system-substitute');
    assert.equal(item.glyphOutlineStatus, 'rendered');
    assert.deepEqual(item.fontSubstitution, { requestedName: fallback.requestedFamily, substituteName: 'Arial Bold Italic' });
    assert.deepEqual([item.x, item.y, Math.round(item.width * 100)], [31, 176, 17568]);
    assert.ok(items.some(row => row.text === 'Standard font control' && row.fontSource === 'standard-font'));
    const [match] = source.readTextPages('missing');
    assert.equal(match.page, 1);
    assert.equal(match.source, undefined);
    assert.ok(match.text.includes(expected));
    const reason = view.conformance.diagnostics.find(row => row.code === 'pdf-font.system-substitution');
    assert.equal(reason.pageNumber, 1);
    assert.match(reason.message, /EchoAbsentFixture-SansBoldItalic.+Arial Bold Italic/u);
    forEachImage(frame, fallback, ctx => {
      assert.ok(ink(ctx, fallback.fallbackInk, (r, g, b, a) => r < 100 && g < 100 && b < 100 && a === 255) > 400);
      assert.ok(ink(ctx, fallback.skewInk, (r, g, b, a) => r < 100 && r < g && g < b && a === 255) > 400);
    });
    return item.editTarget;
  }
  const result = await compareFileEdit({ file, path: join(fixtures, file), label: 'substitute', input,
    async edit(doc, before) {
      const target = await verify(doc.ast(), before, fallback.fallbackText);
      checkedEdit(doc, replace(target, text));
    },
  });
  unchanged(result, 5, 10);
  assert.notDeepEqual(result.before.model.resolve(ref(4)).data, result.after.model.resolve(ref(4)).data);
  await verify(parse(readFileSync(result.output)), result.after, text);
});

test('Type 3 and embedded glyph contours drive hit testing, including misses inside counters', async t => {
  const previous = globalThis.Path2D;
  globalThis.Path2D = canvas.Path2D;
  t.after(() => {
    if (previous === undefined) delete globalThis.Path2D;
    else globalThis.Path2D = previous;
  });
  const file = hits.glyphHitFixture, input = sample(file);
  assert.deepEqual(input, hits.buildGlyphHitFixture(parse(input).model.resolve(ref(7)).data));
  async function verify(ast, frame, saved) {
    const source = reader(file, ast, { environmentBonds });
    const plain = await source.createPreviewSnapshot();
    assert.ok(plain.pages[0].textItems.every(row => !row.glyphHitShapes));
    const view = await source.createPreviewSnapshot(undefined, { textHitGeometry: true });
    const items = view.pages[0].textItems, type3 = items.find(item => item.fontName === 'Stencil');
    assert.equal(type3.text, saved ? 'B' : 'AB');
    const tester = canvas.createCanvas(1, 1).getContext('2d');
    for (const { font, x, y, glyph, color } of hits.expectedHits) {
      const stencil = font === 'Stencil', removed = saved && stencil && glyph === 1;
      // The remaining B fills the counter that used to belong to A.
      const filled = saved && stencil && glyph === -1;
      const run = stencil ? type3 : items.find(item => item.fontSource === 'embedded');
      const shapes = pdfGlyphHitGeometry(run.glyphHitShapes);
      assert.ok(shapes?.length);
      assert.equal(pdfGlyphAt(tester, shapes, x, y)?.start ?? -1, removed ? -1 : filled ? 0 : glyph);
      const expected = removed ? [255, 255, 255] : filled ? [46, 97, 163] : color;
      forEachImage(frame, hits, ctx => {
        const pixel = [...ctx.getImageData(Math.round(x), Math.round(hits.height - y), 1, 1).data];
        assert.ok(pixel[3] === 255 && expected.every((n, i) => Math.abs(n - pixel[i]) <= 13),
          JSON.stringify({ font, x, y, pixel, expected }));
      });
    }
    return type3.editTarget;
  }
  const result = await compareFileEdit({ file, path: join(fixtures, file), label: 'contours', input,
    async edit(doc, before) {
      const initial = doc.ast(), target = await verify(initial, before, false);
      assert.throws(() => doc.apply(replace(target, 'Z')), /CharProc|cannot encode/u);
      assert.strictEqual(doc.ast(), initial);
      checkedEdit(doc, replace(target, 'B'));
    },
  });
  unchanged(result, 5, 10);
  await verify(parse(readFileSync(result.output)), result.after, true);
});

function inspectOperators(pages, model) {
  const [modes, positions] = pages;
  for (const page of pages) {
    const count = type => page.renderOps.filter(command => command.type === type).length;
    assert.equal(count('beginText'), count('endText'));
    for (const entry of page.operations.filter(row => row.operator !== 'd0' && row.operator !== 'd1')) {
      assert.equal(typeof entry.sourceSpan.start, 'number');
      assert.equal(typeof entry.sourceSpan.end, 'number');
    }
  }
  assert.deepEqual(modes.operations.filter(op => op.operator === 'Tr').map(op => op.operands[0]), [0, 1, 2, 3, 4, 5, 6, 7]);
  for (const mode of [4, 5, 6, 7]) {
    assert.equal(modes.renderOps.filter(op => op.type === 'showGlyphRun' && op.renderingMode === mode).length, 2);
  }
  const metrics = positions.operations.filter(op => ['d0', 'd1'].includes(op.operator));
  assert.deepEqual(metrics.map(op => [op.operator, op.operands, op.scope.resources.at(-1)?.objectNumber]),
    Array.from({ length: 2 }, () => [['d0', [600, 0], 11], ['d1', [640, 0, 102, 100, 535, 610], 12]]).flat());
  for (const operator of ['Tc', 'Tw', 'Tz', 'TL', 'Tf', 'Ts', 'Td', 'TD', 'Tm', 'T*', 'Tj', 'TJ', "'", '"']) {
    assert.ok(positions.operations.some(op => op.operator === operator), operator);
  }
  const commands = model.resolve(ref(6)).data;
  const arrays = positions.textItems.filter(({ contentSource: source }) =>
    commands.subarray(source.start, source.end).toString() === '[(A) -450 (B)] TJ');
  assert.deepEqual(arrays.map(({ text, contentSource }) => [text, contentSource.streamReference, contentSource.textOperandIndex]),
    [['A', [6, 0], 0], ['B', [6, 0], 1]]);
}

test('All eight text rendering modes, Type 3 metrics and separate TJ operands survive an edit', async () => {
  const file = atlas.textFixture, bytes = sample(file), text = 'TEXT ATLAS VERIFIED';
  const font = parse(bytes).model.resolve(ref(9)).data;
  assert.deepEqual(bytes, atlas.buildTextFixture(font));
  assert.equal(sha(font), '657b00ed36a31ed52a96a126398baa8e05a416892ea20d43fc41d62c6a5134c2');
  const result = await compareEdit(file, 'operators', () => ({
    operation: 'appendText', pageNumber: 1, x: 26, y: 23, fontSize: 9, text,
  }));
  unchanged(result, 5, 13);
  for (const [stage, frame, path] of [['source', result.before, join(fixtures, file)], ['saved', result.after, result.output]]) {
    const input = readFileSync(path), { pages } = await inspect(path, input);
    assert.equal(pages.length, 2);
    assert.deepEqual(pages.flatMap(page => page.diagnostics), []);
    inspectOperators(pages, frame.model);
    if (stage === 'saved') assert.ok(pages[0].text.includes(text));
    const second = await comparePage(path, parse(input), 'operators-p2-' + stage, undefined, 2);
    for (const [index, page] of [frame, second].entries()) {
      forEachImage(page, atlas, (ctx, native) => atlas.assertTextAtlasPixels(
        (x, y) => [...ctx.getImageData(x, y, 1, 1).data], index, stage + ' page ' + (index + 1), native));
    }
  }
});

function type1Program(path, label) {
  const program = join(out, label + '.bin');
  const data = execFileSync(verifier, ['-c', [
    'import hashlib, json, pathlib, sys',
    'from pypdf import PdfReader',
    'fonts = PdfReader(sys.argv[1], strict=True).pages[0]["/Resources"]["/Font"]',
    'items = (ref.get_object() for ref in fonts.values())',
    'font = next(f for f in items if "/FontDescriptor" in f and "/FontFile" in f["/FontDescriptor"])',
    'program = font["/FontDescriptor"]["/FontFile"]',
    'raw = program.get_data()',
    'pathlib.Path(sys.argv[2]).write_bytes(raw)',
    'print(json.dumps(dict(font=font["/BaseFont"], subtype=font["/Subtype"], sha256=hashlib.sha256(raw).hexdigest(),',
    '    lengths=[int(program["/Length" + str(i)]) for i in (1, 2, 3)])))',
  ].join('\n'), path, program], { encoding: 'utf8', timeout: 30000 });
  const header = JSON.parse(data), bytes = readFileSync(program);
  assert.equal(sha(bytes), header.sha256);
  save(label, header);
  return { header, bytes };
}

test('Type 1 outlines, program bytes and painting survive changes to the catalog language', async () => {
  const { parsePdfType1 } = await engine('font/pdfType1');
  const { inspectSelectedPdfProfile } = await engine('document/pdfSelectedProfileInspection');
  const file = 'pdf-63-legacy-type1-outline-font.pdf', source = join(fixtures, file);
  const original = type1Program(source, 'type1-source'), { header, bytes } = original;
  assert.equal(header.font, '/DarkGardenMK');
  assert.equal(header.subtype, '/Type1');
  assert.equal(bytes.length, header.lengths.reduce((sum, n) => sum + n, 0));
  const font = parsePdfType1(bytes, ...header.lengths.slice(0, 2));
  assert.ok(font);
  assert.ok(font.glyphPath(font.glyphIndexForGlyphName('T')).some(command => command.type === 'curveTo'));
  assert.deepEqual(font.glyphPath(font.glyphIndexForGlyphName('space')), []);
  const { before, after, output } = await compareEdit(file, 'type1', () => ({
    operation: 'setCatalogMetadata', language: 'en-GB',
  }));
  async function painting(path, { model }) {
    const view = await inspect(path, readFileSync(path), { pageLimit: 1, textGeometry: true });
    const { renderOps, textItems } = view.pages[0];
    assert.deepEqual(textItems.slice(0, 2).map(item => [item.text, item.fontSource, item.glyphOutlineStatus]), [
      ['TYPE ONE', 'embedded', 'rendered'], ['Harbor Glyphs', 'embedded', 'rendered'],
    ]);
    const runs = renderOps.filter(op => op.type === 'showGlyphRun');
    assert.deepEqual(runs.slice(0, 2).map(op => op.glyphs.length / 7), [7, 12]);
    const profile = await inspectSelectedPdfProfile(model, 'PDF/A-4');
    assert.ok(profile.fonts.some(item => item.name.includes('DarkGarden') && item.embedded));
    return renderOps;
  }
  assert.deepEqual(await painting(output, after), await painting(source, before));
  assert.deepEqual(type1Program(output, 'type1-reopened'), original);
  assert.deepEqual(after.rendered, before.rendered);
});
