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
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import test from 'node:test';
import { inflateSync } from 'node:zlib';
import { installed, packageFile } from '../document-check.mjs';
import { comparePage } from './support/compare-render.mjs';
import { checkedEdit } from './support/history.mjs';
import { rebuild, referenceSheet, tiff } from './support/printing-samples.mjs';
import { canvas, environmentBonds } from './support/raster.mjs';
import { compile, engine, out, parse, read, sample, save, sha } from './support/runtime.mjs';

const { createPdf2DocumentSession: open } = await engine('editing/pdfDocumentSession');
const { createPdfPreviewDocumentSourceFromAst: reader } = await engine('pdfEngine');
const { renderPdfPageToCanvas: paint } = await installed('document/dist/canvas/pdfCanvasDevice.js');
const folder = 'arlington-graphics-prepress/';
const { records } = JSON.parse(sample(folder + 'prepress-source.json'));
const colors = [[20, 120, 200], [227, 104, 37], [31, 156, 109], [166, 46, 104]];
const pixel = (surface, x, y) => [...surface.getContext('2d').getImageData(x, surface.height - y, 1, 1).data].slice(0, 3);
const close = (a, b, tolerance) => a.every((channel, i) => Math.abs(channel - b[i]) <= tolerance);

function points(surface, probes, tolerance = 8) {
  for (const [x, y, expected] of probes) {
    const observed = pixel(surface, x, y);
    assert.ok(close(observed, expected, tolerance), JSON.stringify({ x, y, expected, observed }));
  }
}

function verifySheet(bytes, generated) {
  const [image] = tiff.decode(bytes);
  tiff.decodeImage(bytes, image);
  assert.deepEqual([image.width, image.height, image.t282[0], image.t283[0], image.t296[0]], [240, 160, 300, 300, 2]);
  assert.deepEqual(image.t305, [(generated ? 'mokrew' : 'Echo Ink') + ' authored proof TIFF']);
  const rgba = tiff.toRGBA8(image);
  for (let y = 0; y < image.height; y++) {
    for (let x = 0; x < image.width; x++) {
      const expected = colors[Number(x >= 120) + 2 * Number(y >= 80)], index = (240 * y + x) * 4;
      if (rgba[index + 3] !== 255 || !expected.every((channel, i) => channel === rgba[index + i]))
        assert.fail('Unexpected TIFF pixel at ' + x + ', ' + y);
    }
  }
  return sha(rgba);
}

function verifyGraph(record, { model, page }, ast) {
  const sheet = model.getPages()[0], resources = sheet.resources.entries;
  const resolve = value => model.resolve(value);
  const image = name => resolve(resolve(resources.XObject).entries[name]);
  const drawn = type => assert.ok(page.renderOps.some(item => item.type === type));
  const key = record.witnesses[0];
  if (record.companion) {
    const fields = image('Proxy').dict.entries, bitmap = key === 'OPIVersion13';
    const opi = fields.OPI.entries[bitmap ? '1.3' : '2.0'].entries;
    assert.equal(fields.Subtype.value, bitmap ? 'Image' : 'Form');
    assert.equal(opi.Version, bitmap ? 1.3 : 2);
    assert.equal(bitmap ? opi.F : opi.F.entries.F, record.companion.filename);
    assert.deepEqual(opi.CropRect, [0, 0, 240, 160]);
    assert.equal(page.images.length, 1);
    if (bitmap) {
      assert.deepEqual(opi.Position, [42, 67, 42, 174, 338, 174, 338, 67]);
      assert.deepEqual(opi.ImageType, [3, 8]);
    } else {
      assert.deepEqual(opi.IncludedImageDimensions, [24, 16]);
      assert.equal(opi.Inks.value, 'full_color');
    }
  } else if (key === 'FontType3') {
    const font = resolve(resolve(resources.Font).entries.Letterpress).entries;
    assert.equal(font.Subtype.value, 'Type3');
    const details = resolve(font.FontDescriptor).entries;
    assert.equal(details.FontName.value, font.Name.value);
    assert.deepEqual([details.FontWeight, details.StemV, details.StemH], [700, 135, 110]);
    assert.equal(resolve(font.CharProcs.entries.H).data.toString().split('\n')[0], '750 0 0 0 650 730 d1');
    const spans = read(ast, { scope: 'text', page: 1 }).items.map(item => item.text);
    assert.equal(spans.filter(value => value === 'H').length, 1);
    assert.match(spans.join('\n'), /\nH\n/u);
  } else if (key === 'AnnotTrapNetwork') {
    const trap = resolve(sheet.dict.entries.Annots.at(-1)).entries;
    const active = resolve(trap.AP.entries.N.entries[trap.AS.value]);
    assert.equal(trap.Subtype.value, 'TrapNet');
    assert.equal(trap.F, 68);
    assert.equal(trap.LastModified, sheet.dict.entries.LastModified);
    assert.equal(active.dict.entries.PCM.value, 'DeviceRGB');
    assert.equal(active.dict.entries.DL, inflateSync(active.data).length);
    const { specialized } = page.annotations.find(item => item.subtype === 'TrapNet');
    assert.equal(specialized.processColorModel, 'DeviceRGB');
    assert.equal(specialized.styles, 'Neutral overlap along the carton colour boundary');
  } else if (key === 'XObjectImageMask') {
    const stencil = image('Stencil'), mask = resolve(image('Soft').dict.entries.SMask);
    assert.deepEqual([...inflateSync(stencil.data)], [15, 15, 255, 255]);
    assert.equal(stencil.dict.entries.ImageMask, true);
    assert.equal(stencil.dict.entries.DL, 4);
    assert.equal(mask.dict.entries.ImageMask, false);
    assert.equal(mask.dict.entries.Intent.value, 'RelativeColorimetric');
    assert.equal(mask.dict.entries.Name.value, 'AlphaWitness');
    assert.deepEqual([...inflateSync(mask.data)], [64, 192, 64, 192]);
    drawn('drawImageMask');
    drawn('drawImage');
  } else if (key === 'CalRGBDict') {
    const [space, values] = resolve(resources.ColorSpace).entries.DefaultRGB;
    assert.equal(space.value, 'CalRGB');
    assert.deepEqual(values.entries.BlackPoint, [.012, .013, .014]);
    const shading = resolve(image('Plot').dict.entries.Resources.entries.Shading.entries.Ramp);
    const fn = resolve(shading.entries.Function), { FunctionType, Order, DL } = fn.dict.entries;
    assert.deepEqual([FunctionType, Order, DL], [0, 1, 12]);
    assert.deepEqual([...inflateSync(fn.data)], [24, 148, 215, 31, 180, 165, 220, 130, 51, 180, 42, 64]);
    drawn('paintShading');
  } else {
    assert.equal(key, 'ICCBasedColorSpace');
    assert.equal(page.images.length, 8);
    for (const [row, space] of ['DeviceRGB', 'DeviceCMYK', 'ICCBased', 'Indexed'].entries()) for (const col of [0, 1]) {
      const { ColorSpace, SMask, Width, Height } = image('Matte' + row + col).dict.entries;
      assert.equal((Array.isArray(ColorSpace) ? ColorSpace[0] : ColorSpace).value, space);
      const mask = resolve(SMask).dict.entries;
      assert.deepEqual([mask.Width, mask.Height, mask.BitsPerComponent], [Width, Height, 8]);
      assert.deepEqual(mask.Decode, row === 1 ? [1, 0] : undefined);
      assert.equal(mask.Matte?.length, col ? [3, 4, 3, 1][row] : undefined);
    }
  }
}

function verifyPixels(record, { native, reference }) {
  for (const surface of [native, reference]) {
    if (record.companion) points(surface, [
      [100, 141, colors[0]], [260, 141, colors[1]], [100, 88, colors[2]], [260, 88, colors[3]],
    ]);
    else switch (record.witnesses[0]) {
      case 'FontType3': {
        const ink = [33, 115, 181];
        points(surface, [[79, 145, ink], [120, 114, ink], [119, 143, [255, 255, 255]], [153, 143, ink]]);
        break;
      }
      case 'AnnotTrapNetwork':
        points(surface, [[180, 110, [31, 156, 171]], [227, 110, [59, 28, 69]], [271, 110, [230, 117, 41]]]);
        break;
      case 'XObjectImageMask':
        points(surface, [[80, 133, [18, 150, 117]], [179, 133, [235, 235, 235]], [80, 82, [235, 235, 235]],
          [301, 127, [181, 199, 232]], [395, 127, [73, 126, 225]]], 12);
        break;
      case 'CalRGBDict': {
        const [r, g, b] = pixel(surface, 113, 110);
        const [left, mid, right] = [277, 340, 419].map(x => pixel(surface, x, 111));
        assert.ok(g > r + 60 && g > b + 40 && g > 160);
        assert.ok(left[2] > left[0] + 115 && right[0] > right[2] + 80 && mid[1] > mid[2] + 15);
        break;
      }
      case 'ICCBasedColorSpace':
        for (const [row, y] of [178, 135, 92, 49].entries()) {
          const xs = [66, 113, 160, 208], background = [235, 235, 235];
          const direct = xs.map(x => pixel(surface, x, y));
          assert.ok(close(direct[0], background, 5));
          assert.ok(!close(direct[2], background, 25) && !close(direct[1], direct[3], 22));
          // Poppler's direct ICC and palette swatches are the independent references for the native matte output.
          if (surface === native || row < 2) points(surface, xs.map((x, i) => [x + 224, y, direct[i]]), 7);
          if (surface === reference && row !== 1) points(native, xs.map((x, i) => [x + 224, y, direct[i]]), 5);
        }
        break;
      default: assert.fail(record.filename);
    }
  }
}

async function inspect(record, path, ast, stage) {
  execFileSync(packageFile('sand.process/qpdf/bin/qpdf'), ['--check', path], { timeout: 15000 });
  const result = await comparePage(path, ast, stage);
  assert.equal(result.model.header.version, record.version);
  if (record.witnesses[0] === 'AnnotTrapNetwork') {
    const { createCanvas, Image, DOMMatrix } = canvas;
    const browserRuntime = { window: { Image, DOMMatrix, DOMException }, document: { createElement: () => createCanvas(1, 1) } };
    const view = reader(path, ast, { environmentBonds, layers: { usage: 'Print' } });
    const { pages: [page], renderResources } = await view.createPreviewSnapshot(() => '', { pageLimit: 1 });
    const surface = createCanvas(1, 1);
    await paint({ canvas: surface, page, renderResources, scale: 1, browserRuntime });
    const png = surface.toBuffer('image/png');
    writeFileSync(join(out, stage + '-print.png'), png);
    result.rendered.print = sha(png);
    result.native = surface;
    result.page = page;
  }
  verifyGraph(record, result, ast);
  verifyPixels(record, result);
  return result;
}

function chart(surface) {
  const { width, height } = surface;
  return sha(surface.getContext('2d').getImageData(0, 0, width, height - 34).data);
}

async function roundtrip(record, bytes, generated) {
  const { filename, title, companion } = record;
  const stage = record.witnesses[0] + (generated ? '-generated' : '-archive');
  const folderOut = join(out, stage);
  mkdirSync(folderOut);
  const input = join(folderOut, filename), output = join(folderOut, 'edited.pdf');
  writeFileSync(input, bytes);
  let sheet, sheetHash;
  if (companion) {
    const data = generated ? referenceSheet() : sample(folder + companion.filename);
    if (!generated) assert.equal(sha(data), companion.sha256);
    sheet = join(folderOut, companion.filename);
    writeFileSync(sheet, data);
    sheetHash = verifySheet(data, generated);
  }
  const Title = 'Reopened - ' + title;
  const session = open(input, bytes, { environmentBonds });
  let before, saved;
  try {
    before = await inspect(record, input, session.ast(), stage);
    const edited = checkedEdit(session, { operation: 'setMetadata', values: { Title } });
    saved = Buffer.from(session.serialize());
    assert.deepEqual(saved, compile(edited));
  } finally { session.close() }
  assert.deepEqual(saved.subarray(0, bytes.length), bytes);
  writeFileSync(output, saved);
  const ast = parse(readFileSync(output));
  assert.deepEqual(compile(ast), saved);
  const after = await inspect(record, output, ast, stage + '-saved');
  const info = before.model.trailer.entries.Info;
  assert.equal(ast.model.resolve(ast.model.trailer.entries.Info).entries.Title, Title);
  for (const [key, original] of before.model.objects) {
    if (key !== info.objectNumber + ' ' + info.generationNumber) assert.deepEqual(after.model.objects.get(key).value, original.value);
  }
  assert.deepEqual(after.page.renderOps, before.page.renderOps);
  assert.deepEqual(after.rendered, before.rendered);
  assert.deepEqual(readFileSync(input), bytes);
  if (companion) assert.equal(verifySheet(readFileSync(sheet), generated), sheetHash);
  const panels = { native: chart(after.native), reference: chart(after.reference), sheetHash };
  save(stage, { sha: sha(bytes), saved: sha(saved), witnesses: record.witnesses, images: before.rendered, panels });
  return panels;
}

for (const record of records) test('Print resources survive an independent metadata edit in ' + record.filename, async () => {
  const file = folder + record.filename, source = sample(file), generated = rebuild(record);
  assert.equal(sha(source), record.sha256);
  const body = bytes => bytes.toString('latin1').split('\nxref\n')[0];
  // Only the author, TIFF software tag and footer spelling differ, including the accompanying stream byte count.
  const updated = body(source).replaceAll('Echo Ink authored', 'mokrew authored')
    .replace('Echo Ink PDF conformance', 'mokrew PDF conformance')
    .replace(/\/Length (\d+) >>\nstream\n1 g 0 0 504 276/u, (match, n) => match.replace(n, String(Number(n) - 2)));
  assert.equal(sha(body(generated)), sha(updated));
  const archive = await roundtrip(record, source, false);
  const built = await roundtrip(record, generated, true);
  assert.deepEqual(built, archive);
  assert.deepEqual(sample(file), source);
});
