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
import { execFileSync, spawnSync } from 'node:child_process';
import { readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import test from 'node:test';
import { fileURLToPath } from 'node:url';
import { installed, packageFile } from '../document-check.mjs';
import { compareFileEdit } from './support/compare-render.mjs';
import { faxChart } from './support/fax-fixture.mjs';
import { checkedEdit } from './support/history.mjs';
import { canvas } from './support/raster.mjs';
import { compile, engine, fixtures, out, parse, sample, save, sha, verifier } from './support/runtime.mjs';

const { decodePdfStreamData: decode } = await engine('filters/pdfFilters');
const { applyPdfDocumentAstMutation: mutate } = await engine('document/pdfDocumentAst');
const { pdfDict: dict } = await installed('document/dist/pdf/syntax/pdfObjectValues.js');
const tiff = fileURLToPath(new URL('./support/fax-strip.py', import.meta.url));
const directory = 'arlington-fax-rows/';
const manifest = JSON.parse(sample(directory + 'manifest.json'));
const { width, height, background, swatches } = manifest;
const recovery = swatches.find(item => item.name === 'Recovered');
const resources = model => model.getPages()[0].resources.entries;
const images = model => model.resolve(resources(model).XObject).entries;
const target = page => page.images.find(item => item.name === 'Aligned')?.editTarget;

function testFlags(model) {
  function withOptions(name, options, Height = name === 'Framed' ? undefined : height) {
    const stream = model.resolve(images(model)[name]), fields = stream.dict.entries;
    const DecodeParms = dict({ ...fields.DecodeParms.entries, ...options });
    return decode(stream.data, dict({ ...fields, Height, DecodeParms }));
  }
  assert.equal(withOptions('Framed', { EndOfBlock: false }).length, 8);
  assert.equal(withOptions('Framed', { EndOfLine: false }).length, 32);
  assert.throws(() => withOptions('Aligned', { EndOfLine: true }), /end-of-line marker/u);
  assert.throws(() => withOptions('Aligned', { EndOfBlock: true }), /CCITT Fax/u);
  assert.throws(() => withOptions('Recovered', { DamagedRowsBeforeError: 1 }), /CCITT Fax/u);
  let wrong;
  try {
    wrong = withOptions('Aligned', { EncodedByteAlign: false });
  } catch (error) {
    assert.match(error.message, /CCITT Fax/u);
    return;
  }
  assert.notEqual(sha(wrong), swatches.find(item => item.name === 'Aligned').expectedSha256);
}

function checkStreams(model, edited) {
  assert.equal(model.header.version, '2.0');
  assert.equal(model.getPages().length, 1);
  if (edited) {
    const states = model.resolve(resources(model).ExtGState).entries;
    assert.deepEqual(Object.values(states).map(state => model.resolve(state).entries.ca), [.5]);
  }
  testFlags(model);
  return swatches.map(row => {
    const { dict: fields, data } = model.resolve(images(model)[row.name]);
    assert.equal(fields.entries.Filter.value, 'CCITTFaxDecode');
    assert.deepEqual(fields.entries.DecodeParms.entries, row.parms);
    assert.equal(sha(data), row.streamSha256);
    const actual = decode(data, fields);
    assert.deepEqual(actual, Buffer.from(row.rows, 'hex'));
    assert.equal(sha(actual), row.expectedSha256);
    const input = row.repairedStream ? Buffer.from(row.repairedStream, 'hex') : data;
    const args = [tiff, String(width), String(height), String(row.tiffCompression)];
    assert.deepEqual(execFileSync(verifier, args, { input, timeout: 15000 }), actual);
    return { id: row.name, stream: sha(data), decoded: sha(actual) };
  });
}

function scan(surface, edited, direct = false) {
  const context = surface.getContext('2d'), samples = {};
  for (const row of swatches) {
    const alpha = row.name === 'Aligned' && edited ? .5 : 1;
    const raw = Buffer.from(row.rows, 'hex');
    samples[row.name] = [...raw].map((gray, i) => {
      const x = row.x + (i % (width / 8) + .5) * row.widthInPage / (width / 8);
      const y = surface.height - row.y - row.heightInPage + (Math.floor(i / (width / 8)) + .5) * row.heightInPage / height;
      const rgb = [...context.getImageData(x, y, 1, 1).data].slice(0, 3);
      if (!(direct && row.repairedStream)) {
        const expected = background.map(v => Math.round(v * (1 - alpha) + gray * alpha));
        rgb.forEach((v, channel) => assert.ok(Math.abs(v - expected[channel]) <= 2,
          JSON.stringify({ name: row.name, x, y, rgb, expected })));
      }
      return rgb;
    });
  }
  return samples;
}

function equivalent(path, _model, label) {
  // The editor and native renderer always receive the damaged rows.
  const ast = parse(readFileSync(path)), ref = images(ast.model).Recovered;
  const value = { ...ast.model.resolve(ref), data: Buffer.from(recovery.repairedStream, 'hex') };
  const output = join(out, label + '-recovery.pdf');
  writeFileSync(output, compile(mutate(ast, { objects: [{ ref, value }] })));
  return output;
}

async function observe(path, frame, label, edited) {
  execFileSync(packageFile('sand.process/qpdf/bin/qpdf'), ['--check', path], { timeout: 30000 });
  assert.ok(target(frame.page));
  const decoded = checkStreams(frame.model, edited);
  const native = scan(frame.native, edited), repaired = scan(frame.reference, edited);
  const direct = spawnSync(process.env.MOKREW_TEST_PDFTOPPM ?? 'pdftoppm',
    ['-r', '72', '-singlefile', '-png', path], { timeout: 30000, maxBuffer: 16000000 });
  assert.equal(direct.status, 0, direct.stderr?.toString());
  writeFileSync(join(out, label + '-direct.png'), direct.stdout);
  const image = await canvas.loadImage(direct.stdout), surface = canvas.createCanvas(image.width, image.height);
  surface.getContext('2d').drawImage(image, 0, 0);
  const original = scan(surface, edited, true);
  const matched = original.Recovered.every((rgb, i) => rgb.every((v, j) => Math.abs(v - native.Recovered[i][j]) <= 2));
  save(label, { decoded, native, repaired, original, directRecoveryMatched: matched, diagnostics: direct.stderr.toString() });
  return { decoded, direct: sha(direct.stdout) };
}

const { bytes, manifest: authored } = faxChart();
const file = directory + manifest.filename, source = sample(file);
const generated = join(out, manifest.filename);
test('Native chart generation reproduces the CCITT streams and all row parameters', () => {
  assert.equal(sha(source), manifest.sha256);
  assert.deepEqual(authored, { ...manifest, sha256: sha(bytes) });
  const old = parse(source), current = parse(bytes);
  assert.equal(old.model.resolve(old.model.trailer.entries.Info).entries.Creator, 'Echo Ink test1');
  assert.equal(current.model.resolve(current.model.trailer.entries.Info).entries.Creator, 'mokrew test1');
  // Creator is the last object. Its string length also changes startxref.
  const offset = pdf => pdf.lastIndexOf('\nxref\n') + 1;
  const expected = source.toString('latin1').replace('/Creator (Echo Ink test1)', '/Creator (mokrew test1)')
    .replace('startxref\n' + offset(source) + '\n', 'startxref\n' + offset(bytes) + '\n');
  assert.equal(offset(bytes), offset(source) - 2);
  assert.equal(bytes.toString('latin1'), expected);
});

for (const [variant, path, input] of [['archive', join(fixtures, file), source], ['generated', generated, bytes]]) {
  test(variant + ' uses row markers and repair limits before and after an aligned image opacity edit', async () => {
    if (variant === 'generated') {
      writeFileSync(path, input);
      save('manifest', authored);
    }
    const { before, after, output } = await compareFileEdit({ file, path, input, label: variant, equivalent,
      inspectImage(resource) { assert.equal(resource.mimeType, 'image/png') },
      edit(doc, frame) {
        checkedEdit(doc, { operation: 'setImageOpacity', pageNumber: 1, imageName: 'Aligned',
          target: target(frame.page), opacity: .5 });
      },
    });
    const a = await observe(path, before, variant + '-before', false);
    const b = await observe(output, after, variant + '-after', true);
    assert.deepEqual(a.decoded, b.decoded);
    assert.notEqual(a.direct, b.direct);
    assert.notEqual(before.rendered.native, after.rendered.native);
    assert.notEqual(before.rendered.reference, after.rendered.reference);
  });
}
