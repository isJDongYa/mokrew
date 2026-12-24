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
import { writeFileSync } from 'node:fs';
import { join } from 'node:path';
import test from 'node:test';
import { fileURLToPath } from 'node:url';
import { packageFile } from '../document-check.mjs';
import { compareFileEdit } from './support/compare-render.mjs';
import { calibration } from './support/detector-fixtures.mjs';
import { checkedEdit } from './support/history.mjs';
import { engine, fixtures, out, sample, save, sha, verifier } from './support/runtime.mjs';

const { decodePdfEmbeddedStreamData: decode } = await engine('filters/pdfEmbeddedStreamData');
const { extractPdfAttachments, readPdfAttachmentResource } = await engine('document/pdfAttachmentStructure');
const independent = fileURLToPath(new URL('./support/detector-mask.py', import.meta.url));
const target = page => page.images.find(item => item.name === 'Detector')?.editTarget;
const directory = 'arlington-soft-mask-attachments/';
const manifest = JSON.parse(sample(directory + 'manifest.json'));
const authored = [calibration('1.4', false), calibration('2.0', false), calibration('2.0', true)];

function inspect(path, { model, page }, record, edited) {
  execFileSync(process.env.MOKREW_TEST_QPDF ?? packageFile('sand.process/qpdf/bin/qpdf'), ['--check', path], { timeout: 30000 });
  assert.ok(target(page));
  assert.equal(model.header.version, record.version);
  assert.equal(model.getPages().length, 1);
  const resources = model.getPages()[0].resources.entries;
  const image = model.resolve(model.resolve(resources.XObject).entries.Detector);
  const pointer = image.dict.entries.SMask, mask = model.resolve(pointer);
  const fields = mask.dict.entries;
  assert.equal(fields.ColorSpace.value, 'DeviceGray');
  assert.deepEqual(fields.Matte, record.matte);
  assert.deepEqual([fields.Width, fields.Height, fields.BitsPerComponent], [record.width, record.height, 8]);
  const metadata = model.resolve(fields.Metadata);
  assert.equal(metadata.dict.entries.Type.value, 'Metadata');
  assert.equal(metadata.dict.entries.Subtype.value, 'XML');
  assert.equal(sha(metadata.data), record.metadataSha256);
  assert.ok(metadata.data.includes(record.metadataTitle));
  const prefix = record.external ? 'F' : '';
  const filters = model.resolve(fields[prefix + 'Filter']);
  assert.deepEqual(filters.map(item => item.value), ['FlateDecode']);
  const params = model.resolve(fields[prefix + 'DecodeParms']);
  assert.equal(params.length, 1);
  assert.deepEqual(model.resolve(params[0]).entries, { Predictor: 2, Colors: 1, BitsPerComponent: 8, Columns: record.width });
  if (record.external) {
    assert.equal(mask.data.length, 0);
    const embedded = model.resolve(model.resolve(fields.F).entries.EF).entries;
    assert.equal(sha(model.resolve(embedded.F).data), record.storedSha256);
  } else {
    assert.equal(fields.F, undefined);
    assert.equal(sha(mask.data), record.storedSha256);
  }
  const values = decode(model.objects, mask);
  assert.equal(sha(values), record.alphaSha256);
  const decoded = execFileSync(verifier, [independent, path, JSON.stringify(record)], { timeout: 15000 });
  assert.deepEqual(Buffer.from(values), decoded);
  const attachments = extractPdfAttachments(model);
  if (record.attachedName) {
    assert.equal(attachments.length, 1);
    const [note] = attachments;
    assert.equal(note.filename, record.attachedName);
    assert.equal(note.association, 'Supplement');
    assert.equal(note.associations[0].scope, 'object');
    assert.equal(note.associations[0].ownerSubtype, 'Image');
    assert.equal(note.associations[0].ownerRef, pointer.objectNumber + ':' + pointer.generationNumber);
    assert.equal(sha(readPdfAttachmentResource(model, note.resourceId).bytes), record.noteSha256);
  } else assert.equal(attachments.length, 0);
  if (edited) {
    const states = model.resolve(resources.ExtGState).entries;
    assert.deepEqual(Object.values(states).map(state => model.resolve(state).entries.ca), [.5]);
  }
  return { alpha: sha(values), maskedRgb: sha(image.data), metadata: sha(metadata.data), attachments };
}

function probes(surface, record, opacity) {
  const context = surface.getContext('2d');
  const colors = record.alphaProfile.map((sample, index) => {
    const alpha = sample * opacity / 255;
    const expected = record.subject.map((value, i) => Math.round(value * alpha + record.background[i] * (1 - alpha)));
    const pixel = [...context.getImageData(60 + 76 * index, surface.height - 76, 1, 1).data].slice(0, 3);
    pixel.forEach((v, i) => assert.ok(Math.abs(v - expected[i]) <= 3, JSON.stringify({ pixel, index, expected })));
    return pixel;
  });
  assert.equal(new Set(colors.map(rgb => rgb.join(','))).size, 4);
  return colors;
}

async function verify(record, variant, path, input, inline) {
  const file = directory + record.filename, label = variant + '-' + record.filename.slice(0, -4);
  const { before, after, output } = await compareFileEdit({
    file, path, input, label,
    // Poppler reads the equivalent inline sample at the same edit stage for /F storage.
    equivalent: record.external ? actual => actual === path ? inline.path : inline.output : undefined,
    inspectImage(item) { assert.equal(item.mimeType, 'image/png') },
    edit(doc, frame) {
      checkedEdit(doc, { operation: 'setImageOpacity', imageName: 'Detector', target: target(frame.page), pageNumber: 1, opacity: .5 });
    },
  });
  const graph = inspect(path, before, record, false);
  assert.deepEqual(inspect(output, after, record, true), graph);
  const pixels = [];
  for (const key of ['native', 'reference']) {
    assert.notEqual(before.rendered[key], after.rendered[key]);
    pixels.push({ key, original: probes(before[key], record, 1), edited: probes(after[key], record, .5) });
  }
  const renders = [before.rendered, after.rendered];
  if (record.external) assert.deepEqual(renders, inline.renders);
  save(label + '-mask', { graph, pixels, renders, inlineReference: record.external });
  return { path, output, renders };
}

for (const version of ['1.4', '2.0']) {
  test('PDF ' + version + ' preserves detector alpha, matte and XMP across an opacity change', async () => {
    let archived, generated;
    for (const { bytes, record } of authored.filter(item => item.record.version === version)) {
      const { external } = record;
      const expected = manifest.find(row => row.version === version && row.external === external);
      const file = directory + record.filename, input = sample(file);
      assert.equal(sha(input), expected.sha256);
      assert.deepEqual(record, { ...expected, sha256: sha(bytes) });
      // The regenerated Creator is two bytes shorter. Require the corresponding exact offset.
      const offset = pdf => pdf.lastIndexOf('\nxref\n') + 1;
      const text = input.toString('latin1').replace('/Creator (Echo Ink test1)', '/Creator (mokrew test1)')
        .replace('startxref\n' + offset(input) + '\n', 'startxref\n' + offset(bytes) + '\n');
      assert.equal(offset(bytes), offset(input) - 2);
      assert.equal(bytes.toString('latin1'), text);
      const path = join(out, record.filename);
      writeFileSync(path, bytes);
      const a = await verify(expected, 'archive', join(fixtures, file), input, archived);
      const b = await verify(record, 'generated', path, bytes, generated);
      assert.deepEqual(a.renders, b.renders);
      if (!external) { archived = a; generated = b }
    }
  });
}

test('The generated detector manifest contains exactly the three source variants', () => {
  const records = authored.map(item => item.record);
  assert.deepEqual(records.map(row => row.filename), manifest.map(row => row.filename));
  assert.equal(new Set(records.map(row => row.alphaSha256)).size, 1);
  assert.equal(new Set(records.map(row => row.metadataSha256)).size, 1);
  save('manifest', records);
});
