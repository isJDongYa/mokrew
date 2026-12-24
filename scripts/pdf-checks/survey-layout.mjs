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
import { buildSurvey } from './support/survey-fixtures.mjs';
import { checkedEdit } from './support/history.mjs';
import { canvas, environmentBonds, paintPage } from './support/raster.mjs';
import { compile, engine, fixtures, out, parse, sample, save, sha } from './support/runtime.mjs';

const { createPdf2DocumentSession: open } = await engine('editing/pdfDocumentSession');
const { readPdfDocumentBuffer: inspect } = await engine('pdfEngine');
const { decodePdfTextString } = await installed('document/dist/pdf/syntax/pdfTextString.js');
const { extractPdfLogicalStructure } = await engine('document/pdfLogicalStructure');
const folder = 'arlington-layout-navigation';
const { records, standards } = JSON.parse(sample(folder + '/layout-navigation-source.json'));
const generated = join(out, 'generated');
const qpdf = packageFile('sand.process/qpdf/bin/qpdf');
const group = id => 'ocg:' + id + ':0';
const object = (model, number) => model.objects.get(number + ' 0').value;
const description = 'Completed handover checklist';
const title = 'Archived blueprint form';

function tagged({ model }, { cell, first, second, line }, view, changed) {
  const style = object(model, cell).entries.A.entries;
  assert.deepEqual(style.BackgroundColor, [.82, .91, .94]);
  for (const key of ['BorderStyle', 'TBorderStyle']) assert.equal(style[key].value, 'Solid');
  for (const key of ['Padding', 'TPadding']) assert.deepEqual(style[key], [8, 8, 8, 8]);
  const row = object(model, line).entries;
  assert.equal(row.PhoneticAlphabet.value, 'ipa');
  assert.equal(decodePdfTextString(row.Phoneme), 'nɔːθ bɜːθ');
  assert.equal(model.resolve(row.A.entries.NS).entries.NS, 'https://example.invalid/harbor-survey/attributes');
  const continuation = object(model, second).entries;
  assert.equal(continuation.Ref[0].objectNumber, first);
  assert.equal(continuation.A.entries.ContinuedFrom, object(model, first).entries.ID);
  assert.equal(continuation.A.entries.ContinuedList, true);
  const associated = model.resolve(continuation.AF[0]).entries;
  assert.equal(associated.AFRelationship.value, 'Data');
  assert.equal(model.resolve(associated.EF.entries.F).data.toString(), 'task,status\narchive depth checks,complete\n');
  const { elements } = extractPdfLogicalStructure(model);
  const heading = elements.find(item => item.type === 'H1');
  assert.equal(heading.alternateDescription, changed ? description : undefined);
  assert.ok(elements.some(item => item.type === 'TH' && item.attributes[0].values.BlockAlign === 'Middle'));
  assert.match(view.pages[0].text, /Archive depth checks/u);
  return { operation: 'setStructureElement', elementId: heading.id, alternateDescription: description };
}

function layers({ model }, refs, view, changed, authored) {
  const { defaultConfig } = view.optionalContent;
  assert.deepEqual(defaultConfig.locked, [group(refs.baseline)]);
  const raw = model.resolve(model.catalog.entries.OCProperties).entries.D.entries;
  assert.equal(raw.Creator, authored ? 'mokrew survey archive' : 'Echo Ink survey archive');
  assert.equal(raw.Intent.value, 'View');
  const expr = object(model, refs.ve).entries;
  assert.equal(expr.P.value, 'AnyOn');
  assert.equal(expr.VE[0].value, 'And');
  assert.equal(expr.VE[2][0].value, 'Not');
  assert.equal(defaultConfig.on.includes(group(refs.annotated)), changed);
  return { operation: 'setOptionalContentGroupVisibility', groupId: group(refs.annotated), visible: true };
}

function rotated({ model }, { form }, view, changed) {
  assert.equal(model.resolve(model.catalog.entries.Pages).entries.Rotate, 90);
  assert.equal(model.getPages()[0].rotation, 90);
  assert.equal(model.getPages()[0].dict.entries.Trans.entries.Dm.value, 'V');
  const { viewArea, viewClip, printArea, printClip } = view.viewerPreferences;
  assert.deepEqual([viewArea, viewClip, printArea, printClip], ['CropBox', 'ArtBox', 'TrimBox', changed ? 'ArtBox' : 'BleedBox']);
  const { dict: { entries }, data } = object(model, form);
  assert.equal(entries.DL, inflateSync(data).length);
  assert.equal(entries.DecodeParms.entries.Predictor, 1);
  assert.equal(entries.LastModified, model.resolve(entries.PieceInfo.entries.Echo_Survey).entries.LastModified);
  assert.match(model.resolve(entries.Metadata).data.toString(), /Painted harbor inset/u);
  return { operation: 'setViewerPreferences', printClip: 'ArtBox' };
}

function blueprint({ model }, { form }, view, changed) {
  assert.deepEqual(object(model, form).dict.entries.XUID, [1000000, 1906, 713]);
  if (changed) assert.equal(view.documentInfo.Title, title);
  return { operation: 'setMetadata', values: { Title: title } };
}

const probes = new Map([
  [tagged, () => [[300, 95, [209, 232, 240]], [34, 96, [41, 125, 148]]]],
  [layers, changed => [[382, 155, [38, 130, 176]], [382, 207, changed ? [227, 237, 245] : [33, 150, 87]]]],
  [rotated, () => [61, 263].map(y => [108, y, [48, 143, 176]])],
  [blueprint, () => [[241, 157, [46, 133, 166]]]],
]);
const checks = new Map([
  ['pdf-survey-qualified-layout-v20.pdf', tagged], ['pdf-survey-layer-membership-v17.pdf', layers],
  ['pdf-survey-rotated-layout-v17.pdf', rotated], ['pdf-survey-legacy-form-identity-v12.pdf', blueprint],
]);

async function verifyImage(path, ast, check, changed, stage) {
  const { canvas: native } = await paintPage(path, ast, 1, 1);
  const png = execFileSync(process.env.MOKREW_TEST_PDFTOPPM ?? 'pdftoppm',
    ['-r', '72', '-cropbox', '-f', '1', '-l', '1', '-singlefile', '-png', path], { timeout: 30000 });
  const image = await canvas.loadImage(png), reference = canvas.createCanvas(image.width, image.height);
  reference.getContext('2d').drawImage(image, 0, 0);
  for (const surface of [native, reference]) {
    if (check === rotated) assert.deepEqual([surface.width, surface.height], [284, 448]);
    for (const [x, y, expected] of probes.get(check)(changed)) {
      const pixel = [...surface.getContext('2d').getImageData(x, y, 1, 1).data];
      assert.ok(expected.every((channel, i) => Math.abs(channel - pixel[i]) <= 8), JSON.stringify({ stage, x, y, expected, pixel }));
    }
  }
  const rendered = native.toBuffer('image/png');
  writeFileSync(join(out, stage + '-native.png'), rendered);
  writeFileSync(join(out, stage + '-poppler.png'), png);
  return { native: sha(rendered), reference: sha(png) };
}

async function verifyCopy(record, authored) {
  const { filename, refs, version } = record;
  const path = join(authored ? generated : join(fixtures, folder), filename);
  const input = authored ? readFileSync(path) : sample(folder + '/' + filename);
  assert.equal(sha(input), record.sha256);
  const check = checks.get(filename), label = (authored ? 'generated-' : 'archive-') + filename.slice(0, -4);
  const doc = open(path, input, { environmentBonds });
  const initial = doc.ast();
  let command, saved;
  try {
    assert.equal(initial.source.headerVersion, version);
    command = check(initial, refs, await inspect(path, input, { environmentBonds }), false, authored);
    if (check === layers) {
      assert.throws(() => doc.apply({ ...command, groupId: group(refs.baseline), visible: false }), /locked/u);
      assert.strictEqual(doc.ast(), initial);
    }
    const edited = checkedEdit(doc, command);
    saved = Buffer.from(doc.save());
    assert.deepEqual(saved, Buffer.from(compile(edited)));
  } finally { doc.close() }
  assert.deepEqual(saved.subarray(0, input.length), input);
  const output = join(out, label + '-saved.pdf');
  writeFileSync(output, saved);
  const syntax = execFileSync(qpdf, ['--check', output], { encoding: 'utf8', timeout: 30000 });
  const reopened = parse(readFileSync(output));
  assert.equal(reopened.source.headerVersion, version);
  check(reopened, refs, await inspect(output, saved, { environmentBonds }), true, authored);
  for (const key of ['cell', 'first', 'second', 'line', 'form', 'any', 've']) {
    if (refs[key]) assert.deepEqual(object(reopened.model, refs[key]), object(initial.model, refs[key]));
  }
  const before = await verifyImage(path, initial, check, false, label + '-before');
  const after = await verifyImage(output, reopened, check, true, label + '-after');
  for (const key of ['native', 'reference']) assert.equal(before[key] !== after[key], check === layers);
  assert.deepEqual(readFileSync(path), input);
  save(label, { filename, version, operation: command.operation, input: sha(input), output: sha(saved), before, after, syntax });
  return { before, after };
}

assert.deepEqual(records.map(item => item.filename).sort(), [...checks.keys()].sort());
mkdirSync(generated, { recursive: true });
const authored = records.map(record => {
  const built = buildSurvey(record);
  assert.deepEqual(built.record.refs, record.refs);
  writeFileSync(join(generated, record.filename), built.bytes);
  return built.record;
});
writeFileSync(join(generated, 'layout-navigation-source.json'), JSON.stringify({ records: authored, standards }, null, 2));

for (const [index, record] of records.entries()) test(record.filename, async () => {
  const archive = await verifyCopy(record, false);
  assert.deepEqual(await verifyCopy(authored[index], true), archive);
});
