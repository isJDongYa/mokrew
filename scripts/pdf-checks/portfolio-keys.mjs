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
import { compareFileEdit, comparePage } from './support/compare-render.mjs';
import { checkedEdit } from './support/history.mjs';
import { collection, dates, names, portfolio, withDates } from './support/portfolio-fixtures.mjs';
import { environmentBonds } from './support/raster.mjs';
import { compile, engine, fixtures, out, parse, sample, save, sha } from './support/runtime.mjs';

const { readPdfDocumentModel: inspect } = await engine('pdfEngine');
const { applyPdfDocumentAstMutation: mutate } = await engine('document/pdfDocumentAst');
const { decodePdfTextString: decode } = await installed('document/dist/pdf/syntax/pdfTextString.js');
const { createPdf2DocumentSession: open } = await engine('editing/pdfDocumentSession');
const qpdf = (path, command) => execFileSync(packageFile('sand.process/qpdf/bin/qpdf'), [command, path], { timeout: 30000 });
const keys = model => names(model).filter((_, i) => i % 2 === 0).map(decode);
const folder = 'arlington-authored/';
const chart = '潮汐测绘.pdf', notes = 'Verified Readings.txt';
const updated = Buffer.from('Tide observations\n2026-11-27: checked midday reading 3.6 m.\n');
const description = 'Verified harbor bathymetry chart';
const original = JSON.parse(sample(folder + 'portfolio-expected.json'));
const generated = portfolio();
const source = folder + 'portfolio-collection-views.pdf';
const direct = 'arlington-collection-dates/portfolio-collection-dates.pdf';

function checkSurvey(archive, authored) {
  const pdf = path => parse(qpdf(path, '--show-attachment=<1>Survey.pdf'));
  const original = pdf(archive), generated = pdf(authored);
  assert.deepEqual([...generated.objectNodes.keys()], [...original.objectNodes.keys()]);
  for (const [key, { value }] of original.objectNodes) {
    const candidate = generated.objectNodes.get(key).value;
    if (value.kind === 'stream') {
      assert.deepEqual(candidate.dict, value.dict);
      assert.deepEqual(candidate.data, value.data);
    } else if (value.entries?.Producer) {
      assert.equal(value.entries.Producer, 'Echo Ink synthetic Arlington witness');
      assert.deepEqual(candidate.entries, { ...value.entries, Producer: 'mokrew synthetic Arlington witness' });
    } else assert.deepEqual(candidate, value);
  }
  assert.equal(generated.model.trailer.entries.ID.length, 2);
}

function checkDisplay(model, view, expected, dated, indirect) {
  const table = view.catalogResources.collection;
  assert.equal(table.view, 'D');
  assert.equal(table.initialDocument, keys(model)[0]);
  assert.deepEqual(table.fields.map(item => [item.key, item.name]), [
    ['Name', 'File'], ['Subject', 'Subject'], ['Series', 'Sequence'], ...(dated ? [['Reviewed', 'Review date']] : []),
  ]);
  const current = collection(model);
  if (dated) assert.equal(model.resolve(current.Schema).entries.Reviewed.entries.Subtype.value, 'D');
  const root = model.resolve(current.Folders).entries, left = model.resolve(root.Child).entries;
  const right = model.resolve(left.Next).entries;
  assert.deepEqual([root, left, right].map(item => [item.ID, item.Name]),
    [[0, 'Harbor station'], [1, 'Survey'], [2, 'Readings']]);
  assert.equal(view.attachments.length, 2);
  return view.attachments.map((file, i) => {
    const ci = model.resolve(names(model)[2 * i + 1]).entries.CI;
    const item = model.resolve(ci).entries, { label, prefix, sequence } = expected[i];
    assert.equal(ci.kind, indirect ? 'ref' : 'dict');
    assert.equal(file.collectionFolderId, sequence);
    assert.deepEqual([item.Subject.entries.D, item.Subject.entries.P, item.Series], [label, prefix, sequence]);
    if (dated) assert.deepEqual([item.Reviewed.entries.P, item.Reviewed.entries.D], ['Reviewed ', dates[i]]);
    const values = file.collectionFields.map(field => field.value);
    const wanted = [label, sequence, ...(dated ? [dates[i]] : [])];
    assert.deepEqual(values, indirect ? wanted : wanted.map(() => undefined));
    if (dated && indirect) assert.equal(file.collectionFields.at(-1).prefix, 'Reviewed ');
    return { ci: ci.kind, raw: wanted, projected: values };
  });
}

function header(frame, expected) {
  assert.equal(frame.page.pageNumber, 1);
  assert.match(frame.page.textItems.map(item => item.text).join(' '), expected);
  const [r, g, b, alpha] = frame.native.getContext('2d').getImageData(6, 10, 1, 1).data;
  assert.ok(alpha === 255 && r < g && g < b && b < 90);
}

async function reopen(path, validate) {
  const doc = open(path, readFileSync(path), { environmentBonds });
  try {
    const { model } = doc.ast();
    await validate(doc, model, await inspect(path, model, { environmentBonds }));
  } finally { doc.close() }
}

async function rename(input, dated, indirect, expected) {
  const { file, path, label } = input;
  let survey, initial;
  const { output, before, after } = await compareFileEdit({ ...input, async edit(doc, frame) {
    const { model } = frame;
    const view = await inspect(path, model, { environmentBonds });
    assert.deepEqual(keys(model), ['<1>Survey.pdf', '<2>Notes.txt']);
    initial = checkDisplay(model, view, expected, dated, indirect);
    const [first, second] = view.attachments;
    assert.deepEqual([first.filename, second.filename], ['Survey.pdf', 'Notes.txt']);
    survey = doc.readPreviewResource(first.resourceId).bytes;
    assert.deepEqual(survey, qpdf(path, '--show-attachment=<1>Survey.pdf'));
    assert.equal(sha(survey), expected[0].sha256);
    const readings = doc.readPreviewResource(second.resourceId).bytes;
    assert.equal(sha(readings), expected[1].sha256);
    assert.match(readings.toString(), /midday reading 3\.4 m/u);
    checkedEdit(doc, { operation: 'updateAttachment', attachmentId: first.id, filename: chart, description });
    assert.equal(decode(collection(doc.ast().model).D), '<1>' + chart);
    checkedEdit(doc, { operation: 'updateAttachment', attachmentId: second.id, filename: notes,
      dataBase64: updated.toString('base64') });
  } });
  header(before, /Harbor field portfolio/u);
  assert.deepEqual(before.rendered, after.rendered);
  await reopen(output, async (doc, model, view) => {
    const [first, second] = view.attachments;
    assert.deepEqual([first.filename, first.description, second.filename], [chart, description, notes]);
    assert.deepEqual(doc.readPreviewResource(first.resourceId).bytes, survey);
    assert.deepEqual(doc.readPreviewResource(second.resourceId).bytes, updated);
    assert.deepEqual(keys(model), ['<1>' + chart, '<2>' + notes]);
    const { D, ...rest } = collection(model);
    const { D: previous, ...prior } = collection(before.model);
    assert.equal(decode(previous), '<1>Survey.pdf');
    assert.equal(D, names(model)[0]);
    assert.deepEqual(rest, prior);
    assert.deepEqual(checkDisplay(model, view, expected, dated, indirect), initial);
    for (const i of [1, 3]) {
      assert.deepEqual(model.resolve(names(model)[i]).entries.CI, before.model.resolve(names(before.model)[i]).entries.CI);
    }
  });
  qpdf(output, '--check');
  assert.deepEqual(qpdf(output, '--show-attachment=<1>' + chart), survey);
  assert.deepEqual(qpdf(output, '--show-attachment=<2>' + notes), updated);
  const nested = join(out, label + '-survey.pdf');
  writeFileSync(nested, survey);
  const picture = await comparePage(nested, parse(survey), label + '-survey');
  header(picture, /Survey map/u);
  save(label + '-values', { file, initial, subject: sha(survey), cover: before.rendered, nested: picture.rendered });
  return { cover: before.rendered, nested: picture.rendered };
}

function changeCatalog(bytes, flat) {
  const ast = parse(bytes), { model } = ast;
  const { Collection, ...entries } = model.catalog.entries;
  assert.ok(Collection);
  if (flat) {
    const { Folders, ...fields } = collection(model);
    assert.ok(Folders);
    entries.Collection = { kind: 'dict', entries: fields };
  }
  const value = { kind: 'dict', entries };
  return compile(mutate(ast, { objects: [{ ref: model.trailer.entries.Root, value }] }));
}

async function checkKeys(base, flat) {
  const label = base.label + (flat ? '-flat' : '-ordinary');
  const input = changeCatalog(base.input, flat), path = join(out, label + '.pdf');
  writeFileSync(path, input);
  const { after, before } = await compareFileEdit({ file: base.file, path, label, input, async edit(doc, frame) {
    const { attachments } = await inspect(path, frame.model, { environmentBonds });
    checkedEdit(doc, { operation: 'updateAttachment', attachmentId: attachments[0].id, filename: 'Chart.pdf' });
  } });
  assert.deepEqual(after.rendered, before.rendered);
  const { model } = after;
  if (flat) {
    assert.equal(model.catalog.entries.Collection.kind, 'dict');
    assert.equal(decode(collection(model).D), 'Chart.pdf');
    assert.deepEqual(keys(model), ['<2>Notes.txt', 'Chart.pdf']);
  } else {
    assert.equal(model.catalog.entries.Collection, undefined);
    assert.deepEqual(keys(model), ['Chart.pdf', '<2>Notes.txt']);
    assert.equal(model.resolve(names(model)[1]).entries.F, 'Chart.pdf');
  }
}

async function checkDeletion(base) {
  const { before, after, output } = await compareFileEdit({ ...base, label: base.label + '-delete', async edit(doc, frame) {
    const { attachments: [first, second] } = await inspect(base.path, frame.model, { environmentBonds });
    checkedEdit(doc, { operation: 'deleteAttachment', attachmentId: second.id });
    assert.equal(decode(collection(doc.ast().model).D), '<1>Survey.pdf');
    assert.equal(doc.undo(), true);
    checkedEdit(doc, { operation: 'deleteAttachment', attachmentId: first.id });
  } });
  assert.deepEqual(before.rendered, after.rendered);
  await reopen(output, (doc, model, view) => {
    assert.equal(collection(model).D, undefined);
    assert.equal(view.catalogResources.collection.initialDocument, undefined);
    assert.deepEqual(keys(model), ['<2>Notes.txt']);
    assert.equal(sha(doc.readPreviewResource(view.attachments[0].resourceId).bytes), original[1].sha256);
  });
  qpdf(output, '--check');
  assert.match(qpdf(output, '--list-attachments').toString(), /^<2>Notes\.txt -> \d+,0\s*$/u);
}

for (const dated of [false, true]) {
  const file = dated ? direct : source, label = dated ? 'dates' : 'views';
  const archived = { label, file, input: sample(file), path: join(fixtures, file) };
  test(label + ' keeps folder keys, metadata, attachment bytes and both pages through two edits', async () => {
    const expected = generated.expected;
    if (dated) assert.deepEqual(withDates(sample(source), false), archived.input);
    else {
      save('portfolio-expected', expected);
      const { sha256: oldDigest, ...oldFields } = original[0];
      const { sha256: newDigest, ...newFields } = expected[0];
      assert.deepEqual(newFields, oldFields);
      assert.notEqual(oldDigest, newDigest);
      assert.deepEqual(expected[1], original[1]);
    }
    const path = join(out, label + '-generated.pdf');
    const input = dated ? withDates(generated.bytes, true) : generated.bytes;
    writeFileSync(path, input);
    checkSurvey(archived.path, path);
    const a = await rename(archived, dated, !dated, original);
    const b = await rename({ path, label: label + '-generated', input, file }, dated, true, expected);
    assert.deepEqual(a, b);
  });
  test(label + ' keeps the other opaque key in a plain PDF', () => checkKeys(archived, false));
  test(label + ' binds the direct default to the renamed key in a collection without folders', () => checkKeys(archived, true));
  test(label + ' drops only the missing default after deletion', () => checkDeletion(archived));
}
