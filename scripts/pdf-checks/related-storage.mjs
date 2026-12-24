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
import * as processes from 'node:child_process';
import * as files from 'node:fs';
import { join } from 'node:path';
import test from 'node:test';
import { installed, packageFile } from '../document-check.mjs';
import { compareFileEdit, comparePage } from './support/compare-render.mjs';
import { checkedEdit } from './support/history.mjs';
import { canvas, environmentBonds } from './support/raster.mjs';
import { associatedFile, code, dispatch, dispatchFile, routes, survey, template, units, unused } from './support/related-fixtures.mjs';
import { compile, engine, fixtures, out, parse, sample, save, sha } from './support/runtime.mjs';

const { create } = await installed('growth.document.pdf/dist/format.js');
const { createPdf2DocumentSession: open } = await engine('editing/pdfDocumentSession');
const { extractPdfAttachments, readPdfFileAttachmentBytes } = await engine('document/pdfAttachmentStructure');
const { applyPdfDocumentAstMutation: mutate } = await engine('document/pdfDocumentAst');
const { pdfRef: ref, pdfName: n, pdfDict: d } = await installed('document/dist/pdf/syntax/pdfObjectValues.js');
const qpdf = (...args) => processes.execFileSync(packageFile('sand.process/qpdf/bin/qpdf'), args, { timeout: 30000 });

function fixture(folder, manifestFile, build) {
  const manifest = JSON.parse(sample(folder + '/' + manifestFile));
  const file = folder + '/' + manifest.filename;
  const input = sample(file), authored = Buffer.from(build());
  assert.equal(sha(input), manifest.sha256);
  assert.deepEqual(authored, input);
  files.writeFileSync(join(out, manifest.filename), authored);
  const current = { ...manifest, sha256: sha(authored), version: parse(authored).model.header.version };
  assert.deepEqual(current, manifest);
  files.writeFileSync(join(out, manifestFile), JSON.stringify(current, null, 2) + '\n');
  return { manifest, file, input, path: join(fixtures, file) };
}

function inspectFork(doc, expected) {
  const { model } = doc.ast();
  assert.equal(model.header.version, '1.7');
  const [file] = extractPdfAttachments(model);
  assert.equal(file.filename, 'route04.txt');
  assert.equal(file.size, expected.length);
  assert.deepEqual(doc.readPreviewResource(file.resourceId).bytes, expected);
  const mac = file.macintosh;
  assert.deepEqual([mac.subtype, mac.creator], [code('TEXT'), code('ttxt')]);
  const pairs = file.relatedFiles.map(({ filename, variant, resourceId }) => {
    const resource = doc.readPreviewResource(resourceId);
    assert.equal(resource.mimeType, 'text/csv');
    assert.deepEqual(resource.bytes, routes[filename]);
    return [variant, filename];
  });
  assert.deepEqual(pairs.toSorted(), ['F', 'UF'].flatMap(v => Object.keys(routes).map(file => [v, file])).sort());
  const fork = doc.readPreviewResource(mac.resourceForkId).bytes;
  const data = fork.readUInt32BE(0), map = fork.readUInt32BE(4);
  const types = map + fork.readUInt16BE(map + 24);
  const index = types + fork.readUInt16BE(types + 8);
  assert.deepEqual(fork.subarray(0, 16), fork.subarray(map, map + 16));
  assert.equal(fork.toString('ascii', types + 2, types + 6), 'TEXT');
  assert.equal(fork.readInt16BE(index), 128);
  assert.deepEqual(fork.subarray(data + 4, data + 4 + fork.readUInt32BE(data)), template);
  return { id: file.id, pairs, fork: sha(fork) };
}

test('Replacing the dispatch preserves Macintosh TEXT resource 128 and both related-file arrays', async () => {
  const source = fixture('arlington-authored-mac-files', 'manifest.json', dispatchFile);
  const revised = Buffer.from('Dispatch board, route 04, 10:00\n');
  const text = 'Revised departure 10:00';
  let expected;
  const { before, after, output } = await compareFileEdit({ ...source, label: 'dispatch', edit(doc) {
    expected = inspectFork(doc, dispatch);
    checkedEdit(doc, { operation: 'updateAttachment', attachmentId: expected.id, dataBase64: revised.toString('base64') });
    checkedEdit(doc, { operation: 'appendText', pageNumber: 1, x: 30, y: 61, fontSize: 12, text });
  } });
  qpdf('--check', output);
  const saved = open(output, files.readFileSync(output), { environmentBonds });
  try {
    assert.deepEqual(inspectFork(saved, revised), expected);
  } finally { saved.close() }
  for (const frame of [before, after]) {
    const line = frame.page.textItems.map(run => run.text).join(' ');
    assert.match(line, /Archive dispatch board/u);
    assert.equal(line.includes(text), frame === after);
    for (const side of ['native', 'poppler']) {
      const name = 'dispatch-' + (frame === after ? 'saved-' : 'input-') + side + '.png';
      assert.ok(files.statSync(join(out, name)).size > 4000);
    }
  }
  for (const key of ['native', 'reference']) assert.notEqual(after.rendered[key], before.rendered[key]);
  save('dispatch-files', expected);
});

function checkPixel(surface) {
  const x = Math.round(surface.width * .75), y = Math.round(surface.height * .2);
  assert.deepEqual([...surface.getContext('2d').getImageData(x, y, 1, 1).data], [43, 74, 110, 255]);
}

test('Associated file and units resolve embedded storage and enforce document access on both resources', async t => {
  const { manifest, input, path } = fixture('arlington-associated-file-storage', 'associated-file-storage-source.json', associatedFile);
  const { refs } = manifest;
  const ast = parse(input), { model } = ast;
  assert.equal(model.header.version, manifest.version);
  const spec = model.resolve(ref(refs.associated)).entries;
  assert.equal(spec.RF.entries.UF.kind, 'ref');
  assert.deepEqual(readPdfFileAttachmentBytes(model, ref(refs.associated)).bytes, survey.data);
  const driver = create({ context: async () => canvas }, files, processes);
  t.after(() => driver.release());
  const start = (id, bytes, extra) => driver.open({ id, name: manifest.filename, bytes, path,
    history: [], cursor: 0, cleanCursor: 0, ...extra });
  const project = id => driver.project(id, { page: 1 });
  async function inspect(id, description = 'Depth samples collected from the harbor') {
    const { attachments } = await project(id);
    assert.equal(attachments.length, 1);
    const [file] = attachments;
    assert.equal(file.association, 'Data');
    assert.equal(file.associations[0].scope, 'document');
    assert.equal(file.description, description);
    assert.equal(file.size, survey.data.length);
    assert.equal(file.relatedFiles.length, 1);
    for (const [item, expected] of [[file, survey], [file.relatedFiles[0], units]]) {
      assert.equal(item.filename, expected.file);
      const resource = await driver.asset(id, item.resourceId);
      assert.equal(resource.mimeType, expected.type);
      assert.deepEqual(resource.bytes, expected.data);
    }
    return file;
  }

  await start('original', input);
  const item = await inspect('original'), description = 'Harbor survey read and checked against the datum';
  assert.equal(driver.apply('original', { operation: 'updateAttachment', attachmentId: item.id, description }).changed, true);
  await inspect('original', description);
  assert.equal(driver.undo('original'), true);
  await inspect('original');
  assert.equal(driver.redo('original'), true);
  const bytes = Buffer.from(await driver.serialize('original', false));
  assert.deepEqual(bytes.subarray(0, input.length), input);
  const output = join(out, 'associated-saved.pdf');
  files.writeFileSync(output, bytes);
  qpdf('--check', output);
  const saved = files.readFileSync(output);
  await start('saved', saved, { path: output });
  await inspect('saved', description);
  const result = parse(saved);
  assert.deepEqual(compile(result), saved);
  for (const key of ['main', 'related']) {
    const pointer = ref(refs[key]);
    const stored = model.resolve(pointer);
    assert.deepEqual(stored.data, unused);
    assert.deepEqual(result.model.resolve(pointer), stored);
  }
  assert.deepEqual(result.model.resolve(ref(refs.associated)).entries.RF, spec.RF);

  const directory = join(out, 'relative');
  files.mkdirSync(directory, { recursive: true });
  files.writeFileSync(join(out, 'outside.csv'), 'This sibling file must stay outside the PDF.');
  for (const [id, F] of [
    ['relative', '../outside.csv'],
    ['url', d({ Type: n('Filespec'), FS: n('URL'), F: 'https://example.invalid/outside.csv' })],
  ]) {
    const pointer = ref(refs.main), stored = model.resolve(pointer);
    const value = { ...stored, dict: d({ ...stored.dict.entries, F }) };
    const invalid = compile(mutate(ast, { objects: [{ ref: pointer, value }] }));
    await start(id, invalid, { path: join(directory, manifest.filename) });
    await assert.rejects(driver.asset(id, item.resourceId), /附件引用已过期/u);
    const [current] = (await project(id)).attachments;
    await assert.rejects(driver.asset(id, current.resourceId), /has no embedded data/u);
  }

  const protectedPath = join(out, 'survey-no-copy.pdf');
  const reader = 'fixture-survey-reader', owner = 'fixture-survey-owner';
  qpdf('--encrypt', reader, owner, '256', '--extract=n', '--', path, protectedPath);
  const restricted = files.readFileSync(protectedPath);
  await start('reader', restricted, { path: protectedPath, password: reader });
  const limited = await project('reader');
  assert.equal(limited.pdfAccess.copy, false);
  for (const file of [item, limited.attachments[0]]) {
    await assert.rejects(driver.asset('reader', file.resourceId), /权限/u);
    await assert.rejects(driver.asset('reader', file.relatedFiles[0].resourceId), /权限/u);
  }
  await start('owner', restricted, { path: protectedPath, password: owner });
  assert.equal((await project('owner')).pdfAccess.copy, true);
  await inspect('owner');

  const before = await comparePage(path, ast, 'survey-input');
  const after = await comparePage(output, result, 'survey-saved');
  assert.deepEqual(after.rendered, before.rendered);
  checkPixel(after.native);
  checkPixel(after.reference);
  const painted = await driver.render('saved', 1, AbortSignal.timeout(8000));
  files.writeFileSync(join(out, 'workbench.png'), painted.bytes);
  const image = await canvas.loadImage(painted.bytes), surface = canvas.createCanvas(image.width, image.height);
  surface.getContext('2d').drawImage(image, 0, 0);
  checkPixel(surface);
  assert.deepEqual(files.readFileSync(path), input);
  save('survey', { source: sha(input), saved: sha(saved), attachment: sha(survey.data), related: sha(units.data), page: after.rendered });
});
