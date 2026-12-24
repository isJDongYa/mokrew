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
import { fileURLToPath } from 'node:url';
import { installed, packageFile } from '../document-check.mjs';
import { associatedFiles, folderTree } from './support/collection-fixtures.mjs';
import { comparePage } from './support/compare-render.mjs';
import { canvas } from './support/raster.mjs';
import { compile, engine, fixtures, out, parse, sample, save, sha, verifier } from './support/runtime.mjs';

const { create } = await installed('growth.document.pdf/dist/format.js');
const { collectPdfAttachmentContexts } = await engine('document/pdfAttachmentStructure');
const { decodePdfTextString: decode } = await installed('document/dist/pdf/syntax/pdfTextString.js');
const { applyPdfDocumentAstMutation: mutate } = await engine('document/pdfDocumentAst');
const independent = fileURLToPath(new URL('./support/collection-pixels.py', import.meta.url));
const pixel = (surface, x, y) => [...surface.getContext('2d').getImageData(x, y, 1, 1).data];
const fields = row => Object.fromEntries(row.collectionFields.map(({ key, value }) => [key, value]));
const entries = data => Object.entries(data).map(([key, value]) => ({ key, value }));
const thumbnail = (attachmentId, dataBase64) => ({ operation: 'setAttachmentThumbnail', attachmentId, dataBase64 });

function color(actual, expected, tolerance = 0) {
  assert.equal(actual.length, expected.length);
  expected.forEach((value, i) => assert.ok(Math.abs(value - actual[i]) <= tolerance, JSON.stringify({ actual, expected })));
}

function swatch(w, h, left, right) {
  const image = canvas.createCanvas(w, h), ink = image.getContext('2d');
  ink.fillStyle = left;
  ink.fillRect(0, 0, right ? w / 2 : w, h);
  if (right) {
    ink.fillStyle = right;
    ink.fillRect(w / 2, 0, w / 2, h);
  }
  return image.toBuffer('image/png').toString('base64');
}

async function picture(session, row, width, height) {
  const resource = await session.asset(row.thumbnailResourceId);
  assert.equal(resource.mimeType, 'image/png');
  const image = await canvas.loadImage(resource.bytes);
  assert.deepEqual([image.width, image.height], [width, height]);
  const surface = canvas.createCanvas(width, height);
  surface.getContext('2d').drawImage(image, 0, 0);
  files.writeFileSync(join(out, session.id + '-thumbnail.png'), resource.bytes);
  return { bytes: resource.bytes, at: x => pixel(surface, x, 4) };
}

async function editor(t, id, path, bytes) {
  const driver = create({ context: async () => canvas }, files, processes);
  await driver.open({ id, name: id + '.pdf', path, bytes, history: [], cursor: 0, cleanCursor: 0 });
  t.after(() => driver.close(id));
  const view = () => driver.project(id, { page: 1 });
  const asset = key => driver.asset(id, key);
  return {
    id, view, asset,
    async data(key) { return (await asset(key)).bytes },
    reject(edit, message) { assert.throws(() => driver.apply(id, edit), message) },
    change(edit) { assert.equal(driver.apply(id, edit).changed, true) },
    async history(key, previous) {
      assert.equal(driver.undo(id), true);
      assert.deepEqual((await asset(key)).bytes, previous);
      assert.equal(driver.redo(id), true);
    },
    async serialize() { return Buffer.from(await driver.serialize(id, false)) },
  };
}

async function editFiles(session) {
  const { attachments: [first, other] } = await session.view();
  assert.equal(first.association, 'Data');
  assert.equal(first.contentType, 'text/csv');
  assert.equal(first.filename, 'berth-a.csv');
  assert.deepEqual(first.collectionFields.map(field => field.key), ['Station', 'Priority', 'Inspected', 'Serial', 'Lot']);
  assert.deepEqual(Object.values(fields(first)), ['South berth', 6, 'D:20251006', 'Station 17', '4']);
  assert.equal(first.collectionFields[3].editable, false);
  assert.equal(first.collectionFields[4].prefix, 'B-');
  const original = await picture(session, first, 40, 24);
  color(original.at(4), [33, 71, 121, 255]);
  color(original.at(32), [238, 165, 61, 255]);
  assert.deepEqual(await session.data(other.thumbnailResourceId), original.bytes);
  const content = await session.data(first.resourceId);
  assert.equal(content.toString(), 'station,reading\nA,6\n');
  const values = data => ({ operation: 'setAttachmentCollectionValues', attachmentId: first.id, values: entries(data) });
  session.reject(values({ Serial: 'read-only' }), /不可编辑/u);
  session.reject(values({ Priority: '9' }), /有限的数字/u);
  session.reject(values({ Inspected: '2026-02-30' }), /集合日期无效/u);
  session.reject(thumbnail('unknown', 'AQ=='), /没有可编辑/u);
  session.reject(thumbnail(first.id, 'AQ=='), /有效的 PNG/u);
  assert.deepEqual((await session.view()).attachments[0], first);
  session.change(values({ Station: '北码头', Priority: 9.25, Inspected: '2026-02-05', Lot: '8' }));
  session.change(thumbnail(first.id, swatch(18, 12, '#298561', 'rgba(119,33,79,.5)')));
  await session.history(first.thumbnailResourceId, original.bytes);

  return async (saved, ast, t, path) => {
    const { attachments: [a, b] } = await saved.view();
    assert.deepEqual(Object.values(fields(a)), ['北码头', 9.25, 'D:20260205', 'Station 17', '8']);
    assert.equal(a.collectionFields[4].prefix, 'B-');
    assert.deepEqual(b.collectionFields, other.collectionFields);
    assert.deepEqual(await saved.data(b.thumbnailResourceId), original.bytes);
    assert.deepEqual(await saved.data(a.resourceId), content);
    const image = await picture(saved, a, 18, 12);
    color(image.at(4), [41, 133, 97, 255]);
    color(image.at(14), [187, 144, 167, 255], 2);
    const { model } = ast;
    assert.equal(model.catalog.entries.AF[0].objectNumber, 5);
    const [current, sibling] = collectPdfAttachmentContexts(model).map(item => item.fileSpec.entries);
    for (const key of ['CI', 'Thumb']) {
      assert.equal(current[key].kind, 'ref');
      assert.notEqual(current[key].objectNumber, sibling[key].objectNumber);
    }
    assert.equal(decode(model.resolve(current.CI).entries.Station), '北码头');
    const stream = model.resolve(current.Thumb);
    assert.equal(stream.dict.entries.Width, 18);
    assert.equal(stream.dict.entries.SMask, undefined);
    saved.change(thumbnail(a.id, null));
    const external = mutate(ast, { objects: [{ ref: current.Thumb, value: {
      ...stream, dict: { ...stream.dict, entries: { ...stream.dict.entries, F: 'external.png' } },
    } }] });
    const blocked = await editor(t, saved.id + '-external', path, compile(external));
    for (const doc of [saved, blocked]) {
      assert.equal((await doc.view()).attachments[0].thumbnailResourceId, undefined);
      assert.equal(await doc.asset(a.thumbnailResourceId), undefined);
    }
  };
}

async function editFolders(session) {
  const { catalogResources: { collection }, attachments: [file] } = await session.view();
  assert.equal(collection.navigator.selected, 'Tree');
  assert.deepEqual(collection.folders.map(({ id, parentId, name }) => [id, parentId, name]),
    [[0, undefined, 'Harbor survey'], [1, 0, 'Near channel'], [2, 0, 'Far channel']]);
  const [, near, far] = collection.folders;
  assert.deepEqual(fields(near), { Team: 'Crew one', Reading: 7 });
  assert.deepEqual(fields(far), { Team: 'Crew two', Reading: 12 });
  assert.equal(file.filename, 'soundings.csv');
  assert.equal(file.collectionFolderId, near.id);
  assert.equal(file.associations, undefined);
  const original = await picture(session, near, 32, 16);
  color(original.at(4), [12, 110, 95, 255]);
  color(original.at(28), [205, 146, 47, 255]);
  for (const row of [far, file]) assert.deepEqual(await session.data(row.thumbnailResourceId), original.bytes);
  const csv = await session.data(file.resourceId);
  assert.equal(csv.toString(), 'channel,depth\n1,7\n');
  const values = (data, folderId = near.id) => ({ operation: 'setCollectionFolderValues', folderId, values: entries(data) });
  session.reject(values({ Private: 'hidden change' }), /不可编辑/u);
  session.reject(values({ Team: 'No folder' }, 99), /有效的 PDF 集合文件夹/u);
  assert.deepEqual((await session.view()).catalogResources.collection, collection);
  session.change(values({ Team: '近岸小组' }));
  session.change(values({ Reading: 11 }));
  session.change({ operation: 'setCollectionFolderThumbnail', folderId: near.id, dataBase64: swatch(20, 10, '#d73b77') });
  session.change(thumbnail(file.id, null));
  await session.history(file.thumbnailResourceId, original.bytes);

  return async (saved, { model }) => {
    const data = await saved.view();
    const [, a, b] = data.catalogResources.collection.folders;
    assert.deepEqual(fields(a), { Team: '近岸小组', Reading: 11 });
    assert.deepEqual(b.collectionFields, far.collectionFields);
    color((await picture(saved, a, 20, 10)).at(4), [215, 59, 119, 255]);
    assert.deepEqual(await saved.data(b.thumbnailResourceId), original.bytes);
    assert.equal(data.attachments[0].thumbnailResourceId, undefined);
    assert.equal(await saved.asset(file.thumbnailResourceId), undefined);
    await assert.rejects(() => saved.data(file.resourceId), /附件引用已过期/u);
    const reopened = data.attachments.find(item => item.filename === file.filename);
    assert.ok(reopened && reopened.resourceId !== file.resourceId);
    assert.deepEqual(await saved.data(reopened.resourceId), csv);
    const root = model.resolve(model.catalog.entries.Collection).entries.Folders;
    const left = model.resolve(model.resolve(root).entries.Child).entries;
    const right = model.resolve(left.Next).entries;
    for (const side of [left, right]) assert.deepEqual(side.Parent, root);
    assert.equal(left.CI.kind, 'dict');
    assert.equal(decode(left.CI.entries.Team), '近岸小组');
    assert.equal(decode(left.CI.entries.Private), 'ignored');
    assert.equal(left.Thumb.kind, 'ref');
    assert.notEqual(left.Thumb.objectNumber, right.Thumb.objectNumber);
  };
}

function matchObjects(source, generated) {
  assert.deepEqual([...generated.objectNodes.keys()], [...source.objectNodes.keys()]);
  for (const [key, { value }] of source.objectNodes) {
    const actual = generated.objectNodes.get(key).value;
    if (value.kind === 'stream') {
      assert.equal(actual.kind, 'stream');
      assert.deepEqual(actual.dict, value.dict);
      assert.deepEqual(actual.data, value.data);
    } else assert.deepEqual(actual, value);
  }
}

for (const [kind, build, edit, rgba] of [
  ['associated-file', associatedFiles, editFiles, [33, 71, 120, 255]],
  ['collection-folder', folderTree, editFolders, [13, 110, 94, 255]],
]) test('Editing a shared ' + kind + ' thumbnail isolates its metadata and pixels', async t => {
  const file = 'arlington-' + kind + '-presentation/pdf20-' + kind + '-presentation.pdf';
  const source = sample(file), generated = build();
  const rebuilt = join(out, kind + '-generated.pdf');
  files.writeFileSync(rebuilt, generated);
  matchObjects(parse(source), parse(generated));
  let archive;
  for (const [variant, path, input] of [['archive', join(fixtures, file), source], ['generated', rebuilt, generated]]) {
    const label = kind + '-' + variant;
    const session = await editor(t, label, path, input);
    const ast = parse(input);
    const before = await comparePage(path, ast, label + '-input');
    color(pixel(before.reference, 40, 60), rgba, kind === 'associated-file' ? 0 : 2);
    if (archive) assert.deepEqual(before.rendered, archive);
    else archive = before.rendered;
    const validate = await edit(session);
    const bytes = await session.serialize();
    assert.deepEqual(bytes.subarray(0, input.length), input);
    const output = join(out, label + '-saved.pdf');
    files.writeFileSync(output, bytes);
    const reopened = files.readFileSync(output);
    const result = parse(reopened);
    for (const [name, tree, data] of [[path, ast, input], [output, result, reopened]]) {
      assert.equal(tree.model.header.version, '2.0');
      assert.deepEqual(compile(tree), data);
      assert.deepEqual(tree.diagnostics, []);
      processes.execFileSync(packageFile('sand.process/qpdf/bin/qpdf'), ['--check', name], { timeout: 30000 });
    }
    const saved = await editor(t, label + '-saved', output, reopened);
    await validate(saved, result, t, output);
    const after = await comparePage(output, result, label + '-saved');
    assert.deepEqual(after.rendered, before.rendered);
    processes.execFileSync(verifier, [independent, path, output], { timeout: 30000 });
    assert.deepEqual(files.readFileSync(path), input);
    save(label, { file, source: sha(input), result: sha(bytes), before: before.rendered, after: after.rendered });
  }
});
