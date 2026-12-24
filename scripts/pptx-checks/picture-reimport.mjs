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
import { test } from 'node:test';
import { crc32, inflateSync } from 'node:zlib';
import { installed } from '../document-check.mjs';
import { decks, session } from './support/deck.mjs';
import { archiveModes, rejectEdit } from './support/native-edits.mjs';

const { read, output } = decks('picture-reimport');
const { createPptxDocumentSession: open } = await session();
const { editPptxAstPictureSources } = await installed('growth.document.pptx/dist/engine/pptxRuntime/editor/pictureSources.js');
const { readOoxmlArchive: unpack } = await installed('document/dist/opc/opc/package.js');
const name = 'pptx-80-native-picture-processing.pptx';
const input = read(name);
const original = unpack(input);
const part = 'ppt/media/background-inspection.png';
const imageName = 'pptx-80-background-inspection.png';
const png = read(imageName);
assert.deepEqual(png, Buffer.from(original.get(part)));
const picture = (data = png) => ({ name: imageName, mimeType: 'image/png', dataBase64: data.toString('base64') });
const agent = (doc, resource = part) => doc.preview({ view: 'pptx-agent-resource', resource });
const pages = doc => doc.ast().presentation.slides;
const command = (doc, images) => ({ kind: 'presentation.importPictureSlides', slideId: pages(doc)[2].id, images });
const add = { kind: 'presentation.addImage', slideId: '256', bounds: { x: 0, y: 0, width: 420000, height: 320000 } };

// Keep dimensions, file length and decoded pixels equal. A different zlib
// compression-level hint with its matching PNG CRC still changes the bytes.
function alternativePng() {
  const copy = Buffer.from(png);
  const idat = copy.indexOf('IDAT');
  const start = idat + 4, end = start + copy.readUInt32BE(idat - 4);
  assert.equal(copy[start], 0x78);
  copy[start + 1] = copy[start + 1] === 1 ? 0x9c : 1;
  copy.writeUInt32BE(crc32(copy.subarray(idat, end)), end);
  assert.deepEqual(inflateSync(copy.subarray(start, end)), inflateSync(png.subarray(start, end)));
  assert.notDeepEqual(copy, png);
  return copy;
}
function inactive(doc) {
  const before = doc.ast();
  assert.ok(!before.resourcePaths.includes(part));
  assert.equal(before.resourceMimeTypes[part], undefined);
  assert.throws(() => doc.readPreviewResource(part), /not found/);
  assert.throws(() => agent(doc), /找不到该图像资源/);
  for (const args of [{ imageResourceId: part }, { ...picture(), imageResourceId: part }]) {
    rejectEdit(doc, { ...add, ...args }, /当前快照没有可用的内嵌图像资源/);
  }
  assert.strictEqual(doc.ast(), before);
}
function removeBackground(doc) {
  const current = pages(doc)[0].elements.find(item => item.id === '5');
  assert.equal(current.resourceId, part);
  assert.deepEqual(agent(doc).bytes, png);
  const id = current.pictureSources.embedded.relationshipId;
  assert.ok(id);
  const change = doc.apply({ kind: 'presentation.processPictures', slideId: '256', shapeIds: ['5'], mode: 'background', tolerance: 16 });
  assert.ok(change.changed && change.changedParts.includes(part));
  inactive(doc);
  return id;
}
function save(doc, file, archiveMode) {
  const revision = doc.state().revision;
  const bytes = doc.serialize({ archiveMode });
  const receipt = doc.outputReceipt();
  assert.equal(doc.lastCompilation().revision,revision);
  assert.equal(doc.lastCompilation().archiveMode,archiveMode);
  writeFileSync(join(output, file), bytes, { flush: true });
  doc.acceptSaved(receipt);
  assert.equal(doc.state().dirty,false);
  const disk = readFileSync(join(output, file));
  assert.deepEqual(disk, Buffer.from(bytes));
  return disk;
}
for (const archiveMode of archiveModes) for (const mode of ['one-save', 'save-between', 'close-between']) {
  test('PPTX-E188/E195 retires the old relationship and imports exact bytes with fresh ownership · ' + mode + ' · ' + archiveMode, () => {
    const label = mode + '-' + archiveMode;
    let doc = open(name, input);
    try {
      const oldId = removeBackground(doc);
      if (mode !== 'one-save') {
        const disk = save(doc, label + '-removed.pptx', archiveMode);
        assert.equal(unpack(disk).has(part), false);
        if (mode === 'close-between') {
          doc.close();
          doc = open(name, disk);
        }
        inactive(doc);
      }
      const before = doc.ast();
      assert.ok(doc.apply(command(doc, [picture(), picture()])).changed);
      const after = doc.ast();
      const [first, second] = pages(doc).slice(3, 5).map(page => page.elements[0]);
      if (mode === 'close-between') assert.notEqual(first.resourceId, part);
      else assert.equal(first.resourceId, part);
      assert.equal(second.resourceId, first.resourceId);
      assert.notEqual(first.relationshipId, second.relationshipId);
      assert.notEqual(first.relationshipId, oldId);
      assert.notEqual(second.relationshipId, oldId);
      assert.deepEqual(agent(doc, first.resourceId).bytes, png);
      assert.ok(doc.undo());
      assert.strictEqual(doc.ast(), before);
      inactive(doc);
      assert.ok(doc.redo());
      assert.strictEqual(doc.ast(), after);
      const bytes = save(doc, label + '-imported.pptx', archiveMode);
      const parts = unpack(bytes);
      assert.deepEqual([...parts].filter(([, data]) => Buffer.from(data).equals(png)).map(([key]) => key), [first.resourceId]);
      doc.close();
      doc = open(name, bytes);
      const links = page => doc.ast().source.relationshipSets.find(set => set.sourcePart === page.partPath).relationships;
      assert.ok(!links(pages(doc)[0]).some(link => link.id === oldId || link.resolvedTarget === part));
      for (const [i, inserted] of [first, second].entries()) {
        const slide = pages(doc)[i + 3], image = slide.elements[0];
        assert.equal(image.resourceId, inserted.resourceId);
        assert.equal(image.relationshipId, inserted.relationshipId);
        assert.equal(links(slide).filter(link => link.type.endsWith('/image') && link.id === image.relationshipId &&
          link.targetMode === 'Internal' && link.resolvedTarget === first.resourceId).length, 1);
        assert.deepEqual(agent(doc, image.resourceId).bytes, png);
      }
      assert.notEqual(pages(doc)[0].elements.find(element => element.id === '5').resourceId, first.resourceId);
    } finally { doc.close(); }
  });
}

test('PPTX-E188 neither name, size nor decoded equality grants access to retired bytes', () => {
  const doc = open(name, input);
  try {
    removeBackground(doc);
    const alt = alternativePng();
    assert.ok(doc.apply(command(doc, [picture(alt)])).changed);
    inactive(doc);
    const id = pages(doc)[3].elements[0].resourceId;
    assert.notEqual(id, part);
    const disk = unpack(save(doc, 'equal-size-alternate.pptx','incremental'));
    assert.ok(!disk.has(part));
    assert.deepEqual(Buffer.from(disk.get(id)), alt);
  } finally { doc.close(); }
});

test('PPTX-E188 staged overrides and absent source bytes cannot be claimed by an exact import', () => {
  const doc = open(name, input);
  try {
    removeBackground(doc);
    const ast = doc.ast();
    const missing = new Map(original);
    missing.delete(part);
    for (const [snapshot, archive] of [
      [ast, missing],
      [{ ...ast, source: { ...ast.source, resources: ast.source.resources.filter(item => item.partPath !== part) } }, original],
      [{ ...ast, pictureFillAssets: { [part]: picture(alternativePng()) } }, original],
      [{ ...ast, resourcePaths: [...ast.resourcePaths, part] }, original],
    ]) {
      const next = editPptxAstPictureSources(snapshot, { ...add, ...picture() }, archive);
      const event = next.ast.shapeStructureEdits.at(-1);
      assert.equal(event.kind, 'insertPicture');
      const inserted = next.ast.presentation.slides[0].elements.find(item => item.id === event.shapeId);
      assert.equal(inserted.type, 'image');
      assert.equal(inserted.resourceId, event.sources[0].partPath);
      assert.notEqual(inserted.resourceId, part);
      assert.deepEqual(Buffer.from(event.sources[0].dataBase64, 'base64'), png);
    }
    inactive(doc);
  } finally { doc.close(); }
});
