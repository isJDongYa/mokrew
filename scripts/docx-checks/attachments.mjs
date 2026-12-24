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
import { pathToFileURL } from 'node:url';
import { documentCheck, installed } from '../document-check.mjs';
import assert from 'node:assert/strict';
import { readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { test } from 'node:test';
import { unzipSync } from 'fflate';
import { attachmentCommand, attachmentDocument, attachmentName, fallbackImage, assertPackageAttachment, assertUpdatedFallback } from '../docx-attachment-cases.mjs';

const checkFiles = documentCheck('docx', 'attachments');

const dir = checkFiles.fixtures;
const output = checkFiles.output;
const { createDocxDocumentSession: open } = await installed('growth.document.docx/dist/engine/docxRuntime/session.js');
const read = name => readFileSync(join(dir, name));
const original = read(attachmentDocument);
const source = () => open(attachmentDocument, original);
const objects = session => session.preview().word.blocks.filter(block => block.drawingKind === 'embedded-object');
const picture = { fileName: fallbackImage, mimeType: 'image/png', base64: read(fallbackImage).toString('base64') };
const originalObject = 'archive-capsule-preview';

const reopen = (working, as) => {
  const path = join(output, as + '-' + attachmentDocument);
  writeFileSync(path, working.save());
  const bytes = readFileSync(path);
  return [open(path, bytes), bytes];
};

test('DOCX-E193 inserts a real OLE file attachment with original Unicode name and exact file bytes', async () => {
  const session = source();
  const payload = read(attachmentName);
  const command = attachmentCommand(session, payload, picture);
  const apply = session.apply(command);
  assert.ok(apply.changed);
  const snapshot = session.ast();
  assert.equal(snapshot.mainPart.modified, true);
  for (const path of ['[Content_Types].xml', 'word/_rels/document.xml.rels']) {
    assert.equal(snapshot.xmlParts.find(part => part.path === path)?.modified, true, path);
  }
  assert.equal(objects(session).find(object => object.programId === 'Package').attachmentName, attachmentName);
  assert.throws(() => session.apply({ ...command, fileName: '../unchecked.csv' }), /filename/iu);
  assert.throws(() => session.apply({ ...command, base64: '???' }), /bytes/iu);
  assert.throws(() => session.apply({ ...command, previewImage: { ...picture, base64: payload.toString('base64') } }), /declared format/iu);
  assert.ok(session.undo());
  assert.ok(!objects(session).some(object => object.programId === 'Package'));
  assert.ok(session.redo());
  const [again, bytes] = reopen(session, 'embedded');
  const part = assertPackageAttachment(bytes, payload);
  const object = objects(again).find(candidate => candidate.partPath === part);
  assert.equal(object.attachmentName, attachmentName);
  assert.ok(object.previewResourceId);
  const parts = unzipSync(bytes);
  assert.match(Buffer.from(parts['[Content_Types].xml']).toString(), /application\/vnd\.openxmlformats-officedocument\.oleObject/u);
  assert.deepEqual((await again.validateSchema()).issues, []);

  assert.ok(again.apply(command).changed);
  const second = objects(again).find(candidate => candidate.programId === 'Package' && candidate.drawingId !== object.drawingId);
  assert.ok(second?.previewResourceId);
  assert.ok(again.apply({ kind: 'word.deleteDrawing', drawingId: object.drawingId }).changed);
  const [retained, survivingBytes] = reopen(again, 'after-first-attachment-removal');
  const survivingPart = assertPackageAttachment(survivingBytes, payload);
  const nativeXml = Buffer.from(retained.readPart('word/document.xml')).toString();
  assert.match(nativeXml, /v:shapetype\b[^>]*id="_x0000_t75_1026"/u);
  assert.match(nativeXml, /v:shape\b[^>]*type="#_x0000_t75_1026"/u);
  assert.notEqual(survivingPart, part);
  assert.equal(objects(retained).find(candidate => candidate.partPath === survivingPart).drawingId, second.drawingId);
  assert.deepEqual((await retained.validateSchema()).issues, []);
});

test('DOCX-E194 replaces just the selected object picture even if another shape shares its relationship', async () => {
  const session = source();
  const before = objects(session).find(block => block.drawingId === originalObject);
  assert.ok(before.previewResourceId);
  const { changed } = session.apply({ kind: 'word.setEmbeddedObjectPreview', drawingId: originalObject, previewImage: picture });
  assert.ok(changed);
  assert.equal(session.ast().xmlParts.find(part => part.path === 'word/_rels/document.xml.rels')?.modified, true);
  const [again, bytes] = reopen(session, 'updated-fallback');
  const updated = objects(again).find(block => block.drawingId === originalObject);
  assert.notEqual(updated.previewResourceId, before.previewResourceId);
  assert.deepEqual([updated.name, updated.partPath, updated.objectResourceId, updated.width, updated.height],
    [before.name, before.partPath, before.objectResourceId, before.width, before.height]);
  assertUpdatedFallback(bytes, original, read(fallbackImage));
  assert.deepEqual((await again.validateSchema()).issues, []);
});

test('a Word file link keeps a passive preview and never embeds a second package',async()=>{
  const session=source(),fileName='docx-72-berth-conditions.txt',linkPath=join(dir,fileName);
  const command={kind:'word.insertFileAttachment',fileName,linkPath,previewImage:picture,drawAspect:'icon'};
  session.apply(command);
  const read=doc=>doc.read({scope:'drawings'}).word.items.map(({id})=>doc.read({scope:'drawings',id}).word.item).find(o=>o.objectType==='link');
  const inserted=read(session);
  assert.equal(inserted.linkTarget,pathToFileURL(linkPath).href);
  assert.equal(inserted.name,fileName);assert.ok(!inserted.attachmentName&&!inserted.objectPartPath);
  assert.ok(session.undo());assert.deepEqual(session.serialize(),original);
  assert.ok(session.redo());
  const [restored,bytes]=reopen(session,'file-link');
  const archive=unzipSync(bytes);
  const embedded=parts=>Object.keys(parts).filter(p=>p.startsWith('word/embeddings/'));
  assert.deepEqual(embedded(archive),embedded(unzipSync(original)));
  assert.match(Buffer.from(archive['word/document.xml']).toString(),/Type="Link"[^>]+UpdateMode="OnCall"/u);
  assert.deepEqual(read(restored),inserted);
  assert.deepEqual((await restored.validateSchema()).issues,[]);
  restored.apply({kind:'word.deleteDrawing',drawingId:inserted.id});
  const after=unzipSync(restored.serialize());
  assert.ok(!Buffer.from(after['word/_rels/document.xml.rels']).toString().includes(inserted.linkTarget));
  assert.deepEqual(embedded(after),embedded(archive));assert.ok(restored.undo());
  assert.deepEqual(read(restored),inserted);
});

test('a file link accepts one local source and rejects conflicting attachment payloads or invalid modes',()=>{
  const session=source(),fileName='docx-72-berth-conditions.txt',linkPath=join(dir,fileName);
  const command={kind:'word.insertFileAttachment',fileName,linkPath,previewImage:picture};
  for(const change of [{base64:'AA=='},{linkPath:'https://example.invalid/'+fileName},
    {linkPath:'//example.invalid/'+fileName},{fileName:'wrong.txt'},{drawAspect:'auto'}]){
    assert.throws(()=>session.apply({...command,...change}));
    assert.deepEqual(session.serialize(),original);
  }
});
