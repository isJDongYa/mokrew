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
import { tree } from './document-check.mjs';
import assert from 'node:assert/strict';
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { test } from 'node:test';
import { pathToFileURL } from 'node:url';

const name = 'pptx-51-ole-embedded-linked-and-fallback.pptx';
const fixtures = resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/pptx');
const output = resolve(process.argv[3] ?? 'dist/test-results/pptx-attachments');
const load = module => import(pathToFileURL(join(tree, 'node_modules/@mokrew', module)));
const { createPptxDocumentSession } = await load('growth.document.pptx/dist/engine/pptxRuntime/session.js');
const { readOoxmlArchive } = await load('document/dist/opc/opc/package.js');
const { readOfficeFileAttachment } = await load('document/dist/opc/ooxml/embeddedFile.js');
const path = join(fixtures,name);
const bytes = readFileSync(path);
const archive = readOoxmlArchive(bytes);
const open = (source = bytes) => createPptxDocumentSession(path,source);
const firstSlide = session => session.ast().presentation.slides[0];
const fileName = '水压附件.pptx';
const previewBytes = Buffer.from(archive.get('ppt/media/ole-archive.png'));
const attachment = session => ({ kind: 'presentation.addAttachment', slideId: firstSlide(session).id,
  fileName, base64: bytes.toString('base64'), previewBase64: previewBytes.toString('base64'),
  bounds: { x: 900000, y: 4850000, width: 7900000, height: 1410000 },
});
const findAttachment = slide => slide.elements.find(shape => shape.name === fileName);
const authoredBinaryParts = ['ppt/embeddings/valve-workbook.xlsx', 'ppt/embeddings/incident-archive.bin'];

test('PPTX-E212 inserts a native AST package attachment with Unicode, exact bytes and fallback PNG before save and after cold reopen', async () => {
  const session = open();
  try {
    const before = session.ast();
    const command = attachment(session);
    assert.throws(() => session.apply({ ...command, fileName: '../report.pptx' }),/Invalid PPTX attachment filename/u);
    assert.throws(() => session.apply({ ...command, base64: '%%%bad' }),/Invalid PPTX attachment bytes/u);
    assert.throws(() => session.apply({ kind: 'document.batch', commands: [command, { ...command, previewBase64: 'AAAA' }] }),
      /does not match a supported image/u);
    assert.strictEqual(session.ast(), before);
    assert.ok(session.serialize().equals(bytes));
    const changed = session.apply(command);
    assert.equal(changed.changed,true);
    assert.strictEqual(session.ast().source, before.source);
    assert.strictEqual(session.ast().presentation.slides[1], before.presentation.slides[1]);
    const live = findAttachment(firstSlide(session));
    assert.ok(Object.isFrozen(live.embeddedObject));
    const liveData = live.embeddedObject;
    const key = `pptx:shape:${command.slideId}:${live.id}`;
    assert.deepEqual(changed.changedNodeIds, [`pptx:slide:${command.slideId}`, key]);
    assert.ok(changed.structuralChanges.some(item => item.kind === 'insert' && item.nodeId === key));
    assert.equal(live.meta.dirtyState, 'created');
    assert.deepEqual(session.preview().presentation.slides[0].elements.find(shape => shape.id === live.id).embeddedObject, liveData);
    const agent = session.preview({ view: 'pptx-agent-ast', selector: { scope: 'shape', slideId: command.slideId, shapeId: live.id } }).pptx.shape;
    assert.equal(agent.embeddedObject.sourcePartPath, liveData.sourcePartPath);
    assert.equal(agent.embeddedObject.fallback.resourceId, liveData.fallback.resourceId);
    assert.deepEqual(session.readPreviewResource(liveData.fallback.resourceId).bytes, previewBytes);
    assert.throws(() => session.apply({ ...command, shapeId: liveData.fallback.id }), /already exists or was retired/u);
    assert.equal(session.undo(), true);
    assert.equal(findAttachment(firstSlide(session)), undefined);
    assert.throws(() => session.readPreviewResource(liveData.fallback.resourceId), /preview resource was not found/u);
    assert.equal(session.redo(), true);
    assert.deepEqual(findAttachment(firstSlide(session)).embeddedObject, liveData);
    const source = session.save();
    const edited = readOoxmlArchive(source);
    const reopened = open(source);
    try {
      const item = findAttachment(firstSlide(reopened));
      assert.equal(item.type,'embedded-object');
      const data = item.embeddedObject;
      assert.deepEqual(data, liveData);
      assert.deepEqual(item.bounds, live.bounds);
      assert.equal(data.kind,'embedded');
      assert.equal(data.programId,'Package');
      assert.equal(data.showAsIcon,true);
      assert.ok(data.sourcePartPath.startsWith('ppt/embeddings/oleObject'));
      assert.ok(changed.changedParts.includes(data.sourcePartPath));
      assert.ok(changed.changedParts.includes(data.fallback.resourceId));
      const attached = readOfficeFileAttachment(reopened.readPart(data.sourcePartPath));
      assert.equal(attached.name,fileName);
      assert.ok(Buffer.from(attached.bytes).equals(bytes));
      assert.ok(reopened.readPreviewResource(data.fallback.resourceId).bytes.equals(previewBytes));
      assert.equal(data.mimeType,'application/vnd.openxmlformats-officedocument.oleObject');
      assert.match(new TextDecoder().decode(edited.get('ppt/slides/slide1.xml')),/<p:oleObj [^>]+progId="Package" showAsIcon="1"/u);
      const schema = await reopened.validateSchema({});
      assert.ok(schema.checkedParts > 0);
      assert.equal(schema.invalidParts, 0);
    } finally { reopened.close() }
    for (const [part, content] of archive) if (!changed.changedParts.includes(part)) assert.deepEqual(edited.get(part),content,part);
    mkdirSync(output,{recursive:true});
    writeFileSync(join(output,'pptx-51-attachment-native-reopened.pptx'),source);
  } finally { session.close() }
});

test('PPTX-E356 preserves both authored binary objects while editing another AST node and saving', () => {
  const session = open();
  try {
    const slide = firstSlide(session);
    const authored = slide.elements.filter(shape => shape.type === 'embedded-object');
    assert.deepEqual(authored.map(shape => shape.embeddedObject.sourcePartPath), authoredBinaryParts);
    session.apply(attachment(session));
    for (const shape of authored) assert.strictEqual(firstSlide(session).elements.find(item => item.id === shape.id), shape);
    const source = session.save();
    const reopened = open(source);
    try {
      for (const shape of authored) {
        const retained = firstSlide(reopened).elements.find(item => item.id === shape.id);
        assert.deepEqual(retained.embeddedObject, shape.embeddedObject);
        assert.deepEqual(reopened.readPart(shape.embeddedObject.sourcePartPath), Buffer.from(archive.get(shape.embeddedObject.sourcePartPath)));
        const fallback = shape.embeddedObject.fallback.resourceId;
        assert.deepEqual(reopened.readPreviewResource(fallback).bytes, Buffer.from(archive.get(fallback)));
      }
    } finally { reopened.close() }
  } finally { session.close() }
});

test('staged attachment resources follow an independent dirty slide copy, undo and final deletion', async () => {
  const session = open();
  try {
    const originalSlide = firstSlide(session).id;
    session.apply(attachment(session));
    const live = findAttachment(firstSlide(session));
    const { sourcePartPath, fallback } = live.embeddedObject;
    session.apply({ kind: 'presentation.duplicateSlide', slideId: originalSlide, name: 'Dirty attachment copy', position: 1 });
    const snapshot = session.ast();
    const copy = snapshot.presentation.slides[1];
    assert.deepEqual(findAttachment(copy).embeddedObject, live.embeddedObject);
    session.apply({ kind: 'presentation.deleteShape', slideId: originalSlide, shapeId: live.id });
    assert.equal(findAttachment(firstSlide(session)), undefined);
    assert.deepEqual(session.readPreviewResource(fallback.resourceId).bytes, previewBytes);
    assert.deepEqual(Buffer.from(readOfficeFileAttachment(session.readPart(sourcePartPath)).bytes), bytes);
    const preserved = session.save();
    const cold = open(preserved);
    try {
      assert.deepEqual(findAttachment(cold.ast().presentation.slides[1]).embeddedObject, live.embeddedObject);
      assert.equal((await cold.validateSchema({})).invalidParts, 0);
      mkdirSync(output, { recursive: true });
      writeFileSync(join(output,'pptx-51-attachment-duplicated-reopened.pptx'), preserved);
    } finally { cold.close() }
    session.apply({ kind: 'presentation.deleteSlide', slideId: copy.id });
    assert.throws(() => session.readPreviewResource(fallback.resourceId), /preview resource was not found/u);
    const afterRemoval = readOoxmlArchive(session.save());
    for (const part of [sourcePartPath, fallback.resourceId]) assert.equal(afterRemoval.has(part), false);
    for (const part of authoredBinaryParts) assert.deepEqual(afterRemoval.get(part), archive.get(part));
    assert.equal(session.undo(), true);
    assert.deepEqual(session.readPreviewResource(fallback.resourceId).bytes, previewBytes);
    assert.equal(session.redo(), true);
    assert.throws(() => session.readPreviewResource(fallback.resourceId), /preview resource was not found/u);
  } finally { session.close() }
});

test('Strict presentation insertion keeps native attachment namespaces and validates after cold reopen', async () => {
  const strictPath = join(fixtures, 'pptx-37-strict-channel-survey.pptx');
  const session = createPptxDocumentSession(strictPath, readFileSync(strictPath));
  try {
    session.apply(attachment(session));
    const expected = findAttachment(firstSlide(session)).embeddedObject;
    assert.equal(expected.sourceRelationshipType, 'http://purl.oclc.org/ooxml/officeDocument/relationships/oleObject');
    const saved = session.save();
    const cold = createPptxDocumentSession(strictPath, saved);
    try {
      assert.equal(cold.ast().source.conformance, 'strict');
      assert.deepEqual(findAttachment(firstSlide(cold)).embeddedObject, expected);
      const schema = await cold.validateSchema({});
      assert.ok(schema.checkedParts > 0);
      assert.equal(schema.invalidParts, 0);
      mkdirSync(output, { recursive: true });
      writeFileSync(join(output,'pptx-37-strict-attachment-reopened.pptx'), saved);
    } finally { cold.close() }
  } finally { session.close() }
});
