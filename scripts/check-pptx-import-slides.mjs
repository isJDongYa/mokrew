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

const fixtures = resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/pptx');
const output = resolve(process.argv[3] ?? 'dist/test-results/pptx-import-slides');
const fromTree = name => import(pathToFileURL(join(tree, 'node_modules/@mokrew', name)));
const runtime = 'growth.document.pptx/dist/engine/pptxRuntime/';
const { createPptxDocumentSession } = await fromTree(runtime + 'session.js');
const { inspectPptxPackage } = await fromTree(runtime + 'presentation/package.js');
const { compilePptxArchive } = await fromTree(runtime + 'compiler/package.js');
const { readOoxmlArchive } = await fromTree('document/dist/opc/opc/package.js');
const target = 'pptx-15-section-organization.pptx';
const donor = 'pptx-16-cross-file-slide-import.pptx';
const media = 'pptx-06-embedded-pictures-and-links.pptx';
const fixture = name => readFileSync(join(fixtures, name));
const command = (theme, slideNumbers, position, file = donor) => ({
  kind:'presentation.importSlides', theme, slideNumbers, position, dataBase64:fixture(file).toString('base64'),
});
const action = slide => slide.elements.find(shape => shape.clickAction?.kind === 'slide');
const sameBytes = (left, right) => Buffer.from(left).equals(Buffer.from(right));

function assertLinkPair(first, second, session) {
  for (const [source, destination] of [[first,second],[second,first]]) {
    const shape = action(source);
    assert.ok(shape);
    assert.equal(shape.clickAction.target, destination.partPath);
    const view = session.preview({ view:'pptx-agent-ast', selector:{ scope:'shape', slideId:source.id, shapeId:shape.id } });
    assert.deepEqual(view.pptx.shape.clickAction, shape.clickAction);
    const record = inspectPptxPackage(session.entries()).parts.slides.find(slide => slide.id === source.id);
    const relationship = record.relationships.find(item => item.id === shape.clickAction.relationshipId);
    assert.equal(relationship.resolvedTarget, destination.partPath);
    assert.equal(relationship.targetMode, 'Internal');
  }
}

function writeWitness(name, bytes) {
  mkdirSync(output, { recursive:true });
  writeFileSync(join(output, name), bytes);
}

for (const [theme, color] of [['source','#156082'],['destination','#4F81BD']]) {
  test(`PPTX-E055 E0${theme === 'source' ? '56' : '57'} E058 ${theme} theme imports native slides through the current AST and reopens with reciprocal links`, async () => {
    const original = fixture(target);
    const input = readOoxmlArchive(original);
    const session = createPptxDocumentSession(target, original);
    try {
      const baseline = session.ast();
      const first = baseline.presentation.slides[0];
      assert.ok(session.apply({ kind:'presentation.replaceText', slideId:first.id,
        search:'Arrival checks', replacement:'Reviewed arrival checks' }).changed);
      const pending = session.ast();
      const pendingBytes = session.serialize();
      const receipt = session.apply(command(theme, [1,2], 1));
      assert.equal(receipt.changed, true);
      const live = session.ast();
      assert.strictEqual(live.source, baseline.source);
      assert.strictEqual(live.presentation.slides[0], pending.presentation.slides[0]);
      assert.strictEqual(live.presentation.slides[3], pending.presentation.slides[1]);
      assert.equal(live.structuralEdits.at(-1).kind, 'presentation.importSlides');
      assert.ok(live.structuralEdits.at(-1).parts.some(part => part.partPath.endsWith('slide1-import1.xml')));
      const incoming = live.presentation.slides.slice(1,3);
      assert.deepEqual(incoming.map(slide => slide.name), ['Source control desk','Handoff record']);
      assert.deepEqual(incoming.map(slide => slide.theme.colors.accent1), [color,color]);
      assert.equal(theme === 'destination', incoming[0].master.partPath === first.master.partPath);
      assert.notEqual(incoming[0].id, first.id);
      assertLinkPair(...incoming, session);
      assert.ok(live.presentation.sections.find(section => section.id === pending.presentation.sections[0].id)
        .slideIds.includes(incoming[0].id));
      const beforeUndo = session.serialize();
      assert.equal(session.undo(), true);
      assert.strictEqual(session.ast(), pending);
      assert.deepEqual(session.serialize(), pendingBytes);
      assert.equal(session.redo(), true);
      assert.deepEqual(session.serialize(), beforeUndo);
      const compiled = compilePptxArchive(session.ast(), input);
      assert.deepEqual(compiled.bytes, beforeUndo);
      assert.equal((await session.validateSchema({})).invalidParts, 0);

      const cold = createPptxDocumentSession(target, compiled.bytes);
      try {
        const slides = cold.ast().presentation.slides;
        assert.ok(slides[0].elements.some(shape => shape.text === 'Reviewed arrival checks'));
        assert.deepEqual(slides.slice(1,3).map(slide => [slide.id, slide.name, slide.theme.colors.accent1]),
          incoming.map(slide => [slide.id, slide.name, color]));
        assertLinkPair(...slides.slice(1,3), cold);
        assert.equal((await cold.validateSchema({})).invalidParts, 0);
        for (const part of ['ppt/slides/slide2.xml','ppt/slides/slide3.xml']) {
          assert.ok(sameBytes(input.get(part), cold.entries().get(part)), part);
        }
      } finally { cold.close() }
      writeWitness(`pptx-16-native-import-${theme}-cold.pptx`, compiled.bytes);
    } finally { session.close() }
  });
}

test('PPTX-E058 scopes links to each import, follows reversed selection, and omits a link to an excluded slide', async () => {
  const session = createPptxDocumentSession(target, fixture(target));
  try {
    assert.ok(session.apply(command('source', [1,2], 1)).changed);
    assert.ok(session.apply(command('destination', [2,1], 3)).changed);
    const current = session.ast();
    const slides = current.presentation.slides;
    const firstBatch = slides.slice(1,3), secondBatch = slides.slice(3,5);
    assert.deepEqual(secondBatch.map(slide => slide.name), ['Handoff record','Source control desk']);
    assertLinkPair(...firstBatch, session);
    assertLinkPair(...secondBatch, session);
    assert.equal(new Set([...firstBatch, ...secondBatch].map(slide => slide.partPath)).size, 4);
    assert.ok(session.apply(command('source', [1], 5)).changed);
    const single = session.ast().presentation.slides[5];
    assert.equal(single.name, 'Source control desk');
    assert.equal(action(single), undefined);
    const entries = session.entries();
    const record = inspectPptxPackage(entries).parts.slides.find(slide => slide.id === single.id);
    assert.equal(record.relationships.some(relationship => relationship.type.endsWith('/slide')), false);
    assert.equal((await session.validateSchema({})).invalidParts, 0);
    const bytes = session.serialize();
    const cold = createPptxDocumentSession(target, bytes);
    try {
      assertLinkPair(...cold.ast().presentation.slides.slice(1,3), cold);
      assertLinkPair(...cold.ast().presentation.slides.slice(3,5), cold);
      assert.equal(action(cold.ast().presentation.slides[5]), undefined);
    } finally { cold.close() }
    writeWitness('pptx-16-native-import-repeated-cold.pptx', bytes);
  } finally { session.close() }
});

test('PPTX-E055 returns real imported bitmap bytes from an unsaved structural snapshot', async () => {
  const session = createPptxDocumentSession(target, fixture(target));
  try {
    const original = session.ast().source;
    assert.ok(session.apply(command('destination', undefined, 1, media)).changed);
    assert.strictEqual(session.ast().source, original);
    const source = readOoxmlArchive(fixture(media));
    const pictures = session.ast().presentation.slides.slice(1).flatMap(slide => slide.elements)
      .filter(shape => shape.type === 'image' && shape.resourceId?.includes('-import'));
    assert.ok(pictures.length >= 2);
    for (const picture of pictures) {
      const id = picture.resourceId;
      const expected = source.get(id.replace(/-import\d+/u, ''));
      assert.ok(expected?.length);
      assert.ok(sameBytes(session.readPreviewResource(id).bytes, expected));
    }
    const bytes = session.serialize();
    const cold = createPptxDocumentSession(target, bytes);
    try {
      assert.equal((await cold.validateSchema({})).invalidParts, 0);
      for (const picture of pictures) assert.ok(sameBytes(cold.readPreviewResource(picture.resourceId).bytes,
        session.readPreviewResource(picture.resourceId).bytes));
    } finally { cold.close() }
    writeWitness('pptx-06-native-import-images-cold.pptx', bytes);
  } finally { session.close() }
});
