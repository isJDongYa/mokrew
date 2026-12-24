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
import { pathToFileURL } from 'node:url';
import { test } from 'node:test';
import { unzipSync } from 'fflate';

const fixtures = resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/pptx');
const output = resolve(process.argv[3] ?? 'dist/test-results/pptx-print');
const { createPptxDocumentSession } = await import(pathToFileURL(join(tree,
  'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime/session.js')).href);
const { compilePptxArchive } = await import(pathToFileURL(join(tree,
  'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime/compiler/package.js')).href);
const { readOoxmlArchive } = await import(pathToFileURL(join(tree,
  'node_modules/@mokrew/document/dist/opc/opc/package.js')).href);
const { parseOoxmlPackageModel, ooxmlContentTypeForPart } = await import(pathToFileURL(join(tree,
  'node_modules/@mokrew/document/dist/opc/ooxml/packageModel.js')).href);
const fixture = join(fixtures, 'pptx-42-notes-and-handout-masters.pptx');
const source = readFileSync(fixture);
const settingsPart = 'ppt/presProps.xml';

test('PPTX-E344 and PPTX-E345 save the print selection and preserve the original hidden-slide states', () => {
  const native = createPptxDocumentSession(fixture, source);
  let saved;
  try {
    const initial = native.ast();
    const flags = initial.presentation.slides.map(slide => slide.hidden);
    assert.deepEqual(flags, [false, false, false, true, false, false]);
    assert.throws(() => native.apply({ kind: 'presentation.setPrintProperties', printWhat: 'handouts5' }), /Invalid PPTX print output/u);
    assert.throws(() => native.apply({ kind: 'presentation.setPrintProperties', printHiddenSlides: '1' }), /Invalid PPTX print hidden slides/u);
    const command = { kind: 'presentation.setPrintProperties', printWhat: 'notes', colorMode: 'gray', printHiddenSlides: true };
    const change = native.apply(command);
    assert.equal(change.changed, true);
    assert.deepEqual(change.changedParts, [settingsPart]);
    assert.equal(native.ast().source, initial.source);
    assert.equal(native.ast().presentation.slides, initial.presentation.slides);
    assert.equal(native.ast().presentation.printProperties.scaleToFitPaper, true);
    assert.equal(native.apply(command).changed, false);
    assert.equal(native.state().revision, change.revision);
    assert.equal(native.ast().presentation.printProperties.printWhat, 'notes');
    assert.equal(native.ast().presentation.printProperties.printHiddenSlides, true);
    assert.deepEqual(native.ast().presentation.slides.map(slide => slide.hidden), flags);
    const selected = native.preview({ view: 'pptx-agent-ast' });
    assert.equal(selected.revision, native.preview().revision);
    assert.equal(selected.revision, native.state().revision);
    assert.deepEqual(selected.pptx.printProperties, native.ast().presentation.printProperties);
    saved = native.serialize();
    assert.deepEqual(compilePptxArchive(native.ast(), readOoxmlArchive(source)).bytes, saved);
  } finally { native.close(); }
  const original = unzipSync(source);
  const changed = unzipSync(saved);
  for (const name of Object.keys(original)) if (name !== settingsPart) assert.deepEqual(changed[name], original[name], name);
  assert.match(Buffer.from(changed[settingsPart]).toString(), /<p:prnPr prnWhat="notes" clrMode="gray" hiddenSlides="1" scaleToFitPaper="1"/u);
  const reopened = createPptxDocumentSession(fixture, saved);
  try {
    const presentation = reopened.ast().presentation;
    assert.deepEqual(presentation.printProperties, {
      printWhat: 'notes', colorMode: 'gray', frameSlides: false, printHiddenSlides: true, scaleToFitPaper: true,
    });
    assert.equal(presentation.slides[3].hidden, true);
    assert.equal(presentation.slides[0].notes.text.includes('Slide 1 briefing notes'), true);
  } finally { reopened.close(); }
  mkdirSync(output, { recursive: true });
  writeFileSync(join(output, 'pptx-42-notes-print-settings-reopened.pptx'), saved);
});

test('PPTX-E346 projects the authored handout layout before compiling print preferences', () => {
  const doc = createPptxDocumentSession(fixture, source);
  try {
    const before = doc.ast();
    const masterPartPath = before.presentation.handoutMasters[0].partPath;
    const command = { kind: 'presentation.setHandoutLayout', masterPartPath, count: 4 };
    assert.throws(() => doc.apply({ ...command, masterPartPath: 'ppt/no-such-master.xml' }), /handout master was not found/u);
    const receipt = doc.apply(command);
    assert.deepEqual(receipt.changedParts, [settingsPart]);
    assert.equal(doc.ast().source, before.source);
    assert.equal(doc.ast().presentation.printProperties.printWhat, 'handouts4');
    const layout = doc.preview().presentation.handoutMasters[0].printLayout;
    assert.deepEqual(layout, { count: 4, partPath: settingsPart });
    assert.ok(doc.undo());
    assert.equal(doc.ast(), before);
    assert.deepEqual(doc.serialize(), source);
    assert.ok(doc.redo());
    assert.deepEqual(doc.preview().presentation.handoutMasters[0].printLayout, layout);
    const bytes = doc.serialize();
    const reopened = createPptxDocumentSession(fixture, bytes);
    try {
      assert.deepEqual(reopened.ast().presentation.handoutMasters[0].printLayout, layout);
      assert.equal(reopened.ast().presentation.printProperties.printWhat, 'handouts4');
    } finally { reopened.close(); }
    mkdirSync(output, { recursive: true });
    writeFileSync(join(output, 'pptx-42-native-handout-settings-reopened.pptx'), bytes);
  } finally { doc.close(); }
});

test('PPTX prints and updates a slideshow from one AST even when there is no authored presentation-properties part', async () => {
  const path = join(fixtures, 'pptx-61-native-blank-presentation.pptx');
  const bytes = readFileSync(path);
  const entries = readOoxmlArchive(bytes);
  const session = createPptxDocumentSession(path, bytes);
  try {
    const before = session.ast();
    assert.equal(before.source.presentationPropertiesPart, undefined);
    assert.equal(before.presentation.printProperties, undefined);
    const print = { kind: 'presentation.setPrintProperties', printWhat: 'notes', frameSlides: true };
    const result = session.apply({ kind: 'document.batch', commands: [print, {
      kind: 'presentation.setShowProperties', mode: 'browse', showScrollbar: true, loop: true,
    }] });
    assert.deepEqual(result.changedParts, ['[Content_Types].xml', 'ppt/_rels/presentation.xml.rels', settingsPart]);
    assert.equal(session.ast().source, before.source);
    assert.equal(session.ast().presentation.slides, before.presentation.slides);
    const saved = session.serialize();
    assert.deepEqual(compilePptxArchive(session.ast(), entries).bytes, saved);
    const parts = readOoxmlArchive(saved);
    for (const [name, raw] of entries) {
      if (!result.changedParts.includes(name)) assert.deepEqual(parts.get(name), raw, name);
    }
    const model = parseOoxmlPackageModel(parts);
    assert.equal(ooxmlContentTypeForPart(model.contentTypes, settingsPart),
      'application/vnd.openxmlformats-officedocument.presentationml.presProps+xml');
    const relationships = model.relationshipSets.find(set => set.sourcePart === 'ppt/presentation.xml').relationships;
    assert.deepEqual(relationships.filter(item => item.type.endsWith('/presProps')).map(item => item.resolvedTarget), [settingsPart]);
    assert.match(Buffer.from(parts.get(settingsPart)).toString(), /<p:prnPr prnWhat="notes" frameSlides="1"\/>\s*<p:showPr/u);
    const reopened = createPptxDocumentSession(path, saved);
    try {
      assert.deepEqual(reopened.ast().presentation.printProperties, session.ast().presentation.printProperties);
      assert.equal(reopened.ast().presentation.showProperties.mode, 'browse');
      assert.equal(reopened.ast().presentation.showProperties.loop, true);
      const schema = await reopened.validateSchema({});
      assert.equal(schema.invalidParts, 0, JSON.stringify(schema.issues));
    } finally { reopened.close(); }
    mkdirSync(output, { recursive: true });
    writeFileSync(join(output, 'pptx-61-created-presProps-reopened.pptx'), saved);
  } finally { session.close(); }
});
