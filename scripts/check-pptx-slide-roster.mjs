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
import { readFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { test } from 'node:test';
import { pathToFileURL } from 'node:url';

const fixtures = resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/pptx');
const name = join(fixtures, 'pptx-14-sections-outline-and-notes.pptx');
const { createPptxDocumentSession } = await import(pathToFileURL(join(tree,
  'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime/session.js')));

test('PPTX-E045 E048 E049 E050 selects the authored blank layout and keeps slide ownership through writeback', async () => {
  const session = createPptxDocumentSession(name, readFileSync(name));
  try {
    const initial = session.ast();
    const template = initial.presentation.layouts.find(layout => layout.type === 'blank');
    assert.ok(template);
    session.apply({ kind: 'presentation.addSlide', position: 1 });
    const blank = session.ast().presentation.slides[1];
    assert.equal(blank.layout.partPath, template.partPath);
    session.apply({ kind: 'presentation.setSlideHidden', slideId: blank.id, hidden: true });
    assert.equal(session.ast().source, initial.source);
    const cold = createPptxDocumentSession(name, session.serialize());
    try {
      assert.equal(cold.ast().presentation.slides[1].layout.partPath, template.partPath);
      assert.equal(cold.ast().presentation.slides[1].hidden, true);
      const part = cold.ast().presentation.slides[1].partPath;
      cold.apply({ kind: 'presentation.setSlideHidden', slideId: blank.id, hidden: false });
      assert.equal(cold.ast().presentation.slides[1].hidden, false);
      cold.apply({ kind: 'presentation.deleteSlide', slideId: blank.id });
      assert.equal(cold.entries().has(part), false);
      assert.deepEqual(cold.ast().presentation.slides.map(({ id }) => id), initial.presentation.slides.map(({ id }) => id));
      assert.equal((await cold.validateSchema({})).invalidParts, 0);
    } finally { cold.close() }
  } finally { session.close() }
});

test('PPTX-E051–E054 stages section split, name, move and merge through the native roster', async () => {
  const session = createPptxDocumentSession(name, readFileSync(name));
  try {
    const initial = session.ast();
    session.apply({ kind: 'presentation.addSection', name: 'Deferred inspection', startSlideId: '257' });
    const [source, inserted] = session.ast().presentation.sections;
    assert.deepEqual([source.slideIds, inserted.slideIds], [['256'], ['257', '258']]);
    session.apply({ kind: 'presentation.updateSection', sectionId: inserted.id, name: 'Site inspection' });
    session.apply({ kind: 'presentation.moveSection', sectionId: inserted.id, position: 0 });
    assert.deepEqual(session.ast().presentation.slides.map(({ id }) => id), ['257', '258', '256', '259', '260']);
    assert.equal(session.ast().presentation.sections[0].name, 'Site inspection');
    session.apply({ kind: 'presentation.mergeSections', sectionId: inserted.id, targetSectionId: source.id });
    assert.equal(session.ast().source, initial.source);
    const cold = createPptxDocumentSession(name, session.serialize());
    try {
      assert.deepEqual(cold.ast().presentation.sections, session.ast().presentation.sections);
      assert.deepEqual(cold.ast().presentation.slides.map(({ id }) => id), ['257', '258', '256', '259', '260']);
      assert.deepEqual(cold.ast().presentation.sections[0].slideIds, ['257', '258', '256']);
      assert.equal((await cold.validateSchema({})).invalidParts, 0);
    } finally { cold.close() }
  } finally { session.close() }
});

const { readOoxmlArchive, writeOoxmlArchive, readArchiveText, writeArchiveText } = await import(pathToFileURL(join(tree,
  'node_modules/@mokrew/document/dist/opc/opc/package.js')));
const { compareVersions } = await import(pathToFileURL(join(tree,
  'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime/ast/comparison.js')));

test('Comparison distinguishes an authored Slide 1 from a changing display number', () => {
  const file = join(fixtures, 'pptx-07-tables-and-charts.pptx');
  const input = readFileSync(file);
  function named(title) {
    const archive = readOoxmlArchive(input);
    const part = 'ppt/slides/slide1.xml';
    const slide = readArchiveText(archive, part);
    assert.ok(slide.includes('<p:cSld>'));
    writeArchiveText(archive, part, slide.replace('<p:cSld>', '<p:cSld name="' + title + '">'));
    return createPptxDocumentSession(file, writeOoxmlArchive(archive));
  }
  const inferred = createPptxDocumentSession(file, input), authored = named('Slide 1'), other = named('Slide 2');
  function names(old, current) {
    const snapshot = (doc, id) => ({ ast: doc.ast(), entries: doc.entries(), snapshot: id, origin: 'file' });
    return compareVersions(snapshot(current, 'new'), snapshot(old, 'old'), { limit: 100 }, false)
      .differences.items.filter(item => item.kind === 'slide' && item.field === 'name').map(({ before, after }) => [before, after]);
  }
  try {
    assert.deepEqual(names(inferred, authored), [[null, 'Slide 1']]);
    assert.deepEqual(names(authored, inferred), [['Slide 1', null]]);
    assert.deepEqual(names(authored, other), [['Slide 1', 'Slide 2']]);
    for (const doc of [inferred, authored]) {
      doc.apply({ kind: 'presentation.addSlide', position: 0 });
      const diff = doc.preview({ view: 'pptx-agent-ast', selector: { scope: 'comparison', limit: 100 } }).pptx;
      assert.deepEqual(diff.counts, { 'slide-added': 1 });
      const cold = createPptxDocumentSession(file, doc.serialize());
      try { assert.deepEqual(names(doc, cold), []) } finally { cold.close() }
    }
  } finally { inferred.close(); authored.close(); other.close() }
});

test('Cross-file comparison resolves only complete, unique shape positions within one parent', () => {
  const file = join(fixtures, 'pptx-02-shapes-groups-and-layering.pptx');
  const doc = createPptxDocumentSession(file, readFileSync(file));
  try {
    const ast = doc.ast(), presentation = ast.presentation, slide = presentation.slides[0];
    const version = (elements, snapshot) => ({
      snapshot, origin: 'file', entries: doc.entries(),
      ast: { ...ast, presentation: { ...presentation, slides: [{ ...slide, elements, directElements: elements }] } },
    });
    const rectangles = slide.elements.filter(n => n.id === '5' || n.id === '6');
    const [a, b] = rectangles;
    assert.equal(rectangles.length, 2);
    const diff = (before, after) => compareVersions(version(after, 'b'), version(before, 'a'), { limit: 100 }, false).differences.items;
    assert.deepEqual(diff(rectangles, rectangles), []);
    const renamed = diff(rectangles, [{ ...b, id: '32' }, { ...a, id: '33', name: 'Renamed' }]);
    assert(!renamed.some(row => row.requiresConfirmation || row.restore));
    assert.equal(renamed.filter(row => row.kind === 'shape-moved').length, 1);
    const change = renamed.find(row => row.kind === 'object' && row.field === 'name');
    assert.equal(change.basis, 'content-and-position');
    assert.equal(change.previousShapeId, '5');
    assert.equal(change.shapeId, '33');
    assert.equal(change.before, a.name);
    assert.equal(change.after, 'Renamed');
    // An unresolved bucket has to survive intact without arbitrary pairings.
    for (const next of [
      [a, { ...b, bounds: a.bounds }],
      [{ ...a, bounds: b.bounds }, { ...b, bounds: a.bounds }],
      [a, { ...b, bounds: { ...b.bounds, x: b.bounds.x + 1 } }],
      [a, { ...b, bounds: undefined }],
    ]) {
      for (const rows of [diff(rectangles, next), diff(next, rectangles)]) {
        const unresolved = rows.filter(row => row.kind === 'shape-ambiguous');
        assert.equal(unresolved.length, 1);
        assert.deepEqual(unresolved[0].before, ['5', '6']);
        assert.deepEqual(unresolved[0].after, ['5', '6']);
        assert.equal(unresolved[0].requiresConfirmation, true);
        assert(!rows.some(row => row.restore || row.shapeId));
      }
    }
  } finally {
    doc.close();
  }
});
