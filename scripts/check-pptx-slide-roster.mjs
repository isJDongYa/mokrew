import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { test } from 'node:test';
import { pathToFileURL } from 'node:url';

const fixtures = resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/pptx');
const tree = resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree');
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
    assert.equal(session.state().legacyFallbackCount, 0);
    const cold = createPptxDocumentSession(name, session.serialize());
    try {
      assert.deepEqual(cold.ast().presentation.sections, session.ast().presentation.sections);
      assert.deepEqual(cold.ast().presentation.slides.map(({ id }) => id), ['257', '258', '256', '259', '260']);
      assert.deepEqual(cold.ast().presentation.sections[0].slideIds, ['257', '258', '256']);
      assert.equal((await cold.validateSchema({})).invalidParts, 0);
    } finally { cold.close() }
  } finally { session.close() }
});
