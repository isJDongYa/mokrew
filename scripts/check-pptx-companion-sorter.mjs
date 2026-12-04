import assert from 'node:assert/strict';
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { test } from 'node:test';
import { pathToFileURL } from 'node:url';
import { unzipSync } from 'fflate';

const tree = resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree');
const fixtures = resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/pptx');
const artifacts = resolve(process.argv[3] ?? 'dist/test-results/pptx-companion-sorter');
const { createPptxDocumentSession } = await import(pathToFileURL(join(tree,
  'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime/session.js')));
const file = 'pptx-40-master-colors-and-backgrounds.pptx';

test('PPTX-E040 grid selection corresponds to one native visibility transaction and exact saved slide IDs', () => {
  const original = readFileSync(join(fixtures, file));
  const session = createPptxDocumentSession(file, original);
  try {
    const initial = session.ast().presentation.slides;
    const picked = new Set([initial[1].id, initial[4].id]);
    assert.ok([...picked].every(id => initial.find(slide => slide.id === id).hidden === false));
    const commands = [...picked].map(slideId => ({ kind: 'presentation.setSlideHidden', slideId, hidden: true }));
    const changed = session.apply({ kind: 'document.batch', commands });
    assert.equal(changed.changed, true);
    assert.equal(session.state().legacyFallbackCount, 0);
    const changedParts = new Set([initial[1].partPath, initial[4].partPath]);
    assert.equal(session.undo(), true);
    assert.deepEqual(session.serialize(), original);
    assert.equal(session.redo(), true);
    const saved = session.save();
    const reopened = createPptxDocumentSession(file, saved);
    try {
      const { slides } = reopened.preview().presentation;
      for (const [index, slide] of slides.entries()) {
        assert.equal(slide.id, initial[index].id);
        assert.equal(slide.hidden, picked.has(slide.id) || initial[index].hidden);
      }
      const before = unzipSync(original), after = unzipSync(saved);
      for (const [name, bytes] of Object.entries(before)) if (!changedParts.has(name)) assert.deepEqual(after[name], bytes, name);
      for (const part of changedParts) assert.match(Buffer.from(after[part]).toString(), /<p:sld\b[^>]*show="0"/u, part);
    } finally { reopened.close(); }
    mkdirSync(artifacts, { recursive: true });
    writeFileSync(join(artifacts, 'pptx-40-native-sorter-visibility-reopened.pptx'), saved);
  } finally { session.close(); }
});
