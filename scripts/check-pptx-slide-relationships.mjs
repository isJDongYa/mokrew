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
const artifacts = resolve(process.argv[3] ?? 'dist/test-results/pptx-slide-relationships');
const load = (module, target) => import(pathToFileURL(join(tree, 'node_modules/@mokrew', module, 'dist', target)));
const { createPptxDocumentSession } = await load('growth.document.pptx', 'engine/pptxRuntime/session.js');
const { parseOoxmlPackageModel, ooxmlContentTypeForPart } = await load('document', 'opc/ooxml/packageModel.js');
const { readOoxmlArchive, readArchiveText } = await load('document', 'opc/opc/package.js');
const { PPTX_MODERN_COMMENTS_RELATIONSHIP, PPTX_MODERN_COMMENTS_CONTENT_TYPE } = await load('growth.document.pptx',
  'engine/pptxRuntime/presentation/modernComments.js');
const review = 'pptx-52-native-review-anchors.pptx';
const notes = 'pptx-05-hidden-slides-and-notes.pptx';
const chart = 'pptx-07-tables-and-charts.pptx';
const revised = 'Picture review for the copied drawing';
const original = file => readFileSync(join(fixtures, file));
const open = (name, bytes = original(name)) => createPptxDocumentSession(name, bytes);
const from = (model, part) => model.relationshipSets.find(set => set.sourcePart === part)?.relationships ?? [];
const support = (model, path) => ooxmlContentTypeForPart(model.contentTypes, path);
const isOwned = type => type === PPTX_MODERN_COMMENTS_RELATIONSHIP || /\/(notesSlide|comments|chart|chartEx)$/u.test(type);
function save(name, bytes) {
  mkdirSync(artifacts, { recursive: true });
  writeFileSync(join(artifacts, name), bytes);
}

test('PPTX-V009 deletes the exact native page references and retains remaining custom-show order after reopen', async () => {
  const session = open(notes);
  try {
    const source = session.ast().presentation;
    const list = source.customShows.find(item => item.name === 'Short briefing');
    assert.deepEqual(list.slideIds, ['256', '259', '260']);
    const removed = source.slides.find(slide => slide.id === '259');
    assert.equal(session.apply({ kind: 'presentation.deleteSlide', slideId: removed.id }).changed, true);
    const draft = session.preview().presentation;
    assert.deepEqual(draft.customShows[0].slideIds, ['256', '260']);
    assert.deepEqual(draft.customShows[0].relationshipIds, list.relationshipIds.filter(item => item !== removed.relationshipId));
    const bytes = session.save();
    const records = readOoxmlArchive(bytes), model = parseOoxmlPackageModel(records);
    assert.equal(records.has(removed.partPath), false);
    const relations = from(model, 'ppt/presentation.xml');
    assert.equal(relations.some(item => item.id === removed.relationshipId), false);
    const listXml = readArchiveText(records, 'ppt/presentation.xml').match(/<p:custShowLst\b[^>]*>[\s\S]*?<\/p:custShowLst>/u)[0];
    assert.ok(!listXml.includes(removed.relationshipId));
    for (const id of draft.customShows[0].relationshipIds) assert.ok(listXml.includes(id));
    const reopened = open(notes, bytes);
    try {
      const current = reopened.preview().presentation;
      assert.deepEqual(current.customShows.map(show => [show.id, show.name, show.slideIds]), [[list.id, list.name, ['256', '260']]]);
      const schema = await reopened.validateSchema({});
      assert.deepEqual([schema.family, schema.invalidParts], ['transitional', 0]);
      assert.equal(current.slides.some(item => item.id === removed.id), false);
    } finally { reopened.close(); }
    save('pptx-05-custom-show-pruned-native-reopen.pptx', bytes);
  } finally { session.close(); }
});

for (const [fixture, role] of [[review, 'modern comments'], [chart, 'chart'], [notes, 'speaker notes']]) {
  test('PPTX-V010 resolves every new target after native slide copy with ' + role, async () => {
    const session = open(fixture);
    try {
      const initial = session.ast().presentation;
      const source = initial.slides[1];
      if (fixture === review) assert.equal(session.apply({ kind: 'presentation.replaceText', slideId: source.id,
        search: 'Picture size and selection', replacement: revised }).changed, true);
      assert.equal(session.apply({ kind: 'presentation.duplicateSlide', slideId: source.id, name: 'Native relationship review' }).changed, true);
      const copiedDraft = session.preview().presentation.slides.at(-1);
      assert.notEqual(source.id, copiedDraft.id);
      assert.equal(copiedDraft.name, 'Native relationship review');
      const oldBytes = original(fixture);
      const saved = session.save();
      const oldParts = readOoxmlArchive(oldBytes), after = readOoxmlArchive(saved);
      const oldModel = parseOoxmlPackageModel(oldParts), newModel = parseOoxmlPackageModel(after);
      const reopened = open(fixture, saved);
      try {
        const result = reopened.preview().presentation.slides.at(-1);
        assert.equal(result.id, copiedDraft.id);
        assert.notEqual(result.partPath, source.partPath);
        assert.equal(result.notes.text, source.notes.text);
        const start = from(oldModel, source.partPath);
        const relationships = from(newModel, result.partPath);
        assert.equal(start.length, relationships.length);
        for (const relation of relationships) {
          const originalRelation = start.find(item => item.id === relation.id);
          assert.ok(originalRelation, relation.id);
          assert.deepEqual([relation.type, relation.targetMode], [originalRelation.type, originalRelation.targetMode], relation.id);
          if (relation.targetMode === 'External') {
            assert.deepEqual([relation.target, relation.resolvedTarget], [originalRelation.target, originalRelation.resolvedTarget], relation.id);
            continue;
          }
          const path = relation.resolvedTarget.split('#', 1)[0];
          assert.ok(after.has(path), path);
          assert.equal(support(newModel, path), support(oldModel, originalRelation.resolvedTarget), path);
          if (isOwned(relation.type)) assert.notEqual(path, originalRelation.resolvedTarget);
          else assert.equal(path, originalRelation.resolvedTarget);
          if (relation.type.endsWith('/notesSlide')) {
            const backReference = from(newModel, path).find(item => item.type.endsWith('/slide'));
            assert.equal(backReference.resolvedTarget, result.partPath);
          }
          if (relation.type === PPTX_MODERN_COMMENTS_RELATIONSHIP) {
            assert.equal(support(newModel, path), PPTX_MODERN_COMMENTS_CONTENT_TYPE);
            const oldThread = source.modernComments[0], newThread = result.modernComments[0];
            assert.ok(oldThread && newThread);
            assert.equal(newThread.text, oldThread.text);
            assert.notEqual(newThread.id, oldThread.id);
            assert.equal(newThread.id, copiedDraft.modernComments[0].id);
            assert.deepEqual(newThread.anchor, { ...oldThread.anchor, slideId: result.id });
            assert.equal(newThread.replies[0].text, oldThread.replies[0].text);
            assert.notEqual(newThread.replies[0].id, oldThread.replies[0].id);
            assert.equal(newThread.replies[0].id, copiedDraft.modernComments[0].replies[0].id);
            assert.match(readArchiveText(after, path), new RegExp('sldId="' + result.id + '"', 'u'));
            assert.deepEqual(after.get(oldThread.partPath), oldParts.get(oldThread.partPath));
            assert.ok(result.elements.some(item => item.id === newThread.anchor.shapeId && item.text === revised));
          }
        }
        for (const set of newModel.relationshipSets.filter(set => !oldParts.has(set.relationshipPart))) {
          for (const relation of set.relationships) {
            if (relation.targetMode === 'Internal') assert.ok(after.has(relation.resolvedTarget.split('#', 1)[0]),
              set.sourcePart + ' #' + relation.id + ' -> ' + relation.resolvedTarget);
          }
        }
        const schema = await reopened.validateSchema({});
        assert.equal(schema.invalidParts, 0);
      } finally { reopened.close(); }
      save(fixture.replace('.pptx', '-copy-native-reopened.pptx'), saved);
    } finally { session.close(); }
  });
}
