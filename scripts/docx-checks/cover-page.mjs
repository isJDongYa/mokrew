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
import { documentCheck, installed } from '../document-check.mjs';
import assert from 'node:assert/strict';
import { readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { test } from 'node:test';
import { bodyTitle, coverPageFixtures, coverTitle, replacementTitle } from '../docx-cover-page-cases.mjs';

const checkFiles = documentCheck('docx', 'cover-page');
const { createDocxDocumentSession: open } = await installed('growth.document.docx/dist/engine/docxRuntime/session.js');

const fixtureRoot = checkFiles.root;
const [name] = coverPageFixtures;
const original = readFileSync(join(fixtureRoot, '__echoink_document_fixtures__', 'docx', name));
const retainedPart = 'word/glossary/document.xml';
const artPart = 'word/glossary/media/cover-mark.png';

test('DOCX-E146 inserts a true native glossary cover with scoped media and replaces only the cover on a second choice', async () => {
  const session = open(name, original);
  const sourceGlossary = session.readPart(retainedPart);
  const image = session.readPart(artPart);
  const gallery = session.ast().word.glossary;
  assert.deepEqual(gallery.map(entry => [entry.name, entry.gallery]), [
    ['Dock intake cover', 'coverPg'], ['Follow-up cover', 'coverPg'], ['Briefing paragraph', 'autoTxt'],
  ]);
  assert.throws(() => session.apply({ kind: 'word.insertCoverPage', entryId: gallery[2].id }), /cover-page building block/u);
  assert.deepEqual(session.serialize(), original);
  session.apply({ kind: 'word.insertCoverPage', entryId: gallery[0].id });
  const first = session.save();
  const reopened = open(name, first);
  const before = reopened.ast().word;
  assert.ok(before.blocks.findIndex(block => block.text === coverTitle) < before.blocks.findIndex(block => block.text === bodyTitle));
  assert.ok(before.blocks.some(block => block.runs?.some(run => run.image?.resourceId === artPart)));
  assert.equal(before.contentControls.filter(item => item.buildingBlock?.gallery === 'Cover Pages').length, 1);
  assert.match(reopened.readPart('word/document.xml').toString(), /<w:docPartGallery w:val="Cover Pages"\/>/u);
  assert.match(reopened.readPart('word/_rels/document.xml.rels').toString(), /Target="glossary\/media\/cover-mark\.png"/u);
  assert.deepEqual(reopened.readPart(retainedPart), sourceGlossary);
  assert.deepEqual(reopened.readPart(artPart), image);
  assert.equal((await reopened.validateSchema()).issueCount, 0);

  reopened.apply({ kind: 'word.insertCoverPage', entryId: before.glossary[1].id });
  const second = open(name, reopened.save());
  assert.ok(second.ast().word.blocks.some(block => block.text === replacementTitle));
  assert.ok(!second.ast().word.blocks.some(block => block.text === coverTitle));
  assert.ok(second.ast().word.blocks.some(block => block.text === bodyTitle));
  assert.equal(second.ast().word.contentControls.filter(item => item.buildingBlock?.gallery === 'Cover Pages').length, 1);
  assert.doesNotMatch(second.readPart('word/_rels/document.xml.rels').toString(), /Target="glossary\/media\/cover-mark\.png"/u);
  assert.deepEqual(second.readPart(artPart), image, 'the original gallery media still belongs to the glossary');
  assert.equal((await second.validateSchema()).issueCount, 0);
  writeFileSync(join(checkFiles.output, 'docx-83-native-inserted-cover.docx'), first);
});
