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
const output = resolve(process.argv[3] ?? 'dist/test-results/pptx-auxiliary-masters');
const model = pathToFileURL(join(tree, 'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime/session.js'));
const { createPptxDocumentSession } = await import(model.href);
const fixture = join(fixtures, 'pptx-42-notes-and-handout-masters.pptx');
const source = readFileSync(fixture);
const masterPart = 'ppt/notesMasters/notesMaster1.xml';
const settingsPart = 'ppt/presProps.xml';
const handoutPart = 'ppt/handoutMasters/handoutMaster1.xml';
const role = (part, type) => part.elements.find(element => element.placeholder?.type === type);

test('PPTX-P103–PPTX-P108 read notes and handout masters plus the real date, page, header and footer placeholders', () => {
  const session = createPptxDocumentSession(fixture, source);
  try {
    const { notesSize, notesMasters: [notes], handoutMasters: [handout], slides, printProperties } = session.ast().presentation;
    assert.deepEqual(notesSize, { width: 6_858_000, height: 9_144_000 });
    assert.equal(notes.partPath, masterPart);
    assert.equal(notes.name, 'Inspection notes master');
    assert.equal(notes.theme.partPath,'ppt/theme/theme2.xml');
    assert.equal(role(notes, 'sldImg').placeholder.index, 2);
    assert.equal(role(notes, 'body').placeholder.index, 3);
    assert.equal(slides[0].notes.master.partPath, masterPart);
    assert.equal(handout.partPath, handoutPart);
    assert.equal(handout.name, 'Inspection handout master');
    assert.deepEqual(handout.printLayout, { count: 3, partPath: settingsPart });
    assert.equal(printProperties.printWhat, 'handouts3');
    for (const part of [notes, handout]) {
      assert.deepEqual(part.headerFooter, { dt: true, sldNum: true, hdr: true, ftr: true });
      assert.equal(role(part, 'dt').text, '10/17/16');
      assert.equal(role(part, 'dt').textBody.paragraphs[0].runs[0].fieldType.startsWith('datetime'), true);
      assert.equal(role(part, 'sldNum').text, '‹#›');
      assert.equal(role(part, 'sldNum').textBody.paragraphs[0].runs[0].fieldType, 'slidenum');
    }
    assert.equal(role(notes, 'hdr').text, 'Inspection reference');
    assert.equal(role(handout, 'hdr').text, 'Harbor inspection');
    assert.equal(role(notes, 'ftr').text, 'Field operations · Notes');
    assert.equal(role(handout, 'ftr').text, 'Field operations · Handout');
  } finally { session.close(); }
});

test('PPTX-E075 PPTX-E076 PPTX-E346 edit an auxiliary placeholder and handout layout with native save and reopen', () => {
  const session = createPptxDocumentSession(fixture, source);
  const [notes] = session.ast().presentation.notesMasters;
  const [handout] = session.ast().presentation.handoutMasters;
  const moved = { ...role(notes, 'hdr').bounds, x: 1_016_000 };
  let edited;
  try {
    assert.throws(() => session.apply({ kind: 'presentation.setHandoutLayout', masterPartPath: handoutPart, count: 5 }), /accepts 1,/u);
    assert.equal(session.apply({ kind: 'presentation.setAuxiliaryMasterPlaceholder', masterPartPath: notes.partPath,
      shapeId: role(notes, 'hdr').id, bounds: moved }).changed, true);
    assert.equal(session.apply({ kind: 'presentation.setHandoutLayout', masterPartPath: handout.partPath, count: 4 }).changed, true);
    assert.deepEqual(role(session.ast().presentation.notesMasters[0], 'hdr').bounds, moved);
    assert.equal(session.ast().presentation.handoutMasters[0].printLayout.count, 4);
    edited = session.serialize();
  } finally { session.close(); }
  const original = unzipSync(source);
  const saved = unzipSync(edited);
  for (const name of Object.keys(original)) if (![masterPart, settingsPart].includes(name)) assert.deepEqual(saved[name], original[name], name);
  assert.match(Buffer.from(saved[masterPart]).toString(), /<a:off x="1016000" y="405000"/u);
  assert.match(Buffer.from(saved[settingsPart]).toString(), /<p:prnPr prnWhat="handouts4" clrMode="clr"/u);
  const reopened = createPptxDocumentSession(fixture, edited);
  try {
    const { notesMasters, handoutMasters, slides } = reopened.ast().presentation;
    assert.deepEqual(role(notesMasters[0], 'hdr').bounds, moved);
    assert.deepEqual(handoutMasters[0].printLayout, { count: 4, partPath: settingsPart });
    assert.equal(role(notesMasters[0], 'hdr').text, 'Inspection reference');
    assert.equal(role(handoutMasters[0], 'ftr').text, 'Field operations · Handout');
    assert.equal(slides[0].notes.master.partPath, masterPart);
  } finally { reopened.close(); }
  mkdirSync(output, { recursive: true });
  writeFileSync(join(output, 'pptx-42-auxiliary-masters-reopened.pptx'), edited);
});
