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
import { unzipSync } from 'fflate';
import { fieldProfile, fieldProfileFixtures, previousProfile, profileFields } from '../docx-field-profile-cases.mjs';

const checkFiles = documentCheck('docx', 'field-profile');
const { createDocxDocumentSession: open } = await installed('growth.document.docx/dist/engine/docxRuntime/session.js');

const source = checkFiles.root;
const output = checkFiles.output;
const [file] = fieldProfileFixtures;
const input = readFileSync(join(source, '__echoink_document_fixtures__', 'docx', file));
const previous = unzipSync(input);

function field(session, keyword) {
  return session.ast().word.fields.find(item => item.instruction === keyword && !item.locked);
}
function visibleField(session, record) {
  const projected = session.preview().word.blocks.find(block => block.id === record.paragraphId);
  return projected.runs.filter(run => run.fieldId === record.id).map(run => run.text).join('');
}

for (const [id, keyword] of [['V089', 'USERADDRESS'], ['V090', 'USERINITIALS'], ['V091', 'USERNAME']]) {
  test('DOCX-' + id + ' keeps the native ' + keyword + ' cache and updates from an explicit profile', () => {
    const session = open(file, input);
    const target = field(session, keyword);
    assert.equal(target.result, previousProfile[keyword]);
    assert.equal(visibleField(session, target), previousProfile[keyword]);
    assert.equal(session.apply({ kind: 'word.refreshFields', fieldIds: [target.id] }).changed, false);
    assert.deepEqual(session.serialize(), input);
    const applied = session.apply({ kind: 'word.refreshFields', fieldIds: [target.id], userProfile: fieldProfile });
    assert.deepEqual(applied.changedParts, ['word/document.xml']);
    const saved = session.save();
    const result = open(file, saved);
    const reopened = field(result, keyword);
    assert.equal(reopened.result, profileFields[keyword]);
    assert.equal(visibleField(result, reopened), profileFields[keyword]);
    assert.equal(result.ast().word.fields.find(item => item.locked).result, 'Signed before reopening');
    const parts = unzipSync(saved);
    assert.deepEqual(Object.keys(parts).sort(), Object.keys(previous).sort());
    for (const member of Object.keys(parts).filter(path => path !== 'word/document.xml')) assert.deepEqual(parts[member], previous[member], member);
    if (keyword === 'USERADDRESS') {
      assert.match(Buffer.from(parts['word/document.xml']).toString(),
        /w:instr="USERADDRESS"[\s\S]{0,200}47 Signal Walk<\/w:t><w:br\/><w:t[^>]*>North Intake Operations<\/w:t><w:br\/>/u);
    }
  });
}

test('profile changes update all three user fields in one native document operation and do not change document author metadata', () => {
  const session = open(file, input);
  assert.throws(() => session.apply({ kind: 'word.refreshFields', userProfile: { name: '\u0001' } }), /Invalid DOCX/u);
  assert.deepEqual(session.serialize(), input);
  session.apply({ kind: 'word.refreshFields', userProfile: fieldProfile });
  const saved = session.save();
  const reopened = open(file, saved);
  assert.equal(reopened.ast().container.properties.core.creator, 'Relay Station Archive');
  for (const [key, expected] of Object.entries(profileFields)) assert.equal(field(reopened, key).result, expected);
  writeFileSync(join(output, 'field-user-profile-native-saved.docx'), saved);
});
