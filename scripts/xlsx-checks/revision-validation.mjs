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
import { documentCheck } from '../document-check.mjs';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { test } from 'node:test';
import { unzipSync, zipSync } from 'fflate';
import { createXlsxDocumentSession as open } from '../xlsx-session.mjs';

const checkFiles = documentCheck('xlsx', 'revision-validation');

const directory = checkFiles.fixtures;
const file = 'xlsx-55-shared-workbook-revision-history.xlsx';
const source = unzipSync(readFileSync(join(directory, file)));
const headers = 'xl/revisions/header.xml', rels = 'xl/revisions/_rels/header.xml.rels', users = 'xl/revisions/users.xml';
const logA = 'xl/revisions/operations-a.xml', logB = 'xl/revisions/operations-b.xml';
const session = files => open(file, zipSync(files));
const history = s => s.ast().workbook.revisionHistory;
const edit = (part, before, after, files = source) => {
  const xml = Buffer.from(files[part]).toString();
  assert.ok(xml.includes(before), before);
  return { ...files, [part]: Buffer.from(xml.replace(before, after)) };
};

test('S-P16 revision boundaries, latest GUID, historical map and unique log targets', () => {
  for (const [part, find, replacement, reason] of [
    [headers, 'minRId="6"', 'minRId="5"', 'invalidRevisionInterval'],
    [headers, 'maxRId="5"', 'maxRId="0"', 'invalidRevisionInterval'],
    [headers, 'guid="{2384C775', 'guid="{3384C775', 'invalidLatestHeader'],
    [headers, 'maxSheetId="43"', 'maxSheetId="42"', 'invalidSheetMap'],
    [headers, 'val="12"', 'val="7"', 'invalidSheetMap'],
    [headers, 'count="3"', 'count="bad"', 'invalidSheetMap'],
    [headers, 'count="1"', 'count="0"', 'invalidReviewedList'],
    [headers, '<reviewed rId="1"', '<reviewed rId="99"', 'unknownReviewedRevision'],
    [headers, 'shared="1"', 'shared="off"', 'invalidHeaderValue'],
    [headers, 'r:id="rIdHistoryB"', 'r:id="bad"', 'missingLogRelationship'],
    [rels, 'operations-b.xml', 'operations-a.xml', 'duplicateLogTarget'],
    [rels, '</Relationships>', '<Relationship Id="unused" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/revisionLog" Target="operations-b.xml"/></Relationships>', 'unusedLogRelationship'],
    [rels, '/revisionLog"', '/worksheet"', 'forbiddenRelationship'],
  ]) {
    const s = session(edit(part, find, replacement));
    assert.ok(history(s).issues.some(issue => issue.reason === reason), reason);
    assert.ok(s.ast().worksheets.get('workbook:sheet:42'));
  }
});

test('S-P17 validate record and nested undo references, enum values and order', () => {
  for (const [part, find, replacement, reason] of [
    [logA, 'rId="5"', 'rId="6"', 'revisionOutsideHeader'],
    [logA, 'rId="4"', 'rId="3"', 'duplicateRevisionId'],
    [logA, 'sId="7"', 'sId="999"', 'unmappedSheet'],
    [logA, 'rId="2"', 'rId="4"', 'revisionOutOfOrder'],
    [logA, 'rId="2"', 'rId="x"', 'missingRevisionId'],
    [logA, 'sqref="B4:B5 B8"', 'sqref="B4:B5 XFE1"', 'invalidRevisionReference'],
    [logA, 'action="deleteCol"', 'action="dropCol"', 'invalidRevisionAction'],
    [logA, 'exp="ref"', 'exp="other"', 'invalidUndo'],
    [logA, 'sId="7"/>', 'sId="7" dn="Name"/>', 'invalidUndo'],
    [logB, 'sourceSheetId="42"', 'sourceSheetId="905"', 'unmappedSourceSheet'],
    [logB, 'source="B8:B9"', 'source="B9:B8"', 'invalidRevisionReference'],
    [logB, 'action="add"', 'action="insert"', 'invalidRevisionAction'],
    [logB, 'fieldId="3"', 'fieldId="-3"', 'invalidRevisionRecord'],
    [logB, '<nc r="B5"', '<nc r="B1048577"', 'invalidRevisionReference'],
  ]) {
    const s = session(edit(part, find, replacement));
    assert.ok(history(s).issues.some(issue => issue.path === part && issue.recordId && issue.reason === reason), reason);
    assert.ok(s.readWorkbookView({ view: 'revisionHistory' }).issues.some(issue => issue.reason === reason));
  }
  // A conflict can refer back to another session more than once (P1 §18.11.1.16).
  const valid = session(edit(logB, '</revisions>', '<rcft rId="2" sheetId="7"/><rcft rId="2" sheetId="7"/></revisions>'));
  assert.deepEqual(history(valid).issues, []);
  assert.deepEqual(history(valid).batches[1].records.slice(-2).map(r => r.revisionId), [2, 2]);
});

test('S-P18 signed user ids, XML dateTime, per-user identity and maximum 256 records', () => {
  const valid = edit(users, 'id="11"', 'id="-264292310"');
  const signed = history(session(edit(users, '11:15:00Z', '11:15:00', valid)));
  assert.equal(signed.users[0].id, -264292310);
  assert.deepEqual(signed.issues, []);
  for (const [find, replacement, reason] of [
    ['id="11"', 'id="12"', 'duplicateUserId'],
    ['id="11"', 'id="2147483648"', 'invalidUser'],
    ['count="2"', 'count="1"', 'invalidUserCount'],
    ['2026-02-04', '2026-02-29', 'invalidUser'],
    ['guid="{0F', 'guid="{ZZ', 'invalidUser'],
    ['<userInfo', '<notUser', 'invalidUserCount'],
  ]) {
    const result = history(session(edit(users, find, replacement)));
    assert.ok(result.issues.some(issue => issue.path === users && issue.reason === reason), reason);
    assert.equal(result.batches.length, 2);
  }
  const many = count => ({
    ...source, [users]: Buffer.from('<users xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="' + count + '">' +
      Array.from({ length: count }, (_, id) => '<userInfo id="' + id + '" name="User" guid="{0F17A276-13D1-4F17-A40D-C0E096C51A11}" dateTime="2026-02-04T11:15:00Z"/>').join('') + '</users>')
  });
  assert.deepEqual(history(session(many(256))).issues, []);
  assert.ok(history(session(many(257))).issues.some(issue => issue.reason === 'invalidUserCount'));
});

test('S-38 unrelated AST edits retain revision parts and all history associations', () => {
  const s = session(source), before = history(s);
  assert.deepEqual(before.issues, []);
  s.apply({ kind: 'sheet.setCell', sheet: 'workbook:sheet:42', cell: 'J21', value: 42 });
  const bytes = s.serialize(), after = open(file, bytes);
  assert.deepEqual(history(after), before);
  const files = unzipSync(bytes);
  for (const part of [headers, logA, logB, rels, users, 'xl/_rels/workbook.xml.rels']) assert.deepEqual(files[part], source[part], part);
  const view = after.readWorkbookView({ view: 'revisionHistory' });
  assert.equal(view.items.find(item => item.revisionId === 3).navigate, undefined);
  assert.equal(view.items.find(item => item.revisionId === 8).sourceSheet, 'Revenue');
});

test('S-38 append respects omitted limits, retired sheet ids and occupied relationship ids', () => {
  let files = edit(headers, 'revisionId="12"', '');
  files = edit(headers, 'maxRId="12"', '', files);
  files = edit(headers, 'minRId="6"', '', files);
  for (const part of [headers, rels]) files = edit(part, 'rIdHistoryB', 'rIdEchoRevision12', files);
  const s = session(files), before = s.ast();
  const identity = { guid: '{7195DDB9-736A-4DD3-9126-FAA02E8B81A4}', dateTime: '2026-09-06T10:30:00Z', author: 'Regression' };
  const save = stamp => s.apply({ kind: 'document.batch', commands: [{ kind: 'sheet.setCell', sheet: 'workbook:sheet:42', cell: 'B4', value: 187 }], revisionIdentity: stamp });
  assert.throws(() => save({ ...identity, guid: history(s).batches[0].id }), /修订身份/);
  assert.throws(() => save({ ...identity, dateTime: '2026-02-31T12:30:00Z' }), /时间/);
  assert.equal(s.ast(), before);
  save(identity);
  const added = history(open(file, s.serialize()));
  assert.deepEqual(added.issues, []);
  assert.equal(added.batches[1].logPart, logB);
  assert.equal(added.batches[2].minRevisionId, 12);
  assert.equal(added.batches[2].maxSheetId, 44);
  assert.notEqual(added.batches[2].relationshipId, added.batches[1].relationshipId);
  s.undo();
  assert.deepEqual(history(s), before.workbook.revisionHistory);
});
