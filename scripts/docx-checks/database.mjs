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
import { databaseFixtures, expectedRows } from '../docx-database-cases.mjs';

const checkFiles = documentCheck('docx', 'database');
const { createDocxDocumentSession: open } = await installed('growth.document.docx/dist/engine/docxRuntime/session.js');
const { readWordDatabaseInstruction, refreshWordDatabaseValues } = await installed('growth.document.docx/dist/engine/docxRuntime/wordDatabaseFields.js');

const fixtureRoot = checkFiles.root;
const directory = join(fixtureRoot, '__echoink_document_fixtures__', 'docx');
const [master, source] = databaseFixtures;
const document = readFileSync(join(directory, master));
const dataBase64 = readFileSync(join(directory, source)).toString('base64');

test('DOCX-V032 reads an approved local data source, returns the requested row window, and writes real WML table cells', async () => {
  const session = open(master, document, {clock:{now:()=>new Date('2026-02-03T04:05:06Z')}});
  const [field] = session.ast().word.databaseFields;
  assert.equal(field.name, source);
  assert.match(field.instruction, /^DATABASE\s/u);
  const data = { sourceName: source, base64: dataBase64 };
  const command = { kind: 'word.refreshDatabaseField', fieldId: field.id, ...data };
  assert.throws(() => session.apply({ ...command, sourceName: 'unapproved.csv' }), /source named/u);
  assert.deepEqual(session.serialize(), document);
  session.apply(command);
  const archive = session.save();
  const reopened = open(master, archive);
  assert.equal(reopened.ast().word.databaseFields[0].instruction, field.instruction);
  const table = reopened.ast().word.blocks.find(block => block.type === 'table');
  const values = table.rows.map(row => row.cells.map(cell => cell.blocks[0].text));
  assert.deepEqual(values, expectedRows);
  assert.equal((await reopened.validateSchema()).issueCount, 0);
  const xml = reopened.readPart('word/document.xml').toString();
  assert.match(xml, /w:fldCharType="separate".*<w:tbl\b[^>]*>.*<w:tblHeader\/>.*w:fldCharType="end"/u);
  assert.match(xml, /Keep a copy of the signed pressure report/u);
  assert.doesNotMatch(xml, /Previous cache|Highest of accepted|Pending approval/u);
  const output = checkFiles.output;
  writeFileSync(join(output, 'docx-74-native-query-cache.docx'), archive);
});

test('DOCX DATABASE rejects unsupported query or file targets without executing anything against a data provider', () => {
  const standard = readWordDatabaseInstruction('DATABASE \\d "' + source + '" \\s "SELECT * FROM [' + source + ']"');
  assert.equal(refreshWordDatabaseValues(standard, source, dataBase64).length, 5);
  assert.throws(() => refreshWordDatabaseValues({ ...standard, query: 'SELECT * FROM [unknown.csv]' }, source, dataBase64), /must refer/u);
  assert.throws(() => refreshWordDatabaseValues({ ...standard, query: 'SELECT [Missing] FROM [' + source + ']' }, source, dataBase64), /unknown column/u);
  assert.throws(() => refreshWordDatabaseValues({ ...standard, query: 'SELECT * FROM [' + source + ']; DROP TABLE X;' }, source, dataBase64), /read-only SELECT/u);
  assert.equal(readWordDatabaseInstruction('DATABASE \\d "https://company.example/recipients.csv" \\s "SELECT * FROM recipients"'), undefined);
});
