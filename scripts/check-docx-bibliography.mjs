import assert from 'node:assert/strict';
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { test } from 'node:test';
import { unzipSync } from 'fflate';
import { bibliographyFixtures, bibliographyResults } from './docx-bibliography-cases.mjs';
import { createDocxDocumentSession as open } from '../dist/tree/node_modules/@mokrew/growth.document.docx/dist/engine/docxRuntime/session.js';
import { compileDocxArchive } from '../dist/tree/node_modules/@mokrew/growth.document.docx/dist/engine/docxRuntime/compiler/package.js';
import { readOoxmlArchive } from '../dist/tree/node_modules/@mokrew/document/dist/opc/opc/package.js';

const source = resolve(process.argv[2] ?? '../../test_echo_code/test1');
const output = process.argv[3] && resolve(process.argv[3]);
const file = bibliographyFixtures[0];
const input = join(source, '__echoink_document_fixtures__', 'docx', file);
const bytes = readFileSync(input);
const original = unzipSync(bytes);
const fields = session => session.ast().word.fields;
const bibliographyPart = 'customXml/item1.xml';

function copy(name, buffer) {
  if (!output) return;
  mkdirSync(output, { recursive: true });
  writeFileSync(join(output, name), buffer);
}

function findByLabel(session, label) {
  const blocks = session.ast().word.blocks;
  let block;
  if (label === 'Source bibliography') block = blocks[blocks.findIndex(item => item.text === label) + 1];
  else block = blocks.find(item => item.text?.startsWith(label + ':'));
  const field = fields(session).find(item => item.paragraphId === block?.id);
  assert.ok(field, label);
  const page = session.preview().word.blocks.find(item => item.id === block.id);
  const visible = page.runs.filter(run => run.fieldId === field.id).map(run => run.text).join('');
  return { field, visible };
}

function assertUnchangedParts(saved, exclusions) {
  const edited = unzipSync(saved);
  assert.deepEqual(Object.keys(edited).sort(), Object.keys(original).sort());
  for (const name of Object.keys(original)) {
    if (!exclusions.includes(name)) assert.deepEqual(original[name], edited[name], name);
  }
}

test('DOCX-P206 field tags resolve to the related native custom XML bibliography source store', () => {
  const session = open(file, bytes);
  assert.equal(session.ast().word.bibliography.style, 'APA');
  assert.deepEqual(session.ast().word.bibliography.sources.map(source => [source.tag, source.partPath, source.type]), [
    ['Board24', 'customXml/item1.xml', 'Book'], ['Chen19', 'customXml/item1.xml', 'JournalArticle'],
  ]);
  assert.equal(session.ast().word.bibliography.sources[0].corporateAuthor, 'River Survey Board');
  assert.deepEqual(session.ast().word.bibliography.sources[1].authors[0], { first: 'Ada', middle: undefined, last: 'Chen' });
  assert.deepEqual(findByLabel(session, 'Two-source comparison').field.bibliographyTags, ['Chen19', 'Board24']);
  assert.deepEqual(findByLabel(session, 'Source bibliography').field.bibliographyTags, ['Board24', 'Chen19']);
  assert.ok(!session.ast().word.bibliography.sources.some(source => source.tag === 'Missing01'));
  assert.deepEqual(session.save(), bytes);
});

test('DOCX-R058 authored citation and bibliography caches retain their body layout before any refresh', () => {
  const session = open(file, bytes);
  for (const [label, result] of Object.entries(bibliographyResults.APA)) {
    const { field, visible } = findByLabel(session, label);
    assert.equal(field.result, result);
    assert.equal(visible, result);
  }
  assert.equal(findByLabel(session, 'Signed handover').field.locked, true);
  assert.deepEqual(session.save(), bytes);
});

test('DOCX-V027 and DOCX-V028 calculate bibliography and per-source citation switches and update native caches', () => {
  const session = open(file, bytes);
  const citation = findByLabel(session, 'Two-source comparison').field;
  const bibliography = findByLabel(session, 'Source bibliography').field;
  for (const field of [citation, bibliography]) session.apply({ kind: 'word.updateField', fieldId: field.id, dirty: true, result: 'Outdated result' });
  const command = session.apply({ kind: 'word.refreshFields', fieldIds: [citation.id, bibliography.id] });
  assert.deepEqual(command.changedParts, ['word/document.xml']);
  const reopened = open(file, session.save());
  for (const label of ['Two-source comparison', 'Source bibliography']) {
    const { field, visible } = findByLabel(reopened, label);
    assert.equal(field.result, bibliographyResults.APA[label]);
    assert.equal(visible, bibliographyResults.APA[label]);
    assert.equal(field.dirty, undefined);
  }
  assert.equal(session.state().legacyFallbackCount, 0);
});

test('DOCX-E213 selects the native bibliography style and updates unlocked field caches atomically', () => {
  const session = open(file, bytes);
  const initial = session.ast();
  const paragraph = initial.word.blocks.find(block => block.text.startsWith('Method follow-up:'));
  assert.throws(() => session.apply({ kind: 'document.batch', commands: [
    { kind: 'word.setBibliographyStyle', style: 'MLA' },
    { kind: 'word.insertCitation', paragraphId: paragraph.id, offset: paragraph.text.length, sourceTag: 'Missing01' },
  ] }), /could not be resolved/u);
  assert.equal(session.ast(), initial);
  assert.deepEqual(session.serialize(), bytes);
  const operation = session.apply({ kind: 'word.setBibliographyStyle', style: 'MLA' });
  assert.deepEqual([...operation.changedParts].sort(), [bibliographyPart, 'word/document.xml']);
  const pending = session.ast();
  assert.equal(pending.mainPart.modified, true);
  assert.equal(initial.xmlParts.find(part => part.path === bibliographyPart).modified, false);
  assert.equal(pending.xmlParts.find(part => part.path === bibliographyPart).modified, true);
  assert.deepEqual(pending.word.bibliography.sources, initial.word.bibliography.sources);
  assert.equal(pending.word.bibliography.style, 'MLA');
  assert.equal(findByLabel(session, 'Two-source comparison').visible, bibliographyResults.MLA['Two-source comparison']);
  const untouched = session.apply({ kind: 'word.setBibliographyStyle', style: 'MLA' });
  assert.equal(untouched.changed, false);
  assert.equal(session.ast(), pending);
  assert.ok(session.undo());
  assert.equal(session.ast(), initial);
  assert.deepEqual(session.serialize(), bytes);
  assert.ok(session.redo());
  assert.equal(session.ast(), pending);
  const saved = session.save();
  const reopened = open(file, saved);
  assert.equal(reopened.ast().word.bibliography.style, 'MLA');
  const store = Buffer.from(unzipSync(saved)['customXml/item1.xml']).toString();
  assert.match(store, /SelectedStyle="\\MLA\.XSL" StyleName="MLA"/u);
  assert.match(store, /URI="http:\/\/schemas\.openxmlformats\.org\/bibliographicStyle\/MLA"/u);
  for (const [label, result] of Object.entries(bibliographyResults.MLA)) {
    const { field, visible } = findByLabel(reopened, label);
    assert.equal(field.result, result, label);
    assert.equal(visible, result, label);
  }
  assertUnchangedParts(saved, ['customXml/item1.xml', 'word/document.xml']);
  assert.equal(session.state().legacyFallbackCount, 0);
  session.close();
  assert.deepEqual(unzipSync(compileDocxArchive(pending, readOoxmlArchive(bytes))), unzipSync(saved));
  copy('bibliography-styles-detached-ast.docx', saved);
});

test('DOCX-E214 inserts a source-backed Word citation at the caret and reopens the selected native tag', () => {
  const session = open(file, bytes);
  const paragraph = session.ast().word.blocks.find(block => block.text.startsWith('Method follow-up:'));
  assert.throws(() => session.apply({ kind: 'word.insertCitation', paragraphId: paragraph.id, offset: paragraph.text.length, sourceTag: 'Missing01' }),
    /could not be resolved/u);
  assert.deepEqual(session.serialize(), bytes);
  session.apply({ kind: 'word.insertCitation', paragraphId: paragraph.id, offset: paragraph.text.length, sourceTag: 'Chen19' });
  const saved = session.save();
  const { field, visible } = findByLabel(open(file, saved), 'Method follow-up');
  assert.equal(field.instruction, 'CITATION "Chen19"');
  assert.deepEqual(field.bibliographyTags, ['Chen19']);
  assert.equal(visible, '(Chen, 2019)');
  assertUnchangedParts(saved, ['word/document.xml']);
  assert.equal(session.state().legacyFallbackCount, 0);
});

test('DOCX-E215 generates a multiline native bibliography field and reopens every rendered record', () => {
  const session = open(file, bytes);
  const paragraph = session.ast().word.blocks.find(block => block.text.startsWith('Additional listing:'));
  session.apply({ kind: 'word.insertBibliography', paragraphId: paragraph.id, offset: paragraph.text.length });
  const saved = session.save();
  const { field, visible } = findByLabel(open(file, saved), 'Additional listing');
  assert.equal(field.representation, 'complex');
  assert.equal(field.instruction, 'BIBLIOGRAPHY');
  assert.equal(field.result, bibliographyResults.APA['Source bibliography']);
  assert.equal(visible, field.result);
  assert.match(Buffer.from(unzipSync(saved)['word/document.xml']).toString(),
    /<w:instrText[^>]*>BIBLIOGRAPHY<\/w:instrText>[\s\S]{0,390}<w:br\/>/u);
  assertUnchangedParts(saved, ['word/document.xml']);
  assert.equal(session.state().legacyFallbackCount, 0);
  copy('bibliography-register-native-saved.docx', saved);
});
