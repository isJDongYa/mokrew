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
import { assertWordStructureEdits, structureFixtures, wordStructureEdits } from '../check-docx-structure-desktop.mjs';

const checkFiles = documentCheck('docx', 'direct-ast');
const { writeOoxmlArchive } = await installed('document/dist/opc/opc/package.js');
const { compileDocxArchive, compileDocxPackageEntries } = await installed('growth.document.docx/dist/engine/docxRuntime/compiler/package.js');
const { readDocxXmlPart } = await installed('growth.document.docx/dist/engine/docxRuntime/parser/xmlPart.js');
const { createDocxDocumentSession: open } = await installed('growth.document.docx/dist/engine/docxRuntime/session.js');

const fixtureRoot = checkFiles.root;
const output = checkFiles.output;
const fixture = name => join(fixtureRoot, '__echoink_document_fixtures__', 'docx', name);
const documentName = 'docx-43-east-canal-shift-register.docx';
const paragraph = (blocks, prefix) => blocks.find(block => block.type === 'paragraph' && block.text.startsWith(prefix));
const table = blocks => blocks.find(block => block.type === 'table' && block.caption === 'Pressure readings');
const sourceText = 'Maintenance packet';

function verifyDocument(session, paragraphId, rowId, oldWidth) {
  const original = session.ast();
  const revision = session.state().revision;
  const { word } = original;
  const state = paragraph(word.blocks, sourceText);
  assert.equal(state.id, paragraphId);
  assert.equal(state.runs[0].text, 'Maintenance');
  assert.equal(state.runs[0].bold, true);
  const grid = table(word.blocks);
  assert.equal(grid.rows[0].id, rowId);
  assert.equal(grid.rows[0].repeatHeader, true);
  assert.equal(word.sections[0].pageLayout.width, oldWidth + 24);
  const render = session.preview();
  assert.equal(render.word.sections[0].pageLayout.width, oldWidth + 24);
  assert.deepEqual(paragraph(render.word.blocks, sourceText).runs, state.runs);
  assert.strictEqual(session.ast(), original);
  assert.equal(session.state().revision, revision);
}

test('DOCX direct AST combines text formatting, table insertion and sectional layout in one transaction', async () => {
  const input = readFileSync(fixture(documentName));
  const originalEntries = unzipSync(input);
  const session = open(documentName, input);
  const before = session.ast();
  const originalSchema = await session.validateSchema();
  const target = paragraph(before.word.blocks, sourceText);
  const grid = table(before.word.blocks);
  const section = before.word.sections[0];
  const format = {
    kind: 'word.setRunFormat', paragraphId: target.id, startOffset: 0, endOffset: 11, format: { bold: true },
  };
  const validEdits = [
    format,
    { kind: 'word.insertTableRow', tableId: grid.id, referenceRowId: grid.rows[0].id, position: 'after' },
    { kind: 'word.setSectionLayout', sectionId: section.id, pageWidth: section.pageLayout.width + 24 },
  ];

  assert.equal(before.mainPart.modified, false);
  assert.ok(Object.isFrozen(before.mainPart.tree.children));
  assert.equal(before.word.documentFamily, 'transitional');
  assert.equal(before.mainPart.path, 'word/document.xml');
  const parsedMain = readDocxXmlPart(before.mainPart.path, new Map(Object.entries(originalEntries)));
  assert.equal(parsedMain.tree.children.find(node => node.kind === 'element').name.localName, 'document');
  assert.deepEqual(parsedMain.tree, before.mainPart.tree);

  assert.throws(() => session.apply({
    kind: 'document.batch',
    commands: [format, { ...format, paragraphId: 'missing-docx-paragraph' }],
  }), /not found/u);
  assert.strictEqual(session.ast(), before);
  assert.equal(session.state().revision, 0);
  assert.deepEqual(session.serialize(), input);

  assert.throws(() => session.apply({
    kind: 'document.batch', commands: [format, { kind: 'word.unsupportedEdit' }],
  }), /DOCX does not support edit command word\.unsupportedEdit/u);
  assert.equal(session.ast(), before);
  assert.equal(session.state().revision, 0);
  assert.deepEqual(session.serialize(), input);

  for (const [index,property] of [[1,'tableId'],[2,'sectionId']]) {
    const commands = validEdits.map((command,i) => i === index ? {...command,[property]:'missing-target'} : command);
    const state = session.state();
    assert.throws(() => session.apply({kind:'document.batch', commands}),e => e.commandIndex === index);
    assert.equal(session.ast(),before);
    assert.deepEqual(session.state(),state);
    assert.deepEqual(session.serialize(),input);
  }
  const receipt = session.apply({ kind: 'document.batch', commands: validEdits });
  const after = session.ast();
  assert.equal(receipt.revision, 1);
  assert.deepEqual(receipt.changedParts, [before.mainPart.path]);
  assert.ok(receipt.changedNodeIds.includes(target.meta.nodeId));
  assert.ok(after.mainPart.modified);
  assert.notStrictEqual(after.mainPart.tree, before.mainPart.tree);
  assert.ok(Object.isFrozen(after.mainPart.tree.children));
  assert.equal(paragraph(before.word.blocks, sourceText).runs[0].bold, target.runs[0].bold);
  assert.equal(table(after.word.blocks).rows.length, grid.rows.length + 1);
  assert.deepEqual(readFileSync(fixture(documentName)), input);
  verifyDocument(session, target.id, grid.rows[0].id, section.pageLayout.width);

  assert.equal(session.undo(), true);
  assert.strictEqual(session.ast(), before);
  assert.deepEqual(session.serialize(), input);
  assert.equal(session.redo(), true);
  assert.strictEqual(session.ast(), after);
  verifyDocument(session, target.id, grid.rows[0].id, section.pageLayout.width);
  const unchanged = session.apply(format);
  assert.equal(unchanged.changed, false);
  assert.equal(session.state().revision, receipt.revision + 2, 'undo and redo each publish a fresh revision');
  assert.equal(session.state().stateId, receipt.stateId);
  assert.equal(unchanged.revision, session.state().revision);
  assert.strictEqual(session.ast(), after);

  const outputBytes = session.serialize();
  const compiledEntries = unzipSync(outputBytes);
  assert.deepEqual(Object.keys(compiledEntries).sort(), Object.keys(originalEntries).sort());
  for (const path of Object.keys(originalEntries)) {
    if (path !== after.mainPart.path) {
      assert.deepEqual(compiledEntries[path], originalEntries[path], path);
    }
  }
  const fromSnapshot = compileDocxPackageEntries(after.xmlParts, new Map(Object.entries(originalEntries)));
  const compilerOnly = open(documentName, writeOoxmlArchive(fromSnapshot));
  const reopened = open(documentName, outputBytes);
  const fullBytes = compileDocxArchive(after,new Map(Object.entries(originalEntries)),'full');
  const full = open(documentName,fullBytes);
  assert.deepEqual(full.preview().word, reopened.preview().word);
  assert.deepEqual(full.ast().container.relationshipSets, reopened.ast().container.relationshipSets);
  verifyDocument(compilerOnly, target.id, grid.rows[0].id, section.pageLayout.width);
  verifyDocument(reopened, target.id, grid.rows[0].id, section.pageLayout.width);
  assert.equal(table(reopened.ast().word.blocks).rows.length, grid.rows.length + 1);
  // This authored sample already carries schema diagnostics in its table and glossary.
  // The edit must not add diagnostics; the Strict sample below requires a clean round trip.
  assert.deepEqual((await reopened.validateSchema()).issues, originalSchema.issues);

  assert.equal(session.undo(), true);
  assert.equal(session.state().canRedo, true);
  assert.ok(session.apply({ ...format, format: { italic: true } }).changed);
  assert.equal(session.state().canRedo, false);
  assert.equal(session.redo(), false);
  assert.notStrictEqual(session.ast(), after);

  writeFileSync(join(output, 'docx-43-ast-text-table-and-section.docx'), outputBytes);
});

test('DOCX native parser and compiler retain Strict main part and unrelated package entries', async () => {
  const name = 'docx-37-canal-service-notice-strict.docx';
  const input = readFileSync(fixture(name));
  const archive = unzipSync(input);
  const session = open(name, input);
  const before = session.ast();
  assert.equal(before.word.documentFamily, 'strict');
  const target = before.word.blocks.find(block => block.type === 'paragraph' && block.text.length > 2);
  assert.ok(target);
  const section = before.word.sections[0];
  session.apply({ kind: 'document.batch', commands: [
    { kind: 'word.setRunFormat', paragraphId: target.id, startOffset: 0, endOffset: 2, format: { italic: true } },
    { kind: 'word.insertTable', afterParagraphId: target.id, rows: 2, columns: 2 },
    { kind: 'word.setSectionLayout', sectionId: section.id, pageWidth: section.pageLayout.width + 24 },
  ] });
  assert.equal(session.ast().mainPart.modified, true);
  const table = session.ast().word.blocks.find(block => block.type === 'table');
  session.apply({ kind: 'document.batch', commands: [
    { kind: 'word.setTableProperties', tableId: table.id, properties: {
      width: { type: 'percent', value: 37.5 },
      borders: { top: { style: 'single' }, left: { style: 'double' }, right: { style: 'single' } },
    } },
    { kind: 'word.setTableCellProperties', tableId: table.id, cellId: table.rows[0].cells[0].id, properties: {
      width: { type: 'points', value: 67.5 },
      margins: { left: 6.25, right: 9.5 },
    } },
  ] });
  const saved = session.serialize();
  const reopened = open(name, saved);
  assert.equal(reopened.ast().word.documentFamily, 'strict');
  const reopenedTable = reopened.ast().word.blocks.find(block => block.type === 'table');
  assert.equal(reopenedTable.rows.length, 2);
  const xml = reopened.readPart(before.mainPart.path).toString('utf8');
  assert.match(xml, /<w:tblW(?=[^>]*w:w="37\.5%")(?=[^>]*w:type="pct")/u);
  assert.match(xml, /<w:tblBorders><w:top[^>]*\/><w:start[^>]*w:val="double"[^>]*\/><w:end[^>]*\/><\/w:tblBorders>/u);
  assert.match(xml, /<w:tcW(?=[^>]*w:w="67\.5pt")(?=[^>]*w:type="dxa")/u);
  assert.match(xml, /<w:tcMar><w:start[^>]*w:w="6\.25pt"[^>]*\/><w:end[^>]*w:w="9\.5pt"/u);
  assert.equal(reopened.ast().word.sections[0].pageLayout.width, section.pageLayout.width + 24);
  assert.equal(reopened.ast().word.blocks.find(block => block.id === target.id).runs[0].italic, true);
  const result = unzipSync(saved);
  for (const path of Object.keys(archive)) {
    if (path !== before.mainPart.path) assert.deepEqual(result[path], archive[path]);
  }
  assert.equal((await reopened.validateSchema()).invalidParts, 0);
  writeFileSync(join(output, 'docx-37-direct-ast-strict.docx'), saved);
});

test('DOCX original and final views use scratch ASTs and preserve comments when text revisions are resolved', () => {
  const name = 'docx-05-tracked-changes-comments.docx';
  const input = readFileSync(fixture(name));
  const session = open(name, input);
  const baseline = session.ast();
  const reviewText = (word) => paragraph(word.blocks, '报告已记录').text;
  assert.equal(reviewText(session.preview({ reviewMode: 'original' }).word), '报告已记录 未复核');
  assert.equal(reviewText(session.preview({ reviewMode: 'final' }).word), '报告已记录 复核通过');
  assert.strictEqual(session.ast(), baseline);
  assert.deepEqual(session.serialize(), input);
  const { revision, changedParts } = session.apply({ kind: 'document.batch', commands: [
    { kind: 'word.resolveRevision', revisionId: '11', resolution: 'accept' },
    { kind: 'word.resolveRevision', revisionId: '10', resolution: 'reject' },
  ] });
  assert.equal(revision, 1);
  assert.deepEqual(changedParts, [baseline.mainPart.path]);
  const edited = session.ast();
  assert.equal(edited.mainPart.modified, true);
  assert.equal(edited.word.revisions.length, 0);
  assert.equal(reviewText(session.preview({ reviewMode: 'final' }).word), '报告已记录 未复核复核通过');
  assert.equal(edited.word.comments.length, baseline.word.comments.length);
  assert.equal(baseline.word.revisions.length, 2);

  const saved = session.serialize();
  const originalEntries = unzipSync(input);
  const savedEntries = unzipSync(saved);
  assert.deepEqual(savedEntries['word/comments.xml'], originalEntries['word/comments.xml']);
  const reopened = open(name, saved);
  assert.equal(reviewText(reopened.ast().word), '报告已记录 未复核复核通过');
  assert.equal(reopened.ast().word.revisions.length, 0);
  assert.ok(session.undo());
  assert.strictEqual(session.ast(), baseline);
  assert.equal(reviewText(session.preview({ reviewMode: 'original' }).word), '报告已记录 未复核');
  writeFileSync(join(output, 'docx-05-review-ast.docx'), saved);
});

test('DOCX compiles combined page, column and section breaks from the modified native tree without edit history', async () => {
  const [name] = structureFixtures;
  const input = readFileSync(fixture(name));
  const session = open(name, input);
  const baseline = session.ast();
  const originalSchema = await session.validateSchema();
  const entries = new Map(Object.entries(unzipSync(input)));
  const plan = wordStructureEdits(baseline.word);
  const storyPaths = {
    headers: [['default', 'word/header1.xml'], ['first', 'word/header3.xml'], ['even', 'word/header2.xml']],
    footers: [['default', 'word/footer1.xml'], ['first', 'word/footer3.xml'], ['even', 'word/footer2.xml']],
  };
  for (const [index, section] of baseline.word.sections.entries()) {
    for (const [kind, paths] of Object.entries(storyPaths)) {
      assert.deepEqual(section[kind].map(story => [story.type, story.partPath, story.inherited]),
        paths.map(([type, path]) => [type, path, index !== 0]));
    }
  }
  const commands = [...plan.sections, ...plan.breaks].map(step => step.command);
  const result = session.apply({ kind: 'document.batch', commands });
  assert.deepEqual(result.changedParts, [baseline.mainPart.path]);
  const snapshot = session.ast();
  assert.equal(snapshot.mainPart.modified, true);
  assert.deepEqual(snapshot.xmlParts.filter(part => part.modified).map(part => part.path), [baseline.mainPart.path]);
  assertWordStructureEdits(snapshot.word, plan);
  assertWordStructureEdits(session.preview().word, plan);

  const compiled = compileDocxPackageEntries(snapshot.xmlParts, entries);
  const output = writeOoxmlArchive(compiled);
  assert.deepEqual(unzipSync(session.serialize()), unzipSync(output));
  const reopened = open(name, output);
  assertWordStructureEdits(reopened.ast().word, plan);
  for (const section of reopened.ast().word.sections) {
    for (const [kind, paths] of Object.entries(storyPaths)) {
      assert.deepEqual(section[kind].map(story => [story.type, story.partPath]), paths);
    }
  }
  assert.deepEqual((await reopened.validateSchema()).issues, originalSchema.issues);
  for (const [path, bytes] of entries) {
    if (path !== baseline.mainPart.path) assert.deepEqual(compiled.get(path), Buffer.from(bytes));
  }
  assert.equal(session.undo(), true);
  assert.strictEqual(session.ast(), baseline);
  assert.equal(session.redo(), true);
  assert.strictEqual(session.ast(), snapshot);
});

test('DOCX section layout preserves odd twips through AST reads, orientation changes and a subsequent edit', () => {
  const name = 'docx-01-operations-handbook.docx';
  const session = open(name, readFileSync(fixture(name)));
  const first = doc => doc.ast().word.sections[0];
  const sectionId = first(session).id;
  const {margins} = first(session).pageLayout;
  assert.equal(margins.top,1123/20);
  assert.equal(margins.bottom,979/20);
  const set = (doc, values) => doc.apply({kind:'word.setSectionLayout',sectionId,...values});
  const measure = doc => {
    const {width,height,margins}=first(doc).pageLayout;
    return [width*20,height*20,margins.top*20,margins.bottom*20].map(Math.round);
  };
  set(session,{pageWidth:7087/20,pageHeight:9978/20});
  assert.deepEqual(measure(session),[7087,9978,1123,979]);
  set(session,{orientation:'landscape'});
  assert.deepEqual(measure(session),[9978,7087,1123,979]);
  const reopened=open(name,session.serialize());
  const page=first(reopened).pageLayout;
  set(reopened,{pageWidth:page.width,pageHeight:page.height,margins:{...page.margins,left:34.05}});
  const saved=open(name,reopened.serialize());
  assert.deepEqual(measure(saved),[9978,7087,1123,979]);
  assert.equal(first(saved).pageLayout.margins.left,34.05);
});
