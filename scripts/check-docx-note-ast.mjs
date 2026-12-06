import assert from 'node:assert/strict';
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import test from 'node:test';
import { unzipSync } from 'fflate';
import { compileDocxArchive } from '../dist/tree/node_modules/@mokrew/growth.document.docx/dist/engine/docxRuntime/compiler/package.js';
import { createDocxDocumentSession } from '../dist/tree/node_modules/@mokrew/growth.document.docx/dist/engine/docxRuntime/session.js';

const fixtureRoot = resolve(process.argv[2] ?? '../../test_echo_code/test1');
const output = process.argv[3];
const file = name => join(fixtureRoot, '__echoink_document_fixtures__', 'docx', name);
const open = name => createDocxDocumentSession(name, readFileSync(file(name)));
const raw = bytes => Buffer.from(bytes).toString('utf8');
const nodes = element => element.children.flatMap(child => child.kind === 'element' ? [child, ...nodes(child)] : []);
const attribute = (element, name) => element.attributes.find(item => item.name.localName === name)?.value;

function witness(name, bytes) {
  if (!output) return;
  mkdirSync(output, { recursive: true });
  writeFileSync(join(output, name), bytes);
}

function noteMarker(word, paragraphId, type, id, offset) {
  const paragraph = word.blocks.find(block => block.id === paragraphId);
  const index = paragraph.runs.findIndex(run => run.noteReference?.noteType === type && run.noteReference.noteId === id);
  assert.ok(index >= 0, type + ':' + id);
  assert.equal(paragraph.runs.slice(0, index).reduce((end, run) => end + run.text.length, 0), offset);
  return paragraph;
}

function assertChangedParts(ast, expected) {
  assert.deepEqual(ast.xmlParts.filter(part => part.modified).map(part => part.path).sort(), [...expected].sort());
}

test('DOCX native note transaction edits linked custom footnote and endnote parts and their settings snapshot', async () => {
  const name = 'docx-90-spillway-separate-stories.docx';
  const session = open(name);
  const footnotes = 'word/annotations/field-notes.xml';
  const endnotes = 'word/notes/closing-record.xml';
  const settings = 'word/settings.xml';
  const source = unzipSync(readFileSync(file(name)));
  const original = session.ast();
  const paragraph = original.word.blocks.find(block => block.id === 'word:para:00009002');
  assert.ok(paragraph?.text.length >= 8);
  assert.equal(original.word.footnotes[0].id, '9');
  assert.equal(original.word.endnotes[0].id, '11');
  const commands = [
    { kind: 'word.insertNote', paragraphId: paragraph.id, offset: 2, noteType: 'footnote', text: 'Record leaf calibration.' },
    { kind: 'word.insertNote', paragraphId: paragraph.id, offset: 5, noteType: 'footnote', text: 'Removed draft note.' },
    { kind: 'word.insertNote', paragraphId: paragraph.id, offset: 8, noteType: 'endnote', text: 'Archived calibration memorandum.' },
    { kind: 'word.updateNote', noteType: 'footnote', noteId: '10', text: 'Record the approved leaf calibration.' },
    { kind: 'word.updateNoteSpecialStory', noteType: 'footnote', storyKind: 'continuation-separator', text: 'Calibrations continued' },
    { kind: 'word.updateNoteSpecialStory', noteType: 'endnote', storyKind: 'continuation-notice', text: 'Archive continues' },
    { kind: 'word.deleteNote', noteType: 'footnote', noteId: '11' },
  ];
  const expectedParts = [original.mainPart.path, footnotes, endnotes, settings].sort();
  const changed = session.apply({ kind: 'document.batch', commands });
  assert.deepEqual([...changed.changedParts].sort(), expectedParts);
  const savedAst = session.ast();
  assertChangedParts(savedAst, expectedParts);
  assert.ok(Object.isFrozen(savedAst) && Object.isFrozen(savedAst.xmlParts));
  assert.ok(savedAst.xmlParts.filter(part => part.modified).every(part => Object.isFrozen(part.tree)));
  assert.equal(session.state().legacyFallbackCount, 0);

  const verify = doc => {
    const { word } = doc.preview();
    assert.deepEqual(word.footnotes.map(note => note.id), ['9', '10']);
    assert.deepEqual(word.endnotes.map(note => note.id), ['11', '12']);
    assert.equal(word.footnotes[0].text, original.word.footnotes[0].text);
    assert.equal(word.footnotes[1].text, commands[3].text);
    assert.equal(word.endnotes[0].text, original.word.endnotes[0].text);
    assert.equal(word.endnotes[1].text, commands[2].text);
    assert.equal(noteMarker(word, paragraph.id, 'footnote', '10', 2).text, paragraph.text);
    assert.equal(noteMarker(word, paragraph.id, 'endnote', '12', 8).text, paragraph.text);
    for (const [kind, partPath, id] of [['footnote', footnotes, '10'], ['endnote', endnotes, '12']]) {
      assert.ok(word.stories.some(story => story.kind === kind && story.partPath === partPath
        && story.anchorParagraphId === paragraph.id && story.id.endsWith(':' + id)));
    }
    assert.ok(word.noteSpecialStories.some(note => note.kind === 'continuation-separator' && note.text === 'Calibrations continued'));
    assert.ok(word.noteSpecialStories.some(note => note.kind === 'continuation-notice' && note.text === 'Archive continues'));
    assert.ok(!word.blocks.find(block => block.id === paragraph.id).runs
      .some(run => run.noteReference?.noteType === 'footnote' && run.noteReference.noteId === '11'));
  };
  verify(session);
  const settingsNodes = savedAst.xmlParts.find(part => part.path === settings).tree.children.find(node => node.kind === 'element').children
    .filter(node => node.kind === 'element');
  assert.deepEqual(settingsNodes.filter(node => ['footnotePr', 'endnotePr', 'compat'].includes(node.name.localName))
    .map(node => node.name.localName), ['footnotePr', 'endnotePr', 'compat']);
  const saved = session.serialize();
  const parts = unzipSync(saved);
  const compiled = unzipSync(compileDocxArchive(savedAst, new Map(Object.entries(source))));
  assert.deepEqual(compiled, parts);
  assert.deepEqual(Object.keys(parts).filter(path => !Buffer.from(parts[path]).equals(Buffer.from(source[path]))).sort(), expectedParts);
  assert.doesNotMatch(raw(parts[footnotes]), /Removed draft note/u);
  assert.doesNotMatch(raw(parts[original.mainPart.path]), /footnoteReference[^>]+w:id="11"/u);
  const reopened = createDocxDocumentSession(name, saved);
  verify(reopened);
  assert.deepEqual((await reopened.validateSchema()).issues, (await open(name).validateSchema()).issues);
  assert.ok(session.undo());
  assert.deepEqual(session.serialize(), readFileSync(file(name)));
  assert.ok(session.redo());
  verify(session);
  witness('docx-90-native-note-transaction.docx', saved);
});

test('DOCX converts a footnote across AST parts, retains its external link and extension, and reopens with intact adjacent notes', async () => {
  const name = 'docx-52-caption-note-register.docx';
  const session = open(name);
  const original = session.ast();
  const partPath = 'word/endnotes.xml';
  const expectedParts = [original.mainPart.path, 'word/footnotes.xml', partPath, 'word/_rels/endnotes.xml.rels'];
  session.apply({ kind: 'word.convertFootnoteToEndnote', noteId: '7' });
  assertChangedParts(session.ast(), expectedParts);
  const verify = doc => {
    const { word } = doc.preview();
    assert.deepEqual(word.footnotes.map(note => note.id), ['8']);
    assert.deepEqual(word.endnotes.map(note => note.id), ['7', '8']);
    assert.equal(word.endnotes[0].text, original.word.endnotes[0].text);
    const converted = word.endnotes[1];
    assert.match(converted.text, /Quality assurance excerpt/u);
    assert.equal(converted.paragraphId, original.word.footnotes[0].paragraphId);
    const rels = doc.ast().container.relationshipSets.find(set => set.sourcePart === partPath);
    assert.ok(rels.relationships.some(relation => relation.targetMode === 'External' && relation.target === 'https://example.org/inspection-note'));
    const endnotesTree = doc.ast().xmlParts.find(part => part.path === partPath).tree;
    const native = nodes(endnotesTree).find(node => node.name.localName === 'endnote' && attribute(node, 'id') === '8');
    const content = nodes(native);
    assert.ok(content.some(node => node.name.localName === 'endnoteRef'));
    assert.ok(content.some(node => node.name.localName === 'p' && attribute(node, 'ledger') === 'QA-21'));
    assert.ok(content.some(node => node.name.localName === 'pStyle' && attribute(node, 'val') === 'EndnoteText'));
  };
  verify(session);
  const saved = session.serialize();
  const reopened = createDocxDocumentSession(name, saved);
  verify(reopened);
  assert.deepEqual((await reopened.validateSchema()).issues, (await open(name).validateSchema()).issues);
  witness('docx-52-native-note-conversion.docx', saved);
});

test('DOCX creates valid Strict note parts and unifies package changes with the native body snapshot', async () => {
  const name = 'docx-37-canal-service-notice-strict.docx';
  const session = open(name);
  const original = session.ast();
  assert.equal(original.word.documentFamily, 'strict');
  const paragraph = original.word.blocks.find(block => block.type === 'paragraph' && block.text.length >= 7);
  const foot = { kind: 'word.insertNote', paragraphId: paragraph.id, offset: 2, noteType: 'footnote', text: 'Calibrated at the upstream gate.' };
  const end = { kind: 'word.insertNote', paragraphId: paragraph.id, offset: 6, noteType: 'endnote', text: 'The certificate is on record.' };
  assert.throws(() => session.apply({ kind: 'document.batch', commands: [foot, { ...end, offset: -1 }] }), /note offset|offset/u);
  assert.strictEqual(session.ast(), original);
  session.apply({ kind: 'document.batch', commands: [foot, end] });
  assertChangedParts(session.ast(), ['[Content_Types].xml', '_rels/brief.xml.rels', 'brief.xml', 'footnotes.xml', 'endnotes.xml', 'settings.xml']);
  const saved = session.serialize();
  const parts = unzipSync(saved);
  const rels = raw(parts['_rels/brief.xml.rels']);
  for (const role of ['footnotes', 'endnotes', 'settings']) {
    assert.ok(rels.includes(`Type="http://purl.oclc.org/ooxml/officeDocument/relationships/${role}" Target="${role}.xml"`));
  }
  const reopened = createDocxDocumentSession(name, saved);
  const { word } = reopened.preview();
  noteMarker(word, paragraph.id, 'footnote', '1', 2);
  noteMarker(word, paragraph.id, 'endnote', '1', 6);
  assert.equal(word.footnotes[0].text, foot.text);
  assert.equal(word.endnotes[0].text, end.text);
  assert.deepEqual((await reopened.validateSchema()).issues, []);
  witness('docx-37-strict-new-note-parts.docx', saved);
});
