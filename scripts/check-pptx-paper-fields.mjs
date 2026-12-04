import assert from 'node:assert/strict';
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { pathToFileURL } from 'node:url';
import { test } from 'node:test';
import { unzipSync } from 'fflate';

const fixtures = resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/pptx');
const output = resolve(process.argv[3] ?? 'dist/test-results/pptx-paper-fields');
const tree = resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree');
const { createPptxDocumentSession } = await import(pathToFileURL(join(tree,
  'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime/session.js')).href);
const fixture = join(fixtures, 'pptx-57-handout-paper-slide-fields-and-notes.pptx');
const raw = readFileSync(fixture);
const text = (archive, name) => Buffer.from(archive[name]).toString('utf8');
const footer = 'Field office A & B';
const notes = ['Intake notes revised for the afternoon shift.', 'Log the final sample count.'];
const numbered = slide => slide.elements.find(value => value.placeholder?.type === 'sldNum');
const footed = slide => slide.elements.find(value => value.placeholder?.type === 'ftr');

test('PPTX-E340–E343 round trip notes, native handout paper and per-slide footer fields', () => {
  const native = createPptxDocumentSession(fixture, raw);
  let bytes;
  const starting = native.ast().presentation;
  const master = starting.handoutMasters[0];
  const header = master.elements.find(shape => shape.placeholder?.type === 'hdr');
  const first = starting.slides[0], second = starting.slides[1];
  assert.deepEqual(starting.notesSize, { width: 6858000, height: 9144000 });
  assert.equal(starting.properties.firstSlideNumber, 7);
  assert.equal(numbered(first), undefined);
  assert.equal(numbered(second), undefined);
  try {
    assert.equal(native.apply({ kind: 'presentation.setNotesText', slideId: second.id,
      paragraphs: notes.map(text => ({ runs: [{ text }] })) }).changed, true);
    assert.equal(native.apply({ kind: 'presentation.setHandoutPaper', masterPartPath: master.partPath,
      width: 9144000, height: 6858000 }).changed, true);
    assert.equal(native.apply({ kind: 'presentation.setSlideFooter', slideId: second.id,
      showNumber: true, footer }).changed, true);
    assert.equal(native.apply({ kind: 'presentation.setSlideFooter', slideId: second.id,
      showNumber: true, footer }).changed, false);
    assert.equal(native.state().legacyFallbackCount, 0);
    bytes = native.serialize();
  } finally { native.close(); }
  const saved = unzipSync(bytes);
  const original = unzipSync(raw);
  assert.deepEqual(saved[first.partPath], original[first.partPath]);
  assert.match(text(saved, 'ppt/presentation.xml'), /<p:notesSz cx="9144000" cy="6858000"\s*\/>/u);
  assert.match(text(saved, second.partPath), /<p:ph type="sldNum"[^>]*\/?>/u);
  assert.match(text(saved, second.partPath), /<a:fld id="\{[0-9A-F-]{36}\}" type="slidenum"><a:t>8<\/a:t><\/a:fld>/u);
  assert.match(text(saved, second.partPath), /<p:ph type="ftr"[^>]*\/?>/u);
  assert.match(text(saved, second.partPath), /<a:t>Field office A &amp; B<\/a:t>/u);
  assert.match(text(saved, second.notes.partPath), /Log the final sample count/u);
  const reopened = createPptxDocumentSession(fixture, bytes);
  try {
    const deck = reopened.ast().presentation;
    assert.deepEqual(deck.notesSize, { width: 9144000, height: 6858000 });
    const currentHeader = deck.handoutMasters[0].elements.find(shape => shape.placeholder?.type === 'hdr');
    assert.equal(currentHeader.bounds.x, Math.round(header.bounds.x * 4 / 3));
    assert.equal(currentHeader.bounds.height, Math.round(header.bounds.height * 3 / 4));
    assert.equal(deck.slides[1].notes.text, notes.join('\n'));
    assert.equal(numbered(deck.slides[0]), undefined);
    assert.equal(footed(deck.slides[0]), undefined);
    assert.equal(numbered(deck.slides[1]).text, '8');
    assert.equal(footed(deck.slides[1]).text, footer);
    assert.equal(reopened.apply({ kind: 'presentation.setSlideFooter', slideId: second.id, showNumber: false, footer: null }).changed, true);
    assert.equal(numbered(reopened.ast().presentation.slides[1]), undefined);
    assert.equal(footed(reopened.ast().presentation.slides[1]), undefined);
  } finally { reopened.close(); }
  mkdirSync(output, { recursive: true });
  writeFileSync(join(output, 'pptx-57-paper-fields-native-reopened.pptx'), bytes);
});
