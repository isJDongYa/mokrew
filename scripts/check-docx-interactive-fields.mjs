import assert from 'node:assert/strict';
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { test } from 'node:test';
import { unzipSync } from 'fflate';
import { autoTextName, autoTextValue, interactiveFieldFixtures, routingAnswer, terminalDefault } from './docx-interactive-field-cases.mjs';
import { createDocxDocumentSession as open } from '../dist/tree/node_modules/@mokrew/growth.document.docx/dist/engine/docxRuntime/session.js';

const samples = resolve(process.argv[2] ?? '../../test_echo_code/test1');
const output = process.argv[3] && resolve(process.argv[3]);
const [name] = interactiveFieldFixtures;
const initial = readFileSync(join(samples, '__echoink_document_fixtures__', 'docx', name));
const original = unzipSync(initial);

const bodyFields = session => session.ast().word.fields.filter(item => item.sourcePartPath === 'word/document.xml');
const field = (session, opcode) => bodyFields(session).find(item => item.instruction.startsWith(opcode));
const cacheByPrefix = (session, prefix) => {
  const block = session.ast().word.blocks.find(block => block.text?.startsWith(prefix));
  assert.ok(block);
  return bodyFields(session).find(item => item.paragraphId === block.id).result;
};
function nativeParts(bytes) {
  const after = unzipSync(bytes);
  assert.deepEqual(Object.keys(original).sort(), Object.keys(after).sort());
  for (const part of Object.keys(original).filter(name => name !== 'word/document.xml')) assert.deepEqual(after[part], original[part], part);
  return Buffer.from(after['word/document.xml']).toString();
}

test('DOCX-V023 ASK writes a native bookmarked response and updates the matching unlocked references', () => {
  const session = open(name, initial);
  const ask = field(session, 'ASK ');
  assert.equal(ask.interactive.prompt, 'Which reporting week?');
  assert.equal(ask.interactive.bookmark, 'RoutingPeriod');
  assert.equal(ask.interactive.defaultValue, 'Week 23');
  assert.equal(ask.result, '');
  const patch = session.apply({ kind: 'word.answerFieldPrompt', fieldId: ask.id, answer: routingAnswer });
  assert.deepEqual(patch.changedParts, ['word/document.xml']);
  assert.ok(session.undo());
  assert.deepEqual(session.serialize(), initial);
  assert.ok(session.redo());
  const saved = session.save();
  const reopened = open(name, saved);
  assert.equal(cacheByPrefix(reopened, 'Confirmed reporting period:'), routingAnswer);
  assert.equal(cacheByPrefix(reopened, 'Repeated reporting period:'), routingAnswer);
  assert.equal(cacheByPrefix(reopened, 'Frozen reporting period:'), 'Signed earlier');
  assert.equal(field(reopened, 'ASK ').result, routingAnswer);
  const bookmark = reopened.ast().word.bookmarks.find(item => item.name === 'RoutingPeriod');
  assert.equal(bookmark.startParagraphId, ask.paragraphId);
  assert.equal(bookmark.endParagraphId, ask.paragraphId);
  const xml = nativeParts(saved);
  assert.match(xml, /w:name="RoutingPeriod"\/><w:fldSimple w:instr="ASK [^"]+"[^>]*><w:r><w:rPr><w:vanish w:val="1"\/>/u);
  assert.equal(session.state().legacyFallbackCount, 0);
});

test('DOCX-V039 FILLIN inserts the authored default for a blank answer and persists typed answers inline', () => {
  const session = open(name, initial);
  const fill = field(session, 'FILLIN ');
  assert.equal(fill.interactive.defaultValue, terminalDefault);
  assert.equal(fill.result, 'Station 2');
  assert.throws(() => session.apply({ kind: 'word.answerFieldPrompt', fieldId: fill.id, answer: '\u0001' }), /Invalid DOCX/u);
  assert.deepEqual(session.serialize(), initial);
  session.apply({ kind: 'word.answerFieldPrompt', fieldId: fill.id, answer: '' });
  let reopened = open(name, session.save());
  assert.equal(field(reopened, 'FILLIN ').result, terminalDefault);
  reopened.apply({ kind: 'word.answerFieldPrompt', fieldId: fill.id, answer: 'Station 12' });
  const saved = reopened.save();
  const result = open(name, saved);
  assert.equal(field(result, 'FILLIN ').result, 'Station 12');
  assert.equal(field(result, 'FILLIN ').instruction, fill.instruction);
  assert.equal(reopened.state().legacyFallbackCount, 0);
  assert.match(nativeParts(saved), /FILLIN [^"]+">[\s\S]{0,100}>Station 12<\/w:t>/u);
});

test('DOCX-V026 filters a native AUTOTEXTLIST by style, retains the tip, and persists a selected glossary entry', () => {
  const session = open(name, initial);
  const auto = field(session, 'AUTOTEXTLIST ');
  assert.equal(auto.result, 'Pick a routing instruction');
  assert.equal(auto.interactive.tip, 'Choose a routing note');
  assert.deepEqual(auto.interactive.options.map(item => item.name), ['Inspect lower platform', 'Inspect central landing']);
  const unrelated = session.ast().word.glossary.find(item => item.name === 'Office-only note');
  assert.throws(() => session.apply({ kind: 'word.selectAutoTextFieldEntry', fieldId: auto.id, entryId: unrelated.id }), /unavailable/u);
  const choice = auto.interactive.options.find(item => item.name === autoTextName);
  session.apply({ kind: 'word.selectAutoTextFieldEntry', fieldId: auto.id, entryId: choice.id });
  const saved = session.save();
  const reopened = open(name, saved);
  const result = field(reopened, 'AUTOTEXTLIST ');
  assert.equal(result.result, autoTextValue);
  assert.equal(result.instruction, auto.instruction);
  assert.deepEqual(result.interactive.options, auto.interactive.options);
  assert.equal(session.state().legacyFallbackCount, 0);
  nativeParts(saved);
  if (output) {
    mkdirSync(output, { recursive: true });
    writeFileSync(join(output, 'interactive-field-register-native-saved.docx'), saved);
  }
});
