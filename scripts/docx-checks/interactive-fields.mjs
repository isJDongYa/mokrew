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
import { glossaryFields, autoTextName, autoTextValue, interactiveFieldFixtures, routingAnswer, terminalDefault } from '../docx-interactive-field-cases.mjs';

const checkFiles = documentCheck('docx', 'interactive-fields');
const { createDocxDocumentSession: open } = await installed('growth.document.docx/dist/engine/docxRuntime/session.js');

const samples = checkFiles.root;
const output = checkFiles.output;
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
  const refs=bodyFields(reopened).filter(f=>/^REF\s+RoutingPeriod\b/iu.test(f.instruction));
  assert.equal(refs.length,3);
  const refresh={kind:'word.refreshFields',fieldIds:refs.map(f=>f.id),report:true};
  const before=reopened.ast();
  const result=reopened.apply(refresh);
  assert.deepEqual(result.diagnostics.map(d=>d.reason),['field-unchanged','field-unchanged','field-locked']);
  assert.equal(reopened.ast(),before);
  assert.deepEqual(reopened.serialize(),saved);
  const bookmark = reopened.ast().word.bookmarks.find(item => item.name === 'RoutingPeriod');
  assert.equal(bookmark.startParagraphId, ask.paragraphId);
  assert.equal(bookmark.endParagraphId, ask.paragraphId);
  const xml = nativeParts(saved);
  assert.match(xml, /w:name="RoutingPeriod"\/><w:fldSimple w:instr="ASK [^"]+"[^>]*><w:r><w:rPr><w:vanish w:val="1"\/>/u);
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
  nativeParts(saved);
  writeFileSync(join(output, 'interactive-field-register-native-saved.docx'), saved);
});

test('WF-005 AUTOTEXT preserves rich runs and leaves missing or locked caches intact',()=>{
  const input=glossaryFields(initial);
  const session=open(name,input);
  const originalFields=bodyFields(session);
  const values=s=>bodyFields(s).map(f=>f.result);
  const expected=['OLD','OLD','Locked','OLD','OLD','Locked'];
  assert.deepEqual(values(session).slice(0,6),expected);
  const check=s=>{
    const next=values(s);
    assert.deepEqual(next.slice(0,6),[autoTextValue,'OLD','Locked',autoTextValue,'OLD','Locked']);
    assert.deepEqual(next.slice(6),originalFields.slice(6).map(f=>f.result));
    assert.deepEqual(bodyFields(s).map(f=>f.instruction),originalFields.map(f=>f.instruction));
    for(const i of [0,3]){
      const p=s.ast().word.blocks.find(p=>p.id===bodyFields(s)[i].paragraphId);
      const span=p.runs.findIndex(r=>r.text==='Check the ');
      assert.notEqual(span,-1);
      assert.equal(p.runs[span].bold,true);
      assert.equal(p.runs[span].color,'#234599');
      assert.equal(p.runs[span+1].italic,true);
    }
  };
  const refresh=s=>s.apply({kind:'word.refreshFields',report:true,fieldIds:bodyFields(s).slice(0,6).map(f=>f.id)});
  const result=refresh(session);
  assert.deepEqual(result.changedParts,['word/document.xml']);
  check(session);
  assert.ok(session.undo());
  assert.deepEqual(session.serialize(),input);
  assert.ok(session.redo());
  check(session);
  const saved=session.save();
  const reopened=open(name,saved);
  check(reopened);
  const original=unzipSync(input),after=unzipSync(saved);
  for(const path of Object.keys(original))if(path!=='word/document.xml')assert.deepEqual(after[path],original[path],path);
  assert.deepEqual(refresh(reopened).changedParts,[]);
  assert.deepEqual(reopened.serialize(),saved);
  writeFileSync(join(output,'wf005.docx'),saved);
});
