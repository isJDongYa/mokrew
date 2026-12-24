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
import { headingContents, headingContentsFixtures, previousContents, linkedContentsPages } from '../docx-heading-contents-cases.mjs';

const checkFiles = documentCheck('docx', 'heading-contents');
const { createDocxDocumentSession: open } = await installed('growth.document.docx/dist/engine/docxRuntime/session.js');

const fixtureRoot = checkFiles.root;
const savedRoot = checkFiles.output;
const [file] = headingContentsFixtures;
const bytes = readFileSync(join(fixtureRoot, '__echoink_document_fixtures__', 'docx', file));
const packageBefore = unzipSync(bytes);
const initialInstruction = 'TOC \\o "1-2" \\h \\z \\u';
const pageFields = (word, group) => word.fields.filter(field => group.paragraphIds.includes(field.paragraphId)
  && field.instruction.startsWith('PAGEREF '));
function rows(session, group) {
  const word = session.ast().word;
  const byId = new Map(word.blocks.map(block => [block.id, block]));
  return group.paragraphIds.flatMap(id => {
    const block = byId.get(id);
    const text = block?.text?.trim();
    if (!text) return [];
    return [text.split('\t')];
  });
}
function pages(session) {
  const word = session.ast().word;
  let page = 1;
  const paragraphs = {};
  for (const block of word.blocks) {
    if (block.type !== 'paragraph') continue;
    paragraphs[block.id] = { label: String(page), section: 1, sectionPages: 3, physical: page };
    if (block.runs.some(run => run.break?.kind === 'page')) page++;
  }
  assert.equal(page, 3);
  return { count: 3, paragraphs };
}
function verifyNativeParts(archive) {
  const after = unzipSync(archive);
  assert.deepEqual(Object.keys(after).sort(), Object.keys(packageBefore).sort());
  for (const partPath of Object.keys(after).filter(name => name !== 'word/document.xml')) assert.deepEqual(after[partPath], packageBefore[partPath], partPath);
  return Buffer.from(after['word/document.xml']).toString();
}

test('DOCX-E208 inserts a native multi-paragraph contents field from Heading 1–2 with named native bookmark links', () => {
  const session = open(file, bytes);
  const source = session.ast().word.blocks.find(block => block.text === 'Placement for new contents');
  const operation = session.apply({ kind: 'word.insertHeadingContents', afterParagraphId: source.id, depth: 2, pagination: pages(session) });
  assert.deepEqual(operation.changedParts, ['word/document.xml']);
  const archive = session.save();
  const result = open(file, archive);
  const word = result.ast().word;
  assert.equal(word.contentsTables.length, 2);
  assert.deepEqual(rows(result, word.contentsTables[0]).map(([text]) => text), previousContents.map(([text]) => text));
  const group = word.contentsTables[1];
  assert.equal(group.instruction, initialInstruction);
  assert.deepEqual(rows(result, group), headingContents);
  assert.equal(pageFields(word, group).length, 4);
  for (const [label] of headingContents) {
    const entry = word.blocks.find(block => group.paragraphIds.includes(block.id) && block.text.startsWith(label));
    const actual = word.blocks.find(block => block.text === label && block.outlineLevel < 9);
    const destination = entry.runs.find(run => run.href).href;
    assert.ok(destination.startsWith('#_Toc'));
    const node = word.bookmarks.find(bookmark => '#' + bookmark.name === destination);
    assert.equal(node.startParagraphId, actual.id);
  }
  const xml = verifyNativeParts(archive);
  assert.match(xml, /<w:docPartGallery w:val="Table of Contents"\/>/u);
  assert.deepEqual(linkedContentsPages(xml), headingContents.map(([, page]) => page));
  writeFileSync(join(savedRoot, 'heading-contents-native-saved.docx'), archive);
});

test('DOCX-E209 updates only nested PAGEREF caches and retains the original entry text and link anchors', () => {
  const session = open(file, bytes);
  const word = session.ast().word;
  const [group] = word.contentsTables;
  const previous = pageFields(word, group);
  assert.deepEqual(previous.map(field => field.result), ['9', '8']);
  const operation = session.apply({ kind: 'word.updateHeadingContents', tableId: group.id, scope: 'pages', pagination: pages(session) });
  assert.deepEqual(operation.changedParts, ['word/document.xml']);
  const archive = session.save();
  const result = open(file, archive);
  const [current] = result.ast().word.contentsTables;
  assert.equal(current.id, group.id);
  assert.deepEqual(rows(result, current), previousContents);
  assert.deepEqual(pageFields(result.ast().word, current).map(field => field.instruction), previous.map(field => field.instruction));
  verifyNativeParts(archive);
});

test('DOCX-E210 rebuilds the existing native TOC from current outline entries using its original depth and replaces obsolete titles', () => {
  const session = open(file, bytes);
  const [group] = session.ast().word.contentsTables;
  const operation = session.apply({ kind: 'word.updateHeadingContents', tableId: group.id, scope: 'all', pagination: pages(session) });
  assert.deepEqual(operation.changedParts, ['word/document.xml']);
  assert.ok(session.undo());
  assert.deepEqual(session.serialize(), bytes);
  assert.ok(session.redo());
  const archive = session.save();
  const result = open(file, archive);
  const word = result.ast().word;
  assert.equal(word.contentsTables.length, 1);
  assert.equal(word.contentsTables[0].id, group.id);
  assert.equal(word.contentsTables[0].instruction, group.instruction);
  assert.deepEqual(rows(result, word.contentsTables[0]), headingContents);
  assert.equal(pageFields(word, word.contentsTables[0]).length, 4);
  assert.ok(word.blocks.some(block => block.text === 'Published contents'));
  assert.ok(word.blocks.some(block => block.text === 'Appendix alarm contacts'));
  assert.doesNotMatch(verifyNativeParts(archive), /Tide board instructions \(old\)|Permit issuing procedure \(old\)/u);
});

test('TOC layout previews a collapsed paragraph split and inserts at that point in one transaction',()=>{
  const session=open(file,bytes);
  const before=session.ast(),source=before.word.blocks.find(block=>block.text==='Placement for new contents');
  const offset='Placement '.length;
  const split={kind:'word.splitAtSelection',paragraphId:source.id,startOffset:offset,endOffset:offset,newParagraphId:'word:para:CDCDA011'};
  const insert={kind:'word.insertHeadingContents',afterParagraphId:source.id,depth:2,pagination:pages(session)};
  const batch=(...commands)=>({kind:'document.batch',commands});
  for(const rejected of [batch(split),batch({...split,endOffset:offset+1},insert),batch(split,{...insert,before:true}),
    batch(split,{...insert,afterParagraphId:before.word.blocks[0].id}),batch(split,insert,insert),
    batch(split,{kind:'word.setParagraph',paragraphId:source.id,text:'BAD'})]){
    assert.throws(()=>session.previewWordFieldLayout(rejected),/pagination field/u);
    assert.equal(session.ast(),before);
  }
  const command=batch(split,insert);
  const verify=word=>{
    const start=word.blocks.findIndex(p=>p.id===source.id);
    const end=word.blocks.findIndex(p=>p.id===split.newParagraphId);
    assert.equal(word.contentsTables.length,2);
    assert.equal(word.blocks[start].text,source.text.slice(0,offset));
    assert.equal(word.blocks[end].text,source.text.slice(offset));
    assert.ok(end>start+1);
    assert.deepEqual(word.blocks.slice(start+1,end).map(p=>p.id),word.contentsTables[1].paragraphIds);
    return word.blocks.map(p=>[p.styleId,p.text]);
  };
  const staged=verify(session.previewWordFieldLayout(command).word);
  assert.equal(session.ast(),before);assert.deepEqual(session.serialize(),bytes);
  assert.throws(()=>session.apply(batch(split,{...insert,depth:10})),/depth/u);
  assert.equal(session.ast(),before);assert.equal(session.state().cursor,0);
  session.apply(command);
  assert.equal(session.state().cursor,1);
  assert.deepEqual(verify(session.ast().word),staged);
  assert.ok(session.undo());assert.deepEqual(session.serialize(),bytes);
  assert.ok(session.redo());const saved=session.serialize();
  const reopened=open(file,saved);
  assert.deepEqual(verify(reopened.ast().word),staged);
  verifyNativeParts(saved);
  reopened.close();session.close();
});
