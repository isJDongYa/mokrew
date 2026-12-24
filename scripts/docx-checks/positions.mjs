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
import { unzipSync, zipSync } from 'fflate';

const checkFiles = documentCheck('docx', 'positions');
const { createDocxDocumentSession: open } = await installed('growth.document.docx/dist/engine/docxRuntime/session.js');
const { readDocxAgentView } = await installed('growth.document.docx/dist/engine/docxRuntime/ast/agentView.js');
const { rememberDocxLayout } = await installed('growth.document.docx/dist/engine/docxRuntime/ast/layout.js');
const { wordPageAt } = await installed('docx-shared/dist/pagination.js');

const input = checkFiles.fixtures;
const output = checkFiles.output;
function artifact(name, value) {

  writeFileSync(join(output, name), name.endsWith('.json') ? JSON.stringify(value, null, 2) : value);
}
function* elements(node, name) {
  if (node.name?.localName === name) yield node;
  for (const child of node.children ?? []) yield* elements(child, name);
}
function* paragraphs(blocks) {
  for (const block of blocks) {
    if (block.type === 'paragraph') yield block;
    for (const row of block.rows ?? []) for (const cell of row.cells) yield* paragraphs(cell.blocks);
  }
}
const query = (session, selector, key) => readDocxAgentView(session.ast(), selector, key).word;
const text = (session, id) => query(session, {scope:'paragraph', id}).text;

// Read run children independently of the semantic text and its range index.
// In particular, a tab stop in pPr/tabs must never advance a text offset.
function nativeText(p) {
  const value = node => {
    switch (node.name?.localName) {
      case 't': return node.children.map(child => child.value).join('');
      case 'br': case 'cr': return '\n';
      case 'tab': return '\t';
      case 'rPr': return '';
      default: assert.fail('Update the native text oracle for '+node.name?.localName);
    }
  };
  return Array.from(elements(p, 'r'), r => r.children.map(value).join('')).join('');
}

test('DOCX-K-075 every native character in 16 and 22 has the same UTF-16 boundaries in AST reads', () => {
  const evidence = [];
  for (const name of ['docx-16-character-formatting.docx', 'docx-22-relay-cabinet-stories.docx']) {
    const bytes = readFileSync(join(input, name));
    const check = (session, variant) => {
      const native = Array.from(elements(session.ast().mainPart.tree, 'p'), nativeText);
      const logical = [...paragraphs(session.ast().word.blocks)];
      assert.deepEqual(logical.map(p => p.text), native);
      let count = 0;
      for (const [i, {id}] of logical.entries()) {
        let offset = 0;
        for (const c of native[i]) {
          const selector = {scope:'paragraph', id, offset, limit:1};
          const part = query(session, selector);
          assert.deepEqual([part.startOffset,part.endOffset,part.length,part.text],
            [offset,offset+c.length,native[i].length,c]);
          if (c.length > 1) {
            const inner = offset + 1, pinned = session.ast();
            assert.throws(() => query(session, {...selector, offset:inner}), /UTF-16|字素|字符/);
            assert.throws(() => session.apply({kind:'word.editTextSelection', paragraphId:id,
              startOffset:inner, endOffset:inner, text:'不可写入'}), /UTF-16/);
            assert.strictEqual(session.ast(), pinned);
          }
          offset += c.length;
          count++;
        }
        assert.equal(offset, native[i].length);
      }
      evidence.push({name,variant,paragraphs:logical.length,characters:count,units:native.join('').length});
      return logical[0];
    };
    const source = open(name, bytes);
    const original = check(source, 'original');
    source.close();
    // A test variant changes only the copy in memory.
    const parts = unzipSync(bytes);
    const path = 'word/document.xml';
    const xml = Buffer.from(parts[path]).toString();
    parts[path] = Buffer.from(xml.replace('</w:pPr>',
      '<w:tabs><w:tab w:val="left" w:pos="360"/></w:tabs></w:pPr><w:r><w:tab/><w:t>😀</w:t></w:r>'));
    const variant = open(name, Buffer.from(zipSync(parts)));
    const first = check(variant, 'stop-tab-emoji');
    assert.equal(first.text, '\t😀'+original.text);
    const before = variant.ast();
    variant.apply({kind:'word.editTextSelection', paragraphId:first.id, startOffset:3, endOffset:4,
      expectedText:original.text[0], text:'点'});
    assert.equal(text(variant,first.id), '\t😀点'+original.text.slice(1));
    variant.undo();
    assert.strictEqual(variant.ast(), before);
    variant.redo();
    const saved = variant.save();
    const cold = open(name,saved);
    assert.equal(check(cold,'reopened').text, '\t😀点'+original.text.slice(1));
    assert.equal([...elements(cold.ast().mainPart.tree, 'tabs')].length, 1);
    artifact('position-'+name, saved);
    variant.close();
    cold.close();
    assert.deepEqual(readFileSync(join(input,name)), bytes);
  }
  artifact('characters.json', evidence);
});

test('DOCX-K-073 equal cell text remains addressable after a new duplicate is inserted on both 29 variants', () => {
  const results = [];
  for (const name of ['docx-29-gate-signal-handoff-accessible-order.docx','docx-29-independent-id-order-variant.docx']) {
    const s = open(name, readFileSync(join(input, name)));
    const before = [...paragraphs(s.ast().word.blocks)];
    const ids = before.filter(p => p.text === 'Ready').map(p => p.id);
    assert.ok(ids.length > 3);
    assert.equal(new Set(ids).size, ids.length);
    const targets = [ids[1],ids.at(-1)];
    const verify = session => ids.forEach(id => {
      const index = targets.indexOf(id);
      assert.equal(text(session,id),index === -1 ? 'Ready' : '完成'+index);
    });
    const initial = s.ast();
    s.apply({kind:'word.insertParagraph',afterParagraphId:before[0].id,text:'Ready'});
    const inserted = s.ast().word.blocks[1];
    assert.ok(!ids.includes(inserted.id));
    assert.equal(inserted.text,'Ready');
    s.apply({kind:'document.batch', commands:targets.map((paragraphId,i) => ({
      kind:'word.editTextSelection', paragraphId, startOffset:0, endOffset:5, expectedText:'Ready', text:'完成'+i,
    }))});
    verify(s);
    assert.equal(text(s,inserted.id),'Ready');
    s.undo();
    for (const id of ids) assert.equal(text(s,id),'Ready');
    s.undo();
    assert.strictEqual(s.ast(),initial);
    s.redo();
    s.redo();
    const saved = s.save(), cold = open(name,saved);
    verify(cold);
    const order = [...paragraphs(cold.ast().word.blocks)].map(p => p.text);
    assert.equal(order[1],'Ready');
    results.push({name,targets,ids,order});
    artifact('position-'+name,saved);
    cold.close();
    s.close();
  }
  assert.deepEqual(results[0].order,results[1].order);
  artifact('duplicate-ids.json',results);
});

test('DOCX-K-080 page and selection hit the same first and last UTF-16 units across an 08 continuation', () => {
  const name = 'docx-08-long-document-breaks.docx';
  const s = open(name, readFileSync(join(input,name)));
  const id = 'word:para:E0000003', key = 'page-edges', offset = 2490;
  const original = s.ast();
  const initial = original.word.blocks.find(p => p.id === id);
  s.apply({kind:'word.editTextSelection',paragraphId:id,startOffset:6,endOffset:initial.text.length,
    text:'同一测点交接后逐项核对，保留原稿中的样式。'.repeat(140)+'核准'});
  const p = s.ast().word.blocks.find(p => p.id === id);
  assert.ok(p.text.length > offset+1);
  const pages = [0,offset].map((start,i) => ({label:i ? 'ii' : 'i',
    spans:[{paragraphId:id,start,end:i ? p.text.length : offset}]}));
  const fragments = pages.map(({label,spans},i) => ({...spans[0],label,physical:i+1,section:1,sectionPages:2}));
  const pagination = {count:2,paragraphs:{[id]:fragments[0]},fragments:{[id]:fragments}};
  const hits = [];
  for (const [i,start] of [offset-1, offset].entries()) {
    const point = at => ({paragraphId:id,offset:at});
    const selection = {start:point(start),end:point(start+1)};
    rememberDocxLayout(s.ast(),key,{pages,selection,serial:i,environment:'08-edges'});
    const selected = query(s,{scope:'selection'},key).items;
    assert.equal(selected.length,1);
    const [hit] = selected;
    assert.deepEqual([hit.physical,hit.startOffset,hit.endOffset,hit.text],[i+1,start,start+1,p.text[start]]);
    const location = wordPageAt(pagination,id,start);
    const page = query(s,{scope:'page',page:location.physical},key);
    assert.equal(page.label,hit.label);
    const span = page.items.find(row => start >= row.startOffset && start < row.endOffset);
    assert.equal(span.text[start-span.startOffset],hit.text);
    hits.push(hit);
  }
  assert.equal(wordPageAt(pagination,id,offset,'backward').physical,1);
  assert.equal(wordPageAt(pagination,id,offset,'forward').physical,2);
  s.undo();
  assert.strictEqual(s.ast(),original);
  s.redo();
  const saved = s.save(), cold = open(name,saved);
  assert.equal(cold.ast().word.blocks.find(p => p.id === id).text,p.text);
  cold.close();
  artifact('page-edges.json',hits);
  artifact('position-'+name,saved);
  s.close();
});
