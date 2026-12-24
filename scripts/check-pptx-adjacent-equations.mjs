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
import assert from 'node:assert/strict';
import { readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { test } from 'node:test';
import { unzipSync, zipSync } from 'fflate';
import { sha256 as digest } from './pptx-external-agent-roundtrip.mjs';
import { decks, session } from './pptx-checks/support/deck.mjs';
import { applyWithHistory, archiveModes, rejectEdit, writeCopy } from './pptx-checks/support/native-edits.mjs';

assert.ok(process.argv[2], 'Pass the archived adjacent equation repro.json');
const receipt = readFileSync(process.argv[2]);
const history = JSON.parse(receipt);
assert.deepEqual([history.id,history.regression],['K236','K166']);
assert.deepEqual(history.cases.map(item=>item.name),['adjacent','minimal']);
for (const hash of [history.build,history.previousSession,history.previousEditor]) assert.match(hash,/^[a-f0-9]{64}$/u);
const { createPptxDocumentSession:open } = await session();
const { read, output, build } = decks('adjacent-equations');
const source = read('pptx-mokrew-113-adjacent-inline-equation.pptx');
assert.equal(digest(source),history.source);

// Preserve the bytes of both original reproductions, down to the ZIP timestamp.
const parts = unzipSync(source);
const slide = 'ppt/slides/slide1.xml';
const xml = Buffer.from(parts[slide]).toString();
const equations = source => source.match(/<a14:m\b[\s\S]*?<\/a14:m>/gu);
const [left] = equations(xml);
const right = left.replace(/<m:sSup>[\s\S]*?<\/m:sSup>/u, '<m:r><m:t>y</m:t></m:r>');
const original = xml.replace(left, left + right);
const minimal = original.replace(/<a:p>[\s\S]*?<\/a:p>/u, '<a:p>' + right.replace('>y<','>x<') + right + '</a:p>')
  .replace(/<a:solidFill>[\s\S]*?<\/a:solidFill>/u, '');
assert.ok(minimal.length < original.length);
const target = { slideId: '256', shapeId: '2' };
const selector = { scope: 'math', ...target };
const values = doc => doc.preview({ view:'pptx-agent-ast', selector }).pptx.equations.items.map(item => item.text);

for (const [name,page] of [['adjacent',original],['minimal',minimal]]) test(name+' inserts a run between two native equations', () => {
  const archived=history.cases.find(entry=>entry.name===name);
  assert.match(archived.failure,/native equation editor for a text range containing formulas/u);
  assert.equal(Buffer.byteLength(page),archived.pageBytes);
  assert.deepEqual(archived.selector,selector);
  const bytes=zipSync({...parts,[slide]:Buffer.from(page)},{mtime:new Date(2020,0,1)});
  const path=join(output,name+'.pptx');
  writeFileSync(path,bytes);
  assert.equal(digest(readFileSync(path)),archived.input);
  const doc=open(path,bytes);
  try {
    assert.equal(doc.ast().presentation.slides.length,1);
    assert.equal(doc.ast().presentation.slides[0].elements.length,1);
    const [left,right]=values(doc);
    assert.deepEqual(values(doc),[name==='minimal'?'x':'x^2','y']);
    const command={kind:'presentation.insertTextToken',...target,
      token:{kind:'betweenEquations',paragraph:0,equation:0,left,right,text:' 与 '}};
    assert.deepEqual(command,archived.command);
    for (const side of ['left','right']) rejectEdit(doc,{...command,token:{...command.token,[side]:'replaced'}},/changed/u);
    applyWithHistory(doc,command);
    rejectEdit(doc,command,/changed/u);
    const copies=[];
    for(const mode of archiveModes){
      const dest=join(output,name+'-'+mode+'.pptx');
      const emitted=writeCopy(doc,dest,mode,slide);
      assert.deepEqual(equations(Buffer.from(unzipSync(emitted)[slide]).toString()),equations(page));
      const reopened=open(dest,emitted);
      try {
        assert.deepEqual(values(reopened),[left,right]);
        const [paragraph]=reopened.ast().presentation.slides[0].elements[0].textBody.paragraphs;
        const text=paragraph.runs.map(run=>run.text);
        assert.ok(text.join('').includes(left+' 与 '+right));
        assert.equal(text.filter(item=>item===' 与 ').length,1);
        copies.push({mode,sha256:digest(emitted),text});
      } finally { reopened.close(); }
    }
    assert.equal(copies.find(item=>item.mode==='full').sha256,archived.output);
    writeFileSync(join(output,name+'.json'),JSON.stringify({
      build,source:history.source,input:archived.input,command,copies,
      historical:{receipt:digest(receipt),build:history.build,failure:archived.failure,output:archived.output},
    },null,2));
  } finally { doc.close(); }
});
