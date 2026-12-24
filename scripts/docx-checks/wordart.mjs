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

const checkFiles = documentCheck('docx', 'wordart');

const sample = 'docx-98-pumping-station-wordart.docx';
const dir = checkFiles.fixtures;
const output = checkFiles.output;
const { createDocxDocumentSession: open } = await installed('growth.document.docx/dist/engine/docxRuntime/session.js');
const original = readFileSync(join(dir, sample));
const arts = session => session.preview().word.blocks.filter(item => item.box?.wordArtPreset);

test('DOCX-E182 inserts three native warp presets and keeps editable WordArt text, formatting and geometry after reload', async () => {

  const editing = open(sample, original);
  const config = [
    ['textArchUp', '#166080', 'Intake gauges'],
    ['textArchDown', '#934B22', 'Shift verification'],
    ['textWave1', '#3C5569', 'Release check'],
  ];
  for (const [preset, color, text] of config) {
    assert.ok(editing.apply({ kind: 'word.insertWordArt', preset, color, text }).changed);
  }
  assert.throws(() => editing.apply({ kind: 'word.insertWordArt', preset: 'unknown', text: 'test' }), /preset/u);
  const before = arts(editing);
  const [arch, down, wave] = before;
  assert.deepEqual(before.map(item => item.box.wordArtPreset), config.map(([preset]) => preset));
  assert.ok(before.every(item => item.box.simple && item.box.paragraphs[0].runs[0].bold));
  const changed = 'Intake round verified';
  assert.throws(() => editing.apply({ kind: 'word.setTextBoxText', drawingId: arch.drawingId, text: 'Two\nlines' }), /one line/u);
  assert.ok(editing.apply({ kind: 'word.setTextBoxText', drawingId: arch.drawingId, text: changed }).changed);
  assert.ok(editing.undo());
  assert.equal(arts(editing)[0].box.paragraphs[0].text, 'Intake gauges');
  assert.ok(editing.redo());
  const file = join(output, 'edited-' + sample);
  writeFileSync(file, editing.save());
  const result = open(file, readFileSync(file));
  const after = arts(result);
  assert.deepEqual(after[0], { ...arch, text: changed, box: { ...arch.box, paragraphs: arch.box.paragraphs.map(p => ({
    ...p, text: changed, runs: p.runs.map(run => ({ ...run, text: changed })),
  })) } });
  assert.deepEqual(after.slice(1), [down, wave]);
  assert.ok(after[0].box.paragraphs[0].nativeId);
  assert.equal(after[0].box.paragraphs[0].runs[0].color.toUpperCase(), '#166080');
  const parts = unzipSync(readFileSync(file));
  const xml = Buffer.from(parts['word/document.xml']).toString();
  assert.equal((xml.match(/<[\w.-]+:bodyPr [^>]*fromWordArt="1"/gu) ?? []).length, 3);
  assert.match(xml, /<w:t xml:space="preserve">Intake round verified<\/w:t>/u);
  assert.match(xml, /<a:prstTxWarp prst="textArchUp"><a:avLst\/><\/a:prstTxWarp>/u);
  assert.equal(Object.keys(parts).filter(part => part.startsWith('word/media/')).length, 0);
  assert.deepEqual((await result.validateSchema()).issues, []);
});

for (const effect of ['plain','outline','reflection','outlineShadow','shadow','glow']){
  test('editable WordArt '+effect+' keeps its effects through recolouring, undo and reopen',async()=>{
    const s=open(sample,original);
    const insert={kind:'word.insertWordArt',text:'SOUTH BAY',color:'#B43342',preset:'textArchDown',effect};
    assert.throws(()=>s.apply({...insert,effect:'unknown'}),/effect/u);
    s.apply(insert);
    const [{id}]=s.read({scope:'drawings'}).word.items;
    const body=session=>session.read({scope:'drawings',id}).word.item;
    const check=(session,updated)=>{
      const item=body(session);
      assert.equal(item.box.simple,true);
      assert.equal(item.box.wordArtPreset,updated?'textWave1':'textArchDown');
      const run=item.box.paragraphs[0].runs[0];
      assert.equal(run.text,updated?'NORTH BAY':'SOUTH BAY');
      assert.equal(run.color,updated?'#195588':'#B43342');
      assert.equal(!!run.glyphReflection,effect==='reflection');
      assert.equal(!!run.glyphShadow,effect==='shadow'||effect==='outlineShadow');
      assert.equal(!!run.glyphGlow,effect==='glow');
      assert.equal(run.glyphFill==='none',effect==='outline');
      if(effect==='outline')assert.deepEqual(run.glyphOutline,{color:run.color,width:1});
      else if(effect==='outlineShadow')assert.deepEqual(run.glyphOutline,{color:'#123149',width:.75});
      else assert.ok(!run.glyphOutline);
    };
    check(s,false);
    s.apply({kind:'word.setTextBoxText',drawingId:id,text:'NORTH BAY',preset:'textWave1',color:'#195588'});
    check(s,true);assert.ok(s.undo());check(s,false);assert.ok(s.redo());check(s,true);
    const after=s.save();
    const cold=open(sample,after);check(cold,true);
    assert.deepEqual((await cold.validateSchema()).issues,[]);
    assert.ok(!Object.keys(unzipSync(after)).some(path=>path.startsWith('word/media/')));
    cold.close();s.close();
    assert.deepEqual(readFileSync(join(dir,sample)),original);
  });
}
