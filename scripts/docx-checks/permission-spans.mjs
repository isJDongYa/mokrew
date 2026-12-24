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
const checkFiles = documentCheck('docx', 'permission-spans');
import assert from 'node:assert/strict';
import {test} from 'node:test';
import {readFileSync} from 'node:fs';
import {join} from 'node:path';
import {unzipSync,zipSync,strFromU8,strToU8} from 'fflate';
const { createDocxDocumentSession: open } = await installed('growth.document.docx/dist/engine/docxRuntime/session.js');
const { compareWordDocuments } = await installed('growth.document.docx/dist/engine/docxRuntime/wordComparison.js');
import {mainName,id,permissionFixture,protect} from '../docx-permission-fixture.mjs';

const parts=unzipSync(readFileSync(join(checkFiles.fixtures,mainName)));
const source=strFromU8(parts['word/document.xml']);
function fresh(peer=false,modify=xml=>xml){
  const xml=modify(permissionFixture(source,peer));
  return open(mainName,zipSync({...parts,'word/document.xml':strToU8(xml)}));
}
const fieldResults=s=>s.read({scope:'fields'}).word.items.map(f=>f.result);
const lines=s=>[1,2].map(n=>s.read({scope:'paragraph',id:id(n)}).word.text);
const reject=(s,command,pattern)=>{
  const state=s.state(),bytes=s.serialize(),ast=s.ast();
  assert.throws(()=>s.apply(command),pattern);
  assert.deepEqual(s.state(),state);assert.strictEqual(s.ast(),ast);
  assert.deepEqual(s.serialize(),bytes);
};
const replace=ranges=>({kind:'word.replaceFoundRanges',ranges,replacement:'valve'});
const compare=edits=>({kind:'word.applyComparisonEdits',edits});
const edit=n=>({kind:'word.editTextSelection',paragraphId:id(n),startOffset:8,endOffset:12,text:'bypass'});
const batch=(...commands)=>({kind:'document.batch',commands});

test('Every accepted span stays in the public range after undo, redo, save and reopen',()=>{
  const s=fresh();s.apply(protect);
  const hits=s.read({scope:'search',query:'flow'}).word.items;
  assert.deepEqual(hits.map(h=>h.replacementCandidate),[false,true]);
  reject(s,replace([hits[1],hits[0]]),/允许编辑/u);
  reject(s,batch(edit(2),edit(1)),e=>e.commandIndex===1);
  reject(s,{...edit(2),endParagraphId:id(3)},/允许编辑/u);
  s.apply(replace([hits[1]]));
  const after=lines(s);assert.deepEqual(after,['Station flow 19 sealed','Station valve 28 open']);
  s.undo();assert.equal(lines(s)[1],'Station flow 28 open');s.redo();
  const cold=open(mainName,s.save());assert.deepEqual(lines(cold),after);
  assert.equal(cold.read({scope:'overview'}).word.editableRanges[0].end.offset,16);
  reject(cold,edit(1),/允许编辑/u);
  cold.close();s.close();
});

test('Comparison advertises only grant-contained changes and retains the markers when merging',()=>{
  const s=fresh(),peer=fresh(true);
  const all=compareWordDocuments(s.ast().word,peer.ast().word,s.ast().word);
  s.apply(protect);
  const current=compareWordDocuments(s.ast().word,peer.ast().word,s.ast().word);
  const numbers=current.changes.filter(c=>c.kind==='text');
  assert.deepEqual(numbers.map(c=>[c.before,c.mergeable]),[['19',false],['28',true]]);
  reject(s,compare([...all.edits.values()]),/允许编辑/u);
  s.apply(compare([...current.edits.values()]));
  const after=lines(s);
  assert.deepEqual(after,['Station flow 19 sealed','Station flow 33 open']);
  s.undo();assert.equal(lines(s)[1],'Station flow 28 open');s.redo();
  const cold=open(mainName,s.save());
  assert.deepEqual(lines(cold),after);
  assert.equal(cold.read({scope:'overview'}).word.editableRangeCount,2);
  cold.apply(edit(2));assert.equal(lines(cold)[1],'Station bypass 33 open');
  s.close();peer.close();cold.close();
});

test('Explicit and automatic refresh validate every output before the first field cache changes',()=>{
  const s=fresh();s.apply(protect);
  const [blocked,permitted]=s.read({scope:'fields'}).word.items;
  const refresh={kind:'word.refreshFields'};
  reject(s,refresh,/允许编辑/u);
  reject(s,{...refresh,fieldIds:[permitted.id,blocked.id]},/允许编辑/u);
  reject(s,batch(edit(2),refresh),e=>e.commandIndex===1);
  const selected={...refresh,fieldIds:[permitted.id]};
  s.apply(selected);
  assert.deepEqual(fieldResults(s),['OLD','15']);
  s.undo();assert.deepEqual(fieldResults(s),['OLD','OLD']);s.redo();
  const cold=open(mainName,s.save());
  assert.deepEqual(fieldResults(cold),['OLD','15']);
  assert.equal(cold.read({scope:'overview'}).word.editableRanges[1].end.offset,10);
  reject(cold,{...refresh,fieldIds:[blocked.id]},/允许编辑/u);
  cold.close();s.close();
});

test('A named or column-specific exception does not authorize a public comparison, search or field write',()=>{
  for(const attrs of ['w:ed="AssignedEditor"','w:edGrp="everyone" w:colFirst="0" w:colLast="1"']){
    const s=fresh(false,xml=>xml.replaceAll('w:edGrp="everyone"',attrs));
    const peer=fresh(true);
    s.apply(protect);
    assert.ok(s.read({scope:'search',query:'flow'}).word.items.every(h=>!h.replacementCandidate));
    const plan=compareWordDocuments(s.ast().word,peer.ast().word,s.ast().word);
    assert.equal(plan.edits.size,0);
    reject(s,edit(2),/允许编辑/u);
    reject(s,{kind:'word.refreshFields'},/允许编辑|受保护|只读/u);
    s.close();peer.close();
  }
});
