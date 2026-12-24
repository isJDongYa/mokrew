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
import { parse, read, out, sample, sha, save, fixtures, verifier } from './support/runtime.mjs';
import { desktopOutputs } from './support/desktop-outputs.mjs';
import { test } from 'node:test';
import { strict as assert } from 'node:assert';
import { execFileSync } from 'node:child_process';
import { join } from 'node:path';
import { readFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';

test('PDF-K-226 new process checks both desktop edit directions against dirty AST glyphs and page images',()=>{
  const editor=desktopOutputs('pdfAst');
  const input=name=>readFileSync(join(editor,'pdf-ast-'+name));
  const forward=JSON.parse(input('shared-edit-evidence.json')),reverse=JSON.parse(input('reverse.json'));
  assert.equal(forward.fixture,'pdf-50-canal-native-links-bookmarks-and-text.pdf');
  const source=sample(forward.fixture);
  assert.equal(sha(source),forward.originalSha256);
  assert.equal(forward.savedSha256,reverse.before);
  assert.deepEqual(forward.ui.node.operands,['UPPER BLUE TIDE LOWER']);
  assert.deepEqual(forward.agent.node.operands,['UPPER GREEN TIDE LOWER']);
  assert.ok(forward.ui.origin.revision<forward.agent.origin.revision);
  assert.ok(forward.agent.origin.revision<forward.redone.revision);
  const record=[];
  let bytes=source;
  for(const [key,current,reopened,expected,hash,png] of [
    ['shared-edit',forward.liveGreen,forward.reloadedGreen,'GREEN',forward.savedSha256,forward.nativePageSha256],
    ['reverse',reverse.liveMint,reverse.reloadedMint,'MINT',reverse.after,reverse.reverseBefore]
  ]){
    const file=input(key+'-reopened.pdf');
    assert.deepEqual(file.subarray(0,bytes.length),bytes);
    assert.equal(sha(file),hash);
    assert.equal(current.version.version,sha(bytes));
    assert.equal(current.version.dirty,true);
    assert.equal(reopened.version.version,hash);
    assert.equal(reopened.version.dirty,false);
    assert.notEqual(current.version.id,reopened.version.id);
    assert.equal(sha(input(key+'-native-before-save.png')),png);
    assert.equal(sha(input(key+'-native-reopened.png')),png);
    const ast=parse(file,{documentId:'fresh-process'});
    const text='UPPER '+expected+' TIDE LOWER';
    const items=read(ast,{scope:'text',page:1}).items;
    const target=items.find(r=>r.text===text);
    assert.equal(target.editTarget.nodeId,forward.sourceNodeId);
    assert.equal(target.editTarget.streamObjectNumber,7);
    for(const k of ['text','style','sourceCodes','glyphs','transform','rect','userRect']){
      assert.deepEqual(JSON.parse(JSON.stringify(target[k])),current[k]);
      assert.deepEqual(current[k],reopened[k]);
    }
    assert.equal(target.glyphs.length,text.length);
    assert.equal(Buffer.from(target.sourceCodes.map(c=>c.hex).join(''),'hex').toString(),text);
    record.push({key,node:target.editTarget.nodeId,current,reopened:reopened.version,png,output:hash,source:sha(bytes),
      refs:ast.pages.map(p=>p.pageRef.objectNumber),prefix:bytes.length,increment:file.length-bytes.length});
    bytes=file;
  }
  save('layers',record);
  execFileSync(verifier,
    [fileURLToPath(new URL('./support/edit-directions.py',import.meta.url)),join(fixtures,forward.fixture),editor,out],
    {timeout:20000,stdio:'inherit'});
});
