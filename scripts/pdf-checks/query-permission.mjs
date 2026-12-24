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
import { installed } from '../document-check.mjs';

import assert from 'node:assert/strict';
import test from 'node:test';
import { join } from 'node:path';
import { readFileSync, writeFileSync } from 'node:fs';
import { setup, save, sha, sample, read, parse } from './support/runtime.mjs';

const file='pdf-34-calibration-packet-protection.pdf';
const {pdfReadSelectorSchema} = await installed('contracts/dist/document-tools.js');
const scopes=pdfReadSelectorSchema.properties.scope.enum.filter(scope=>scope!=='capabilities');

test('PDF-KQ-020 the authenticated no-copy report lists static operations without inspecting content',()=>setup(async({send,query,project})=>{
  const bytes=sample(file),path=join(project,'limited.pdf');
  writeFileSync(path,bytes);
  const locked=parse(bytes);
  assert.throws(()=>read(locked,{scope:'capabilities'},{access:{copy:true}}),{code:'pdf-password-required'});
  await assert.rejects(send('document.open',{path,editor:true}),{code:'pdf-password-required'});
  const {id}=await send('document.open',{path,editor:true,password:'synthetic-reader-34'});
  const initial=await send('document.status',{id});
  const items=[],counts=[];
  let cursor;
  do {
    const result=await query(id,'capabilities',{limit:5,maxBytes:1024,...(cursor?{cursor}:{})});
    assert.equal(result.protectedSource,true);
    assert.equal(result.policyOnly,true);
    assert.equal(result.offset,items.length);
    assert.ok(result.items.length>0 && result.items.length<=5);
    assert.doesNotMatch(JSON.stringify(result),/synthetic|objectNumber|generationNumber|nodeId|documentId|pageCount|Title|Contents|digest|editTarget|base64/u);
    for(const entry of result.items) {
      assert.deepEqual(Object.keys(entry).sort(),['feature','operation','query','reason','reasonCode']);
      assert.equal(entry.operation,'document_read');
      assert.equal(entry.query,'denied');
      assert.equal(entry.reasonCode,'pdf-copy-restricted');
      assert.match(entry.reason,/禁止复制/u);
    }
    items.push(...result.items);
    counts.push(result.items.length);
    cursor=result.nextCursor;
    assert.ok(items.length<=scopes.length);
  } while(cursor);
  assert.deepEqual(items.map(item=>item.feature).sort(),[...scopes].sort());
  for(const args of [{page:1},{path:['Title']},{objectNumber:1},{editHints:true},{query:'x'},{nodeId:'pdf:object:1:0'}])
    await assert.rejects(query(id,'capabilities',args),/权限摘要/u);
  const specific={page:{page:1},selection:{page:1,intent:'text',point:[2,2]},search:{query:'x'},
    object:{objectNumber:1},node:{nodeId:'pdf:object:1:0'},'content-stream':{objectNumber:4}};
  for (const scope of scopes) {
    await assert.rejects(query(id,scope,specific[scope]??{}),/用户权限不允许读取文档内容/u);
  }
  assert.deepEqual(await send('document.status',{id}),initial);
  assert.deepEqual(readFileSync(path),bytes);
  await send('document.discard',{id});
  await assert.rejects(query(id,'capabilities'));
  save('query-permission',{file,hash:sha(bytes),locked:'blocked',counts,items,denied:scopes,discarded:'blocked'});
}));
