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
import { test } from 'node:test';
import { readComposerDraft } from '../dist/tree/node_modules/@mokrew/workbench/dist/session-ui.js';
import { isToolResult, parseJson } from '../dist/tree/node_modules/@mokrew/contracts/dist/json-values.js';

test('recover queued composer edits together with their prior draft and request identity', () => {
  const previous = { text: 'original', references: [], permissionMode: 'approval', template: 'chosen' };
  const target = { kind: 'queued', id: 'item', requestId: 'r', version: 2 };
  const draft = { text: 'changed', references: [], submission: {requestId:'retry',mode:'send'}, queueEdit: { target, previous } };
  assert.deepEqual(readComposerDraft(draft), draft);
  assert.equal(readComposerDraft({ ...draft, queueEdit: {target:{...target,version:'2'},previous} }), undefined);
  assert.equal(readComposerDraft({ ...draft, references: true }), undefined);
  assert.equal(readComposerDraft({ ...draft, submission: {mode:'send'} }), undefined);
  draft.queueEdit.previous = draft;
  assert.equal(readComposerDraft(draft), undefined);
});

test('tool result recovery validates nested resources, pagination and output files', () => {
  const page = { fromLine:1, bytes:12, nextCursor:null };
  const result = { ok:true, text:'restored', resources:['id'], views:[{type:'file',resource:'id',name:'example'}], page };
  assert.equal(isToolResult(result), true);
  assert.equal(isToolResult({...result, views:[{name:'missing resource'}]}), false);
  assert.equal(isToolResult({...result, page:{...page,nextCursor:false}}), false);
  assert.equal(isToolResult({...result, outputFiles:[{name:'x',bytes:1,resource:'id',preview:3}]}), false);
  assert.deepEqual(parseJson('["hello",{"value":null},true,1]'), ['hello',{value:null},true,1]);
  assert.throws(()=>parseJson('1e999'), TypeError);
});
