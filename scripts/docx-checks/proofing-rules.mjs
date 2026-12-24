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
import {test} from 'node:test';
import assert from 'node:assert/strict';
const { wordLocalChecks } = await installed('growth.document.docx/dist/ui/word-proofing-rules.js');

const inspect=(text,kind='grammar',locale='en-US')=>wordLocalChecks(text,locale,kind)
  .map(({start,length,suggestions})=>[start,text.slice(start,start+length),...suggestions]);
test('English agreement and participle proposals retain the original subject, case and UTF-16 offsets',()=>{
  assert.deepEqual(inspect('🚪 He are ready. It is checks twice. They is here.'),[
    [3,'He are','He is'],[20,'is checks','is checked'],[37,'They is','They are']]);
  assert.deepEqual(inspect('It was sent. It was writes.','grammar','en-GB'),[[16,'was writes','was written']]);
});
test('No changes for correct forms, other locales or cross-line fragments',()=>{
  assert.deepEqual(inspect('I am here. You are. It is checked. They are ready. It is\nchecks twice.'),[]);
  assert.deepEqual(inspect('It is checks twice.','grammar','fr-FR'),[]);
  assert.deepEqual(inspect('We is checks twice.'),[[0,'We is','We are']]);
});
test('Spacing suggestions retain indentation and tabs and identify CJK punctuation',()=>{
  assert.deepEqual(inspect('   A  B ,\tC  D\n  下一段 。','spacing','zh-CN'),[
    [4,'  ',' '],[7,' ,',','],[11,'  ',' '],[20,' 。','。']]);
  assert.deepEqual(inspect('  A\tB\n  段首空格。','spacing'),[]);
});
