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
import {join} from 'node:path';
import {writeFileSync} from 'node:fs';
import {setup} from './check-docx-region-transfer-desktop.mjs';
import {files,catalog,expected,fixture} from './docx-legacy-field-copy.mjs';
export {files};

export async function legacyFields(c){
  const [file]=files,tag='legacy-fields';
  const d=await setup(c,file,tag,bytes=>{
    const original=fixture(bytes);
    writeFileSync(join(c.savedChecklistSamples,tag+'-input.docx'),original);
    return original;
  });
  const check=async(stage,changed)=>{
    const fields=(await d.word()).fields.map(f=>[f.instruction,f.result]);
    const target=expected(changed);
    assert.deepEqual(fields,target);
    const ink=await c.until(()=>c.evaluate('('+function(values){
      const text=[...document.querySelectorAll('.document-body .office-page p[data-paragraph] [data-word-field-id]')].map(n=>n.textContent);
      return text.length===values.length&&text.every((s,i)=>s===values[i])&&text;
    }+')('+JSON.stringify(target.map(([,value])=>value))+')'),stage+' cached fields');
    await d.step(stage,{fields,ink});
    await c.shot(tag+'-'+stage);
  };
  await check('input',false);
  await c.mouseClick('.document-ribbon:not([hidden]) [role=tab][aria-label="引用"]');
  await d.command('更新所有正文域');
  await d.count(1);await check('updated',true);
  await d.back('撤销',0);await check('undo',false);
  await d.back('重做',1);await check('redo',true);
  const saved=await d.save(/^word\/document\.xml$/u);
  assert.deepEqual(saved[catalog],d.before[catalog]);
  await check('cold',true);
  c.passed('DR-12');
}
