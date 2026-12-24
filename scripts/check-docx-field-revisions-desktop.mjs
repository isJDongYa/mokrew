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
import {createHash} from 'node:crypto';
import {readFileSync} from 'node:fs';
import {join} from 'node:path';
import {localDocxDriver} from './check-docx-visual-desktop.mjs';

export const fixtures=['arch07-input-40d44dea189d.docx'];
export async function checkFieldRevisions(c) {
  const d=localDocxDriver(c),name=fixtures[0];
  const sha=path=>createHash('sha256').update(readFileSync(path)).digest('hex');
  const disk=()=>sha(join(c.project,name));
  const evidence={name,original:disk(),build:sha(join(c.tree,'tree-lock.json')),steps:[]};
  await c.resize(1530,980);
  await d.scenario(name);
  const before=Array(5).fill('9876'),after=['14','20','GOOD','#DIV/0!','42'];
  const inspect=async(label,expected)=>{
    await c.until(async()=>JSON.stringify((await d.word()).fields.map(v=>v.result))===JSON.stringify(expected),label+' results');
    const state=await d.status();
    const fields=(await d.word()).fields;
    const view=await c.until(()=>c.evaluate(`(()=>{
      const paper=document.querySelector('.document-body .office-page[data-document-page="1"]');
      const output=${JSON.stringify(fields.map(v=>v.id))}.map(id=>{
        const node=paper?.querySelector('[data-word-field-id="'+id+'"]');
        return {text:node?.textContent,title:node?.title,description:node?.getAttribute('aria-description')};
      });
      if(output.every((v,i)=>v.text===${JSON.stringify(expected)}[i]))return output;
    })()`),label+' displayed values');
    if(expected===after){
      assert.equal(view[3].title,'公式的除数不能为零');
      assert.equal(view[3].description,view[3].title);
    }
    evidence.steps.push({label,id:state.id,revision:state.revision,cursor:state.cursor,view,disk:disk()});
    d.record('field-revisions',null,evidence);
    await c.shot('fields-'+label);
  };
  await inspect('before',before);
  await c.mouseClick('.document-ribbon:not([hidden]) [role=tab][aria-label="引用"]');
  await d.command('更新所有正文域');
  await inspect('update',after);
  await d.history('撤销');
  await inspect('undo',before);
  await d.history('重做');
  await inspect('redo',after);
  assert.ok(evidence.steps.every(v=>v.disk===evidence.original));
  await c.saveDocument();
  await c.reopenSavedOffice(name,'.office-page');
  await inspect('reopen',after);
  assert.notEqual(disk(),evidence.original);
  assert.notEqual(evidence.steps[0].id,evidence.steps.at(-1).id);
  assert.deepEqual(evidence.steps.slice(0,4).map(v=>v.cursor),[0,1,0,1]);
  d.record('field-revisions',name,evidence);
  console.log('Field text, localized division error, history and cold reopen verified');
}
