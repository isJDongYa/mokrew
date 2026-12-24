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
import {readFileSync,copyFileSync} from 'node:fs';
import {join} from 'node:path';
import {controlDriver} from './check-docx-oc-controls-desktop.mjs';
import {file,checksummed,readBinding,verifyArchive} from './docx-binding-checksum-fixture.mjs';

export const files=[file];
export async function checkBindingChecksum(c){
  const t=await controlDriver(c,file,'checksum-proof',checksummed);
  const source=readFileSync(join(c.project,file)),control=t.word.contentControls[1];
  const para='.document-body .office-page p[data-paragraph="'+control.paragraphId+'"]';
  const node=para+' [data-word-control-id="'+control.contentControlId+'"]';
  const before=readBinding(t.word);assert.equal(before.state[1].checksumStatus,'match');
  await t.show(para);await t.d.clickGlyph(para,3);
  const center=readBinding(await t.step('layout',()=>t.press('居中','home'),readBinding));
  assert.equal(center.align,'center');assert.deepEqual(center.state,before.state);
  await t.shot('display');
  await c.saveDocument();
  const path=join(c.project,file);
  t.log('display-only',verifyArchive(readFileSync(path),source,'le',true));
  copyFileSync(path,join(c.savedChecklistSamples,'layout.docx'));
  await c.reopenSavedOffice(file,'.office-page');await t.idle();
  assert.deepEqual(readBinding(await t.d.word()),center);
  await t.resume();await t.show(node);await t.d.clickGlyph(node,2);
  const after=readBinding(await t.step('content',()=>t.d.typing('校'),readBinding));
  assert.equal(after.state[1].text,'HK校-2601');assert.equal(after.state[1].checksumStatus,'match');
  assert.notEqual(after.state[1].storeItemChecksum,before.state[1].storeItemChecksum);
  await t.shot('value');await t.cold('value',readBinding);
  t.log('result-bytes',verifyArchive(readFileSync(path),source,'le'));
  copyFileSync(path,join(c.savedChecklistSamples,'value.docx'));
  c.passed('MX-050');
}
