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
import {localDocxDriver} from './check-docx-visual-desktop.mjs';
import { copyFileSync, mkdirSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync } from 'fflate';

const filename = 'docx-80-legacy-layout-register.docx';
const paper = '.document-body .office-page[data-document-page="1"]:not(.word-measure):not([hidden])';
const story = '.word-story-dialog[open]';
const report = '.word-conformance-dialog[open]';
const addition = 'Review notes were added without revising legacy layout.';
export const wordLegacyLayoutFixtures = [filename];

export async function checkDocxLegacyLayout(context) {
  const { openOffice, reopenSavedOffice, saveDocument, evaluate, until, shot, hit, click, valueOf, toggleMax, project,
    savedChecklistSamples, ui, waitForForm, passed } = context;
  const file=join(project,filename);
  const before=unzipSync(readFileSync(file));
  const xml=(parts,key)=>Buffer.from(parts[key]).toString();
  const compatibility=parts=>xml(parts,'word/settings.xml').match(/<w:compat>[\s\S]*?<\/w:compat>/u)[0];
  const mainLayout=parts=>[...xml(parts,'word/document.xml').matchAll(/<w:(pPr|tblPr|tcPr)>[\s\S]*?<\/w:\1>/gu)].map(match=>match[0]);
  const shown=(selector,value)=>until(()=>evaluate(ui(selector)+'?.innerText.includes('+JSON.stringify(value)+')'),'paint '+value);
  const physical=side=>'Array.from('+ui(paper)+'.querySelectorAll("p")).find(node=>node.textContent.startsWith('
    +JSON.stringify('Physical '+side+' alignment')+'))';
  const aligned=side=>until(()=>evaluate('(() => {const n='+physical(side)+';return n && getComputedStyle(n).textAlign==='+JSON.stringify(side)+';})()'),
    'actual legacy physical '+side+' paragraph alignment');

  await openOffice(filename,paper);
  await shown(paper,'Installed legacy layout register');
  await aligned('left');
  await aligned('right');
  for (const alias of ['btLr','lrTb','lrTbV','tbLrV','tbRl','tbRlV']) await shown(paper,alias+' 水門');
  await shot('checklist-docx-80-legacy-layout-source');

  await hit('open the native Word editor','.document-mode[aria-label="编辑"]');
  await hit('open the insert ribbon','[role=tab][aria-label="插入"]');
  await hit('write a nearby native paragraph','.document-ribbon button[aria-label="插入段落"]');
  await until(()=>evaluate('Boolean('+ui('.form-popover textarea')+')'),'the native paragraph form is visible');
  await valueOf('.form-popover textarea',addition);
  await click('.form-popover button[type=submit]');
  await waitForForm();
  await paragraphHistory(context,addition);

  const header=paper+' > header[data-word-story="header"]';
  await until(()=>evaluate('Boolean('+ui(header)+')'),'the original Word header remains editable');
  await evaluate(ui(header)+'.dispatchEvent(new MouseEvent("dblclick",{bubbles:true}))');
  await hit('open the active page story settings',header+'[data-word-story-active] [aria-label="页眉页脚设置"]');
  const toggle=story+' input[aria-label="奇偶页不同"]';
  await until(()=>evaluate('Boolean('+ui(toggle)+')'),'the original Word settings dialog is displayed');
  assert.equal(await evaluate(ui(toggle)+'.checked'),false);
  await click(toggle);
  await until(()=>evaluate(ui(toggle)+'?.checked === true && Boolean('+ui(story+' fieldset:not(:disabled)')+')'),
    'update the native settings part');
  await click(story+' button[aria-label="关闭"]');
  await until(()=>evaluate('!'+ui(story)),'finish editing the parity option');
  await hit('leave header editing','[data-word-story-active] button[aria-label="关闭页眉页脚编辑"]');
  await saveDocument();

  const after=unzipSync(readFileSync(file));
  assert.deepEqual(Object.keys(after).sort(),Object.keys(before).sort());
  const changed = Object.keys(before).filter(part=>!Buffer.from(before[part]).equals(Buffer.from(after[part])));
  assert.deepEqual(changed,['word/document.xml','word/settings.xml']);
  assert.equal(compatibility(after),compatibility(before));
  assert.deepEqual(mainLayout(after),mainLayout(before));
  assert.match(xml(after,'word/settings.xml'),/<w:evenAndOddHeaders\s*\/>/u);
  assert.match(xml(after,'word/settings.xml'),/<o:shapedefaults spidmax="8192"\/>/u);

  await reopenSavedOffice(filename,paper);
  await shown(paper,addition);
  await aligned('left');
  await aligned('right');
  await shot('checklist-docx-80-native-layout-reopened');
  await hit('open the Word editor on the reopened file','.document-mode[aria-label="编辑"]');
  await hit('open File in the active Word ribbon','.document-ribbon:not([hidden]) .office-file-menu');
  await hit('inspect exact compatibility effects in the reopened sample','[role=menuitem][aria-label="转换一致性类别"]');
  await shown(report+' [data-word-conversion-issue="legacy-markup"]','shapedefaults');
  await until(()=>evaluate(`Array.from(document.querySelectorAll(${JSON.stringify(report+' [data-word-conversion-issue="target-schema"]')}))
    .some(node=>node.innerText.includes("word/document.xml") && node.innerText.includes("left"))`),
    'show the formatted paragraph incompatibility alongside the legacy package marker');
  assert.equal(await evaluate('Boolean('+ui(report+' button[aria-label="保存转换副本"]')+')'),false);
  await shot('checklist-docx-80-multiple-compatibility-effects');
  await click(report+' button[aria-label="关闭"]');
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples,{recursive:true});
    copyFileSync(file,join(savedChecklistSamples,'docx-80-reopened-desktop.docx'));
  }
  await toggleMax(false);
  passed('DOCX-P272','DOCX-P273');
}


export async function paragraphHistory(context,text){
  const d=localDocxDriver(context);
  const present=expected=>context.until(async()=>{
    const word=await d.word();
    return word.blocks.filter(b=>b.text===text).length===Number(expected)
      && await context.evaluate('[...document.querySelectorAll(".document-body .office-page p")].some(n=>n.textContent==='+JSON.stringify(text)+')==='+expected);
  },'check inserted text and its original after a legacy document history step');
  await present(true);
  const {cursor}=await d.status();
  await d.history('撤销');
  await present(false);
  assert.equal((await d.status()).cursor,cursor-1);
  await d.history('重做');
  await present(true);
  assert.equal((await d.status()).cursor,cursor);
}
