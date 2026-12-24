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
import {paragraphHistory} from './check-docx-legacy-layout-desktop.mjs';
import { copyFileSync,mkdirSync,readFileSync } from 'node:fs';
import { join } from 'node:path';
import { createCanvas,loadImage } from '@napi-rs/canvas';
import { unzipSync } from 'fflate';

const filename='docx-85-tidal-archive-certificate.docx';
const paper=page=>`.document-body .office-page[data-document-page="${page}"]:not(.word-measure):not([hidden])`;
const form='.form-popover';
const comment='Keep the 1986 entry together with the archived copy.';
const amendment='The native text was reviewed with the archived records.';
const main='word/document.xml';
const settings='word/settings.xml';
export const wordTransitionalRecordFixtures=[filename];

export async function checkDocxTransitionalRecords(context) {
  const { openOffice,reopenSavedOffice,saveDocument,evaluate,until,shot,hit,click,valueOf,toggleMax,project,savedChecklistSamples,
    ui,waitForForm,call,passed }=context;
  const path=join(project,filename);
  const original=unzipSync(readFileSync(path));
  const shown=(selector,value)=>until(()=>evaluate(ui(selector)+'?.innerText.includes('+JSON.stringify(value)+')'),'paint '+value);
  const first=paper(1), art=first+' [data-word-page-border-art]';
  const artColors=[[61,104,129],[68,106,81],[145,75,66]];
  async function verifyArt(stage) {
    // Reopening restores the last scroll position, which may leave the
    // header above the viewport after editing. Inspect the top edge itself.
    await evaluate(ui(first)+'.scrollIntoView({block:"start",behavior:"instant"})');
    await until(()=>evaluate(`(() => {
      const artwork=Array.from(document.querySelectorAll(${JSON.stringify(art)}));
      return artwork.length === 3 && artwork.every(tile=>tile.style.backgroundImage.startsWith('url(') && tile.offsetWidth>12);
    })()`),'paint package-sourced art rail and independent corners');
    assert.deepEqual(await evaluate(`Array.from(document.querySelectorAll(${JSON.stringify(art)}), tile=>tile.dataset.wordPageBorderArt)`),
      ['top','topLeft','topRight']);
    const border=first+' [data-word-page-border="page"]';
    const [styleTop,styleBottom,styleLeft,styleRight,offset]=await evaluate(`(() => {
      const node=${ui(border)};
      return [node.dataset.borderTop,node.dataset.borderBottom,node.dataset.borderLeft,node.dataset.borderRight,parseFloat(node.style.top)];
    })()`);
    assert.deepEqual([styleTop,styleBottom,styleLeft,styleRight],['apples','double','single','dotted']);
    assert.ok(Math.abs(offset-19*4/3)<.001, String(offset));
    await shot(stage);
    const capture=await call('Page.captureScreenshot',{format:'png'});
    const bitmap=await loadImage(Buffer.from(capture.data,'base64'));
    const canvas=createCanvas(bitmap.width,bitmap.height);
    const painter=canvas.getContext('2d');
    painter.drawImage(bitmap,0,0);
    const pixels=painter.getImageData(0,60,bitmap.width,340).data;
    const counts=[0,0,0];
    for (let offset=0;offset<pixels.length;offset+=4) for (const [index,color] of artColors.entries()) {
      if (color.every((channel,i)=>Math.abs(pixels[offset+i]-channel)<=2)) counts[index]++;
    }
    assert.ok(counts.every(value=>value>75),JSON.stringify(counts));
    await shown(paper(2),'Appendix: transcribed signal log');
    assert.equal(await evaluate('Boolean('+ui(paper(2)+' [data-word-page-border-art]')+')'),false);
  }

  async function checkFieldsAndLists() {
    for (const marker of ['Tidal ledger 1986','West channel reading','Verify launch clearance','Cross-check pilot stamps']) await shown(first,marker);
    assert.deepEqual(await evaluate(`Array.from(${ui(first)}.querySelectorAll('.word-list-marker[data-list-marker]'), node=>JSON.parse(getComputedStyle(node,'::before').content))`),
      ['IV)','V)','◆','07.']);
    assert.equal(await evaluate(ui(first)+'.innerText.includes("bWV0YS1zaW1wbGU=")'),false);
  }

  await openOffice(filename,first);
  await shown(first,'Tidal chart archive certificate');
  await checkFieldsAndLists();
  await verifyArt('checklist-docx-85-legacy-certificate');
  await hit('show the original annotation from the original DOCX part','.document-reading-controls button[aria-label="批注窗格"]');
  await shown('.word-comments [data-word-comment-thread="8"]',comment);
  await shot('checklist-docx-85-old-comment');
  await hit('close the source comment pane','.document-reading-controls button[aria-label="批注窗格"]');
  await hit('enable the native editor','.document-mode[aria-label="编辑"]');
  await hit('open the insert ribbon','[role=tab][aria-label="插入"]');
  await hit('insert a native AST paragraph','.document-ribbon button[aria-label="插入段落"]');
  await until(()=>evaluate('Boolean('+ui(form+' textarea')+')'),'show the paragraph form');
  await valueOf(form+' textarea',amendment);
  await click(form+' button[type=submit]');
  await waitForForm();
  await paragraphHistory(context,amendment);

  const header=first+' > header[data-word-story="header"]';
  await until(()=>evaluate('Boolean('+ui(header)+')'),'find the existing page header');
  await evaluate(ui(header)+'.dispatchEvent(new MouseEvent("dblclick",{bubbles:true}))');
  const active=header+'[data-word-story-active]';
  await hit('open the selected header settings',active+' [aria-label="页眉页脚设置"]');
  const story='.word-story-dialog[open]';
  const checkbox=story+' input[aria-label="奇偶页不同"]';
  await until(()=>evaluate('Boolean('+ui(checkbox)+')'),'enter the native header settings editor');
  await click(checkbox);
  await until(()=>evaluate(ui(checkbox)+'?.checked && Boolean('+ui(story+' fieldset:not(:disabled)')+')'),'update another setting in the same part');
  await click(story+' button[aria-label="关闭"]');
  await until(()=>evaluate('!'+ui(story)),'finish the native header settings edit');
  await hit('return from the edited header to the certificate',active+' button[aria-label="关闭页眉页脚编辑"]');
  await saveDocument();

  const saved=unzipSync(readFileSync(path));
  assert.deepEqual(Object.keys(saved).sort(),Object.keys(original).sort());
  assert.deepEqual(Object.keys(original).filter(part=>!Buffer.from(original[part]).equals(Buffer.from(saved[part]))),[main,settings]);
  const archiveMarkers=/<w:(numberingChange|commentRangeStart|commentRangeEnd|commentReference)\b[^>]*\/>|<w:(fldData|pgBorders)\b[\s\S]*?<\/w:\2>/gu;
  const passwordMarkers=/<w:(writeProtection|documentProtection)\b[^>]*\/>/gu;
  for (const [part,marker] of [[main,archiveMarkers],[settings,passwordMarkers]]) {
    const before=Buffer.from(original[part]).toString().match(marker);
    assert.ok(before?.length>=2);
    assert.deepEqual(Buffer.from(saved[part]).toString().match(marker),before);
  }

  await reopenSavedOffice(filename,first);
  await shown(first,amendment);
  await checkFieldsAndLists();
  await verifyArt('checklist-docx-85-reopened-certificate');
  await hit('reopen Edit on the saved document','.document-mode[aria-label="编辑"]');
  await hit('open the native Word file menu','.document-ribbon:not([hidden]) .office-file-menu');
  await hit('show original provider sources, font metadata, and old numbering changes','[role=menuitem][aria-label="文档属性"]');
  const info='.office-properties';
  for (const value of ['Tidal Archive Write Provider','Tidal Archive Document Provider','Archive Gothic · 80 · windows-31j',
    'IV) · Mara Cho','2) · Rene Marin']) await shown(info,value);
  await shot('checklist-docx-85-source-metadata-reopened');
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples,{recursive:true});
    copyFileSync(path,join(savedChecklistSamples,'docx-85-saved-and-reopened.docx'));
  }
  await toggleMax(false);
  passed('DOCX-P162','DOCX-P184','DOCX-P185','DOCX-P189','DOCX-P190','DOCX-P191','DOCX-P192');
}
