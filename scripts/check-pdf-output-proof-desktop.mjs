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
import {copyFileSync,mkdirSync,readFileSync} from 'node:fs';
import {join} from 'node:path';

const file='pdf-66-selected-output-profile-press-proof.pdf';
export const pdfOutputProofFixtures=[file];

export async function checkPdfOutputProofDesktop({openOffice,reopenSavedOffice,saveDocument,
  evaluate,until,shot,passed,hit,valueOf,waitForForm,toggleMax,resize,project,savedChecklistSamples,ui}) {
  const paper='.pdf-stage[data-page="1"]:not([hidden]) canvas.pdf-page';
  const ribbon='.document-ribbon:not([hidden]) ';
  const dialog='.pdf-output-proof[open]';
  const picker=dialog+' select[aria-label="输出意图"]';
  const page=dialog+' input[aria-label="页码"]';
  const proof=dialog+' .pdf-output-proof-paper[aria-busy=false] img';
  const command=name=>ribbon+'button[aria-label='+JSON.stringify(name)+']:not(:disabled)';
  const filePath=join(project,file);
  const original=readFileSync(filePath);
  const card=async (expected,id) => until(() => evaluate(`(() => {
    const image=${ui(proof)};
    const option=${ui(picker)};
    if(!image?.complete || !image.naturalWidth || option?.value!==${JSON.stringify(id)}) return false;
    const canvas=document.createElement('canvas'); canvas.width=420; canvas.height=300;
    const ctx=canvas.getContext('2d'); ctx.drawImage(image,0,0,420,300);
    const colors=[100,290].map(x=>Array.from(ctx.getImageData(x,130,1,1).data).slice(0,3));
    return colors.every(rgb=>rgb.every((v,i)=>Math.abs(v-${JSON.stringify(expected)}[i])<=4)) && colors;
  })()`),'paint the selected native output intent '+id);
  const edit=async()=>{
    await hit('switch to PDF editing','button.document-mode[aria-label="编辑"]');
    await hit('open edit ribbon',ribbon+'[role=tab][aria-label="编辑"]');
  };
  const show=()=>hit('show output intent proof',command('输出意图预览'));
  const close=()=>hit('close output proof',dialog+' button[aria-label="关闭"]');

  await resize(1500,950);
  await openOffice(file,paper);
  const screen=await until(()=>evaluate(`(() => {
    const node=${ui(paper)};
    if(!node?.width) return false;
    const color=Array.from(node.getContext('2d').getImageData(Math.round(node.width*100/420),Math.round(node.height*130/300),1,1).data);
    return color[3]===255 && color[0]<color[1] && color;
  })()`),'paint the original unrestricted screen colors');
  await edit();
  await show();
  const bright=await card([140,185,215],'output-intent:8:0');
  assert.notDeepEqual(bright[0],screen.slice(0,3));
  await shot('pdf-press-proof-first-output-intent');
  await valueOf(picker,'output-intent:9:0');
  const dense=await card([63,123,172],'output-intent:9:0');
  assert.notDeepEqual(dense,bright);
  await valueOf(page,'2');
  await valueOf(picker,'output-intent:page:2:10:0');
  await card([103,158,197],'output-intent:page:2:10:0');
  await shot('pdf-press-proof-scoped-output-intent');
  await close();
  assert.deepEqual(readFileSync(filePath),original);
  await hit('edit native Catalog metadata',command('文档语言'));
  await valueOf('.form-popover input[aria-label="语言标记"]','en-AU');
  await hit('commit the native edit','.form-popover button[type=submit]');
  await waitForForm();
  await saveDocument();
  await reopenSavedOffice(file,paper);
  await edit();
  await show();
  assert.deepEqual(await card([140,185,215],'output-intent:8:0'),bright);
  await valueOf(picker,'output-intent:9:0');
  assert.deepEqual(await card([63,123,172],'output-intent:9:0'),dense);
  await shot('pdf-press-proof-native-reopened');
  await close();
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples,{recursive:true});
    copyFileSync(filePath,join(savedChecklistSamples,'pdf-66-output-proof-native-desktop-reopened.pdf'));
  }
  await toggleMax(false);
  passed('PDF-E263');
}
