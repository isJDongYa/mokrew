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
import {readFileSync} from 'node:fs';
import {join} from 'node:path';

const fixture='standard-rc4-96.pdf';
export const pdfLegacyPageReorderFixtures=['arlington-legacy-rc4-page-order/'+fixture];

export async function checkPdfLegacyPageReorderDesktop({
  activeDocument,evaluate,hit,host,project,resize,saveDocument,shot,toggleMax,ui,until,valueOf,waitForForm,
}) {
  const owner='fixture-reorder-owner';
  const reader='fixture-reorder-reader';
  const unlock='.pdf-unlock-dialog[open]';
  const tab='.tab[data-active=true] button[aria-label='+JSON.stringify(fixture)+']';
  const file='.file-row[aria-label='+JSON.stringify(fixture)+']';
  const ribbon='.document-ribbon:not([hidden]) ';
  const canvas='.pdf-stage[data-page="1"]:not([hidden]) canvas.pdf-page';
  const button=label=>'button[aria-label='+JSON.stringify(label)+']';
  const proofFile=join(project,fixture);
  const before=readFileSync(proofFile);
  const open=async password=>{
    await hit('open the legacy encrypted document',file);
    await until(()=>evaluate('Boolean('+ui(unlock)+')'),'ask for the original document password');
    await valueOf(unlock+' input[aria-label="打开密码"]',password);
    await hit('unlock with an original credential',unlock+' '+button('解锁'));
    await until(()=>evaluate('Boolean('+ui(tab)+' && '+ui(canvas)+') && !'+ui(unlock)),'render the first protected page');
  };
  const close=async()=>{
    const id=await activeDocument();
    await hit('close this protected document',tab+' ~ .tab-close');
    await until(()=>evaluate('!'+ui(tab)),'clear the protected document tab');
    await host.runtime.dispatch('document.discard',{id});
  };
  const pageText=async()=> {
    const {content}=await host.runtime.dispatch('document.preview',{id:await activeDocument(),page:1});
    return content.pages[0].textItems.map(item=>item.text).join(' ');
  };
  const color=awaited=>until(()=>evaluate(`(() => {
    const canvas = ${ui(canvas)};
    if (!canvas?.width) return false;
    const pixel = [...canvas.getContext('2d').getImageData(Math.round(canvas.width*.2),Math.round(canvas.height*.65),1,1).data];
    return pixel[3] === 255 && (${awaited === 'blue' ? 'pixel[2] > pixel[0]+40' : 'pixel[0] > pixel[2]+40'}) && pixel;
  })()`),'render the '+awaited+' first-page exhibit');
  await resize(1500,950);
  await open(reader);
  assert.equal(await evaluate(ui('button.document-mode')+'?.disabled'),true);
  await close();

  await open(owner);
  await color('blue');
  await toggleMax(true);
  await hit('enter the restricted page-order editor','button.document-mode[aria-label="页面排序"]');
  await until(()=>evaluate('Boolean('+ui(ribbon+' [role=tab][aria-label="页面"]')+')'),'open the page-only ribbon');
  assert.deepEqual(await evaluate(`Array.from(document.querySelectorAll(${JSON.stringify(ribbon+' [role=tab]')}),tab=>tab.getAttribute('aria-label'))`),['页面']);
  assert.equal(await evaluate('Boolean('+ui(ribbon+button('查找'))+')'),true);
  await hit('start thumbnail page organization',button('组织页面'));
  assert.equal(await evaluate(ui(button('移动选中页'))+'?.hidden'),false);
  assert.equal(await evaluate(ui(button('复制选中页'))+'?.hidden'),true);
  assert.equal(await evaluate(ui(button('删除选中页'))+'?.hidden'),true);
  await hit('move the first protected page',ribbon+button('移动页'));
  await valueOf('.form-popover input[aria-label="移到页码"]','2');
  await hit('submit the new page position','.form-popover button[type=submit]');
  await waitForForm();
  await until(async()=> (await pageText()).includes('Second page exhibit'),'show the reordered native content');
  await saveDocument();
  await shot('pdf-legacy-rc4-page-order-restricted');
  const saved=readFileSync(proofFile);
  assert.deepEqual(saved.subarray(0,before.length),before);
  assert.ok(saved.length>before.length);
  await toggleMax(false);
  await close();

  await open(owner);
  assert.match(await pageText(),/Second page exhibit/u);
  await color('red');
  await shot('pdf-legacy-rc4-page-order-reopened');
  await close();
}
