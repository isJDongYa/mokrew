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
import { copyFileSync, mkdirSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync } from 'fflate';

const file = 'pptx-69-image-only-shoreline-report.pptx';
const reader = '.document-reading-controls:not([hidden])';
const ribbon = '.document-ribbon:not([hidden])';
const nav = reader + ' button[aria-label="幻灯片导航"]';
const page = index => '.office-center .document-body .slide-surface[data-document-page="'+index+'"]';
const active = index => page(index)+':not([hidden])';
const miniature = index => '[data-slide-number="'+index+'"] img';
const retry = '.office-slide-thumbnail-retry[aria-label="重试第 2 页缩略图"]:not([hidden])';
const image2 = 'ppt/media/image2.png';
export const pptxRenderRecoveryFixtures = [file];

export async function checkPptxRenderRecoveryDesktop(context) {
  const { openOffice, saveDocument, reopenSavedOffice, evaluate, valueOf, ui, hit, resize, shot, until, passed,
    toggleMax, project, savedChecklistSamples, activeDocument, host } = context;
  const exact = (code, label) => until(() => evaluate(code),label);
  const image = (selector, label) => exact(`(() => { const image=${ui(selector)}; return image?.complete && image.naturalWidth > 1; })()`,label);
  const pick = index => valueOf(reader+' input[aria-label="页码"]',String(index));
  const single = async () => {
    const selector = reader+' button[aria-label="单页查看"]';
    if ((await evaluate(ui(selector) + '?.getAttribute("aria-pressed")')) !== 'true') {
      await hit('use the single page native view',selector);
    }
    await exact('!' + ui(page(2)), 'leave the second canvas unmounted in single-page mode');
  };
  const navigation = async open => {
    const value = await evaluate(ui(nav) + '?.getAttribute("aria-pressed")');
    if ((value === 'true') !== open) await hit(open ? 'open the actual slide miniatures' : 'close the miniature list before paging',nav);
    await exact(ui(nav)+'?.getAttribute("aria-pressed") === '+JSON.stringify(String(open)), 'activate native slide navigation visibility');
  };
  const capture = async mode => evaluate(`(() => {
    const original=window.fetch;
    const previousKeySuffix = ':document-slide:' + ${JSON.stringify(await activeDocument())};
    const previousKey = Object.keys(localStorage).find(key => key.endsWith(previousKeySuffix));
    if (!previousKey) throw new Error('Source reader has no saved slide state');
    const treeKey = previousKey.slice(0, -previousKeySuffix.length);
    const state=window.mokrewPptxRecovery={count:0,held:false,aborted:false,released:false,signals:[],restore(){window.fetch=original}};
    window.fetch=async (url,init) => {
      const args=url==='/api/action' && typeof init?.body==='string' && JSON.parse(init.body);
      if (args?.action==='document.open' && args.args.path?.endsWith('/' + ${JSON.stringify(file)})) {
        const response = await original(url,init);
        const id = (await response.clone().json()).result?.id;
        if (id) localStorage.setItem(treeKey + ':document-slide:' + id + ':mode', 'single');
        return response;
      }
      if (args?.action!=='document.resource' || args.args.resource!==${JSON.stringify(image2)}) return original(url,init);
      ++state.count;
      const justOnce=state.count===1;
      if (justOnce && ${JSON.stringify(mode)}==='failure') return new Response(JSON.stringify({error:'temporary thumbnail resource state'}),
        {status:503,headers:{'content-type':'application/json'}});
      if (!justOnce) return original(url,init);
      state.signals.push(Boolean(init?.signal));
      init?.signal?.addEventListener('abort',()=>{state.aborted=true},{once:true});
      const response=await original(url,init);
      state.held=true;
      return new Promise(resolve=>{state.release=()=>{state.released=true;resolve(response)}});
    };
  })()`);
  const stop = () => evaluate('window.mokrewPptxRecovery?.release?.(); window.mokrewPptxRecovery?.restore()');

  await resize(1580,980);
  await openOffice(file,active(1));
  await single();
  await navigation(false);
  await pick(1);
  await image(active(1)+' img','show page one before the controlled retry test');
  await capture('failure');
  try {
    await reopenSavedOffice(file,active(1));
    await single();
    await image(active(1)+' img','reopen page one with a fresh resource scope');
    assert.equal(await evaluate('window.mokrewPptxRecovery.count'),0);
    await navigation(true);
    await image(miniature(1),'decode the unaffected first miniature');
    await exact(ui(retry)+'?.closest(".office-slide-thumbnail-entry").dataset.thumbnailStatus === "error"',
      'show the retry for the one failed native miniature');
    assert.equal(await evaluate('document.querySelectorAll(".office-slide-thumbnail-retry:not([hidden])").length'),1);
    assert.equal(await evaluate('window.mokrewPptxRecovery.count'),1);
    await evaluate('window.mokrewPptxThumbnailBefore='+ui(miniature(1)));
    await shot('checklist-pptx-69-thumbnail-only-failure');
    await hit('retry just page two in the thumbnail list',retry);
    await image(miniature(2),'decode real image bytes for the recovered miniature');
    await exact(ui(miniature(2))+'?.closest(".office-slide-thumbnail-entry").dataset.thumbnailStatus === "ready"','finish the isolated retry');
    assert.equal(await evaluate('window.mokrewPptxRecovery.count'),2);
    assert.equal(await evaluate('window.mokrewPptxThumbnailBefore==='+ui(miniature(1))),true);
    assert.equal(await evaluate(ui(reader+' input[aria-label="页码"]')+'.value'),'1');
    assert.equal((await host.runtime.dispatch('document.status',{id:await activeDocument()})).dirty,false);
    await shot('checklist-pptx-69-thumbnail-recovered-without-changing-current-page');
  } finally { await stop() }

  await navigation(false);
  await capture('delay');
  try {
    await reopenSavedOffice(file,active(1));
    await single();
    await image(active(1)+' img','start the independent rapid navigation test on page one');
    assert.equal(await evaluate('window.mokrewPptxRecovery.count'),0);
    await pick(2);
    await exact('window.mokrewPptxRecovery.held','hold the actual decoded-image resource response for pending page two');
    assert.deepEqual(await evaluate('window.mokrewPptxRecovery.signals'),[true]);
    await pick(1);
    await exact('window.mokrewPptxRecovery.aborted','abort only the out-of-date page render request when rapidly navigating');
    await evaluate('window.mokrewPptxRecovery.release()');
    await image(active(1)+' img','keep page one painted after an old response arrives');
    assert.equal(await evaluate('Boolean(' + ui(page(2)) + ')'), false);
    await pick(2);
    await image(active(2)+' img','start a fresh resource request while revisiting page two');
    assert.equal(await evaluate('window.mokrewPptxRecovery.count'),2);
    await shot('checklist-pptx-69-cancelled-page-renders-cleanly-on-revisit');
  } finally { await stop() }

  const original=unzipSync(readFileSync(join(project,file)));
  await hit('edit the recovered image-only native document','.document-mode[aria-label="编辑"]');
  await hit('select recovered page two in the native editor','.office-nav [data-slide-number="2"]');
  await exact('Boolean('+ui(active(2)+' img')+')','render the recovered slide in native edit mode');
  await hit('open the Design tools',ribbon+' [role=tab][aria-label="设计"]');
  await valueOf(ribbon+' input[aria-label="背景颜色"]','#f2ebe5');
  await exact('getComputedStyle('+ui(active(2))+').backgroundColor === "rgb(242, 235, 229)"','apply the native edit after retry and cancellation');
  await saveDocument();
  const after=unzipSync(readFileSync(join(project,file)));
  for (const entry of Object.keys(original)) if (entry !== 'ppt/slides/slide2.xml') assert.deepEqual(after[entry],original[entry],entry);
  await reopenSavedOffice(file,page(1));
  await pick(2);
  await image(active(2)+' img','reopen the same decoded source image from its native package');
  await exact('getComputedStyle('+ui(active(2))+').backgroundColor === "rgb(242, 235, 229)"','display the persisted native background');
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples,{recursive:true});
    copyFileSync(join(project,file),join(savedChecklistSamples,'comparison-69-render-recovery-native-reopened.pptx'));
  }
  passed('PPTX-R021','PPTX-R022');
  await toggleMax(false);
}
