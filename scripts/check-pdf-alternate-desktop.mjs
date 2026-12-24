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
import {basename,join} from 'node:path';
import {owner,page} from './check-pdf-core-metrics-desktop.mjs';

export const alternateFixtures=['arlington-alternate-presentation/pdf-alternate-presentation-harbor-route-v14.pdf','pdf-11-native-presentation.pdf'];
export async function alternatePresentation(ctx) {
  const {activeDocument,openOffice,project,hit,host,until,evaluate,ui,shot,toggleMax}=ctx;
  const dialog='.pdf-catalog-details[open] ';
  const slide=dialog+'.pdf-alternate-presentation';
  const preview=dialog+'button[aria-label^="预览首页"]';
  const ribbon='.document-ribbon:not([hidden]) ';
  for(const [index,path] of alternateFixtures.entries()){
    const file=basename(path),source=readFileSync(join(project,file));
    await owner(ctx);
    await openOffice(file,page(1));
    const id=await activeDocument();
    const status=()=>host.runtime.dispatch('document.status',{id});
    if((await status()).mode!=='edit')await hit('open PDF editor','button.document-mode[aria-label="编辑"]');
    await until(async()=>(await status()).mode==='edit','PDF edit mode');
    const prior=await status();
    const view=async()=>(await host.runtime.dispatch('document.preview',{id,page:1})).content.catalogResources.alternatePresentations;
    const available=await view();
    assert.equal(available.length,index?0:1);
    await hit('editing ribbon',ribbon+'[role=tab][aria-label="编辑"]');
    await hit('catalog',ribbon+'button[aria-label="格式声明与输出意图"]');
    await until(()=>evaluate('!!'+ui(dialog.trim())),'document catalog');
    assert.ok(!await evaluate('!!'+ui(slide+' img')));
    const readSlide=presentationId=>host.runtime.dispatch('document.preview',{id,view:'alternate-presentation-preview',presentationId});
    if(index){
      assert.ok(!await evaluate('!!'+ui(preview)));
      await assert.rejects(readSlide('alternate-presentation:0'),/SVG/);
    }else{
      await hit('explicitly load authorized presentation',preview);
      await until(()=>evaluate('!!'+ui(slide+' img')+'?.naturalWidth || '+ui(slide)+'?.textContent.includes("无法")'),'presentation output');
      const result=await evaluate(`(()=>{const box=${ui(slide)},img=box.querySelector('img');return [box.textContent,img?.alt,img?.naturalWidth,img?.naturalHeight,img?.src.slice(0,24)]})()`);
      console.log('opening slide',result);
      await shot('alternate-opening-slide');
      assert.deepEqual(result.slice(2,4),[320,196]);
      assert.ok(result[1].includes(available[0].startResource));
      const {content}=await readSlide(available[0].id);
      assert.match(content.svg,/<title>Alternate route \/ 航线<\/title>/u);
      await assert.rejects(readSlide('alternate-presentation:1'),/SVG/);
    }
    await hit('close catalog',dialog+'button[aria-label="关闭"]');
    await until(()=>evaluate('!'+ui(dialog.trim())),'release catalog');
    assert.deepEqual(await status(),prior);
    assert.deepEqual(await view(),available);
    assert.deepEqual(readFileSync(join(ctx.project,file)),source);
    await shot('alternate-release-'+index);
    await toggleMax(false);
  }
}
