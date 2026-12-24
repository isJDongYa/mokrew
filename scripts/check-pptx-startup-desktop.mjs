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
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { derive } from './pptx-derive-performance.mjs';

export const pptxStartupFixtures = ['pptx-55-audio-video-captions.pptx','pptx-58-native-animation-cues-and-paragraphs.pptx',
  'pptx-47-transition-directions-and-morph.pptx'];

export async function checkPptxStartupDesktop(context) {
  const {openOffice,project,ui,hit,until,evaluate,activeDocument,host,passed,resize,toggleMax,savedChecklistSamples}=context;
  const first = '.document-body .slide-surface[data-document-page="1"]';
  const seed=readFileSync(join(project,pptxStartupFixtures[0]));
  const results=[];
  await resize(1580,986);
  // Files in the isolated project only. Install the observer before the
  // opening click and report the first text paint and settled AST surface.
  for (const [i,count] of [30,100,300].entries()) {
    const name=pptxStartupFixtures[i];
    writeFileSync(join(project,name),derive(count,seed));
    await evaluate(`(() => {
      const t=performance.now();
      const state=window.startupSample={};
      const current=()=>document.querySelector('.tab[data-active=true] button[aria-label="'+${JSON.stringify(name)}+'"]');
      const frame=()=>{
        const surface=${ui(first)};
        if(current() && surface?.dataset.slideId === '257' && surface.textContent.includes('New resources')) {
          state.readable ??= performance.now()-t;
          if(surface.dataset.astRevision && surface.dataset.documentRevision) state.stable ??= performance.now()-t;
          if (state.stable && surface.querySelector('[data-slide-shape="2"]')) {
            state.editable=performance.now()-t;
            return;
          }
        }
        if(window.startupSample===state && performance.now()-t<90000)requestAnimationFrame(frame);
      };
      requestAnimationFrame(frame);
    })()`);
    await openOffice(name,first);
    await until(()=>evaluate('window.startupSample.stable'), 'settle the first revision before editing',60000);
    const id=await activeDocument();
    const status=()=>host.runtime.dispatch('document.status',{id});
    if((await status()).mode==='read') await hit('request editing','.document-mode[aria-label="编辑"]');
    await until(()=>evaluate('window.startupSample.editable'),'make the first title an editable target',60000);
    await hit('select the first slide title',first+' [data-slide-shape="2"]');
    const {content}=await host.runtime.dispatch('document.preview',{id,view:'pptx-agent-ast',selector:{page:count,scope:'slide'}});
    assert.equal(content.pptx.slide.slideId,'256');
    const result=await evaluate(`(() => {
      const pages=[...document.querySelectorAll('.document-body .slide-surface[data-document-page]')];
      return {...window.startupSample,mounted:pages.length,rendered:pages.filter(p=>p.dataset.astRevision).length,
        video:pages.flatMap(page=>[...page.querySelectorAll('audio,video')]).length,
        tailRendered:pages.some(page=>page.dataset.slideId==='256' && !!page.dataset.astRevision)};
    })()`);
    result.count=count;
    assert.ok(result.rendered>=1 && result.rendered<count);
    assert.ok(result.mounted<count);
    assert.equal(result.video,0);
    assert.equal(result.tailRendered,false);
    assert.ok(result.readable<=result.stable && result.stable<=result.editable);
    assert.equal((await status()).dirty,false);
    results.push(result);
    console.log(JSON.stringify(result));
    await toggleMax(false);
  }
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples,{recursive:true});
    writeFileSync(join(savedChecklistSamples,'startup.json'),JSON.stringify(results,null,2));
  }
  passed('K218 first text, settled page, editable title and deferred tail at 30, 100 and 300 slides');
}
