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
import { mkdirSync,readFileSync,writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { glyphHitFixture, expectedHits, width, height } from './pdf-glyph-hit-fixture.mjs';

export const pdfGlyphHitFixtures=[glyphHitFixture];
export const pdfGlyphHitIds=['PDF-V130'];

export async function checkPdfGlyphHitDesktop(context) {
  const {openOffice,reopenSavedOffice,saveDocument,resize,evaluate,call,until,ui,hit,valueOf,waitForForm,shot,passed,project,savedChecklistSamples}=context;
  const stage='.pdf-stage[data-page="1"]:not([hidden])';
  const canvas=stage+' canvas.pdf-page';
  const spans=stage+' [data-office-pdf-text]';
  const selected=spans+'.office-active-object';
  const edit='button[aria-label="编辑选中文字"]';
  const source=join(project,glyphHitFixture);
  const original=readFileSync(source);
  const colorMatches=(pixel,color)=>pixel[3]===255 && color.every((value,index)=>Math.abs(value-pixel[index])<=13);

  async function openEditor() {
    await hit('enter native PDF edit mode','button.document-mode[aria-label="编辑"]');
    await hit('show native edit ribbon','[role=tab][aria-label="编辑"]');
    await until(()=>evaluate(`document.querySelectorAll(${JSON.stringify(spans)}).length===2`),'both native text runs load');
  }
  async function pointer(probe) {
    const at = await evaluate(`(() => {
      getSelection().removeAllRanges();
      const stage=${ui(stage)};
      const canvas=${ui(canvas)};
      const bounds=stage.getBoundingClientRect();
      const x=(${probe.x})/${width}, y=1-(${probe.y})/${height};
      const pixel=Array.from(canvas.getContext('2d').getImageData(Math.round(x*canvas.width),Math.round(y*canvas.height),1,1).data);
      return {x:bounds.left+x*bounds.width,y:bounds.top+y*bounds.height,pixel};
    })()`);
    assert.ok(colorMatches(at.pixel,probe.color),JSON.stringify({probe,actual:at.pixel}));
    const {x,y}=at;
    await call('Input.dispatchMouseEvent',{type:'mousePressed',button:'left',buttons:1,clickCount:1,x,y});
    await call('Input.dispatchMouseEvent',{type:'mouseReleased',button:'left',clickCount:1,x,y});
    await evaluate('new Promise(done=>requestAnimationFrame(()=>requestAnimationFrame(()=>done(true))))');
    const state=await evaluate(`(()=>{
      const button=${ui(edit)};
      return {enabled:button?!button.disabled:null,edit:!!document.querySelector('.pdf-inline-text-input'),
        active:document.activeElement?.className,hit:document.elementsFromPoint(${x},${y}).slice(0,4).map(v=>v.className),
        text:Array.from(document.querySelectorAll(${JSON.stringify(spans)}),s=>[s.className,s.textContent,s.style.left])};
    })()`);
    console.log('Glyph hit',JSON.stringify({probe,state}));
    await until(()=>evaluate(`(() => {
      const span=${ui(selected)};
      const control=${ui(edit)};
      const enabled=Boolean(control && !control.disabled);
      if (${probe.glyph < 0}) return !span && !enabled;
      const type3=Number.parseFloat(span?.style.left) > 45;
      return Boolean(span) && enabled && type3===${probe.font==='Stencil'};
    })()`),'pointer distinguishes the actual painted glyph from its hole');
  }
  await resize(1440,1000);
  await openOffice(glyphHitFixture,canvas);
  await openEditor();
  for(const probe of expectedHits) await pointer(probe);
  await shot('checklist-pdf-65-affine-glyph-hit');
  await hit('edit the hit Type 3 run',edit+':not(:disabled)');
  const field='.form-popover input[aria-label="文字"]';
  await until(()=>evaluate(`${ui(field)}?.value==='AB'`),'native Type 3 operands load through the selected glyph');
  await valueOf(field,'B');
  await evaluate(ui('.form-popover form')+'.requestSubmit()');
  await waitForForm();
  await saveDocument();
  const saved=readFileSync(source);
  assert.ok(saved.length>original.length);
  assert.deepEqual(saved.subarray(0,original.length),original);
  if(savedChecklistSamples) {
    mkdirSync(savedChecklistSamples,{recursive:true});
    writeFileSync(join(savedChecklistSamples,'pdf-65-glyph-hit-desktop-saved-reopened.pdf'),saved);
  }
  await reopenSavedOffice(glyphHitFixture,canvas);
  await openEditor();
  await pointer(expectedHits[0]);
  await pointer(expectedHits[2]);
  await pointer({...expectedHits[4],glyph:-1,color:[255,255,255]});
  await pointer(expectedHits[2]);
  await hit('edit the hit in the reopened Type 3 run',edit+':not(:disabled)');
  await until(()=>evaluate(`${ui(field)}?.value==='B'`),'edit action hits the newly saved one-glyph source');
  await evaluate(`document.dispatchEvent(new KeyboardEvent('keydown',{key:'Escape',bubbles:true}))`);
  await waitForForm();
  await shot('checklist-pdf-65-affine-glyph-reopened');
  passed(...pdfGlyphHitIds);
}
