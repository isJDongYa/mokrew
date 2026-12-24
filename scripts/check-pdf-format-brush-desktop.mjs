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
import { copyFileSync, mkdirSync } from 'node:fs';
import { join } from 'node:path';

const pdf='pdf-87-format-brush-input.pdf';
export const pdfFormatBrushFixtures=[['pdf-87-native-replacement-font.pdf',pdf]];
export async function checkPdfFormatBrushDesktop(context) {
  const {activeDocument,evaluate,hit,host,openOffice,passed,project,reopenSavedOffice,resize,saveDocument,savedChecklistSamples,
    shot,ui,until,valueOf,waitForForm}=context;
  const canvas='.pdf-stage[data-page="1"] canvas.pdf-page';
  const ribbon='.document-ribbon:not([hidden])';
  const controls=name=>ribbon+' button[aria-label='+JSON.stringify(name)+']:not(:disabled)';
  const source='LEFT RED TIDE RIGHT', target='Unchanged footer';
  const read=async()=>(await host.runtime.dispatch('document.preview',{id:await activeDocument(),page:1})).content.pages[0];
  const find=(page,word)=>page.textItems.find(run=>run.text===word);
  const select=async word=>{
    const match=`[...document.querySelectorAll('.pdf-stage[data-page="1"] [data-office-pdf-text]')].find(run=>run.textContent===${JSON.stringify(word)})`;
    await until(()=>evaluate('Boolean('+match+')'),'observe native run '+word);
    await evaluate(`(() => {
      const span=${match};
      const range=document.createRange(); range.setStart(span.firstChild,0); range.setEnd(span.firstChild,span.firstChild.length);
      getSelection().removeAllRanges(); getSelection().addRange(range);
      const r=range.getBoundingClientRect();
      span.dispatchEvent(new PointerEvent('pointerup',{bubbles:true,button:0,clientX:r.left+4,clientY:r.top+r.height/2}));
    })()`);
    await until(()=>evaluate(`(${match})?.classList.contains('office-active-object')`),'active native run '+word);
    await evaluate('new Promise(resolve=>requestAnimationFrame(()=>resolve(true)))');
  };
  const begin=async()=>{
    await hit('enter native editing','button.document-mode[aria-label="编辑"]');
    await hit('open PDF text controls',ribbon+' [role=tab][aria-label="编辑"]');
  };
  const strokes=page=>page.renderOps.filter(op=>op.type==='stroke').length;
  await resize(1520,970);
  await openOffice(pdf,canvas);
  const initial=await read();
  await begin();
  await select(source);
  await hit('open direct native formatting',controls('所选文字格式'));
  for(const [tag,label,value] of [
    ['select','字体','Times'],['input','字号（pt）','23'],['select','粗体','true'],['select','斜体','true'],
    ['select','添加下划线','true'],['select','添加删除线','true'],['input','字色（#RRGGBB）','#2e66c7'],['input','文字不透明度（%）','80'],
  ]) await valueOf('.form-popover '+tag+'[aria-label='+JSON.stringify(label)+']',value);
  await evaluate(ui('.form-popover form')+'.requestSubmit()');
  await waitForForm();
  await select(source);
  await hit('capture original source text formatting',controls('吸取文字格式'));
  await until(()=>evaluate(ui(controls('吸取文字格式'))+'?.getAttribute("aria-pressed")==="true"'),'source ribbon holds a formatting brush');
  await select(target);
  await hit('apply the brush to the distinct footer run',controls('刷入所选文字'));
  let brushed;
  try {
    brushed=await until(async()=>{
      const page=await read();
      return find(page,target)?.fontSize===23 && strokes(page)>=4 && page;
    },'real paper paints matching native font, color and two decorations on the second run');
  } catch (error) {
    const current=await read();
    console.log('PDF brush evidence',JSON.stringify({runs:current.textItems.map(({text,fontSize})=>({text,fontSize})),
      strokes:strokes(current),tail:await evaluate('document.body.innerText.slice(-650)')}));
    throw error;
  }
  await shot('checklist-pdf-native-text-format-brush');
  await saveDocument();
  if(savedChecklistSamples){
    mkdirSync(savedChecklistSamples,{recursive:true});
    copyFileSync(join(project,pdf),join(savedChecklistSamples,'pdf-87-format-brush-saved.pdf'));
  }
  await reopenSavedOffice(pdf,canvas);
  assert.equal(find(await read(),target).fontSize,23);
  await begin();
  await select(target);
  await hit('clear only the styled footer run',controls('清除文字直接式样'));
  const cleared=await until(async()=>{
    const page=await read();
    return find(page,target)?.fontSize===12 && strokes(page)<strokes(brushed) && page;
  },'restore original native state while preserving source styling');
  assert.deepEqual([find(cleared,target).x,find(cleared,target).y],[find(initial,target).x,find(initial,target).y]);
  assert.equal(find(cleared,source).fontSize,23);
  await saveDocument();
  await reopenSavedOffice(pdf,canvas);
  const restored=await read();
  assert.equal(find(restored,source).fontSize,23);
  assert.equal(find(restored,target).fontSize,12);
  if(savedChecklistSamples) copyFileSync(join(project,pdf),join(savedChecklistSamples,'pdf-87-cleared-format-reopened.pdf'));
  await shot('checklist-pdf-cleared-direct-text-format-reopened');
  passed('PDF-E072','PDF-E073');
}
