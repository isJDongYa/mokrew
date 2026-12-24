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
import { vectorAppearanceFixture } from './pdf-vector-objects-fixture.mjs';

const annotationFixture='pdf-18-annotation-review-and-measurement.pdf';
export const pdfSelectionHistoryFixtures=[vectorAppearanceFixture,annotationFixture];
const form='.form-popover';
const status='.pdf-selection-status';

export async function checkPdfSelectionHistoryDesktop(context) {
  const {activeDocument,call,evaluate,hit,host,openOffice,passed,project,reopenSavedOffice,resize,
    saveDocument,savedChecklistSamples,shot,toggleMax,ui,until,valueOf,waitForForm}=context;
  const page='.pdf-stage[data-page="1"]:not([hidden])';
  const canvas=page+' canvas.pdf-page';
  const button=(label)=>'button[aria-label="'+label+'"]:not(:disabled)';
  const undo=()=>hit('undo the native PDF command','.office-quick-actions '+button('撤销'));
  const redo=()=>hit('redo the native PDF command','.office-quick-actions '+button('重做'));
  const history = (cursor, canUndo, canRedo) => until(async () => {
    const state = await host.runtime.dispatch('document.status', { id:await activeDocument() });
    const ribbon = await evaluate(`['撤销','重做'].map(label =>
      document.querySelector('.office-quick-actions button[aria-label="' + label + '"]')?.disabled)`);
    return state.cursor === cursor && state.canUndo === canUndo && state.canRedo === canRedo
      && ribbon[0] === !canUndo && ribbon[1] === !canRedo;
  }, 'the visible undo and redo commands match the native transaction cursor at ' + cursor);
  let w=410,h=310;
  async function open(name,tab) {
    await openOffice(name,canvas);
    await hit('fit the PDF page','button[aria-label="适应整页"]');
    await evaluate(ui('button.document-mode[aria-label="编辑"]')+'?.click()');
    await hit('show PDF editing tools','[role=tab][aria-label="'+tab+'"]');
  }
  async function choose(x,y,wanted) {
    const point=await until(()=>evaluate(`(() => {
      const paper=${ui(canvas)};
      if(!paper) return;
      const rect=paper.getBoundingClientRect();
      const x=rect.left+rect.width*${x/w},y=rect.top+rect.height*${1-y/h};
      return document.elementFromPoint(x,y)?.closest(${JSON.stringify(page)}) && {x,y};
    })()`),'expose selection on the paper');
    await call('Input.dispatchMouseEvent',{type:'mousePressed',button:'left',buttons:1,clickCount:1,...point});
    await call('Input.dispatchMouseEvent',{type:'mouseReleased',button:'left',clickCount:1,...point});
    await until(()=>evaluate(`${ui(status)}?.textContent===${JSON.stringify(wanted)}`),'show the wanted PDF selection');
  }
  async function pixel(x,y,color) {
    let actual;
    try {
      await until(async()=>{
        actual=await evaluate(`(() => {
          const paper=${ui(canvas)};
          if(!paper?.width) return;
          return [...paper.getContext('2d').getImageData(Math.floor(paper.width*${x/w}),Math.floor(paper.height*${1-y/h}),1,1).data];
        })()`);
        if(!actual) return false;
        const alpha=actual[3]/255;
        return color.every((channel,index)=>Math.abs(channel-actual[index]*alpha-255*(1-alpha))<32);
      },'paint current native PDF content');
    } catch(error) { throw new Error(`${error.message}: ${JSON.stringify({x,y,color,actual})}`,{cause:error}); }
  }
  const selected=page+' .pdf-selected-annotation';
  async function annotation(id,x,y,width,height) {
    await until(()=>evaluate(`(() => {
      const item=${ui(selected)};
      return item?.dataset.annotationId===${JSON.stringify(id)}
        && Math.abs(parseFloat(item.style.left)-${x/w*100})<.03
        && Math.abs(parseFloat(item.style.top)-${(1-(y+height)/h)*100})<.03
        && Math.abs(parseFloat(item.style.width)-${width/w*100})<.03;
    })()`),'restore the right annotation selection rectangle');
  }

  await resize(1440,1000);
  await open(vectorAppearanceFixture,'编辑');
  await history(0,false,false);
  const green=[31,128,46], white=[255,255,255], red=[204,51,38];
  await choose(40,89,'自由路径');
  const source=await evaluate(`${ui(status)}.dataset.pathSource`);
  await hit('delete the selected native path',button('删除选中图形'));
  await pixel(40,89,white);
  await history(1,true,false);
  await undo();
  await history(0,false,true);
  await pixel(40,89,green);
  await until(()=>evaluate(`${ui(status)}?.dataset.pathSource===${JSON.stringify(source)}
    && Boolean(${ui(page+' .pdf-object-selection[data-kind=path]')})`),'restore native path provenance and visible highlight');
  await shot('checklist-pdf-selection-undo-path');
  await redo();
  await history(1,true,false);
  await pixel(40,89,white);
  await until(()=>evaluate(`${ui(status)}?.hidden===true`),'restore the post-deletion empty selection');
  passed('PDF-U010');

  await toggleMax(false);
  w=612; h=792;
  await open(annotationFixture,'批注');
  await pixel(400,385,red);
  await pixel(321,284,white);
  await choose(443,385,'批注');
  await annotation('annot:14:0',399,359,94,55);
  await hit('move selected native annotation',button('移动批注'));
  await valueOf(form+' input[aria-label="左位置"]','320');
  await valueOf(form+' input[aria-label="下位置"]','258');
  await evaluate(ui(form+' form')+'.requestSubmit()');
  await waitForForm();
  await pixel(400,385,white);
  await pixel(320,284,red);
  await annotation('annot:14:0',320,258,94,55);
  await choose(504,624,'批注');
  await annotation('annot:12:0',493,612,24,24);
  await undo();
  await pixel(400,385,red);
  await annotation('annot:14:0',399,359,94,55);
  await shot('checklist-pdf-selection-undo-annotation');
  await choose(504,624,'批注');
  await annotation('annot:12:0',493,612,24,24);
  await redo();
  await pixel(320,284,red);
  await annotation('annot:14:0',320,258,94,55);
  await shot('checklist-pdf-selection-redo-annotation');
  const file=join(project,annotationFixture);
  const original=readFileSync(file);
  await saveDocument();
  const saved=readFileSync(file);
  assert.ok(saved.length>original.length);
  assert.deepEqual(saved.subarray(0,original.length),original);
  if(savedChecklistSamples){
    mkdirSync(savedChecklistSamples,{recursive:true});
    writeFileSync(join(savedChecklistSamples,'pdf-18-selection-redo-native-reopened.pdf'),saved);
  }
  await reopenSavedOffice(annotationFixture,canvas);
  await pixel(320,284,red);
  await pixel(400,385,white);
  const snapshot=(await host.runtime.dispatch('document.preview',{id:await activeDocument(),page:1})).content;
  assert.deepEqual(snapshot.pages[0].annotations.find(item=>item.id==='annot:14:0').rect,[320,258,414,313]);
  passed('PDF-E017','PDF-E018');
}
