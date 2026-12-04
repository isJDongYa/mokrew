import assert from 'node:assert/strict';
import { mkdirSync,readFileSync,writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { height, objectPickFixture, picks, width } from './pdf-object-picks-fixture.mjs';

export const pdfObjectPickFixtures=[objectPickFixture];

export async function checkPdfObjectPicksDesktop(context) {
  const {activeDocument,call,evaluate,hit,host,openOffice,passed,project,reopenSavedOffice,resize,saveDocument,savedChecklistSamples,shot,ui,until}=context;
  const stage='.pdf-stage[data-page="1"]:not([hidden])';
  const canvas=stage+' canvas.pdf-page';
  const selection='.pdf-selection-status';
  const source=join(project,objectPickFixture);
  const original=readFileSync(source);
  const white=[255,255,255];
  async function colors(points) {
    let pixels;
    try {
      await until(async()=>{
        pixels=await evaluate(`(() => {
          const paper=${ui(canvas)};
          if(!paper?.width) return;
          const context=paper.getContext('2d');
          return ${JSON.stringify(points.map(([x,y])=>[x/width,1-y/height]))}.map(([x,y])=>
            [...context.getImageData(Math.floor(paper.width*x),Math.floor(paper.height*y),1,1).data]);
        })()`);
        return pixels && points.every(([, , color],i)=>{
          const pixel=pixels[i], a=pixel[3]/255;
          return color.every((value,c)=>Math.abs(value-pixel[c]*a-255*(1-a))<=10);
        });
      },'paint the native PDF objects');
    } catch(error) { throw new Error(`${error.message} ${JSON.stringify({points,pixels})}`,{cause:error}); }
  }
  async function position([x,y]) {
    return until(()=>evaluate(`(() => {
      const paper=${ui(canvas)};
      if(!paper) return;
      const rect=paper.getBoundingClientRect();
      const x=rect.left+rect.width*${x/width},y=rect.top+rect.height*${1-y/height};
      return document.elementFromPoint(x,y)?.closest(${JSON.stringify(stage)}) && {x,y};
    })()`),'reveal the object on the PDF paper');
  }
  async function click(pick,modifiers=0) {
    const point=await position(pick);
    await call('Input.dispatchMouseEvent',{type:'mousePressed',button:'left',buttons:1,clickCount:1,modifiers,...point});
    await call('Input.dispatchMouseEvent',{type:'mouseReleased',button:'left',clickCount:1,modifiers,...point});
  }
  async function caption(label) {
    await until(()=>evaluate(`${ui(selection)}?.textContent===${JSON.stringify(label)}`),'show PDF selection ' + label);
  }
  async function forms(expected) {
    const id=await activeDocument();
    const page=(await host.runtime.dispatch('document.preview',{id,page:1,textHitGeometry:true})).content.pages[0];
    assert.equal(page.formHits.length,expected);
  }
  const highlights=() => evaluate(`[...document.querySelectorAll(${JSON.stringify(stage+' .pdf-object-selection')})].map(item=>item.dataset.kind)`);
  async function arrow(key,label) {
    for(const type of ['keyDown','keyUp']) await call('Input.dispatchKeyEvent',{type,key,code:key,modifiers:1});
    await caption(label);
  }
  await resize(1440,1000);
  await openOffice(objectPickFixture,canvas);
  await colors(Object.values(picks));
  await hit('fit the selected objects to the viewport','button[aria-label="适应整页"]');
  await hit('enter PDF editing','button.document-mode[aria-label="编辑"]');
  await hit('activate PDF edit toolbar','[role=tab][aria-label="编辑"]');
  const left=await position([23,162]), right=await position([363,257]);
  await call('Input.dispatchMouseEvent',{type:'mousePressed',button:'left',buttons:1,clickCount:1,...left});
  await call('Input.dispatchMouseEvent',{type:'mouseMoved',buttons:1,...right});
  await call('Input.dispatchMouseEvent',{type:'mouseReleased',button:'left',clickCount:1,...right});
  await caption('已选 3 个对象');
  assert.deepEqual(await highlights(),['path','form','image']);
  await shot('checklist-pdf-86-select-three-objects');
  await click(picks.image,4);
  await caption('已选 2 个对象');
  assert.deepEqual(await highlights(),['path','form']);
  await click(picks.image,4);
  await caption('已选 3 个对象');
  await click(picks.image);
  await caption('图片');
  await arrow('ArrowLeft','复用图形');
  assert.deepEqual(await highlights(),['form']);
  await arrow('ArrowLeft','自由路径');
  const first=await evaluate(`${ui(selection)}.dataset.pathSource`);
  await arrow('ArrowLeft','自由路径');
  const fourth=await until(()=>evaluate(`${ui(selection)}.dataset.pathSource!==${JSON.stringify(first)} && ${ui(selection)}.dataset.pathSource`),
    'wrap to the separate fourth object');
  assert.ok(fourth);
  await arrow('ArrowRight','自由路径');
  await until(()=>evaluate(`${ui(selection)}.dataset.pathSource===${JSON.stringify(first)}`),'return to the first graphic');
  await arrow('ArrowRight','复用图形');
  await hit('apply native deletion to the keyboard-selected Form','button[aria-label="删除选中图形"]:not(:disabled)');
  await colors([picks.path,[...picks.form.slice(0,2),white],picks.image,picks.distant]);
  await saveDocument();
  const saved=readFileSync(source);
  assert.deepEqual(saved.subarray(0,original.length),original);
  if(savedChecklistSamples) {
    mkdirSync(savedChecklistSamples,{recursive:true});
    writeFileSync(join(savedChecklistSamples,'pdf-86-keyboard-selected-object-deleted-reopened.pdf'),saved);
  }
  await reopenSavedOffice(objectPickFixture,canvas);
  await colors([picks.path,[...picks.form.slice(0,2),white],picks.image,picks.distant]);
  await forms(0);
  await shot('checklist-pdf-86-keyboard-edit-reopened');
  passed('PDF-E038','PDF-E039','PDF-E040');
}
