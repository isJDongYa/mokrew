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
import { pathHitFixture,width,height,targets } from './pdf-path-hit-fixture.mjs';

export const pdfPathHitFixtures=[pathHitFixture];
export const pdfPathHitIds=['PDF-E095'];

export async function checkPdfPathHitDesktop(context) {
  const {openOffice,reopenSavedOffice,saveDocument,activeDocument,project,savedChecklistSamples,host,resize,hit,call,shot,until,ui,evaluate,passed}=context;
  const stage='.pdf-stage[data-page="1"]:not([hidden])';
  const sheet=stage+' canvas.pdf-page';
  const selection='.pdf-selection-status';
  const source=join(project,pathHitFixture);
  const bytes=readFileSync(source);
  let seen=[];

  async function openEditor() {
    await hit('enter native PDF editor','button.document-mode[aria-label="编辑"]');
    await hit('open native editing controls','[role=tab][aria-label="编辑"]');
    await until(()=>evaluate(`Boolean(${ui(stage+' .pdf-text')})`),'mount the PDF editing surface');
  }
  async function check(target) {
    const point=await until(()=>evaluate(`(() => {
      const paper=${ui(sheet)};
      if(!paper) return;
      const rect=paper.getBoundingClientRect();
      const dx=${target.x/width},dy=${1-target.y/height};
      const x=rect.left+rect.width*dx,y=rect.top+rect.height*dy;
      if(!document.elementFromPoint(x,y)?.closest(${JSON.stringify(stage)})) return;
      const color=paper.getContext('2d').getImageData(Math.floor(paper.width*dx),Math.floor(paper.height*dy),1,1).data;
      return {x,y,color:[...color]};
    })()`),'render actual path and expose its pointer coordinate');
    assert.ok(point.color[3]===255 && target.color.every((channel,index)=>Math.abs(channel-point.color[index])<9),JSON.stringify({target,point}));
    const {x,y}=point;
    await call('Input.dispatchMouseEvent',{type:'mousePressed',button:'left',buttons:1,clickCount:1,x,y});
    await call('Input.dispatchMouseEvent',{type:'mouseReleased',button:'left',clickCount:1,x,y});
    if (target.operator) {
      const key=await until(()=>evaluate(`(() => {
        const status=${ui(selection)};
        return status.hidden || status.textContent!=='自由路径' ? '' : status.dataset.pathSource;
      })()`),'identify the original source stream and path operations');
      assert.ok(key.includes(':0:'));
      seen.push(key);
    } else {
      await until(()=>evaluate(`${ui(selection)}?.hidden===true`),'clicking a painted path hole, dash gap or clipped area selects no path');
    }
  }
  async function verifyHitSources(reopened=false) {
    seen=[];
    const snap=(await host.runtime.dispatch('document.preview',{id:await activeDocument(),page:1,textHitGeometry:true})).content.pages[0];
    for (const target of targets) await check(target);
    const sourceKeys=snap.pathHits.map(({source})=>[source.streamObjectNumber,source.streamGenerationNumber,source.startOperatorIndex,source.operatorIndex].join(':'));
    assert.deepEqual(seen,sourceKeys);
    if (reopened) assert.ok(snap.markedContent.some(item=>item.artifact && item.properties.Type==='/Layout'));
    return seen[0];
  }

  await resize(1440,1000);
  await openOffice(pathHitFixture,sheet);
  await hit('fit the vector layout to the viewport','button[aria-label="适应整页"]');
  await openEditor();
  const old=await verifyHitSources();
  await check(targets[0]);
  await shot('checklist-pdf-71-source-specific-vector-hit');
  await hit('mark the exact selected path as decorative','button[aria-label="标记为装饰"]:not(:disabled)');
  await saveDocument();
  const saved=readFileSync(source);
  assert.ok(saved.length>bytes.length);
  assert.deepEqual(saved.subarray(0,bytes.length),bytes);
  if(savedChecklistSamples){
    mkdirSync(savedChecklistSamples,{recursive:true});
    writeFileSync(join(savedChecklistSamples,'pdf-71-free-path-desktop-saved-reopened.pdf'),saved);
  }
  await reopenSavedOffice(pathHitFixture,sheet);
  await openEditor();
  assert.notEqual(await verifyHitSources(true),old);
  await shot('checklist-pdf-71-source-specific-vector-hit-reopened');
  passed(...pdfPathHitIds);
}
