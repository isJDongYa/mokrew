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
import { execFileSync } from 'node:child_process';
import { copyFileSync, existsSync, mkdirSync, readFileSync } from 'node:fs';
import { join } from 'node:path';

const fixture='pdf-ui-negative-origin-quarter-turns-20261210.pdf';
export const pdfPageRotationFixtures=[fixture];

export async function checkPdfPageRotationDesktop({activeDocument,call,evaluate,hit,host,openOffice,project,
  reopenSavedOffice,resize,saveDocument,savedChecklistSamples,shot,ui,until,valueOf}) {
  const stage=n=>`.pdf-stage[data-page="${n}"]:not([hidden])`;
  const canvas=n=>stage(n)+' canvas.pdf-page';
  const button=label=>'button[aria-label='+JSON.stringify(label)+']';
  const thumb=n=>`.office-nav [data-office-pdf-page="${n}"]`;
  const prior=[180,270], rotations=[270,0];
  const source=join(project,fixture), original=readFileSync(source);
  const get=async page=>(await host.runtime.dispatch('document.preview',{id:await activeDocument(),page,textHitGeometry:true})).content;
  const permanent=async()=> (await get(1)).pageSizes.map(p=>p.rotation);
  const waitRotations=values=>until(async()=>JSON.stringify(await permanent())===JSON.stringify(values),'project the correct native page rotations');
  const history=async()=> (await host.runtime.dispatch('document.status',{id:await activeDocument()})).cursor;
  const canvasAspect=selector=>evaluate(`(() => {const item=${ui(selector)};
    return item?.width>0 && item.height>0 && item.width/item.height; })()`);
  function expectAspect(selector,expected) {
    return until(async()=>Math.abs(await canvasAspect(selector)-expected)<.018,'paint the native page aspect at '+expected);
  }
  await resize(1540,945);
  await openOffice(fixture,canvas(1));
  const before=[await get(1),await get(2)];
  assert.deepEqual(await permanent(),prior);
  await hit('open the PDF for native page organization',button('编辑')+'.document-mode');
  await hit('enter page thumbnail organization','.office-nav '+button('组织页面'));
  await hit('select the first negative-origin page',thumb(1));
  await evaluate(ui(thumb(1))+'.focus()');
  for (const type of ['keyDown','keyUp']) await call('Input.dispatchKeyEvent',{type,key:'a',code:'KeyA',
    windowsVirtualKeyCode:65,modifiers:process.platform==='darwin'?4:2});
  await until(()=>evaluate('document.querySelectorAll(".office-nav [data-office-pdf-page][aria-pressed=true]").length===2'),
    'select both independently rotated physical pages');
  await hit('open the rotation options for the real selected pages','.office-nav '+button('旋转选中页')+':enabled');
  assert.match(await evaluate(ui('.pdf-delete-pages-summary')+'?.textContent'),/永久旋转 1.*2/u);
  await hit('permanently rotate both selected pages clockwise','[role=menuitem][aria-label="顺时针旋转 90°"]');
  await waitRotations(rotations);
  assert.equal(await history(),1);
  for (const [index,page] of [1,2].entries()) {
    const item=await get(page);
    assert.deepEqual(item.pages[0].cropBox,before[index].pages[0].cropBox);
    assert.deepEqual(item.formFields,before[index].formFields);
    assert.deepEqual(item.pages[0].textItems.map(run=>run.text),before[index].pages[0].textItems.map(run=>run.text));
  }
  await expectAspect(thumb(1)+' canvas',363/456);
  await hit('undo the grouped native rotation','.office-quick-actions '+button('撤销')+':enabled');
  await waitRotations(prior);
  await expectAspect(thumb(1)+' canvas',456/363);
  await hit('redo the grouped native rotation','.office-quick-actions '+button('重做')+':enabled');
  await waitRotations(rotations);
  await expectAspect(thumb(1)+' canvas',363/456);
  await hit('stop organizing while keeping the resulting page','.office-nav '+button('组织页面'));
  await hit('show the editing view controls','.document-ribbon [role=tab][aria-label="开始"]');
  await hit('rotate the view by a further right angle',button('顺时针旋转视图'));
  await until(()=>evaluate(ui(stage(1)+' .pdf-surface')+'?.style.transform.includes("rotate(90deg)")'),
    'compose a ninety-degree viewing rotation with the native 270 degree first page');
  await hit('switch to the Widget design tools with both rotations applied','.document-ribbon [role=tab][aria-label="填写并签名"]');
  await hit('enable actual Widget hit testing',button('设计字段'));
  await until(()=>evaluate(ui('.pdf-document')+'?.dataset.pdfTool==="form"'),'settle the actual form-design mode');
  await until(()=>evaluate(`(() => {
    const panel=${ui('.office-properties:not([hidden])')},surface=${ui(stage(1)+' .pdf-surface')};
    if(!panel || !surface) return false;
    const read=()=>JSON.stringify(surface.getBoundingClientRect().toJSON());
    const before=read();
    return new Promise(resolve=>requestAnimationFrame(()=>requestAnimationFrame(()=>resolve(before===read()))));
  })()`),'settle paper and inspector geometry before clicking a Widget');
  const point=await until(()=>evaluate(`(() => {
    const sheet=${ui(stage(1))},surface=${ui(stage(1)+' .pdf-surface')};
    if(!surface?.querySelector('canvas')) return;
    const box=surface.getBoundingClientRect();
    const x=box.left+box.width*${(232.5+56)/456},y=box.top+box.height*${(325-71)/363};
    if(sheet.contains(document.elementFromPoint(x,y))) return {x,y};
  })()`),'reach the known native Widget under both rotations');
  await call('Input.dispatchMouseEvent',{type:'mousePressed',...point,button:'left',buttons:1,clickCount:1});
  await call('Input.dispatchMouseEvent',{type:'mouseReleased',...point,button:'left',clickCount:1});
  await until(()=>evaluate(ui('.pdf-widget-transform-label')+'?.dataset.fieldName==="projection_A"'),
    'hit the same original Widget at the geometry of the composed rotations').catch(async error=>{
    await shot('pdf-rotation-composed-widget-diagnostic');
    const found=await evaluate(`({selection:${ui('.pdf-selection-status')}?.textContent,active:${ui('.pdf-page-status')}?.textContent,
      paper:${ui(stage(1))}?.getBoundingClientRect().toJSON(), surface:${ui(stage(1)+' .pdf-surface')}?.getBoundingClientRect().toJSON(),
      point:document.elementFromPoint(${point.x},${point.y})?.className})`);
    throw new Error(error.message+' '+JSON.stringify({found,point}),{cause:error});
  });
  await waitRotations(rotations);
  assert.deepEqual(readFileSync(source),original);
  await shot('pdf-permanent-group-rotation-composed-with-view');
  await saveDocument();
  await reopenSavedOffice(fixture,canvas(1));
  await waitRotations(rotations);
  const nativeBoxes=execFileSync('pdfinfo',['-f','1','-l','2','-box',source],{encoding:'utf8'});
  assert.match(nativeBoxes,/^Page\s+1 rot:\s+270$/m);
  assert.match(nativeBoxes,/^Page\s+2 rot:\s+0$/m);

  await hit('open the actual print preview for the rotated native pages',button('打印预览'));
  const dialog='dialog.pdf-print-preview[open]';
  await until(()=>evaluate(`${ui(dialog+' [data-pdf-print-page="2"] img')}?.complete && !${ui(dialog+' '+button('导出打印版 PDF'))}?.disabled`),
    'load the actual images for both permanently rotated source pages',30000);
  await valueOf(dialog+' select[aria-label="输出纸张"]','original');
  await until(()=>evaluate(`${ui(dialog+' [data-pdf-print-page="2"] img')}?.complete && !${ui(dialog+' '+button('导出打印版 PDF'))}?.disabled`),
    'settle the original paper setting for both permanent rotations',30000);
  const shape=await evaluate(`Array.from(${ui(dialog)}.querySelectorAll('[data-pdf-print-page]'),node=>{
    const b=node.getBoundingClientRect(); return [b.width,b.height]; })`);
  assert.ok(shape[0][0]<shape[0][1] && shape[1][0]>shape[1][1]);
  const downloads=join(project,'rotated-native-print');
  mkdirSync(downloads,{recursive:true});
  await call('Page.setDownloadBehavior',{behavior:'allow',downloadPath:downloads});
  await hit('export the permanent rotation to a print PDF',dialog+' '+button('导出打印版 PDF')+':enabled');
  const output=join(downloads,fixture.replace(/\.pdf$/u,'-print.pdf'));
  await until(()=>existsSync(output),'receive the actual generated print PDF',30000);
  const printed=execFileSync('pdfinfo',['-f','1','-l','2','-box',output],{encoding:'utf8'});
  const sizes=[...printed.matchAll(/^Page\s+\d+ size:\s+([\d.]+) x ([\d.]+) pts/gm)].map(match=>match.slice(1,3).map(Number));
  for (const [actual,expected] of sizes.map((size,index)=>[size,[[453.75,570],[768,592]][index]])) {
    assert.ok(actual.every((value,index)=>Math.abs(value-expected[index])<1),JSON.stringify({actual,expected}));
  }
  assert.equal(sizes.length,2);
  if (savedChecklistSamples) {
    copyFileSync(source,join(savedChecklistSamples,'rotated-native-reopened.pdf'));
    copyFileSync(output,join(savedChecklistSamples,'rotated-native-print.pdf'));
  }
  await shot('pdf-print-two-permanently-rotated-pages');
}
