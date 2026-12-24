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
import {blockWorksheetCapture,checkWorksheetCapture} from './check-xlsx-retained-pictures-desktop.mjs';
import {copyFileSync,mkdirSync,readFileSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {assertCameraPackage,cameraFixture,cameraLabel,cameraReference,cameraRequest} from './check-xlsx-camera.mjs';

export const cameraFixtures=[cameraFixture];

export async function checkXlsxCamera({openOffice,reopenSavedOffice,saveDocument,evaluate,ui,until,shot,hit,
  resize,toggleMax,valueOf,pressEnter,project,call,mouseClick,savedChecklistSamples,gridValue,passed}) {
  const path=join(project,cameraFixture);
  const original=readFileSync(path);
  const grid='.worksheet-grid:not([hidden])';
  const drawing='.worksheet-drawing[data-drawing-kind="camera"][data-drawing-name='+JSON.stringify(cameraLabel)+']';
  const surface=drawing+' .worksheet-camera-surface[data-camera-source='+JSON.stringify(cameraReference)+']';
  const button=label=>'.document-ribbon button[aria-label='+JSON.stringify(label)+']:not(:disabled)';
  const tab=label=>'.document-ribbon [role=tab][aria-label='+JSON.stringify(label)+']';
  const form=label=>'.form-popover [aria-label='+JSON.stringify(label)+']';
  const submit='.form-popover button[type=submit]';
  const nameBox='.worksheet-formula-editing input:first-child', formula='.worksheet-formula-editing .worksheet-formula-input';
  const cell=ref=>grid+' td[data-cell='+JSON.stringify(ref)+']';
  const ref=address=>surface+' td[title='+JSON.stringify(address)+']';
  const ready=(selector,description)=>until(()=>evaluate('Boolean('+ui(selector)+')'),description);
  async function captured(first,second) {
    for (const [address,value] of [['C3',first],['C4',second]]) {
      await until(()=>evaluate(ui(ref(address))+'?.textContent.trim() === '+JSON.stringify(value)),'paint live camera value '+address+' '+value);
    }
    const observed=await evaluate(`(() => {
      const live=${ui(surface)}, anchor=${ui(cell('B3'))};
      const box=live.getBoundingClientRect(), cell=anchor.getBoundingClientRect();
      const graphic=live.querySelector('[data-drawing-name="Inspection seal"] [data-preset="ellipse"]');
      const holder=live.parentElement.getBoundingClientRect();
      const zoom = Number(getComputedStyle(live.closest('.worksheet-panes')).zoom);
      return {zoom,width:box.width,height:box.height,holderWidth:holder.width,holderHeight:holder.height,x:box.left-cell.left,y:box.top-cell.top,
        projected:getComputedStyle(${ui(ref('C4'))}).backgroundColor,
        header:getComputedStyle(${ui(ref('B2'))}).backgroundColor,
        seal:graphic?.querySelector('svg path') ? getComputedStyle(graphic.querySelector('svg path')).fill
          : graphic&&getComputedStyle(graphic).backgroundColor,checked:graphic?.textContent};
    })()`);
    // The four B2:D5 source rows are 24 points each. The drawing scales with the host sheet.
    assert.ok(observed.zoom > 0 && observed.width / observed.zoom >= 335 && Math.abs(observed.height - 128 * observed.zoom)<1,
      JSON.stringify(observed));
    assert.ok(Math.abs(observed.width-observed.holderWidth)<2 && Math.abs(observed.height-observed.holderHeight)<2 && Math.abs(observed.x)<2 && Math.abs(observed.y)<2,JSON.stringify(observed));
    assert.deepEqual([observed.header,observed.projected,observed.seal,observed.checked],['rgb(190, 217, 230)','rgb(242, 207, 127)','rgb(100, 164, 150)','QA']);
  }
  await resize(1700,1020);
  await openOffice(cameraFixture,grid);
  await blockWorksheetCapture(evaluate);
  await hit('open edit mode','button.document-mode[aria-label="编辑"]');
  await ready(nameBox,'show the editable grid');
  await pressEnter(nameBox,'B3');
  await ready(cell('B3')+'.worksheet-active-cell','select B3 as the camera destination');
  await hit('switch to Insert tools',tab('插入'));
  await ready(button('指定照相机范围和位置'),'offer explicit placement');
  await mouseClick(button('指定照相机范围和位置'));
  await ready(submit,'open the direct cell-reference form');
  await valueOf(form('引用范围'),cameraRequest);
  await valueOf(form('名称'),cameraLabel);
  await valueOf(form('放置位置'),'B3');
  await hit('insert linked camera and capture its PNG fallback',submit);
  await until(async()=>{
    const notice = await evaluate('document.querySelector("#notice")?.textContent');
    if (notice) throw new Error('Camera insertion failed: '+notice);
    return evaluate('!'+ui('.form-popover'));
  },'the camera insertion form closes');
  await captured('7.0','14.0');
  await shot('xlsx-116-camera-original-paint');

  await gridValue('Intake readings','C3','7.0');
  await pressEnter(nameBox,'C3');
  await ready(cell('C3')+'.worksheet-active-cell','select the live camera source');
  await pressEnter(formula,'11');
  await gridValue('Intake readings','C3','11.0');
  await gridValue('Intake readings','C4','22.0');
  await gridValue('Intake board','A2','Linked snapshot area');
  await captured('11.0','22.0');
  await shot('xlsx-116-camera-reflects-source-edits');
  await saveDocument();
  const asset=assertCameraPackage(original,readFileSync(path));
  assert.equal(asset.readUInt32BE(16)>=336,true);
  assert.equal(asset.readUInt32BE(20)>=128,true);
  await reopenSavedOffice(cameraFixture,grid);
  await gridValue('Intake board','A2','Linked snapshot area');
  await captured('11.0','22.0');
  await shot('xlsx-116-camera-native-reopened');
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples,{recursive:true});
    copyFileSync(path,join(savedChecklistSamples,cameraFixture));
    writeFileSync(join(savedChecklistSamples,'xlsx-116-native-camera-fallback.png'),asset);
  }
  if (!await evaluate('Boolean('+ui(nameBox)+')')) await hit('return to edit mode','button.document-mode[aria-label="编辑"]');
  await ready(nameBox,'edit the reopened workbook');
  const key=async (key,windowsVirtualKeyCode)=>{
    for (const type of ['keyDown','keyUp']) await call('Input.dispatchKeyEvent',{type,key,windowsVirtualKeyCode});
  };
  const pending=grid+'[data-camera-placement]';
  const localPhoto=grid+' .worksheet-drawing[data-drawing-kind="camera"] .worksheet-camera-surface[data-camera-source="$C$4:$C$7"]';
  const linked=localPhoto+' td[title="C5"]';
  const source=cell('C5')+' .worksheet-camera-source';
  await gridValue('Intake readings','C4','22.0');
  await pressEnter(nameBox,'C5');
  await ready(cell('C5')+'.worksheet-active-cell','select C5');
  await pressEnter(formula,'2');
  await gridValue('Intake readings','C5','2');
  await pressEnter(nameBox,'C4:C7');
  await hit('show camera tools',tab('插入'));
  await ready(button('照相机'),'show camera beside pictures');
  await shot('xlsx-116-camera-button');
  await mouseClick(button('照相机'));
  await ready(source,'mark C4:C7 for placement');
  assert.equal(await evaluate('document.querySelectorAll(".worksheet-camera-source").length'),4);
  assert.equal(await evaluate('Boolean('+ui('.form-popover')+')'),false);
  await shot('xlsx-116-camera-source');
  await key('Escape',27);
  await until(()=>evaluate('!'+ui(pending)+' && !'+ui(source)+' && !'+ui(localPhoto)),'cancel placement');
  await mouseClick(button('照相机'));
  await ready(source,'source restored after cancel');
  await mouseClick(cell('F5'));
  await until(()=>evaluate(ui(linked)+'?.textContent.trim()==="2"'),'C5 visible inside the linked picture');
  const placement=await evaluate('(() => {const p='+ui(localPhoto)+'.getBoundingClientRect(), c='+ui(cell('F5'))+'.getBoundingClientRect();return [p.left-c.left,p.top-c.top]})()');
  assert.ok(placement.every(offset=>Math.abs(offset)<2),JSON.stringify(placement));
  assert.equal(await evaluate('Boolean('+ui(pending)+')'),false);
  await shot('xlsx-116-camera-point-placement');
  await mouseClick(cell('C5'));
  await ready(cell('C5')+'.worksheet-active-cell','focus C5 after insertion');
  await pressEnter(formula,'77');
  await until(()=>evaluate(ui(linked)+'?.textContent.trim()==="77"'),'the camera reflects C5=77');
  await shot('xlsx-116-camera-point-update');
  await mouseClick(localPhoto);
  await key('Delete',46);
  await until(()=>evaluate('!'+ui(localPhoto)),'delete only the linked picture');
  await gridValue('Intake readings','C5','77');
  await shot('xlsx-116-camera-point-delete');
  await mouseClick('.office-quick-actions button[aria-label="撤销"]:not(:disabled)');
  await until(()=>evaluate(ui(linked)+'?.textContent.trim()==="77"'),'undo restores the link and the current value');
  await shot('xlsx-116-camera-point-undo');
  await toggleMax(false);
  await resize(1280,900);
  await checkWorksheetCapture(evaluate);
  passed('XLSX-E231','XLSX-E232');
}
