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
import {copyFileSync,mkdirSync,readFileSync} from 'node:fs';
import {join} from 'node:path';
import {unzipSync} from 'fflate';
import {assertNativeCheckboxPackage,checkboxLabel,formCheckboxFixture,returnCell} from './check-xlsx-form-controls.mjs';

export const formCheckboxFixtures=[formCheckboxFixture];

export async function checkXlsxFormControls({openOffice,reopenSavedOffice,saveDocument,evaluate,ui,until,shot,hit,mouseClick,
  resize,toggleMax,valueOf,waitForForm,pressEnter,project,savedChecklistSamples,gridValue,passed,activeDocument,host}) {
  const path=join(project,formCheckboxFixture);
  const original=readFileSync(path);
  const grid='.worksheet-grid:not([hidden])';
  const drawing='.worksheet-drawing[data-drawing-kind="control"][data-drawing-name='+JSON.stringify(checkboxLabel)+']';
  const checkbox=drawing+' input[type=checkbox]';
  const button=label=>'.document-ribbon button[aria-label='+JSON.stringify(label)+']:not(:disabled)';
  const tab=label=>'.document-ribbon [role=tab][aria-label='+JSON.stringify(label)+']';
  const form=label=>'.form-popover [aria-label='+JSON.stringify(label)+']';
  const submit='.form-popover button[type=submit]';
  const cell=ref=>grid+' td[data-cell='+JSON.stringify(ref)+']';
  const ready=(selector,description)=>until(()=>evaluate('Boolean('+ui(selector)+')'),description);
  // Read the explanation, value and geometry in the same renderer turn.
  // The committed sheet may replace the control between separate CDP calls.
  const state=(checked,mode='editable')=>until(()=>evaluate(`(() => {
    const control=${ui(checkbox)};
    if (!control || control.checked!==${checked} || control.disabled!==${mode!=='editable'}) return false;
    if (${mode==='protected'} && !control.getAttribute('aria-description')?.includes('工作表保护')) return false;
    const box=control.getBoundingClientRect(), drawing=${ui(drawing)}.getBoundingClientRect(), cell=${ui(cell('B4'))}.getBoundingClientRect();
    // Client rects include both the sheet zoom and the grid's font density.
    const scale=control.currentCSSZoom;
    const center=document.elementFromPoint(box.x+box.width/2,box.y+box.height/2);
    return scale>0 && control.offsetWidth>=13 && control.offsetHeight>=13
      && Math.abs(box.width-14*scale)<0.1 && Math.abs(box.height-14*scale)<0.1
      && box.x>=drawing.x && box.y>=drawing.y && box.right<=drawing.right && box.bottom<=drawing.bottom
      && (control.disabled || center===control)
      && Math.abs(drawing.x-cell.x)<2 && Math.abs(drawing.y-cell.y)<2
      && control.getAttribute('aria-label')===${JSON.stringify(checkboxLabel)};
  })()`),'paint the '+mode+' '+(checked?'checked':'unchecked')+' native control in cell B4');

  // The linked cell in this workbook is itself an in-cell checkbox.
  const returnValue=async(checked,readOnly=false)=>{
    await gridValue('Survey return','C4',checked?'Accepted':'Pending');
    const input=cell('B4')+' input.worksheet-cell-checkbox';
    await until(()=>evaluate(`(() => {
      const field=${ui(input)};
      return field?.checked===${checked} && !field.indeterminate && field.disabled===${readOnly};
    })()`),'linked B4 and the dependent formula agree');
  };

  await resize(1680,1000);
  await openOffice(formCheckboxFixture,grid);
  assert.equal(await evaluate('Boolean('+ui(drawing)+')'),false);
  await hit('enter native workbook editing','button.document-mode[aria-label="编辑"]');
  await ready('.worksheet-formula-editing','mount the editable worksheet');
  await pressEnter('.worksheet-formula-editing input:first-child','B4');
  await ready(cell('B4')+'.worksheet-active-cell','select the intended checkbox location');
  await hit('open the Insert ribbon',tab('插入'));
  await hit('insert a workbook form checkbox',button('插入复选框'));
  await ready(submit,'show checkbox caption entry');
  await valueOf(form('标签'),checkboxLabel);
  await hit('commit the checkbox drawing',submit);
  await waitForForm();
  await state(false);
  await shot('xlsx-107-created-native-checkbox');

  await hit('select the new form control',drawing);
  await hit('open the contextual form control ribbon',tab('表单控件'));
  await hit('choose a native return-value cell',button('绑定返回值单元格'));
  await ready(submit,'edit the control linkage');
  await valueOf(form('返回值单元格'),"'Survey return'!B4");
  await hit('bind checkbox to the workbook cell',submit);
  await waitForForm();
  await returnValue(false);
  await gridValue('Choice board','A4','Gate sample');
  await state(false);
  await mouseClick(checkbox);
  await state(true);
  await shot('xlsx-107-checked-form-control');
  await returnValue(true);
  await shot('xlsx-107-native-return-cell-and-formula');
  await mouseClick(cell('B4')+' input.worksheet-cell-checkbox');
  await shot('B4-after');
  await returnValue(false);
  await shot('B4-false-pending');
  await gridValue('Choice board','A4','Gate sample');
  await shot('host-after-source');
  await state(false);
  await hit('undo input toggle',button('撤销'));
  await shot('undo-input');
  await returnValue(true);
  await gridValue('Choice board','A4','Gate sample');
  await state(true);
  await hit('redo input toggle',button('重做'));await returnValue(false);
  await mouseClick(cell('B4')+' input.worksheet-cell-checkbox');
  await returnValue(true);
  await gridValue('Choice board','A4','Gate sample');
  await state(true);
  await shot('host-after-return');

  await gridValue('Choice board','A4','Gate sample');
  await mouseClick(checkbox);
  await state(false);
  await returnValue(false);
  await gridValue('Choice board','A4','Gate sample');
  await mouseClick(checkbox);
  await state(true);
  await hit('undo changing the form checkbox','button[aria-label="撤销"]:not(:disabled)');
  await state(false);
  await returnValue(false);
  await hit('redo the binding and formula update','button[aria-label="重做"]:not(:disabled)');
  await returnValue(true);
  await gridValue('Choice board','A4','Gate sample');
  await state(true);
  await saveDocument();
  assertNativeCheckboxPackage(original,readFileSync(path));

  await reopenSavedOffice(formCheckboxFixture,grid);
  await gridValue('Choice board','A4','Gate sample');
  await state(true,'readonly');
  await shot('xlsx-107-native-form-control-reopened');
  await returnValue(true,true);
  await shot('xlsx-107-native-return-value-reopened');
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples,{recursive:true});
    copyFileSync(path,join(savedChecklistSamples,formCheckboxFixture));
  }
  await gridValue('Choice board','A4','Gate sample');
  await hit('edit the reopened native form','button.document-mode[aria-label="编辑"]');
  await state(true);
  await hit('open worksheet protection',tab('审阅'));
  await hit('protect the worksheet hosting the checkbox',button('保护工作表'));
  await hit('confirm worksheet protection with default permissions','.sheet-protection button[type=submit]');
  await state(true,'protected');
  const blocked = async()=>host.runtime.dispatch('document.status',{id:await activeDocument()});
  const guarded = await blocked();
  await mouseClick(checkbox);
  await returnValue(true);
  assert.equal((await blocked()).revision,guarded.revision);
  await gridValue('Choice board','A4','Gate sample');
  await hit('undo sheet protection',button('撤销'));
  await state(true);
  await hit('redo sheet protection',button('重做'));
  await state(true,'protected');
  await saveDocument();
  await reopenSavedOffice(formCheckboxFixture,grid);
  await hit('enter editing to recheck native protection','button.document-mode[aria-label="编辑"]');
  await state(true,'protected');
  await gridValue('Survey return','C4','Accepted');
  const native = unzipSync(readFileSync(path));
  assert.match(Buffer.from(native['xl/worksheets/sheet1.xml']).toString(),/<(?:\w+:)?sheetProtection\b/u);
  if (savedChecklistSamples) copyFileSync(path,join(savedChecklistSamples,'xlsx-visual-102-protected-control-reopened.xlsx'));
  console.log('XLSX-102: an actual checkbox updates its linked value and formula, while native sheet protection disables it with a reason after reopen.');
  await toggleMax(false);
  await resize(1280,900);
  passed('XLSX-E238','XLSX-E239');
}
