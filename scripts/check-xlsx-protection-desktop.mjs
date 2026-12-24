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
import { selectNameBoxRange } from './xlsx-name-box-selection.mjs';
import assert from 'node:assert/strict';
import {randomUUID} from 'node:crypto';
import { copyFileSync,mkdirSync,readFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync } from 'fflate';
const filename='xlsx-53-intake-control-register.xlsm';
const priorFile='xlsx-39-transitional-calibration-schema.xlsx';
const overview='.workbook-package-dialog[open]';
const records=overview+' .workbook-package-records';
const formula='.worksheet-formula-input';
const sheetAddress='.worksheet-formula > input:first-child';
const paper='.worksheet-grid';
export const xlsxProtectionFixtures=[filename,priorFile];

export async function checkXlsxProtection(context) {
  const { openOffice,reopenSavedOffice,saveDocument,evaluate,until,shot,hit,click,valueOf,toggleMax,project,savedChecklistSamples,
    ui,pressEnter,passed,gridValue,waitForForm,resize,activeDocument,host,mouseClick,call,mousePoint }=context;
  const original=unzipSync(readFileSync(join(project,filename)));
  const contains=(selector,value)=>until(()=>evaluate(ui(selector)+'?.textContent.includes('+JSON.stringify(value)+')'),'display '+value);
  const button=caption=>'.document-ribbon button[aria-label='+JSON.stringify(caption)+']';
  async function capturePopup(name) {
    await evaluate('Promise.all([...document.querySelectorAll(".popup-enter")].flatMap(el=>el.getAnimations()).map(a=>a.finished.catch(()=>{})))');
    await shot(name);
  }
  const review=()=>hit('open workbook Review ribbon','[role=tab][aria-label="审阅"]');
  const edit=async()=>{
    if (!await evaluate('Boolean('+ui('.worksheet-formula-editing')+')')) await hit('enable workbook editing','.document-mode[aria-label="编辑"]');
    await until(()=>evaluate('Boolean('+ui('.document-ribbon:not([hidden]) .office-file-menu')+')'),'workbook edit ribbon loaded');
  };
  const command=caption=>hit(caption,button(caption)+':not(:disabled)');
  const permission=(caption,disabled)=>until(()=>evaluate(ui(button(caption))+'?.disabled === '+disabled),caption+' '+(disabled?'disabled':'enabled'));
  async function locate(active) {
    await pressEnter(sheetAddress,active);
    await until(()=>evaluate(ui('td.worksheet-active-cell')+'?.dataset.cell === '+JSON.stringify(active)),'selected '+active);
  }
  async function inspect() {
    await hit('open workbook file actions','.document-ribbon:not([hidden]) .office-file-menu');
    await hit('open Workbook package inspector','[role=menuitem][aria-label="检查工作簿封装"]');
    await contains(overview+' .workbook-package-identity','XLS');
  }
  const close=()=>hit('close package inspector',overview+' button[aria-label="关闭"]');
  const isReadOnly=value=>until(()=>evaluate(ui(formula)+'?.readOnly === '+value),value?'locked cell entry disabled':'allowed range can be edited');

  await resize(1780,975);
  await openOffice(filename,paper);
  await gridValue('Intake Ledger','A1','CANAL INTAKE INSPECTION');
  await edit();
  await inspect();
  await hit('open passive macro and legacy control catalog',overview+' [data-workbook-package-section="resources"]');
  for (const value of ['VBA 宏项目','旧式 ActiveX 控件','xl/vbaProject.bin','xl/activeX/activeX1.xml','执行已禁用']) await contains(records,value);
  await shot('checklist-xlsx-53-passive-resources');
  await close();
  await review();
  await command('允许编辑区域');
  const form='.sheet-allowed-ranges';
  await hit('create an editable range',form+' button[aria-label=新建]');
  await until(()=>evaluate('Boolean('+ui(form+' input[aria-label="区域名称"]')+')'),'show allowed range title and cell coordinates');
  await valueOf(form+' input[aria-label="区域名称"]','Gauge recording range');
  await valueOf(form+' input[aria-label="范围"]','B5:B6 C7');
  await click(form+' button[type=submit]');
  await until(()=>evaluate('Boolean('+ui(form+' [role=option]')+')'),'new range in draft list');
  await click(form+' button[aria-label=确定]');
  await waitForForm();
  await until(async()=> {
    const status=await host.runtime.dispatch('document.status',{id:await activeDocument()});
    return status.dirty && await evaluate('Boolean('+ui(button('保护工作表'))+'?.getClientRects().length)');
  },'apply editable areas and redraw the Review ribbon');
  const protect=async(book)=>{
    const kind=book?'book':'sheet';
    const panel='.sheet-protection[data-kind='+kind+']';
    const secret=panel+' input[type=password]';
    const submit=panel+' button[type=submit]';
    const confirm='.sheet-protection[data-kind=confirm]';
    const check=confirm+' input[type=password]';
    const id=await activeDocument();
    const rev=async()=>(await host.runtime.dispatch('document.status',{id})).revision;
    const before=await rev();
    const open=async()=>{
      const target=button(book?'保护工作簿结构':'保护工作表')+':not(:disabled)';
      await until(()=>evaluate('Boolean('+ui(target)+'?.getClientRects().length)'),'protection action visible');
      await mouseClick(target);
    };
    await open();
    await until(()=>evaluate('Boolean('+ui(secret)+')'),'show single optional password');
    assert.equal(await evaluate(ui(panel)+'.getAttribute("aria-label")'),book?'保护工作簿':'保护工作表');
    assert.equal(await evaluate(ui(panel)+'.querySelectorAll("input[type=password]").length'),1);
    if(!book){
      const flags=await evaluate('[...'+ui(panel)+'.querySelectorAll("input[type=checkbox]")].map(b=>[b.name,b.checked])');
      assert.deepEqual(flags.map(([name])=>name),['selectLockedCells','selectUnlockedCells','formatCells','formatColumns','formatRows','insertColumns','insertRows','insertHyperlinks','deleteColumns','deleteRows','sort','autoFilter','pivotTables','objects']);
      assert.deepEqual(flags.filter(([,checked])=>checked).map(([name])=>name),['selectLockedCells','selectUnlockedCells']);
    }
    await capturePopup('xlsx-53-'+kind+'-first');
    if(!book){
      await evaluate(ui(panel+' fieldset')+'.scrollTop=900');
      await shot('xlsx-53-sheet-last');
    }
    await valueOf(secret,'test only');
    await mouseClick(submit);
    await until(()=>evaluate('Boolean('+ui(check)+')'),'password confirmation is a separate step');
    await capturePopup('xlsx-53-'+kind+'-confirm');
    await valueOf(check,'different');
    await mouseClick(confirm+' button[type=submit]');
    await contains(confirm+' [role=alert]','不一致');
    await mouseClick(confirm+' button[type=button]');
    await until(()=>evaluate('!'+ui(check)+' && '+ui(secret)+'?.value === "test only"'),'return to the same first step');
    await mouseClick(panel+' .sheet-data-actions button[type=button]');
    await waitForForm();
    assert.equal(await rev(),before);
    await open();
    await mouseClick(submit);
  };
  await protect(false);
  await waitForForm();
  await review();
  await permission('允许编辑区域',true);
  await permission('取消工作表保护',false);
  await protect(true);
  await waitForForm();
  await review();
  await permission('取消工作簿结构保护',false);
  await shot('checklist-xlsx-53-review-allowed-actions');
  await hit('view locked sheet management operations','[role=tab][aria-label="开始"]');
  const pressKey=async(key,windowsVirtualKeyCode)=>{
    for (const type of ['keyDown','keyUp']) await call('Input.dispatchKeyEvent',{type,key,code:key,windowsVirtualKeyCode});
  };
  const assertStructure=async locked=>{
    await until(()=>evaluate(ui('button.worksheet-new-tab')+'?.disabled === '+locked),'new sheet button lock follows workbook structure');
    const tab = await until(()=>mousePoint('.worksheet-tab[aria-label="Intake Ledger"]'),'the worksheet tab remains reachable');
    for (const type of ['mousePressed','mouseReleased']) await call('Input.dispatchMouseEvent',{type,...tab,button:'right',buttons:type==='mousePressed'?2:0,clickCount:1});
    const action=label=>'[role=menuitem][aria-label='+JSON.stringify(label)+']';
    await until(()=>evaluate('Boolean('+ui(action('新建工作表'))+')'),'show sheet actions under protection');
    for (const label of ['新建工作表','重命名','复制工作表','复制到其他工作簿','工作表标签颜色'])
      assert.equal(await evaluate(ui(action(label))+'?.disabled'),locked,label);
    for (const label of ['删除工作表','向右移动工作表','向左移动工作表','隐藏工作表']) {
      assert.equal(await evaluate('Boolean('+ui(action(label))+')'),true,label);
      // The first tab cannot move further left even after unprotecting.
      assert.equal(await evaluate(ui(action(label))+'.disabled'),locked || label==='向左移动工作表',label);
    }
    const caption=await evaluate('(() => { const label='+ui(action('新建工作表'))+
      '.closest("[role=menu]").querySelector(".menu-label");return label?.getClientRects().length ? label.textContent : null })()');
    assert.equal(caption,locked?'工作簿结构受保护':null);
    await capturePopup(locked?'xlsx-visual-082-structure-protection-tab-menu':'xlsx-53-structure-unlocked');
    await pressKey('Escape',27);
  };
  await assertStructure(true);
  await locate('A1');
  await isReadOnly(true);
  await gridValue('Intake Ledger','A1','CANAL INTAKE INSPECTION');
  const header='.worksheet-column-heads > [data-index="2"]';
  await until(()=>evaluate(ui(header)+'?.title.includes("禁止调整尺寸") && !'+ui(header+' .worksheet-heading-resize')),
    'locked dimensions expose a reason and removed resize target');
  await call('Input.dispatchKeyEvent',{type:'keyDown',key:'F2',code:'F2',windowsVirtualKeyCode:113});
  await call('Input.dispatchKeyEvent',{type:'keyUp',key:'F2',code:'F2',windowsVirtualKeyCode:113});
  assert.equal(await evaluate('Boolean('+ui('.worksheet-editing .worksheet-cell-input')+')'),false);
  await call('Input.insertText',{text:'blocked replacement'});
  await gridValue('Intake Ledger','A1','CANAL INTAKE INSPECTION');
  await shot('checklist-xlsx-53-locked-cell');
  assert.equal(await evaluate(ui('.worksheet-fill-handle')+'?.hidden'),true,'the locked cell exposes no fill target');
  await locate('B5');
  await isReadOnly(false);
  await until(()=>evaluate('Boolean('+ui('.worksheet-fill-handle:not([hidden])')+')'),'the unlocked source exposes its fill handle');
  await pressEnter(formula,'33');
  await gridValue('Intake Ledger','D9','113');
  await locate('C7');
  await isReadOnly(false);
  await pressEnter(formula,'17');
  await gridValue('Intake Ledger','D9','115');
  await selectNameBoxRange({pressEnter,evaluate,ui,until},sheetAddress,'B7:C7');
  await mouseClick(button('复制选区'));
  await until(()=>evaluate('Boolean('+ui('.worksheet-copy-outline')+')'),'the protected sheet can copy its selected cells');
  await locate('B5');
  const status=async()=>host.runtime.dispatch('document.status',{id:await activeDocument()});
  const beforePaste=await status();
  await command('选择性粘贴');
  await hit('paste values into the protected range','[role=menuitem][aria-label="仅数值"]');
  await contains('#notice','C5 已锁定');
  assert.equal((await status()).revision,beforePaste.revision);
  await gridValue('Intake Ledger','B5','33');
  await gridValue('Intake Ledger','C5','18');
  await gridValue('Intake Ledger','D9','115');
  await shot('xlsx-visual-112-protected-native-paste');
  await locate('B5');
  const from=await evaluate(`(() => {
    const cell=${ui(paper+' td[data-cell="B5"]')}.getBoundingClientRect();
    return {x:cell.left+cell.width/2,y:cell.top+1.5};
  })()`);
  const to=await mousePoint(paper+' td[data-cell="C5"]');
  await call('Input.dispatchMouseEvent',{type:'mousePressed',...from,button:'left',buttons:1,clickCount:1});
  await call('Input.dispatchMouseEvent',{type:'mouseMoved',...to,button:'left',buttons:1});
  await until(()=>evaluate('Boolean('+ui(paper+'[data-range-dragging="move"]')+')'),'the protected-range gesture is routed as a move');
  await call('Input.dispatchMouseEvent',{type:'mouseReleased',...to,button:'left',buttons:0,clickCount:1});
  await contains('#notice','无法剪切或粘贴单元格格式');
  assert.equal(await evaluate('Boolean('+ui('[role=menuitem][aria-label="覆盖目标内容"]')+')'),false);
  assert.equal((await status()).revision,beforePaste.revision);
  assert.equal(await evaluate(ui(sheetAddress)+'.value'),'B5');
  await gridValue('Intake Ledger','B5','33');
  await gridValue('Intake Ledger','C5','18');
  const mixedRange='B5,C6';
  await pressEnter(sheetAddress,mixedRange);
  await until(()=>evaluate(ui(sheetAddress)+'?.value === '+JSON.stringify(mixedRange)),
    'the disjoint selection includes both an allowed cell and a separate locked cell');
  for (const type of ['keyDown','keyUp']) await call('Input.dispatchKeyEvent',{type,key:'Delete',code:'Delete',windowsVirtualKeyCode:46});
  await contains('#notice','C6 已锁定');
  assert.equal((await status()).revision,beforePaste.revision);
  assert.equal(await evaluate(ui(sheetAddress)+'?.value'),mixedRange);
  await gridValue('Intake Ledger','B5','33');
  await gridValue('Intake Ledger','D9','115');
  await shot('xlsx-visual-119-protected-disjoint-edit-is-atomic');
  await shot('xlsx-visual-ui-028-protected-range-drag');
  await saveDocument();
  const saved=unzipSync(readFileSync(join(project,filename)));
  for (const path of ['xl/vbaProject.bin','xl/activeX/activeX1.xml','xl/activeX/activeX1.bin']) assert.deepEqual(saved[path],original[path]);
  await reopenSavedOffice(filename,paper);
  await gridValue('Intake Ledger','B5','33');
  await gridValue('Intake Ledger','C7','17');
  await gridValue('Intake Ledger','D9','115');
  await edit();
  await locate('A1');
  await isReadOnly(true);
  await locate('B5');
  await isReadOnly(false);
  await shot('checklist-xlsx-53-protected-workbook-reopened');
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples,{recursive:true});
    copyFileSync(join(project,filename),join(savedChecklistSamples,'xlsx-53-desktop-protected-reopened.xlsm'));
  }
  await review();
  await command('取消工作簿结构保护');
  await assertStructure(false);
  await review();
  await command('取消工作表保护');
  await locate('A1');
  await isReadOnly(false);
  await review();
  const cjk=async(name)=>{
    await until(()=>evaluate('Boolean('+ui(button(name)+':not(:disabled)')+'?.getClientRects().length)'),'Chinese conversion available for the active range');
    return mousePoint(button(name));
  };
  const top=await cjk('繁转简'), bottom=await cjk('简转繁');
  assert.ok(Math.abs(top.x-bottom.x)<3 && top.y<bottom.y,JSON.stringify({top,bottom}));
  await shot('xlsx-53-chinese-actions');
  await locate('E5');
  await pressEnter(formula,'繁體漢字');
  await gridValue('Intake Ledger','E5','繁體漢字');
  await pressEnter(sheetAddress,'B5:E5');
  await review();
  await mouseClick(button('繁转简'));
  await gridValue('Intake Ledger','E5','繁体汉字');
  await gridValue('Intake Ledger','B5','33');
  await gridValue('Intake Ledger','D9','115');
  await shot('xlsx-53-chinese-simplified');
  await mouseClick(button('简转繁'));
  await gridValue('Intake Ledger','E5','繁體漢字');
  await mouseClick('.office-quick-actions button[aria-label="撤销"]:not(:disabled)');
  await gridValue('Intake Ledger','E5','繁体汉字');
  await shot('xlsx-53-chinese-undo');
  await review();
  const secret=randomUUID().slice(0,12);
  for (const [protect,release] of [['保护工作表','取消工作表保护'],['保护工作簿结构','取消工作簿结构保护']]) {
    await command(protect);
    const input='.sheet-protection input[type=password]';
    const submit='.sheet-protection button[type=submit]';
    const confirm='.sheet-protection[data-kind=confirm]';
    await valueOf(input,secret);
    await mouseClick(submit);
    await valueOf(confirm+' input[type=password]',secret);
    await mouseClick(confirm+' button[type=submit]');
    await waitForForm();
    await review();
    await permission(release,false);
    await command(release);
    await valueOf(input,secret);
    await mouseClick(submit);
    await waitForForm();
    await review();
    await permission(protect,false);
  }
  const mark='.worksheet-final';
  await command('标记为最终状态');
  await hit('confirm mark as final','.form-popover button[type=submit]');
  await contains(mark,'已定稿');
  await until(()=>evaluate('!'+ui('.worksheet-formula-editing')),'the finalized workbook has no live editor');
  await saveDocument();
  await reopenSavedOffice(filename,paper);
  await contains(mark,'已定稿');
  await gridValue('Intake Ledger','D9','115');
  await shot('xlsx-53-final-reopened');
  if (!await evaluate('Boolean('+ui(mark+' button')+')')) await hit('open the review tools for this read-only workbook','.document-mode[aria-label="编辑"]');
  await until(()=>evaluate('Boolean('+ui(mark+' button[aria-label="仍然编辑"]')+')'),'offer explicit resume after reopening');
  await shot('xlsx-53-final-resume');
  await mouseClick(mark+' button');
  await until(()=>evaluate('!'+ui(mark)+' && Boolean('+ui('.worksheet-formula-editing')+')'),'clear final flag and re-enable the editor');
  await locate('B5');
  await pressEnter(formula,'35');
  await gridValue('Intake Ledger','B5','35');
  await shot('xlsx-53-final-resumed-edit');
  await saveDocument();
  await reopenSavedOffice(filename,paper);
  await gridValue('Intake Ledger','B5','35');
  assert.equal(await evaluate('Boolean('+ui(mark)+')'),false);
  await toggleMax(false);

  await openOffice(priorFile,paper);
  await gridValue('Calibration','A1','TRANSITIONAL CALIBRATION');
  await edit();
  await review();
  await permission('取消工作簿结构保护',true);
  await permission('取消工作表保护',true);
  await shot('checklist-xlsx-53-authored-password-lock');
  await toggleMax(false);
  passed('XLSX-E289','XLSX-E290','XLSX-E291','XLSX-E292','XLSX-E294');
}
