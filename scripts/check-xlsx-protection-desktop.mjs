import assert from 'node:assert/strict';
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
  const form='.form-popover';
  await until(()=>evaluate('Boolean('+ui(form+' input[aria-label="区域名称"]')+')'),'show allowed range title and cell coordinates');
  await valueOf(form+' input[aria-label="区域名称"]','Gauge recording range');
  await valueOf(form+' input[aria-label="范围"]','B5:B6 C7');
  await click(form+' button[aria-label=更新列表]');
  await click(form+' button[aria-label=确定]');
  await waitForForm();
  await command('保护工作表');
  await click('.sheet-protection button[type=submit]');
  await waitForForm();
  await review();
  await permission('允许编辑区域',true);
  await permission('取消工作表保护',false);
  await command('保护工作簿结构');
  await click('.sheet-protection button[type=submit]');
  await waitForForm();
  await review();
  await permission('取消工作簿结构保护',false);
  await shot('checklist-xlsx-53-review-allowed-actions');
  await hit('view locked sheet management operations','[role=tab][aria-label="开始"]');
  await permission('新建工作表',true);
  await permission('重命名工作表',true);
  await until(()=>evaluate('!'+ui('button.worksheet-new-tab')),'tab strip also disables structural changes');
  const protectedTab = await until(()=>mousePoint('.worksheet-tab[aria-label="Intake Ledger"]'),'the protected worksheet tab remains reachable');
  await call('Input.dispatchMouseEvent',{type:'mouseMoved',...protectedTab});
  await call('Input.dispatchMouseEvent',{type:'mousePressed',...protectedTab,button:'right',buttons:2,clickCount:1});
  await call('Input.dispatchMouseEvent',{type:'mouseReleased',...protectedTab,button:'right',clickCount:1});
  await until(()=>evaluate('Boolean('+ui('[role=menuitem][aria-label="工作簿结构受保护"]:disabled')+') && '
    +ui('[role=menuitem][aria-label="复制到其他工作簿"]')+'?.disabled === true'),'the protected tab menu explains its structural restriction');
  await shot('xlsx-visual-082-structure-protection-tab-menu');
  for (const type of ['keyDown','keyUp']) await call('Input.dispatchKeyEvent',{type,key:'Escape',code:'Escape',windowsVirtualKeyCode:27});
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
  await pressEnter(sheetAddress,'B7:C7');
  await until(()=>evaluate(ui(sheetAddress)+'?.value === "B7:C7"'),'source contains two native numeric cells');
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
