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
import { copyFileSync, mkdirSync, readFileSync } from 'node:fs';
import { join } from 'node:path';

const formSample = 'pdf-14-form-tree-and-validation.pdf';
export const pdfWorkbenchFixtures = [formSample];
const btn = label => 'button[aria-label=' + JSON.stringify(label) + ']';
const reader = '.document-reading-controls:not([hidden]) ';
const ribbon = '.document-ribbon:not([hidden]) ';
const canvas = page => `.pdf-stage[data-page="${page}"]:not([hidden]) canvas.pdf-page`;
const pane = '.office-properties:not([hidden])';

export async function checkPdfWorkbenchDesktop(context) {
  const { host, activeDocument, openOffice, saveDocument, reopenSavedOffice, evaluate, until, shot, passed, hit,
    valueOf, resize, project, savedChecklistSamples, ui, call, waitForForm } = context;
  const path = join(project,formSample);
  const original = readFileSync(path);
  const state = async page => (await host.runtime.dispatch('document.preview',{ id:await activeDocument(),page })).content;
  const tool = label => hit(label,ribbon + btn(label) + ':not(:disabled)');
  const tab = label => hit(label,ribbon+'[role=tab][aria-label='+JSON.stringify(label)+']');
  const rect = selector => evaluate(ui(selector)+'?.getBoundingClientRect().toJSON()');
  const focus = target => evaluate(ui(target)+'.focus()');
  const currentField = async name => (await state(1)).formFields.find(field => field.name===name);
  const sendPointer = (type, pos, button, buttons) => call('Input.dispatchMouseEvent',{type,...pos,button,buttons,clickCount:1});

  await resize(1510,960);
  await openOffice(formSample,canvas(1));
  const initial = await state(1);
  const widgets = initial.formFields.filter(field => field.terminal && !(field.flags & 1)).flatMap(field => field.widgets)
    .filter(widget => widget.pageNumber === 1 && !(widget.flags & (1|2|32)));
  const marked = () => evaluate(`([...document.querySelectorAll('.pdf-stage[data-page="1"] [data-pdf-form-highlight]')]
    .filter(node => getComputedStyle(node).display === 'block').map(node => node.dataset.pdfFormHighlight).sort())`);
  assert.deepEqual(await marked(),[]);
  await hit('highlight native writable widgets',reader+btn('高亮表单域'));
  const expected = widgets.map(widget => widget.id).sort();
  assert.ok(expected.length>=3);
  await until(async () => JSON.stringify(await marked()) === JSON.stringify(expected), 'highlight every writable widget on the first physical page');
  await shot('checklist-pdf-14-writable-form-field-highlights');

  await hit('enter form PDF editing','button.document-mode[aria-label="编辑"]');
  await tab('开始');
  await tool('属性窗格');
  const props = await until(() => rect(pane),'open the property pane for the selected native object');
  const grip = await rect('.office-pane-grip:not(.pdf-navigation-grip):not([hidden])');
  const origin = { x:grip.left+grip.width/2,y:grip.top+Math.min(grip.height/2,150) };
  assert.equal(await evaluate('document.elementFromPoint('+origin.x+','+origin.y+')?.matches(".office-pane-grip:not(.pdf-navigation-grip)")'),true);
  await sendPointer('mousePressed',origin,'left',1);
  await sendPointer('mouseMoved',{x:origin.x-75,y:origin.y},'left',1);
  await shot('pdf-workbench-properties-grip');
  await until(async () => (await rect(pane)).width > props.width+50,'resize the native PDF property pane with the pointer');
  await sendPointer('mouseReleased',{x:origin.x-75,y:origin.y},'left',0);
  const field = await currentField('station');
  const station = field ?? initial.formFields.find(item => item.terminal && item.type==='Tx' && item.widgets[0]?.pageNumber===1);
  const widget = station.widgets[0];
  const [x1,y1,x2,y2] = widget.rect;
  const [c1,c2,c3,c4] = initial.pageSizes[0].cropBox;
  const shown = await until(() => rect(canvas(1)),'render the first editable PDF canvas');
  const point = { x:shown.left+shown.width*((x1+x2)/2-c1)/(c3-c1), y:shown.top+shown.height*(c4-(y1+y2)/2)/(c4-c2) };
  await sendPointer('mouseMoved',point, 'none',0);
  await sendPointer('mousePressed',point,'left',1);
  await sendPointer('mouseReleased',point,'left',0);
  const selected = () => evaluate(ui('.pdf-selection-status:not([hidden])')+'?.textContent');
  await until(async () => await selected()==='表单字段','show the picked physical widget type in the status bar');
  await until(() => evaluate(ui(pane)+'?.innerText.includes('+JSON.stringify(station.alternateName ?? station.name)+')'),'show the picked widget native name in its property pane');
  await hit('close the property pane',pane+' '+btn('关闭窗格'));
  assert.equal(await selected(),'表单字段');
  await tab('页面');
  const rightClick = await rect(ribbon+btn('裁剪页面'));
  const marker = {x:rightClick.left+rightClick.width/2,y:rightClick.top+rightClick.height/2};
  await sendPointer('mousePressed',marker,'right',2);
  await sendPointer('mouseReleased',marker,'right',0);
  await hit('pin the native crop command','.menu '+btn('固定到快捷工具栏'));
  await until(() => evaluate('Boolean('+ui('.office-pinned-actions '+btn('裁剪页面'))+')'),'the PDF Quick Access Toolbar contains a pinned command');
  await tab('开始');
  await hit('find a PDF ribbon command',ribbon+btn('查找命令'));
  const searchField = '.office-command-search input[type=search]';
  await until(() => evaluate('document.activeElement === ' + ui(searchField)), 'focus the ribbon search input');
  await call('Input.insertText',{ text:'裁剪' });
  await hit('run the search result','.office-command-result[aria-label="裁剪页面"]:not(:disabled)');
  await until(() => evaluate('Boolean('+ui('.form-popover input[aria-label="左"]')+')'),'search activates the native crop form');
  await call('Input.dispatchKeyEvent',{type:'keyDown',key:'Escape',code:'Escape',windowsVirtualKeyCode:27});
  await waitForForm();
  const pageBeforeFold = await evaluate(ui('.pdf-page-status')+'.textContent');
  await tool('折叠功能区');
  await until(() => evaluate('Boolean('+ui(ribbon+btn('展开功能区'))+')'),'collapse the edit controls');
  assert.equal(await evaluate(ui('.pdf-page-status')+'.textContent'),pageBeforeFold);
  await tool('展开功能区');
  await focus(ribbon+btn('查找命令'));
  await call('Input.dispatchKeyEvent',{type:'keyDown',key:'Tab',code:'Tab',windowsVirtualKeyCode:9});
  await until(() => evaluate(`document.activeElement?.getAttribute('aria-label') === '折叠功能区'`),'move between enabled ribbon commands with only the keyboard');
  await tab('页面');
  await resize(570,930);
  const overflow = ribbon+btn('更多功能组')+':not([hidden])';
  await until(() => evaluate(`Boolean(document.querySelector('.document-ribbon:not([hidden]) .office-group-slot[data-office-group="hidden"]'))`),
    'let the narrow Dock really hide at least one ribbon group');
  await hit('open the narrow ribbon overflow',overflow);
  const choice = await until(() => evaluate(`(() => {
    const found = document.querySelector('.menu[role=menu] button[role=menuitem]:not(:disabled)');
    return found?.getAttribute('aria-label') || found?.textContent;
  })()`),'show commands grouped in the overflow menu');
  await hit('open a folded group', '.menu button[aria-label='+JSON.stringify(choice)+']');
  await until(() => evaluate('Boolean('+ui('.office-group-popup [data-office-command]:not(:disabled)')+')'),'render the usable controls from a hidden ribbon group');
  await call('Input.dispatchKeyEvent',{type:'keyDown',key:'Escape',code:'Escape',windowsVirtualKeyCode:27});
  await resize(1510,960);
  const save = '.office-quick-actions '+btn('保存');
  await tab('编辑');
  await tool('添加文字');
  await valueOf('.form-popover input[aria-label="文字"]','Workbench native proof');
  await evaluate(ui('.form-popover form')+'.requestSubmit()');
  await waitForForm();
  const quickSave = await rect(save);
  await sendPointer('mouseMoved',{ x:quickSave.left+quickSave.width/2,y:quickSave.top+quickSave.height/2 },'none',0);
  await until(() => evaluate(`/⌘S|Ctrl\\+S/u.test(document.querySelector('.workbench-hint[role=tooltip]')?.textContent || '')`),
    'read the actual PDF keyboard shortcut in its rendered tooltip');
  await saveDocument();
  await reopenSavedOffice(formSample,'canvas.pdf-page');
  const disk = readFileSync(path);
  assert.deepEqual(disk.subarray(0,original.length),original);
  assert.ok((await state(1)).pages[0].textItems.some(item => item.text==='Workbench native proof'));
  assert.equal((await currentField(station.name)).value,station.value);
  const highlighted = await evaluate(ui(reader+btn('高亮表单域'))+'?.getAttribute("aria-pressed")');
  if (highlighted === 'false') await hit('show field highlights again on the reopened file',reader+btn('高亮表单域'));
  await until(async () => JSON.stringify(await marked()) === JSON.stringify(expected),'show all writable widget appearances in the reopened PDF');
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples,{recursive:true});
    copyFileSync(path,join(savedChecklistSamples,'pdf-14-native-workbench-desktop-reopened.pdf'));
  }
  const artifact = await rect(reader+btn('高亮表单域'));
  assert.ok(artifact.width>0);
  await shot('checklist-pdf-14-native-workbench-reopened');
  passed('PDF-R074','PDF-E004','PDF-E007','PDF-E008','PDF-E009','PDF-E010','PDF-E012','PDF-E013','PDF-E014','PDF-E034','PDF-E035','PDF-E042');
}
