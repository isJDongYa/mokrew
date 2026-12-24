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
// MOKREW_XLSX_SCENARIO_ONLY=1 MOKREW_XLSX_SCENARIO=filePanel node scripts/check-desktop.mjs
import assert from 'node:assert/strict';
import {readFileSync, existsSync} from 'node:fs';
import {join} from 'node:path';
import {setTimeout as delay} from 'node:timers/promises';
import {unzipSync} from 'fflate';

const first = 'xlsx-47-retention-draft-journey.xlsx', second = 'xlsx-47-retention-disk-update.xlsx';
const fresh = 'Blank local.xlsx', copy = 'Save As local.xlsx';
export const filePanelFixtures = [first, second];

export async function checkFilePanel({resize, openOffice, activeDocument, evaluate, host, ui, until,
  call, mousePoint, mouseClick, pressEnter, shot, passed, project}) {
  const panel = '.sheet-file-panel', menu = '.sheet-file-tab-menu', picker = '.path-picker[open]';
  const close = '.sheet-close-dialog[open]', file = '.document-ribbon:not([hidden]) .office-file-menu';
  const nameBox = '.worksheet-formula-editing > input:first-child', grid = '.worksheet-grid:not([hidden])';
  const button = label => ' button[aria-label=' + JSON.stringify(label) + ']';
  const tab = name => '.tab[data-file-tab=true]:has(button.title[aria-label=' + JSON.stringify(name) + '])';
  const active = name => tab(name) + '[data-active=true]';
  const current = ref => grid + ' td[data-cell="' + ref + '"].worksheet-active-cell';
  const shown = selector => evaluate('Boolean(' + ui(selector) + '?.getClientRects().length)');
  const wait = selector => until(() => shown(selector), selector);
  const gone = selector => until(async () => !await shown(selector), 'dismiss ' + selector);
  const click = async selector => {
    await wait(selector + ':not(:disabled)');
    await evaluate(ui(selector) + '.scrollIntoView({block:"nearest",inline:"nearest"})');
    await mouseClick(selector);
  };
  const key = async (key, windowsVirtualKeyCode) => {
    for (const type of ['keyDown','keyUp']) await call('Input.dispatchKeyEvent', {type, key, code:key, windowsVirtualKeyCode});
  };
  const ready = async name => {
    await wait(active(name));
    await wait(grid);
    await until(async () => await shown(nameBox) || await shown('.document-mode[aria-label="编辑"]:not(:disabled)'), 'mode visible');
    if (!await shown(nameBox)) await click('.document-mode[aria-label="编辑"]');
    await wait(nameBox);
    await wait(grid+' td[data-cell="A1"]');
  };
  const open = async () => { await click(file); await wait(panel); await delay(180) };
  const context = async name => {
    await wait(tab(name));
    const point = await mousePoint(tab(name) + ' button.title');
    for (const type of ['mousePressed','mouseReleased']) await call('Input.dispatchMouseEvent', {type,...point,button:'right',clickCount:1});
    await wait(menu);
    await evaluate('Promise.all('+ui(menu)+'.getAnimations().map(a=>a.finished))');
  };
  const item = async (name, label) => { await context(name); await click(menu + button(label)); await gone(menu) };
  const files = async label => { await open(); await click(panel + button(label)); await gone(panel) };
  const cancel = async () => { await click(picker + button('取消')); await gone(picker) };
  const filenames = () => evaluate('Array.from(document.querySelectorAll(".tab[data-file-tab][data-document-id] button.title"), n => n.ariaLabel)');
  const accept = async () => { await click(picker + ' .path-picker-accept'); await gone(picker) };
  const writeName = async name => {
    const field = picker + ' .path-picker-details input';
    await wait(field + ':not(:disabled)');
    await evaluate(ui(field) + '.value=' + JSON.stringify(name) + ';' + ui(field) + '.dispatchEvent(new Event("input",{bubbles:true}))');
    await accept();
  };
  const enter = async (ref, value) => {
    await pressEnter(nameBox, ref);
    await wait(current(ref));
    await key('F2', 113);
    const target = '.worksheet-editing .worksheet-cell-input';
    await wait(target);
    await evaluate(ui(target) + '.select()');
    await call('Input.insertText', {text:value});
    await key('Enter', 13);
    await gone(target);
    await until(() => evaluate(ui(grid + ' td[data-cell="'+ref+'"]')+'?.textContent.trim() === '+JSON.stringify(value)), value);
    await wait('.tab[data-active=true] .tab-dirty:not([hidden])');
  };
  const source = readFileSync(join(project, first));
  await resize(1440, 900);
  await openOffice(first, grid);
  await ready(first);
  const id = await activeDocument();
  const status = () => host.runtime.dispatch('document.status', {id});
  await pressEnter(nameBox, 'C5');
  await wait(current('C5'));
  await open();
  assert.deepEqual(await evaluate('['+ui(panel)+'.offsetWidth,'+ui(panel)+'.offsetHeight]'), [721,668]);
  assert.ok(await shown('.sheet-file-recent' + button(first)));
  await shot('xlsx-file-panel');
  await click(panel + button('返回')); await gone(panel);
  await wait(current('C5'));
  await open(); await key('Escape',27); await gone(panel);
  await resize(485,430);
  await open();
  assert.deepEqual(await evaluate('Array.from(document.querySelectorAll(".sheet-file-panel, .sheet-file-commands, .sheet-file-open, .sheet-file-recent"), n=>n.scrollWidth<=n.clientWidth+1)'), [true,true,true,true]);
  await key('Escape',27); await gone(panel);
  await resize(1440,900);
  await files('打开'); await cancel();
  await files('新建'); await cancel();
  await wait(current('C5'));
  assert.equal(await activeDocument(), id);
  passed('U-A04');
  await files('打开文件');
  await click(picker + ' .path-picker-row[data-path$="/'+second+'"]'); await accept();
  await ready(second);
  await files('新建');
  await writeName(fresh.slice(0,-5));
  await ready(fresh);
  assert.ok(unzipSync(readFileSync(join(project,fresh)))['xl/worksheets/sheet1.xml']);
  assert.equal(await evaluate(ui(grid+' td[data-cell="A1"]')+'.textContent.trim()'), '');
  await files(first);
  await ready(first);
  assert.deepEqual(await filenames(), [first, second, fresh]);
  passed('U-A05');
  await context(fresh);
  assert.ok(await shown(menu + button('右侧') + ':disabled'));
  assert.equal(await activeDocument(), id);
  assert.ok(await shown(menu + button('在新的工作区中打开') + ':not(:disabled)'));
  await shot('xlsx-tab-context');
  await click(menu + button('固定标签'));
  assert.deepEqual(await filenames(), [fresh,first,second]);
  await wait(tab(fresh) + '[data-pinned=true]');
  await item(fresh,'取消固定标签');
  await gone(tab(fresh) + '[data-pinned=true]');
  await item(second,'打开文件位置');
  await wait(picker + ' .path-picker-row[aria-selected=true][data-path$="/'+second+'"]');
  await cancel();
  await item(second, '属性');
  await ready(second);
  const prop = '.office-properties:not([hidden])';
  await wait(prop);
  await until(() => evaluate(ui(prop)+'.innerText.includes('+JSON.stringify(second)+')'), 'correct background workbook properties');
  await click(prop + button('关闭窗格'));
  await gone(prop);
  await click(tab(first)+' button.title'); await ready(first);
  await item(second,'关闭'); await gone(tab(second));
  assert.equal(await activeDocument(), id);
  await files(second); await ready(second);
  await item(first, '右侧'); await gone(tab(second)); await ready(first);
  assert.deepEqual(await filenames(), [fresh,first]);
  passed('U-A07 right and background close');
  for (const [label,format] of [['输出为 PDF','pdf'],['输出为图片','png']]) {
    await files(label);
    const dialog = '.sheet-print-output[open]';
    await wait(dialog + button('开始输出') + ':not(:disabled)');
    assert.equal(await evaluate(ui(dialog+' select[aria-label="输出类型"]')+'.value'), format);
    assert.deepEqual(await evaluate('Array.from('+ui(dialog+' select[aria-label="输出范围"]')+'.options, o=>o.value)'), ['workbook','sheet','selection']);
    await click(dialog + button('取消'));
    await gone(dialog);
    await wait(current('C5'));
  }
  passed('U-A10 export previews and cancel');
  await enter('B2','Local draft');
  await item(first,'关闭');
  await wait(close);
  assert.deepEqual(await evaluate('Array.from('+ui(close)+'.querySelectorAll("button"), b=>b.textContent)'), ['不保存','取消','保存']);
  await shot('xlsx-unsaved');
  await click(close + button('取消')); await gone(close);
  assert.ok((await status()).dirty);
  await wait(current('B3'));
  await item(first,'另存为'); await cancel();
  assert.equal((await status()).name, first);
  assert.ok((await status()).dirty);
  await item(first,'保存');
  await until(async () => !(await status()).dirty && !await shown(active(first)+' .tab-dirty:not([hidden])'), 'save clean');
  assert.notDeepEqual(readFileSync(join(project,first)), source);
  const saved = readFileSync(join(project,first));
  await files('备份与恢复');
  await click('[role=menu]'+button('本机备份'));
  const versions='.word-file-versions[open]';
  await wait(versions+button('恢复备份副本'));
  await click(versions+button('关闭'));await gone(versions);
  await files('拆分与合并');
  await wait('[role=menu]'+button('工作簿按工作表拆分'));
  await click('[role=menu]'+button('工作簿按工作表拆分'));
  await wait('[aria-label="处理方式"]');
  await key('Escape',27);await gone('[aria-label="处理方式"]');
  await files('压缩工作簿');
  await wait('dialog[open] [aria-label="压缩方式"]');
  await key('Escape',27);await gone('dialog[open] [aria-label="压缩方式"]');
  assert.deepEqual(readFileSync(join(project, first)), saved);
  passed('U-A12');
  await enter('B2','Saved copy');
  await item(first,'另存为'); await writeName(copy); await ready(copy);
  assert.ok(existsSync(join(project,copy)));
  await gone(active(copy)+' .tab-dirty:not([hidden])');
  assert.deepEqual(readFileSync(join(project,first)),saved);
  await enter('C3','Unwanted');
  await click(tab(fresh)+' button.title'); await ready(fresh);
  await enter('A1','Local edit');
  await item(fresh,'全部'); await wait(close);
  assert.deepEqual(await evaluate('Array.from('+ui(close)+'.querySelectorAll("li"), n=>n.textContent)'), [fresh,copy]);
  await click(close + button('取消')); await gone(close);
  await item(fresh,'关闭其他'); await wait(close);
  assert.ok(await evaluate(ui(close)+'.ariaLabel.includes('+JSON.stringify(copy)+')'));
  await click(close + button('不保存')); await gone(tab(copy));
  await ready(fresh);
  await files(copy); await ready(copy);
  assert.equal(await evaluate(ui(grid+' td[data-cell="B2"]')+'.textContent.trim()'),'Saved copy');
  assert.notEqual(await evaluate(ui(grid+' td[data-cell="C3"]')+'.textContent.trim()'),'Unwanted');
  await item(fresh,'关闭'); await click(close + button('保存')); await gone(tab(fresh));
  assert.equal(await shown(active(copy)),true);
  passed('U-A07 U-A08 U-A09');
  await item(copy,'历史版本');
  await wait(versions);
  await click(versions + button('关闭'));await gone(versions);
  const windowCount = () => evaluate('window.mokrew.sheetWindow("list").then(windows=>windows.length)');
  assert.equal(await windowCount(),1);
  await item(copy,'在新的工作区中打开');
  await until(async () => await windowCount()===2, 'new workbook window');
  passed('U-A06');
}
