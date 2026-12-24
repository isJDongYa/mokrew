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
import { copyFileSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync } from 'fflate';

const fixture = 'docx-43-east-canal-shift-register.docx';
const historyFixture = 'docx-44-gate-station-change-register.docx';
const movesFixture = 'docx-26-tide-gate-revision-batches.docx';
const commentsFixture = 'docx-27-spillway-relay-comment-threads.docx';
export const editingFixtures = [fixture, historyFixture, movesFixture, commentsFixture];
export const quickEditingFixtures = [fixture];

export async function checkDocxQuickEditing({ openOffice, evaluate, call, until, shot, mouseClick, hit,
  saveDocument, reopenSavedOffice, resize, toggleMax, project }) {
  const paper = '.document-body .office-page';
  const toolbar = '.word-selection-toolbar';
  const edit = 'button.document-mode[aria-label="编辑"]';
  const paragraph = prefix => '[...document.querySelectorAll(".document-body p[data-paragraph]")].find(p => p.textContent.startsWith('
    + JSON.stringify(prefix) + '))';
  const point = (prefix, offset) => evaluate('(() => { const p = ' + paragraph(prefix) + ';'
    + 'const walker = document.createTreeWalker(p, NodeFilter.SHOW_TEXT); let offset = ' + offset + ';'
    + 'for (let node = walker.nextNode(); node; node = walker.nextNode()) {'
    + ' if (offset > node.length) { offset -= node.length; continue; }'
    + ' const range = document.createRange(); range.setStart(node, offset); range.collapse(true);'
    + ' const box = range.getBoundingClientRect(); return { x: box.left + .2, y: (box.top + box.bottom) / 2 }; } })()');
  const mouse = (type, location, button = 'left') => call('Input.dispatchMouseEvent', {
    type, ...location, button, buttons: type === 'mouseReleased' ? 0 : button === 'right' ? 2 : 1, clickCount: 1,
  });
  const drag = async (from, to) => {
    await mouse('mousePressed', from);
    await mouse('mouseMoved', to);
    await mouse('mouseReleased', to);
  };
  const key = async (key, windowsVirtualKeyCode, options = {}) => {
    await call('Input.dispatchKeyEvent', { type: 'keyDown', key, windowsVirtualKeyCode, ...options });
    await call('Input.dispatchKeyEvent', { type: 'keyUp', key, windowsVirtualKeyCode, modifiers: options.modifiers ?? 0 });
  };
  const selectionIs = expected => evaluate('getSelection()?.toString() === ' + JSON.stringify(expected));
  const formatOf = (prefix, value, property) => evaluate('(() => { const p = ' + paragraph(prefix) + ';'
    + 'const span = [...p.querySelectorAll("span")].find(node => node.textContent === ' + JSON.stringify(value) + ');'
    + 'return span && getComputedStyle(span)[' + JSON.stringify(property) + ']; })()');
  const table = '.document-body table[aria-label="Pressure readings"]';
  const widths = () => evaluate('[...document.querySelector(' + JSON.stringify(table) + ').querySelectorAll("col")].map(col => col.getBoundingClientRect().width)');
  const gridOnDisk = () => {
    const archive = unzipSync(readFileSync(join(project, fixture)));
    const xml = Buffer.from(archive['word/document.xml']).toString();
    const grid = /<w:tblGrid>([\s\S]*?)<\/w:tblGrid>/u.exec(xml)?.[1] ?? '';
    return [...grid.matchAll(/<w:gridCol\b[^>]*w:w="(\d+)"/gu)].map(([, width]) => Number(width));
  };

  await resize(1536, 960);
  await openOffice(fixture, paper);
  assert.equal(await evaluate('document.querySelector(".document-ribbon").hidden'), true);
  await mouseClick(edit);
  await until(() => evaluate('!document.querySelector(".document-ribbon").hidden'), 'DOCX edit mode');

  const prefix = 'Maintenance packet';
  await drag(await point(prefix, 0), await point(prefix, 11));
  await until(() => selectionIs('Maintenance'), 'real mouse selection of the first word');
  await until(() => evaluate('Boolean(document.querySelector(' + JSON.stringify(toolbar) + '))'), 'shared selection toolbar');
  assert.ok(await evaluate('(() => { const p = ' + paragraph(prefix) + '; const selection = getSelection();'
    + 'return p.isContentEditable && document.activeElement === p.closest("[contenteditable=true]")'
    + ' && p.contains(selection.anchorNode) && p.contains(selection.focusNode); })()'),
    'the paper editing host owns focus and both selection endpoints are in the intended paragraph');
  await shot('docx-quick-formatting');
  await mouseClick(toolbar + ' button[aria-label="加粗"]');
  await until(async () => Number(await formatOf(prefix, 'Maintenance', 'fontWeight')) >= 600, 'bold applies to the selected word');
  await until(() => selectionIs('Maintenance'), 'bold keeps the original selection');

  const right = await point(prefix, 4);
  await mouse('mousePressed', right, 'right');
  await mouse('mouseReleased', right, 'right');
  const menu = '[role=menu][class~="menu"]';
  await until(() => evaluate('Boolean(document.querySelector(' + JSON.stringify(menu + ' [aria-label="文字格式"]') + '))'), 'Word selection context menu');
  for (const label of ['剪切', '复制', '粘贴', '新建批注', '添加到会话']) {
    assert.equal(await evaluate('Boolean(document.querySelector(' + JSON.stringify(menu + ' [aria-label="' + label + '"]') + '))'), true, label);
  }
  await shot('docx-context-actions');
  await mouseClick(menu + ' [aria-label="文字格式"]');
  await mouseClick(menu + ' [aria-label="斜体"]');
  await until(async () => await formatOf(prefix, 'Maintenance', 'fontStyle') === 'italic', 'right-click formatting uses the captured range');

  const typing = await point('Continue', 8);
  await mouse('mousePressed', typing);
  await mouse('mouseReleased', typing);
  await key('z', 90, { text: 'z' });
  await until(() => evaluate('Boolean(' + paragraph('Continuez') + ') && !document.querySelector(".document-inline-input")'),
    'typing updates the paper at the original caret without an overlay editor');
  await evaluate('new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(() => resolve(true))))');
  await key('ArrowLeft', 37, { modifiers: 8 });
  try {
    await until(() => evaluate('Boolean(document.querySelector(".word-selection-toolbar"))'), 'paper selection displays the same toolbar');
  } catch (error) {
    const actual = await evaluate('(() => { const p = ' + paragraph('Continue') + '; const s = getSelection();'
      + 'return [document.activeElement.className, p?.textContent, s.toString(), s.anchorOffset, s.focusOffset, p?.contains(s.anchorNode),'
      + 'p?.contains(s.focusNode), document.querySelector("#notice")?.innerText]; })()');
    throw new Error(error.message + ' ' + JSON.stringify(actual), { cause: error });
  }
  assert.deepEqual(await evaluate('(() => { const p = ' + paragraph('Continuez') + '; const s = getSelection();'
    + ' const r = s.getRangeAt(0); const before = document.createRange(); before.selectNodeContents(p);'
    + ' before.setEnd(r.startContainer, r.startOffset); return [before.toString().length, s.toString(), p.contains(r.endContainer)]; })()'),
    [8, 'z', true]);
  await mouseClick(toolbar + ' button[aria-label="加粗"]');
  try {
    await until(async () => Number(await formatOf('Continuez', 'z', 'fontWeight')) >= 600, 'toolbar commits input and formats the newly typed glyph');
  } catch (error) {
    const actual = await evaluate('({ paragraph: (' + paragraph('Continue') + ')?.outerHTML,'
      + ' selection: getSelection()?.toString(), notice: document.querySelector("#notice")?.innerText })');
    throw new Error(error.message + ': ' + JSON.stringify(actual), { cause: error });
  }

  const originalGrid = gridOnDisk();
  const before = await widths();
  const originalText = 'Depot C receives the spare meter';
  const changedText = originalText + 'x';
  const beforeDragTyping = await point(originalText, originalText.length);
  await mouse('mousePressed', beforeDragTyping);
  await mouse('mouseReleased', beforeDragTyping);
  await key('x', 88, { text: 'x' });
  await until(() => evaluate('(' + paragraph(changedText) + ')?.textContent === ' + JSON.stringify(changedText)
    + ' && !document.querySelector(".document-inline-input")'),
    'typing starts an edit before touching the table border');
  const edge = await evaluate('(() => { const cell = document.querySelector(' + JSON.stringify(table) + ').rows[1].cells[0];'
    + ' const box = cell.getBoundingClientRect(); return { x: box.right - 1, y: (box.top + box.bottom) / 2 }; })()');
  await mouse('mousePressed', edge);
  await mouse('mouseMoved', { x: edge.x + 42, y: edge.y });
  await until(() => evaluate('Boolean(document.querySelector(".word-column-guide"))'), 'table border grab displays a resize guide');
  await shot('docx-column-drag');
  await mouse('mouseReleased', { x: edge.x + 42, y: edge.y });
  await until(async () => (await widths())[0] > before[0] + 35, 'table drag widens the column');
  const resized = await widths();
  assert.ok(resized[1] < before[1] - 35);
  assert.ok(Math.abs(resized[0] + resized[1] - before[0] - before[1]) < 2);
  const quick = '.office-quick-actions button';
  await hit('undo the width drag', quick + '[aria-label="撤销"]');
  await until(async () => Math.abs((await widths())[0] - before[0]) < 2, 'one undo restores the grid');
  assert.equal(await evaluate(paragraph(changedText) + '?.textContent'), changedText);
  await hit('redo the width drag', quick + '[aria-label="重做"]');
  await until(async () => Math.abs((await widths())[0] - resized[0]) < 2, 'one redo restores the resized grid');
  await saveDocument();
  const writtenGrid = gridOnDisk();
  assert.equal(writtenGrid.length, originalGrid.length);
  assert.ok(writtenGrid[0] > originalGrid[0] && writtenGrid[1] < originalGrid[1]);
  assert.equal(writtenGrid[0] + writtenGrid[1], originalGrid[0] + originalGrid[1]);
  await reopenSavedOffice(fixture, paper);
  assert.equal(await evaluate('document.querySelector(".document-ribbon").hidden'), true);
  assert.equal(await formatOf(prefix, 'Maintenance', 'fontStyle'), 'italic');
  const declared = await evaluate('[...document.querySelector(' + JSON.stringify(table) + ').querySelectorAll("col")]'
    + '.map(col => Math.round(parseFloat(col.style.width) * 20))');
  assert.deepEqual(declared, writtenGrid, 'the reader renders the same saved Word grid');
  await mouseClick(edit);
  await until(async () => Math.abs((await widths())[0] - resized[0]) < 2, 'the reopened edit view restores the dragged width');
  await toggleMax(false);
  await resize(1280, 900);
  console.log('Desktop verified the DOCX selection toolbar, context editing, and native table resize');
}

export async function checkDocxEditing(context) {
  const { openOffice, activeDocument, reopenSavedOffice, saveDocument, evaluate, until, shot, passed, hit, click, toggleMax,
    resize, project, savedChecklistSamples, host, waitForForm, ui } = context;
  const paper = '.document-body .office-page[data-document-page="1"]';
  const body = '.document-body';
  const button = name => 'button[aria-label=' + JSON.stringify(name) + ']:not(:disabled)';
  const tab = name => '[role=tab][aria-label=' + JSON.stringify(name) + ']';
  const waitFrame = () => evaluate('new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(() => resolve(true))))');
  const q = value => JSON.stringify(value);
  const para = text => `[...document.querySelectorAll('${body} p[data-paragraph]')].find(node => node.textContent.startsWith(${q(text)}))`;
  const table = '.document-body table[aria-label="Pressure readings"]';
  const chooseTab = async name => {
    await hit(name + ' tab', tab(name));
    await waitFrame();
  };
  const edit = async () => {
    const mode='button.document-mode[aria-label="编辑"]';
    if(await evaluate('Boolean('+ui(mode)+')'))await hit('enter DOCX editing',mode);
    await until(() => evaluate('Boolean(' + ui('.document-ribbon:not([hidden])') + ')'), 'DOCX shows the edit ribbon');
  };
  const form = async (name, values) => {
    await hit('open ' + name, button(name));
    await until(() => evaluate('Boolean(' + ui('.form-popover form') + ')'), 'form opens: ' + name);
    await evaluate(`(() => {
      const form = document.querySelector('.form-popover form');
      for (const [label, value] of Object.entries(${q(values)})) {
        const field = [...form.elements].find(node => node.getAttribute('aria-label') === label);
        if (!field) throw new Error('Missing form control ' + label);
        field.value = value;
      }
      form.requestSubmit();
    })()`);
    await waitForForm();
    await waitFrame();
  };
  const select = async (first, last = first, from = 0, to) => {
    await until(() => evaluate(`(() => {
      const first = ${para(first)}, last = ${para(last)};
      if (!first || !last) return false;
      const a = document.createTreeWalker(first, NodeFilter.SHOW_TEXT).nextNode();
      const walker = document.createTreeWalker(last, NodeFilter.SHOW_TEXT);
      let end;
      for (let node = walker.nextNode(); node; node = walker.nextNode()) end = node;
      if (!a || !end) return false;
      const range = document.createRange();
      range.setStart(a, ${from});
      range.setEnd(end, ${to === undefined ? 'end.length' : to});
      const selection = getSelection();
      selection.removeAllRanges();
      selection.addRange(range);
      last.dispatchEvent(new PointerEvent('pointerup', { bubbles: true }));
      return !selection.isCollapsed && last.classList.contains('office-active-object');
    })()`), 'select native range from ' + first + ' through ' + last);
    await waitFrame();
  };
  const selectTable = async () => {
    await until(() => evaluate('Boolean(' + ui(table + ' td') + ')'), 'native pressure table cell');
    await evaluate(`${ui(table + ' td')}.dispatchEvent(new PointerEvent('pointerup', { bubbles: true }))`);
    await waitFrame();
    await chooseTab('表格工具');
  };
  const selectedPaint = async (selector, witness, label) => until(() => evaluate(`(() => {
    const node = ${ui(selector)};
    return Boolean(node && node.getBoundingClientRect().height > 0 && (${witness}));
  })()`), label);
  const rows = () => evaluate(`[...${ui(table)}.rows].map(row => [...row.cells].map(cell => cell.innerText.trim()))`);
  const colors = () => evaluate(`[...${ui(table)}.rows].map(row => getComputedStyle(row.cells[0]).backgroundColor)`);
  const bandColors = ['rgb(216, 229, 234)', 'rgb(240, 245, 246)', 'rgb(240, 245, 246)', 'rgb(245, 240, 230)', 'rgb(226, 238, 228)'];
  const sortedPressures = ['Pressure', '9', '14', '14', '26'];
  const saved = label => {
    const disk = join(project, fixture);
    if (savedChecklistSamples) copyFileSync(disk, join(savedChecklistSamples, 'docx-43-' + label + '.docx'));
    return unzipSync(readFileSync(disk));
  };
  const mainText = entries => Buffer.from(entries['word/document.xml']).toString();

  await resize(1860, 1060);
  await openOffice(fixture, paper);
  assert.deepEqual((await rows()).map(row => row[1]), ['Pressure', '26', '9', '14', '14']);
  assert.deepEqual(await colors(), bandColors);
  await edit();
  await selectTable();
  await form('按列排序', { 排序列: '2', 顺序: 'ascending', 数据类型: 'number' });
  await until(async () => JSON.stringify((await rows()).map(row => row[1])) === JSON.stringify(sortedPressures), 'sort changes the measured table');
  await saveDocument();
  await reopenSavedOffice(fixture, paper);
  assert.deepEqual((await rows()).map(row => row[1]), sortedPressures);
  assert.deepEqual(await colors(), bandColors);
  assert.match(mainText(saved('sorted')), /w:cnfStyle w:val="100000000000"/u);
  await shot('docx-43-table-reopened');
  passed('DOCX-E166', 'DOCX-P151', 'DOCX-R051');

  await edit();
  await chooseTab('开始');
  await select('Depot C receives', 'Depot B reviews');
  await form('排序段落', { 顺序: 'ascending', 数据类型: 'text' });
  const currentDepots = () => evaluate(`[...document.querySelectorAll('${body} p[data-paragraph]')].map(node => node.textContent).filter(text => text.startsWith('Depot')).map(text => text.slice(0, 7))`);
  assert.deepEqual(await currentDepots(), ['Depot A', 'Depot B', 'Depot C']);
  await select('Bay X', 'Bay Y');
  await form('文本转换成表格', { 分隔方式: 'tab' });
  const convertedTable = `${body} table:not([aria-label])`;
  const verifyConverted = () => selectedPaint(convertedTable,
    "node.rows.length === 2 && node.rows[0].cells[0].innerText === 'Bay X' && node.rows[0].cells[1].innerText === '13' && getComputedStyle(node.rows[0].cells[0].querySelector('span')).fontWeight === '700'",
    'the converted table preserves rows and individual styled runs');
  await verifyConverted();
  await selectTable();
  await form('表格转换成文本', { 分隔方式: 'comma' });
  await until(() => evaluate(`Boolean(${para('Canal east,9,New packing')}) && !${ui(table)}`), 'the source table now appears as separated paragraphs');
  await chooseTab('开始');
  await select('Archive this shift');
  await context.call('Emulation.setFocusEmulationEnabled',{enabled:true});
  await evaluate(`navigator.clipboard.writeText('Reading\\tValve\\n13\\tNorth\\n18\\tSouth').then(() => true)`);
  await hit('paste native table from the clipboard', button('粘贴为表格'));
  const pasted = () => evaluate(`[...document.querySelectorAll('${body} table')].some(table => table.rows.length === 3 && table.rows[2]?.cells[1]?.innerText === 'South')`);
  await until(pasted, 'clipboard contents are rendered as a rectangular native table');
  await context.call('Emulation.setFocusEmulationEnabled',{enabled:false});
  await saveDocument();
  await reopenSavedOffice(fixture, paper);
  await verifyConverted();
  assert.deepEqual(await currentDepots(), ['Depot A', 'Depot B', 'Depot C']);
  assert.ok(await pasted());
  assert.ok(await evaluate(`Boolean(${para('Canal east,9,New packing')})`));
  const conversionXml = mainText(saved('conversions'));
  assert.match(conversionXml, /<w:tblGrid>/u);
  assert.match(conversionXml, /Canal east[^<]*<\/w:t>[\s\S]*?New packing/u);
  passed('DOCX-E055', 'DOCX-E113', 'DOCX-E167', 'DOCX-E168');

  await edit();
  await chooseTab('开发工具');
  await form('文本控件', { 标题: 'Dispatch memo', 初始内容: 'Check relief line' });
  await form('日期控件', { 标题: 'Restock date', 日期: '2026-03-12' });
  await form('富文本控件', { 标题: 'Meter observation', 初始内容: 'Line inspected\nValve cleared' });
  await form('复选框控件', { 标题: 'Seal accepted', 初始状态: 'true' });
  await form('构建基块控件', { 文档部件: 'Gate release note' });
  await form('编辑下拉选项', {
    '每行一个选项，值=显示文字': 'continue=Resume service\nhold=On standby\ninspect=Inspect again', 选中值: 'hold',
  });
  await form('添加重复记录', { 在第几条记录后: '1' });
  await form('下拉控件', { 标题: 'Inspection outcome', '选项（逗号分隔）': 'Await approval, Proceed' });
  await hit('insert native picture content control', button('图片内容控件'));
  await hit('fill its picture placeholder', '.word-picture-placeholder');
  const picker = '.path-picker[open]';
  const address = picker + ' .path-picker-toolbar input';
  const folder = join(project, 'files');
  const imageName = 'monalisa-500x500.png';
  const row = picker + ' .path-picker-row[data-path=' + q(join(folder, imageName)) + ']';
  await until(() => evaluate('Boolean(' + ui(address) + ')'), 'picture control opens the real file picker');
  await evaluate(`(() => { const address = ${ui(address)}; address.value = ${q(folder)}; address.form.requestSubmit() })()`);
  await hit('select the fixture PNG', row);
  await hit('confirm the actual image file', picker + ' .path-picker-accept');
  await until(() => evaluate('!' + ui(picker)), 'image is imported into the control');
  const checkControls = async () => {
    await until(() => evaluate(`(() => {
      const root = ${ui(body)};
      const portrait = [...root.querySelectorAll('img')].some(img => img.naturalWidth === 500 && img.naturalHeight === 500);
      const text = root.innerText;
      const repeats = [...root.querySelectorAll('p[data-paragraph]')].filter(node => node.textContent.startsWith('Assignment '));
      return portrait && /Line inspected\\s+Valve cleared/u.test(text) && text.includes('☒') && text.includes('On standby')
        && text.includes('Check relief line') && text.includes('2026-03-12') && text.includes('Await approval')
        && text.includes('Dispatch confirms that the gate may be returned to service.') && repeats.length === 3;
    })()`), 'the saved rich, checkbox, picture, glossary, dropdown and repeat results are all painted');
  };
  await checkControls();
  await saveDocument();
  await reopenSavedOffice(fixture, paper);
  await checkControls();
  const output = saved('controls');
  const xml = mainText(output);
  for (const token of ['<w:text', '<w:richText', '<w:date w:fullDate="2026-03-12T00:00:00Z"', '<w14:checkbox', '<w:picture', '<w:docPartObj',
    'w:lastValue="hold"', 'w:value="Await approval"']) assert.ok(xml.includes(token), token);
  assert.equal(xml.match(/<w15:repeatingSectionItem\/>/gu).length, 3);
  assert.ok(output['word/media/' + imageName]);
  await shot('docx-43-controls-reopened');
  passed('DOCX-E222', 'DOCX-E223', 'DOCX-E224', 'DOCX-E225', 'DOCX-E226', 'DOCX-E227', 'DOCX-E228', 'DOCX-E229', 'DOCX-E230');

  await edit();
  const id = await activeDocument();
  const state = await host.runtime.dispatch('document.preview', { id });
  const original = state.content.word.blocks.find(node => node.text?.startsWith('Maintenance packet'));
  const native = { kind: 'document.batch', commands: [
    { kind: 'word.setRunFormat', paragraphId: original.id, startOffset: 0, endOffset: 11, format: { bold: true } },
    { kind: 'word.setParagraphFormat', paragraphId: original.id, paragraphFormat: { alignment: 'center' } },
  ] };
  const entry = await host.runtime.dispatch('document.command', { id, command: native });
  assert.ok(entry);
  await saveDocument();
  await reopenSavedOffice(fixture, paper);
  const batch = mainText(saved('native-batch'));
  assert.match(batch, /<w:jc w:val="center"\/>[\s\S]*?<w:b\/>[\s\S]*?Maintenance/u);
  passed('DOCX-E027');
  await toggleMax(false);

  const currentWord = async () => (await host.runtime.dispatch('document.preview', { id: await activeDocument() })).content.word;
  const toggleReview = async (name, mode) => {
    await hit('open review mode selector', '.document-reading-controls ' + button('修订显示'));
    await hit('choose review mode ' + name, '[role=menuitem][aria-label=' + q(name) + ']');
    await until(() => evaluate(ui(body) + '?.dataset.wordReviewMode === ' + q(mode)), 'render Word ' + mode);
  };
  const archive = name => {
    if (savedChecklistSamples) copyFileSync(join(project, name), join(savedChecklistSamples, 'review-' + name));
    return unzipSync(readFileSync(join(project, name)));
  };
  const saveTitleChange = async name => {
    await edit();
    const id = await activeDocument();
    const first = (await currentWord()).blocks.find(node => node.type === 'paragraph');
    await host.runtime.dispatch('document.command', { id,
      command: { kind: 'word.setRunFormat', paragraphId: first.id, startOffset: 0, endOffset: 3, format: { italic: true } } });
    await saveDocument();
    await reopenSavedOffice(name, paper);
    return archive(name);
  };
  await openOffice(historyFixture, paper);
  const cssWidth = () => evaluate('parseFloat(' + ui(paper) + '.style.inlineSize)');
  await until(() => evaluate(ui(body) + '?.dataset.wordReviewMode === "markup"'), 'initial page is in markup mode');
  const currentWidth = await cssWidth();
  assert.equal(await evaluate('getComputedStyle(' + ui(paper) + ').backgroundColor'), 'rgb(243, 238, 229)');
  assert.equal(await evaluate('getComputedStyle((' + para('Alignment updated') + ')).textAlign'), 'center');
  await toggleReview('原稿', 'original');
  assert.ok(await cssWidth() > currentWidth + 100);
  assert.equal(await evaluate('getComputedStyle((' + para('Alignment updated') + ')).textAlign'), 'right');
  await toggleReview('标记视图', 'markup');
  const savedHistory = await saveTitleChange(historyFixture);
  assert.equal(await cssWidth(), currentWidth);
  assert.equal(await evaluate('getComputedStyle(' + ui(paper) + ').backgroundColor'), 'rgb(243, 238, 229)');
  const historyBody = mainText(savedHistory);
  for (const native of ['rPrChange', 'pPrChange', 'tblPrChange', 'trPrChange', 'tcPrChange', 'sectPrChange']) assert.ok(historyBody.includes('<w:' + native));
  const review = await currentWord();
  assert.equal(review.revisions.find(item => item.type === 'section-format')?.previousProperties.name, 'sectPr');
  assert.equal(review.settings.compatibilityMode, '14');
  assert.equal(review.settings.documentProtection.cryptProvider, 'Office Fixture Provider');
  assert.equal(review.settings.lineBreaking.noLineBreaksBefore.characters, '、。');
  await shot('docx-44-reviewed-reopened');
  passed('DOCX-P140', 'DOCX-P141', 'DOCX-P179', 'DOCX-P183', 'DOCX-P194', 'DOCX-P195', 'DOCX-P222', 'DOCX-P229', 'DOCX-P230', 'DOCX-P231', 'DOCX-P232');
  await toggleMax(false);

  await openOffice(movesFixture, paper);
  const moveMarkers = () => evaluate(`['621','623'].every(id => Boolean(document.querySelector('[data-word-revision="'+id+'"]'))) `);
  assert.ok(await moveMarkers());
  const moved = await saveTitleChange(movesFixture);
  assert.ok(await moveMarkers());
  assert.equal((await currentWord()).revisions.find(item => item.id === '623').pairedRevisionId, '621');
  assert.match(mainText(moved), /<w:moveFromRangeStart[^>]*w:name="RelocatedInspectionSteps"/u);
  passed('DOCX-P228', 'DOCX-V014');
  await toggleMax(false);

  await openOffice(commentsFixture, paper);
  const withComments = await saveTitleChange(commentsFixture);
  assert.ok(withComments['word/commentsExtended.xml']);
  await hit('open saved comment threads', '.document-reading-controls ' + button('批注窗格'));
  await hit('show resolved and open native threads', '.word-comments ' + button('全部'));
  await hit('locate exact reopened cross-paragraph range', '[data-word-comment-locate="7"]');
  await until(() => evaluate(`Boolean(document.querySelector('[data-word-comment-thread="7"][data-word-comment-active="true"]'))`), 'activate the reopened comment range');
  const highlights = await evaluate(`Array.from(CSS.highlights.get('word-comment-selected') || [], mark => {
    const range = document.createRange();
    range.setStart(mark.startContainer, mark.startOffset); range.setEnd(mark.endContainer, mark.endOffset);
    return range.toString();
  })`);
  assert.deepEqual(highlights, ['confirm the guard lock', 'before applying power']);
  const pane = await evaluate(ui('.word-comments') + '.innerText');
  assert.ok(pane.includes('Dara Voss') && pane.includes('Miles Hart') && pane.includes('Asha Reed'));
  const threads = (await currentWord()).comments;
  assert.equal(threads.find(item => item.id === '43').replyToCommentId, '42');
  assert.equal(threads.find(item => item.id === '7').resolved, true);
  passed('DOCX-P113', 'DOCX-P233', 'DOCX-P235', 'DOCX-P236');
  await toggleMax(false);
  await resize(1280, 900);
}
