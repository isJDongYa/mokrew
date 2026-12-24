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
import {clickWordRibbon} from './docx-ribbon-controls.mjs';
import assert from 'node:assert/strict';
import { copyFileSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync } from 'fflate';

const reader = 'docx-42-northbank-inspection-reader.docx';
const long = 'docx-32-river-gate-asset-register.docx';
const picture = 'docx-23-valve-marker-pictures.docx';
const tables = 'docx-21-valve-handover-table-layout.docx';
export const readerFixtures = [reader, long, picture, tables];
const paper = (index = 1) => '.document-body .office-page[data-document-page="' + index + '"]';
const paragraph = index => '.document-body [data-paragraph="word:para:' + String(4200 + index).padStart(8, '0') + '"]';
const reading = '.document-reading-controls:not([hidden])';
const ribbon = '.document-ribbon:not([hidden])';
const statusBar = '.document-toolbar:not([hidden])';
const readPage = reading + ' .page-controls input[type=number]';
const editPage = ribbon + ' .page-controls input[type=number]';
const search = reading + ' input[type=search]';
const mode = label => 'button.document-mode[aria-label="' + label + '"]';
const wordCount = '.document-pane .word-count-status:not([hidden])';
const wordPage = '.document-pane .word-page-status:not([hidden])';
const wordDirty = '.document-pane .word-dirty-status:not([hidden])';
const button = (label, prefix = ribbon) => prefix + ' button[aria-label="' + label + '"]';
const tab = label => ribbon + ' button[role=tab][aria-label="' + label + '"]';

export async function checkDocxReader({ openOffice, reopenSavedOffice, saveDocument, activeDocument, host, evaluate, until, shot,
  passed, hit, click, pressEnter, valueOf, mouseClick, toggleMax, resize, call, ui, project, savedChecklistSamples }) {
  const query = value => 'document.querySelector(' + JSON.stringify(value) + ')';
  async function wait(selector, label) { await until(() => evaluate('Boolean(' + query(selector) + ')'), label); }
  async function frame() { await evaluate('new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(() => resolve(true))))'); }
  const pageValue = () => evaluate(query(readPage) + '?.value');
  async function jump(control, index) {
    if (control === editPage && !await evaluate('Boolean(' + query(control) + ')')) await click(tab('视图'));
    await wait(control, 'Word page navigation is available');
    await valueOf(control, String(index));
    await until(() => evaluate(query(control) + '?.value === ' + JSON.stringify(String(index))), 'Word jumps to page ' + index);
    await frame();
  }
  async function select(selector, start, end) {
    await evaluate(`(() => {
      const p = ${query(selector)};
      p.scrollIntoView({ block: 'center' });
      const node = p.firstElementChild?.firstChild;
      if (!(node instanceof Text)) throw Error('Expected a Word text run');
      getSelection().setBaseAndExtent(node, ${start}, node, ${end});
      p.dispatchEvent(new PointerEvent('pointerup', {bubbles:true, button:0}));
    })()`);
    await frame();
  }
  async function pointer(start, end, steps = 4) {
    await call('Input.dispatchMouseEvent', { type: 'mouseMoved', ...start });
    await call('Input.dispatchMouseEvent', { type: 'mousePressed', ...start, button: 'left', buttons: 1, clickCount: 1 });
    for (let index = 1; index <= steps; index++) {
      await call('Input.dispatchMouseEvent', { type: 'mouseMoved', x: start.x + (end.x - start.x) * index / steps,
        y: start.y + (end.y - start.y) * index / steps, button: 'left', buttons: 1 });
    }
    await call('Input.dispatchMouseEvent', { type: 'mouseReleased', ...end, button: 'left', clickCount: 1 });
  }
  async function key(key, modifiers = 0) {
    const codes = { ArrowLeft: 37, ArrowRight: 39, ArrowDown: 40, Enter: 13, Tab: 9, Escape: 27, F2: 113 };
    await call('Input.dispatchKeyEvent', { type: 'keyDown', key, code: key, modifiers, windowsVirtualKeyCode: codes[key] });
    await call('Input.dispatchKeyEvent', { type: 'keyUp', key, code: key, modifiers, windowsVirtualKeyCode: codes[key] });
  }
  async function enterEdit() {
    if (await evaluate('Boolean(' + query(mode('编辑')) + ')')) await hit('enter editable Word view', mode('编辑'));
    await wait(ribbon, 'Word edit ribbon available');
  }
  async function returnToReader() {
    await hit('return to the Word reading view', mode('只读'));
    await wait(reading, 'Word reading tools available');
  }
  async function saveReadingSample(name, surface) {
    await enterEdit();
    const id = await activeDocument();
    const view = await host.runtime.dispatch('document.preview', { id });
    const first = view.content.word.blocks.find(block => block.type === 'paragraph' && /^[\p{L}\p{N}]/u.test(block.text));
    assert.ok(first, name + ' has a visible source paragraph on its first page');
    await host.runtime.dispatch('document.command', {
      id,
      command: { kind: 'word.setRunFormat', paragraphId: first.id, startOffset: 0, endOffset: 1, format: { color: '#2468ac' } },
    });
    await saveDocument();
    await reopenSavedOffice(name, surface);
    const firstParagraph = paper(1) + ' [data-paragraph=' + JSON.stringify(first.id) + ']';
    await until(() => evaluate(`[...${query(firstParagraph)}?.querySelectorAll('span') ?? []]
      .some(span => span.textContent === ${JSON.stringify(first.text[0])} && getComputedStyle(span).color === 'rgb(36, 104, 172)')`),
    'reopened Word paper paints the saved AST color on only the selected character');
    if (savedChecklistSamples) copyFileSync(join(project, name), join(savedChecklistSamples, name));
  }
  async function checkReaderControls() {
    const visiblePapers = () => evaluate(`Array.from(document.querySelectorAll('[data-word-pages] > .office-page:not([hidden]), [data-word-pages] > .document-spread:not([hidden]) > .office-page:not([hidden])'), node => Number(node.dataset.documentPage))`);
    await click(button('连续查看', reading));
    assert.deepEqual(await visiblePapers(), [1, 2, 3, 4]);
    await jump(readPage, 4);
    assert.equal(await pageValue(), '4');
    await click(button('单页查看', reading));
    assert.deepEqual(await visiblePapers(), [4]);
    await click(button('上一页', reading));
    assert.deepEqual(await visiblePapers(), [3]);
    await click(button('下一页', reading));
    assert.deepEqual(await visiblePapers(), [4]);
    await jump(readPage, 1);
    await jump(readPage, 4);
    assert.deepEqual(await visiblePapers(), [4]);
    await until(() => evaluate(query(paper(4)) + '?.innerText.includes("Reserved for an inspector")'),
      'the direct page entry displays the final source paragraph');
    assert.equal(await evaluate(query(wordPage) + '.innerText'), '第 4 / 4');
    await shot('docx-42-reopened-reader-final-page');
    passed('DOCX-R001', 'DOCX-R002', 'DOCX-R006', 'DOCX-U002', 'DOCX-U003', 'DOCX-U005', 'DOCX-U006', 'DOCX-V103');

    await click(button('对页', reading));
    await jump(readPage, 1);
    if (await evaluate(query(button('独立封面', reading)) + '?.getAttribute("aria-pressed") === "true"')) {
      await click(button('独立封面', reading));
    }
    assert.deepEqual(await visiblePapers(), [1, 2]);
    assert.ok(await evaluate(query(paper(1)) + '.getBoundingClientRect().left < ' + query(paper(2)) + '.getBoundingClientRect().left'));
    await click(button('独立封面', reading));
    assert.deepEqual(await visiblePapers(), [1]);
    await click(button('下一页', reading));
    assert.deepEqual(await visiblePapers(), [2, 3]);
    await shot('docx-42-reopened-facing-pages');
    await jump(readPage, 1);
    await click(button('独立封面', reading));
    await click(button('连续查看', reading));
    passed('DOCX-R003', 'DOCX-R004');

    const viewport = query('.document-body');
    const page = query(paper(1));
    const zoom = reading + ' input[data-zoom]';
    const scale = () => evaluate(page + '.getBoundingClientRect().width / ' + page + '.offsetWidth');
    await click(button('适应宽度', reading));
    const dimensions = await evaluate(`(() => {
      const root = ${viewport}, rect = ${page}.getBoundingClientRect(), css = getComputedStyle(root);
      return [rect.width, root.clientWidth - parseFloat(css.paddingLeft) - parseFloat(css.paddingRight)];
    })()`);
    assert.ok(Math.abs(dimensions[0] - dimensions[1]) < 2, JSON.stringify(dimensions));
    await click(button('适应整页', reading));
    assert.ok(await evaluate(`(() => {
      const root = ${viewport}, rect = ${page}.getBoundingClientRect(), css = getComputedStyle(root);
      return rect.height <= root.clientHeight - parseFloat(css.paddingTop) - parseFloat(css.paddingBottom) + 2;
    })()`));
    await click(button('原始大小', reading));
    assert.ok(Math.abs(await scale() - 1) < .01);
    await valueOf(zoom, '137');
    assert.equal(await evaluate(query(zoom) + '.value'), '137%');
    assert.ok(Math.abs(await scale() - 1.37) < .01);
    await click(button('原始大小', reading));
    passed('DOCX-R008', 'DOCX-R009', 'DOCX-R010', 'DOCX-R011', 'DOCX-U004');

    await click(button('文档导航', reading));
    await hit('show Word heading navigation', '.word-navigation-tabs button[aria-label=标题]');
    await hit('jump to the native third-page heading', '[data-word-heading="word:para:00004215"]');
    await until(() => evaluate(query(readPage) + '?.value === "3"'), 'the Word heading navigator selects the exact physical page');
    assert.ok(await evaluate(`(() => {
      const heading = ${query(paragraph(15))}.getBoundingClientRect(), root = ${viewport}.getBoundingClientRect();
      return heading.top >= root.top && heading.bottom <= root.bottom;
    })()`));
    await click(button('文档导航', reading));
    await jump(readPage, 1);
    passed('DOCX-R014');
  }
  const xy = selector => evaluate(`(() => {
    const node = ${query(selector)}, bounds = node.getBoundingClientRect();
    return {x: (bounds.left + bounds.right) / 2, y: (bounds.top + bounds.bottom) / 2};
  })()`);

  await resize(1536, 960);
  await openOffice(reader, paper(4));
  const baseBytes = readFileSync(join(project, reader));
  const sourceId = await activeDocument();
  const sourceStatus = await host.runtime.dispatch('document.status', { id: sourceId });
  const activeTab = '.tab[data-active=true] button.title[aria-label=' + JSON.stringify(reader) + ']';
  assert.equal(await evaluate(query(statusBar + ' .editor-status .document-format') + '?.textContent'), 'DOCX');
  assert.ok(await evaluate(`(() => {
    const footer = ${query(statusBar)}, format = footer.querySelector('.document-format');
    const edit = footer.querySelector('.editor-tools ' + ${JSON.stringify(mode('编辑'))});
    return Boolean(edit?.querySelector('.icon')) && format.getBoundingClientRect().right < edit.getBoundingClientRect().left;
  })()`), 'the file format sits to the left of the edit icon in the document footer');
  await until(() => evaluate(query(wordPage) + '?.innerText === "第 1 / 4"'), 'physical Word page appears in the status bar');
  assert.match(await evaluate(query(wordCount) + '.innerText'), /^正文词数 [1-9][0-9]+$/u);
  assert.equal(await evaluate(query(paper(1)) + '.style.backgroundColor'), 'rgb(247, 249, 243)');
  await click(button('护眼色', reading));
  assert.deepEqual(await evaluate(`[getComputedStyle(${query(paper(1))}).backgroundColor,${query(paper(1))}.style.backgroundColor]`),
    ['rgb(247, 249, 243)', 'rgb(247, 249, 243)'], 'warm reading tone preserves the authored page background');
  await click(button('护眼色', reading));
  assert.equal(await evaluate(`getComputedStyle(${query(paper(1))}).backgroundColor`), 'rgb(247, 249, 243)');
  const previousTheme = await evaluate('document.documentElement.dataset.theme');
  await evaluate('document.documentElement.dataset.theme = "dark"');
  assert.equal(await evaluate(`getComputedStyle(${query(paper(1))}).backgroundColor`), 'rgb(247, 249, 243)');
  await shot('docx-42-dark-paper');
  await evaluate('document.documentElement.dataset.theme = ' + JSON.stringify(previousTheme));
  passed('DOCX-R026', 'DOCX-E037', 'DOCX-E038', 'DOCX-V095');

  await click(button('文档导航', reading));
  await hit('show docx thumbnail navigation', '.word-navigation-tabs button[aria-label=缩略图]');
  const thumb = '.word-reader-thumbnails [data-word-reader-thumbnail="3"]';
  await wait(thumb + ' .office-page', 'actual third paper thumbnail paints authored Word content');
  assert.match(await evaluate(query(thumb) + '.textContent'), /Spillway discharge results/u);
  await mouseClick(thumb);
  await until(() => evaluate(query(readPage) + '?.value === "3" && ' + query(thumb) + '?.getAttribute("aria-current") === "page"'),
    'selecting the actual thumbnail activates the third page');
  await click(button('文档导航', reading));
  passed('DOCX-R015');

  await click(button('大纲视图', reading));
  const parent = 'details[data-word-outline-heading="word:para:00004203"]';
  const child = 'details[data-word-outline-heading="word:para:00004205"]';
  await wait(parent + ' ' + child, 'the level-2 gate heading is nested under its level-1 chapter');
  assert.equal(await evaluate(query(child) + '.open'), false, 'authored collapsed flag is reflected in the Outline UI');
  assert.equal(await evaluate(query(paragraph(6)) + '.getBoundingClientRect().height'), 0);
  await click(child + ' summary');
  await until(() => evaluate(query(paragraph(6)) + '.getBoundingClientRect().height > 0'), 'expanding the authored outline displays its body');
  await click(parent + ' summary');
  assert.equal(await evaluate(query(paragraph(6)) + '.getBoundingClientRect().height'), 0);
  assert.ok(await evaluate(query(paragraph(9)) + '.getBoundingClientRect().height > 0'), 'closing a chapter does not hide its sibling');
  await pressEnter(search, 'Selected range witness');
  await until(() => evaluate(query(parent) + '.open && getSelection().toString()==="Selected range witness"'), 'search can reveal a folded outline heading');
  await shot('docx-42-outline');
  await click(button('大纲视图', reading));
  await wait(paper(1), 'page flow returns after outline reading');
  assert.equal(await evaluate('getSelection().toString()'), 'Selected range witness');
  assert.equal(await evaluate(query(button('大纲视图', reading)) + '.getAttribute("aria-pressed")'), 'false');
  assert.equal(await evaluate(query(paragraph(8)) + '.querySelector("span[hidden]").textContent.trim()'), 'Unsealed draft note');
  assert.doesNotMatch(await evaluate(query(paragraph(8)) + '.innerText'), /Unsealed draft note/u);
  passed('DOCX-R024', 'DOCX-P098');

  await click(button('网页布局', reading));
  const web = '.document-body article[data-word-layout=web]';
  await wait(web + ' ' + paragraph(20).replace('.document-body ', ''), 'final native paragraph is present in web layout');
  assert.equal(await evaluate('getSelection().toString()'), 'Selected range witness');
  assert.equal(await evaluate(query(button('网页布局', reading)) + '.getAttribute("aria-pressed")'), 'true');
  assert.equal(await evaluate('document.querySelector(".document-body").isContentEditable'), false);
  assert.equal(await evaluate(`Math.abs(${query(web)}.getBoundingClientRect().width -
    (${query('.document-body')}.clientWidth - 2 * parseFloat(getComputedStyle(${query('.document-body')}).paddingInlineStart))) < 4`), true);
  const wide = await evaluate(query(web) + '.clientWidth');
  await resize(760, 880);
  await until(() => evaluate(query(web) + '.clientWidth < ' + (wide - 300)), 'web layout reflows to the actual viewport width');
  await shot('docx-42-web-layout');
  await resize(1536, 960);
  await frame();
  await click(button('网页布局', reading));
  await wait(paper(1), 'return from web layout to fixed paper geometry');
  passed('DOCX-R025', 'DOCX-013-reader-layout-selection-and-focus');

  await click(button('单页查看', reading));
  await jump(readPage, 1);
  await wait(search, 'the read-only toolbar exposes its search field');
  await evaluate(query(search) + '.focus()');
  assert.equal(await evaluate('document.activeElement === ' + query(search)), true);
  await pressEnter(search, 'Valve readback');
  await until(() => evaluate(`(() => {
    const range = [...(CSS.highlights.get('echo-word-find') ?? [])][0];
    return ${query(readPage)}?.value === '2' && range?.toString() === 'Valve readback' &&
      range.startContainer !== range.endContainer && range.getClientRects().length >= 3;
  })()`), 'document search highlights one complete range across three distinct formatted runs');
  passed('DOCX-R020', 'DOCX-U001');
  const anchored = await pageValue();
  await click(button('连续查看', reading));
  await frame();
  assert.equal(await pageValue(), anchored);
  assert.equal(await evaluate('getSelection().toString()'), 'Valve readback');
  passed('DOCX-R012', 'DOCX-V113');

  const nativeCopy = (first, last) => evaluate(`(() => {
    const from=${query(first)}, to=${query(last)};
    const a=document.createTreeWalker(from,NodeFilter.SHOW_TEXT), b=document.createTreeWalker(to,NodeFilter.SHOW_TEXT);
    const start=a.nextNode(); let end=b.nextNode(), node;
    while ((node=b.nextNode())) if (!node.parentElement.closest('[hidden]')) end=node;
    document.querySelector('.document-body').focus({preventScroll: true});
    getSelection().setBaseAndExtent(start,0,end,end.length);
    let result;
    function capture(event) {
      result = [event.isTrusted, event.defaultPrevented, event.clipboardData.getData('text/plain')];
    }
    document.addEventListener('copy', capture, {once:true});
    document.execCommand('copy');
    document.removeEventListener('copy', capture);
    return result;
  })()`);
  assert.deepEqual(await nativeCopy(paragraph(8), paragraph(9)), [true, true, 'End of page one\nWest channel procedure']);
  assert.deepEqual(await nativeCopy(paragraph(13), paragraph(13)), [true, true, 'مضخة 17 جاهزة Echo قبل الإغلاق']);
  passed('DOCX-R021', 'DOCX-R022');

  await jump(readPage, 3);
  const japaneseLines = await evaluate(`(() => {
    const p=${query(paragraph(16))}, walker=document.createTreeWalker(p,NodeFilter.SHOW_TEXT);
    const lines = new Map(), range=document.createRange();
    for(let node=walker.nextNode();node;node=walker.nextNode()) {
      for(let i=0;i<node.length;i++) {
        range.setStart(node,i); range.setEnd(node,i+1);
        const y=Math.round(range.getBoundingClientRect().top);
        lines.set(y,(lines.get(y)||'')+node.data[i]);
      }
    }
    return {rule:getComputedStyle(p).lineBreak, lang:p.lang, lines:[...lines.values()]};
  })()`);
  assert.equal(japaneseLines.rule, 'strict');
  assert.equal(japaneseLines.lang, 'ja-JP');
  assert.ok(japaneseLines.lines.length > 3);
  assert.ok(japaneseLines.lines.every(line => !/^[）、。]/u.test(line) && !line.endsWith('（')), JSON.stringify(japaneseLines));
  await shot('docx-42-cjk-line-wrap');
  passed('DOCX-R032');

  await jump(readPage, 2);
  await hit('edit from the right end of the document footer', statusBar + ' .editor-tools ' + mode('编辑'));
  await wait(ribbon, 'the native edit workbench replaces the reading toolbar');
  assert.equal(await activeDocument(), sourceId);
  await wait(activeTab, 'the original file tab remains active in edit mode');
  await hit('open the native Insert ribbon', tab('插入'));
  await wait(button('插入段落'), 'Insert activates its own controls');
  assert.equal(await evaluate(query(tab('插入')) + '?.getAttribute("aria-selected")'), 'true');
  await jump(editPage, 3);
  await returnToReader();
  assert.equal(await activeDocument(), sourceId);
  await wait(activeTab, 'the original file tab remains active in read mode');
  await until(() => evaluate(query(readPage) + '?.value === "2"'), 'reading returns to the pre-edit paper anchor');
  assert.equal(await evaluate(`Object.keys(localStorage).some(key => key.endsWith(${JSON.stringify(':document-word-page:' + sourceId)})
    && localStorage.getItem(key) === '2')`), true);
  assert.deepEqual(readFileSync(join(project, reader)), baseBytes);
  const afterViewport = await host.runtime.dispatch('document.status', { id: sourceId });
  assert.equal(afterViewport.cursor, sourceStatus.cursor);
  assert.equal(afterViewport.version, sourceStatus.version);
  assert.equal(afterViewport.dirty, false);
  await shot('docx-42-reader-viewport-restored');
  passed('DOCX-A011', 'DOCX-U007', 'DOCX-U008', 'DOCX-U009', 'DOCX-U012', 'DOCX-E001', 'DOCX-E005');

  await jump(readPage, 1);
  await select(paragraph(6), 0, 8);
  await evaluate(query(paragraph(6)) + '.focus({preventScroll:true})');
  await key('F2');
  await evaluate(`(() => {
    const data = new DataTransfer();
    data.setData('text/plain', 'This text must never be written into the reader.');
    ${query(paragraph(6))}.dispatchEvent(new ClipboardEvent('paste', { bubbles:true, cancelable:true, clipboardData:data }));
  })()`);
  await frame();
  assert.equal(await evaluate('Boolean(' + query(ribbon + ', .document-body .document-inline-input') + ')'), false);
  assert.doesNotMatch(await evaluate(query(paper(1)) + '.innerText'), /This text must never be written/u);
  assert.equal((await host.runtime.dispatch('document.status', { id: sourceId })).revision, afterViewport.revision);
  await assert.rejects(host.runtime.dispatch('document.command', { id: sourceId, command: {
    kind:'word.setRunFormat', paragraphId:'word:para:00004206', startOffset:0, endOffset:8, format:{ italic:true },
  } }), /文档处于只读模式/u);
  passed('DOCX-E019');
  await jump(readPage, 1);
  await enterEdit();
  await select(paragraph(6), 0, 8);
  await returnToReader();
  await enterEdit();
  await until(() => evaluate(`getSelection().toString() === 'Selected' && ${query(paragraph(6))}.classList.contains('office-active-object')`),
    'reader/editor switch restores the native Word range in the browser');
  passed('DOCX-E002', 'DOCX-E003');

  await click(tab('视图'));
  await hit('show Word formatting marks', button('显示格式标记'));
  await jump(editPage, 2);
  // The DOCX editor now paints nonprinting marks on a viewport overlay.
  const marks = () => evaluate('[...document.querySelectorAll(".word-format-mark")].filter(m=>m.getClientRects().length).map(m=>m.dataset.wordFormatMark+" "+m.textContent)');
  await evaluate(`${query(paragraph(12))}.scrollIntoView({block:"center"})`);
  await until(async()=>{const shown=await marks();return ['paragraph ¶','tab →','soft ↵'].every(s=>shown.includes(s))},'visible paragraph, tab, and soft break markers');
  await returnToReader();
  await until(async()=>!(await marks()).length,'no formatting marks in reader');
  passed('DOCX-E034', 'DOCX-R023');

  await enterEdit();
  await jump(editPage, 1);
  await select(paragraph(6), 0, 8);
  await click(tab('视图'));
  await hit('show Word properties pane', button('属性窗格'));
  await wait('.office-pane-grip:not([hidden])', 'editable properties grip');
  const paintWidth = await evaluate(query('.document-body') + '.clientWidth');
  const grip = await xy('.office-pane-grip:not([hidden])');
  await pointer(grip, {x: grip.x - 80, y: grip.y});
  await until(() => evaluate(query('.document-body') + '.clientWidth < ' + (paintWidth - 66)), 'dragged properties pane takes genuine width from the document viewport');
  await click('.office-properties:not([hidden]) .office-side-title button');
  assert.equal(await evaluate(query(paragraph(6)) + '.classList.contains("office-active-object")'), true);
  passed('DOCX-E009', 'DOCX-E010');

  await click(tab('视图'));
  await evaluate(query(button('导航窗格')) + '.dispatchEvent(new MouseEvent("contextmenu",{bubbles:true,cancelable:true}))');
  await hit('pin the Word navigation command', '[role=menuitem][aria-label="固定到快捷工具栏"]');
  const pinned = '.office-pinned-actions button[aria-label="导航窗格"]';
  await wait(pinned, 'command has a quick access button');
  await click(pinned);
  await wait('.office-nav:not([hidden])', 'pinned command performs the selected ribbon action');
  await click(pinned);
  await hit('find native ribbon command', button('查找命令'));
  const commandSearch = '.office-command-search input[type=search]';
  await evaluate(`(() => { const input=${query(commandSearch)}; input.value='标尺'; input.dispatchEvent(new Event('input',{bubbles:true})); })()`);
  await pressEnter(commandSearch, '标尺');
  await wait('.word-ruler-x:not([hidden])', 'command search executes the actual ruler action');
  await wait('.word-ruler-y:not([hidden])', 'vertical ruler follows the selected Word page');
  const rulers = await evaluate(`['.word-ruler-x','.word-ruler-y'].map(selector => {
    const ruler=document.querySelector(selector);
    const ticks=[...ruler.querySelectorAll('[data-word-tick=cm]')];
    const distances=ticks.slice(0,3).map(node=>parseFloat(node.style.getPropertyValue('--word-tick-position')));
    return {values:ticks.map(node=>Number(node.innerText)),distances};
  })`);
  assert.deepEqual(rulers.map(ticks => ticks.values.slice(0,3)), [[0,1,2],[0,1,2]]);
  for (const ruler of rulers) assert.ok(Math.abs(ruler.distances[2]-2*ruler.distances[1])<.01&&ruler.distances[1]>0);
  passed('DOCX-E004', 'DOCX-E013', 'DOCX-E032');

  const saveButton = '.office-quick-actions button[aria-label="保存"]';
  await call('Input.dispatchMouseEvent', { type: 'mouseMoved', ...await xy(saveButton) });
  await until(() => evaluate(`/⌘S|Ctrl\\+S/u.test(${query('[role=tooltip]')}?.innerText || '')`), 'the displayed save tooltip includes its platform shortcut');
  passed('DOCX-E012');
  await evaluate(query(tab('视图')) + '.focus()');
  await key('ArrowLeft');
  assert.equal(await evaluate('document.activeElement.getAttribute("role")'), 'tab');
  assert.notEqual(await evaluate('document.activeElement.getAttribute("aria-label")'), '视图');
  await key('Tab');
  assert.ok(await evaluate('document.activeElement.closest(".document-ribbon") && document.activeElement.matches(":is(button, input, select):not(:disabled)")'));
  passed('DOCX-E014');

  await click(tab('视图'));
  await jump(editPage, 2);
  await select(paragraph(11), 0, 8);
  const relativeTop = () => evaluate(query(paragraph(11)) + '.getBoundingClientRect().top - ' + query('.document-body') + '.getBoundingClientRect().top');
  const beforeFold = await relativeTop();
  await hit('fold Word ribbon', button('折叠功能区'));
  await frame();
  assert.ok(Math.abs(await relativeTop() - beforeFold) < 3);
  await hit('expand Word ribbon', button('展开功能区'));
  passed('DOCX-E008');

  await click(tab('开始'));
  await resize(460, 880);
  await frame();
  await clickWordRibbon({evaluate,mouseClick,until},'button[aria-label="查找"]');
  await wait('.word-advanced-find[open] input[aria-label="查找内容"]', 'the narrow ribbon opens the same find and replace dialog');
  await key('Escape');
  await resize(1536, 960);
  await frame();
  passed('DOCX-E007', 'DOCX-V094');

  await jump(editPage, 1);
  await select(paragraph(6), 0, 8);
  const indent = '.word-indent-handle:not([hidden])';
  await wait(indent, 'selected body paragraph offers a first-line indentation slider');
  const start = await xy(indent);
  const scale = await evaluate(query(paper(1)) + '.getBoundingClientRect().width / ' + query(paper(1)) + '.offsetWidth');
  await pointer(start, {x: start.x + 48 * scale, y: start.y});
  await until(() => evaluate(query(paragraph(6)) + '?.style.textIndent === "36pt"'), 'ruler drag writes 36 native points on the selected paragraph');
  await wait(wordDirty, 'unsaved Word edit is shown in status');
  assert.equal(await evaluate(query(wordDirty) + '.textContent'), '未保存');
  assert.equal((await host.runtime.dispatch('document.status', { id: await activeDocument() })).dirty, true);
  await select(paragraph(7), 0, 4);
  await hit('edit the selected text language from the status bar', 'button.word-proofing-status:not(:disabled)');
  await evaluate(`(() => {
    const form = document.querySelector('.form-popover form');
    form.querySelector('input[aria-label="语言标签"]').value = 'fr-ca';
    form.requestSubmit();
  })()`);
  await until(() => evaluate(query(paragraph(7) + ' span[lang=fr-CA]') + '?.textContent === "This"'),
    'proofing language is normalized and applies only to the selected native run');
  await shot('docx-42-edit-ruler');
  await saveDocument();
  assert.equal(await evaluate('Boolean(' + query(wordDirty) + ')'), false);
  await reopenSavedOffice(reader, paper(4));
  await wait(paragraph(6), 'reopened paragraph location');
  assert.equal(await evaluate(query(paragraph(6)) + '.style.textIndent'), '36pt');
  const savedParts = unzipSync(readFileSync(join(project, reader)));
  const xml = Buffer.from(savedParts['word/document.xml']).toString();
  assert.match(xml, /<w:p(?=[^>]*w14:paraId="00004206")[^>]*>\s*<w:pPr>[\s\S]*?<w:ind[^>]*w:firstLine="720"/u);
  assert.match(xml, /<w15:collapsed\b/u);
  assert.match(xml, /<w:vanish\b/u);
  assert.match(xml, /<w:background[^>]*w:color="F7F9F3"/u);
  assert.match(xml, /<w:lang[^>]*w:val="fr-CA"/u);
  assert.equal(await evaluate(query(paragraph(7) + ' span[lang=fr-CA]') + '.textContent'), 'This');
  assert.equal(await evaluate('getComputedStyle(' + query(paper(1)) + ').backgroundColor'), 'rgb(247, 249, 243)');
  assert.doesNotMatch(await evaluate(query(paragraph(8)) + '.innerText'), /Unsealed draft note/u);
  await click(button('大纲视图', reading));
  await wait(parent + ' ' + child, 'reopened Word retains its authored outline levels');
  assert.equal(await evaluate(query(child) + '.open'), false);
  await shot('docx-42-reopened-outline');
  await click(button('大纲视图', reading));
  await wait(paper(1), 'reopened Word returns to paginated reading');
  if (savedChecklistSamples) copyFileSync(join(project, reader), join(savedChecklistSamples, 'docx-reader-layout-saved.docx'));
  passed('DOCX-E033', 'DOCX-E011', 'DOCX-E039', 'DOCX-V093');
  await checkReaderControls();

  await enterEdit();
  await jump(editPage, 1);
  const caretClick = await evaluate(`(() => {
    const paragraph = ${query(paragraph(6))};
    paragraph.scrollIntoView({block:'center'});
    const range = document.createRange(), node = paragraph.firstElementChild.firstChild;
    range.setStart(node,9); range.collapse(true);
    const bounds = range.getBoundingClientRect();
    return {x: bounds.left, y: bounds.top + bounds.height/2};
  })()`);
  await pointer(caretClick, caretClick, 0);
  await key('F2');
  const textInput = paragraph(6) + ' textarea.document-inline-input';
  await wait(textInput, 'clicked Word paragraph opens its inline native editing surface with F2');
  const caret = await evaluate(query(textInput) + '.selectionStart');
  assert.equal(caret, 9);
  await key('ArrowRight', 8);
  assert.deepEqual(await evaluate(`[${query(textInput)}.selectionStart,${query(textInput)}.selectionEnd]`), [9,10]);
  await key('Escape');
  passed('DOCX-E041', 'DOCX-E042');

  await toggleMax(false);
  await openOffice(long, paper(123));
  await saveReadingSample(long, paper(123));
  await evaluate(`(() => {
    const delegate = window.fetch.bind(window);
    window.__echoDocxReaderRestore = () => { window.fetch = delegate };
    window.__echoDocxReaderAssets = { waiting: 0, aborted: 0 };
    window.fetch = (url, init) => {
      const data = typeof init?.body === 'string' && init.body.startsWith('{') ? JSON.parse(init.body) : undefined;
      if (data?.action === 'document.resource' && data.args.resource === 'word/media/image62.png') {
        window.__echoDocxReaderAssets.waiting++;
        return new Promise((resolve,reject) => {
          init.signal.addEventListener('abort',()=> {
            window.__echoDocxReaderAssets.aborted++;
            reject(init.signal.reason);
          },{once:true});
        });
      }
      return delegate(url,init);
    };
  })()`);
  await until(() => evaluate(`Math.abs(${query(paper(62))}.getBoundingClientRect().width - ${query(paper(62))}.offsetWidth) < 1`),
    'full-width Word document has finished fitting its physical paper');
  await frame();
  const firstExtent = await evaluate(`[${query('.document-body')}.scrollHeight,${query(paper(62))}.getBoundingClientRect().height]`);
  assert.equal(await evaluate('Boolean(' + query(paper(62) + ' p[data-paragraph]') + ')'), false);
  await jump(readPage, 62);
  await until(() => evaluate('window.__echoDocxReaderAssets.waiting === 1'), 'middle paper resource request stays pending');
  assert.equal(await evaluate(query(paper(62)) + '.getBoundingClientRect().height'), firstExtent[1]);
  await jump(readPage, 123);
  await until(() => evaluate(`window.__echoDocxReaderAssets.aborted === 1 && !${query(paper(62) + ' p[data-paragraph]')}
    && ${query(paper(123) + ' img[src]')}?.naturalWidth > 0`), 'obsolete Word resource is canceled and only the selected late page paints');
  assert.equal(await evaluate(query('.document-body') + '.scrollHeight'), firstExtent[0]);
  assert.equal(await evaluate(query(paper(123)) + '.dataset.pageLabel'), '1241');
  assert.equal(await evaluate(query(reading + ' .word-page-label:not([hidden])') + '.textContent'), '1241');
  await jump(readPage, 1);
  assert.equal(await evaluate('Boolean(' + query(paper(123) + ' p[data-paragraph]') + ')'), false);
  await pressEnter(search, 'End of register record RG-123');
  await until(() => evaluate(query(readPage) + '?.value === "123" && getSelection().toString() === "End of register record RG-123"'),
    'full-text search reveals an unmounted paper without losing its live range');
  await evaluate('window.__echoDocxReaderRestore(); delete window.__echoDocxReaderRestore;');
  await shot('docx-32-reopened-terminal-page');
  passed('DOCX-R007', 'DOCX-R019', 'DOCX-R027', 'DOCX-R028', 'DOCX-R075', 'DOCX-V104');
  await toggleMax(false);

  await openOffice('docx-02-mixed-sections.docx', paper(3));
  await saveReadingSample('docx-02-mixed-sections.docx', paper(3));
  const geometry = await evaluate(`[...document.querySelectorAll('.document-body .office-page[data-document-page]')].map(p=>([parseFloat(p.style.inlineSize),parseFloat(p.style.minBlockSize)]))`);
  assert.ok(geometry[0][0] < geometry[0][1]);
  const landscape = geometry.findIndex(([width,height]) => width > height);
  assert.ok(landscape > 0 && geometry[landscape][0] > geometry[landscape - 1][0]);
  assert.ok(geometry.slice(landscape + 1).some(([width,height]) => height > width));
  await jump(readPage, landscape + 1);
  await shot('docx-02-reopened-mixed-sections');
  passed('DOCX-R005', 'DOCX-V105');
  await toggleMax(false);

  await openOffice(tables, paper(2));
  await saveReadingSample(tables, paper(2));
  const repeated = await evaluate(`[...document.querySelectorAll('.document-body [data-word-repeated-header]')].map(row=>[row.closest('[data-document-page]').dataset.documentPage,row.textContent])`);
  const initialHeaders = await evaluate(`[...document.querySelectorAll('.document-body [data-word-repeat-header]:not([data-word-repeated-header])')].map(row=>row.textContent)`);
  assert.ok(repeated.some(([page,text]) => Number(page) > 1 && initialHeaders.includes(text)), JSON.stringify(repeated));
  await enterEdit();
  const cellSelectors = await evaluate(`[...document.querySelectorAll('.document-body [data-word-table]')][0].rows[0].cells.length`);
  assert.ok(cellSelectors > 1);
  const cells = await evaluate(`[...document.querySelectorAll('.document-body [data-word-table]')][0].rows[0] && [...[...document.querySelectorAll('.document-body [data-word-table]')][0].rows[0].cells].slice(0,2).map(cell=>cell.dataset.wordCell)`);
  const cell = id => '.document-body [data-word-cell="' + id + '"]';
  const caretCell = () => evaluate(`(() => {
    const selection = getSelection();
    const owner = selection?.focusNode;
    if (!selection?.isCollapsed || !document.activeElement?.matches('.document-body')) return;
    return (owner instanceof Element ? owner : owner?.parentElement)?.closest('[data-word-cell]')?.dataset.wordCell;
  })()`);
  await evaluate(`${query(cell(cells[0]))}.scrollIntoView({block:'center'})`);
  await frame();
  await mouseClick(cell(cells[0])+' [data-inline-editable]');
  await until(async () => await caretCell() === cells[0], 'click sets the editing caret in the first table cell');
  await key('Tab');
  await until(async () => await caretCell() === cells[1], 'Tab places the caret in the next cell');
  await key('Tab',8);
  await until(async () => await caretCell() === cells[0], 'Shift+Tab returns to the previous cell');
  await jump(editPage, 2);
  await shot('docx-21-reopened-table-header');
  passed('DOCX-R050', 'DOCX-R412', 'DOCX-V108', 'DOCX-E045');
  await returnToReader();
  await toggleMax(false);

  await openOffice(picture, paper(1) + ' [data-word-picture]');
  await saveReadingSample(picture, paper(1) + ' [data-word-picture]');
  await enterEdit();
  const pictureFrame = paper(1) + ' [data-word-picture][tabindex="0"]';
  await wait(pictureFrame, 'editable Word picture is exposed as a keyboard focus target');
  await frame();
  await evaluate(`(() => {
    const picture = ${query(pictureFrame)};
    // Headings also contain a native collapse button with an implicit tab stop.
    const focusables = [...document.querySelectorAll('.document-body :is([tabindex],button,a[href],input,select,textarea)')]
      .filter(el => el.tabIndex >= 0 && !el.matches(':disabled') && el.checkVisibility());
    const previous = focusables[focusables.indexOf(picture) - 1];
    if (!previous) throw Error('No preceding Word tab stop');
    previous.focus({preventScroll:true});
  })()`);
  await key('Tab');
  await frame();
  await until(() => evaluate(`document.activeElement.matches('[data-word-picture][data-selected]') && ${query(tab('图片格式'))}?.getAttribute('aria-selected') === 'true'`),
    'tab focuses the figure and activates the contextual Word Picture tab');
  await shot('docx-23-reopened-keyboard-picture');
  passed('DOCX-E046', 'DOCX-E006');
  await returnToReader();
  await toggleMax(false);
  await resize(1280, 900);
}
