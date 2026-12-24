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
import { commitSlideText, slideTextEditor } from './check-pptx-text-input.mjs';
import assert from 'node:assert/strict';
import { copyFileSync, existsSync, mkdirSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync } from 'fflate';

const name = 'New native dispatch.pptx';
const copy = 'Verified dispatch copy.pptx';
const title = 'Quay inspection completed.';
const placeholderTitle = 'Dispatch handover';
const contentLayoutPart = 'ppt/slideLayouts/slideLayout2.xml';
const projectSource = 'pptx-06-embedded-pictures-and-links.pptx';
const page = index => '.document-body .slide-surface[data-document-page="' + index + '"]';
const ribbon = '.document-ribbon:not([hidden])';
const readTools = '.document-reading-controls:not([hidden])';
const statusTools = '.editor-toolbar .slide-status-tools:not([hidden])';
const chooser = '.path-picker[open]';
const command = label => ribbon + ' button[aria-label=' + JSON.stringify(label) + ']:not(:disabled)';
const tab = label => ribbon + ' [role=tab][aria-label=' + JSON.stringify(label) + ']';
export const pptxNewViewFixtures = [projectSource];

export async function checkPptxNewAndViewDesktop(context) {
  const { host, project, activeDocument, openOffice, reopenSavedOffice, evaluate, valueOf, ui, click, hit, toggleMax, resize,
    until, shot, readable, passed, savedChecklistSamples, mouseClick, call } = context;
  const wait = (selector, description) => until(() => evaluate('Boolean(' + ui(selector) + ')'), description);
  const seen = (selector, text) => until(() => evaluate(ui(selector) + '?.textContent.includes(' + JSON.stringify(text) + ')'), 'render ' + text);
  const edit = () => hit('enter the current presentation editor', '.document-mode[aria-label="编辑"]');
  const path = join(project, name);
  const alternate = join(project, copy);
  const capture = (src, evidence) => {
    if (!savedChecklistSamples) return;
    mkdirSync(savedChecklistSamples, { recursive: true });
    copyFileSync(src, join(savedChecklistSamples, evidence));
  };
  const workspace = host.runtime.snapshot().workspaces.find(item => item.path === project);
  assert.ok(workspace);
  const showFiles = async () => {
    const picker = 'select[aria-label="文件工作区"]';
    if (!(await evaluate('Boolean(' + ui(picker) + ')'))) await hit('show the Files pane', '#activity [data-rail-view=files]');
    await wait(picker, 'show this presentation workspace in the tree');
    await valueOf(picker, workspace.id);
  };

  await resize(1560, 970);
  await showFiles();
  const list = '.file-list[aria-label]';
  await wait(list, 'show the Files explorer before creating a native presentation');
  assert.equal(existsSync(path), false);
  await evaluate(`(() => {
    const explorer = ${ui(list)};
    const rect = explorer.getBoundingClientRect();
    explorer.dispatchEvent(new MouseEvent('contextmenu', { bubbles: true, cancelable: true, clientX: rect.left + 12, clientY: rect.top + 24, button: 2 }));
  })()`);
  await hit('choose the native New Presentation entry', '[role=menuitem][aria-label="新建演示文稿"]');
  const pathInput = '.form-popover input';
  await wait(pathInput, 'show a path for the empty presentation');
  await valueOf(pathInput, name.replace(/\.pptx$/u, ''));
  await click('.form-popover form button[type=submit]');
  await until(() => existsSync(path), 'create a genuine native blank PPTX without overwriting another file');
  await wait(page(1), 'paint the genuinely blank slide');
  assert.equal(await evaluate(ui(page(1)) + '.querySelectorAll("[data-slide-text-object]").length'), 0);
  const initial = readFileSync(path);
  const inspection = unzipSync(initial);
  assert.match(Buffer.from(inspection['ppt/presentation.xml']).toString(), /sldId id="256"/u);
  assert.match(Buffer.from(inspection['ppt/slideLayouts/slideLayout1.xml']).toString(), /type="blank"/u);
  assert.match(Buffer.from(inspection[contentLayoutPart]).toString(), /type="obj"/u);
  await shot('checklist-pptx-61-native-blank-created');
  capture(path, 'pptx-61-native-blank-presentation.pptx');

  await toggleMax(true);
  await edit();
  await hit('open the presentation insertion tools', tab('插入'));
  await hit('draw the first editable native text object', command('文本框'));
  await mouseClick(page(1));
  const inline = slideTextEditor;
  await wait(inline, 'enter the original blank presentation’s newly drawn shape');
  await call('Input.insertText', { text: title });
  await commitSlideText(context);
  await seen(page(1), title);
  assert.deepEqual(readFileSync(path), initial);
  passed('PPTX-E030');

  const editingId = await activeDocument();
  const revision = async () => (await host.runtime.dispatch('document.status', { id: editingId })).revision;
  const addPage = command('新建幻灯片选项');
  const layoutPicker = '.office-slide-layout-picker';
  await hit('open the Home slide commands', tab('开始'));
  await wait(ribbon + ' button[aria-label="删除幻灯片"]:disabled[aria-description="演示文稿至少保留一页"]',
    'explain why the last native slide stays in the deck');
  await hit('open the layout gallery for the first slide', command('版式'));
  const contentChoice = layoutPicker + ' [data-layout-part=' + JSON.stringify(contentLayoutPart) + ']';
  await wait(contentChoice + ' [data-layout-placeholder="title"]', 'preview the native title slot in the layout gallery');
  await hit('apply Title and Content to the first slide', contentChoice);
  const projection = async id => (await host.runtime.dispatch('document.preview', { id, view: 'workbench' })).content.presentation;
  const first = await until(async () => {
    const slide = (await projection(editingId)).slides[0];
    if (slide.layout.partPath === contentLayoutPart && slide.elements.some(node => node.placeholder?.type === 'title')) return slide;
  }, 'materialize the selected title and content placeholders on the first native slide');
  assert.equal(first.elements.find(node => node.id === '2').text, title);
  const titleId = first.elements.find(node => node.placeholder?.type === 'title').id;
  const firstTitle = page(1) + ' [data-slide-shape=' + JSON.stringify(titleId) + '] .slide-text-box';
  await wait(firstTitle + '[data-slide-empty-text]', 'show the empty native title prompt in the first slide');
  await wait(page(1) + ' [data-slide-content-placeholder="obj"] [data-slide-placeholder-insert="table"]', 'show the related content insertion actions');
  await mouseClick(firstTitle);
  await until(() => evaluate(`document.activeElement === ${ui(firstTitle + slideTextEditor)}`), 'place the caret in the first slide title');
  await call('Input.insertText', { text: placeholderTitle });
  await commitSlideText(context);
  await until(async () => (await projection(editingId)).slides[0].elements.find(node => node.id === titleId).text === placeholderTitle,
    'write the title to the first slide placeholder');
  await seen(firstTitle, placeholderTitle);
  await shot('pptx-107-first-slide-with-authored-title-and-content');
  const beforeInsert = await revision();
  await hit('open the real new-slide layout gallery', addPage);
  await wait(layoutPicker, 'show the layout gallery before adding a slide');
  await evaluate(ui(layoutPicker + ' [role=menuitem]') + '.focus()');
  for (const type of ['keyDown', 'keyUp']) {
    await call('Input.dispatchKeyEvent', { type, key: 'Escape', code: 'Escape', windowsVirtualKeyCode: 27 });
  }
  await until(() => evaluate('!' + ui(layoutPicker)), 'cancel the layout gallery without adding a slide');
  assert.equal(await revision(), beforeInsert);
  await hit('open the new-slide gallery again', addPage);
  await hit('insert a blank slide from the gallery', layoutPicker + ' [role=menuitem][aria-label="空白"]');
  const firstPage = statusTools + ' input[aria-label="页码"]';
  try {
    const result = await until(() => evaluate(`(() => {
      const message = ${ui('#notice')}?.textContent.trim();
      if (message) return { message };
      return ${ui(firstPage)}?.value === '2' && ${ui(statusTools + ' .pdf-total')}?.textContent.trim() === '/ 2'
        && Boolean(${ui(page(2) + ':not([hidden])[data-document-revision]')}) && { ready: true };
    })()`), 'make the inserted slide active and paint it at the native size');
    assert.ok(result.ready, result.message);
  } catch (cause) {
    const state = await host.runtime.dispatch('document.status', { id: editingId });
    const screen = await evaluate(`({
      page: ${ui(firstPage)}?.value,
      notice: ${ui('#notice')}?.innerText,
      slides: Array.from(document.querySelectorAll('.document-body .slide-surface[data-document-page]'), slide => ({
        page: slide.dataset.documentPage, revision: slide.dataset.documentRevision, id: slide.dataset.slideId
      }))
    })`);
    throw new Error(JSON.stringify({ revision: state.revision, cursor: state.cursor, beforeInsert, screen }), { cause });
  }
  await shot('checklist-pptx-61-editor-status-page-number');
  passed('PPTX-E041');

  const history = action => hit(action, '.office-quick-actions button[aria-label="' + action + '"]:not(:disabled)');
  await history('撤销');
  await until(() => evaluate(ui(firstPage) + '?.value === "1" && !' + ui(page(2))), 'undo slide insertion and return to the original slide');
  await history('重做');
  await until(() => evaluate(ui(firstPage) + '?.value === "2" && Boolean(' + ui(page(2) + ':not([hidden])') + ')'), 'redo slide insertion and restore page 2');
  passed('PPTX-107 create, cancel, add slide and history');

  await hit('switch the editor status bar to continuous slides', statusTools + ' button[aria-label="连续查看"]');
  await wait(page(1) + ':not([hidden])', 'continuous view includes the preceding native slide');
  await wait(page(2) + ':not([hidden])', 'continuous view includes the current native slide');
  await hit('switch the editor status bar back to a single slide', statusTools + ' button[aria-label="单页查看"]');
  await until(() => evaluate('!' + ui(page(1) + ':not([hidden])')), 'single native slide paging removes the previous page from view');
  assert.equal(await evaluate(ui(firstPage) + '?.value'), '2');
  passed('PPTX-E042');

  const zoom = statusTools + ' input[data-zoom]';
  await valueOf(zoom, '151%');
  await until(() => evaluate(ui(zoom) + '.value === "151%"'), 'show the exact magnification before fitting');
  await hit('fit the second live slide into the available editing region', statusTools + ' button[aria-label="适应宽度"]');
  await until(() => evaluate(`(() => {
    const slide = ${ui(page(2))};
    const viewport = ${ui('.document-body')};
    const width = slide.getBoundingClientRect().width;
    return width <= viewport.clientWidth && width > viewport.clientWidth * .90;
  })()`), 'fit the presentation canvas to the actual available editor width');
  assert.notEqual(await evaluate(ui(zoom) + '.value'), '151%');
  passed('PPTX-E044');

  await hit('go back to the first page in the editor', statusTools + ' button[aria-label="上一页"]');
  const shape = page(1) + ' [data-slide-shape="2"]';
  await hit('select the newly authored native shape', shape);
  await hit('open its view controls', tab('视图'));
  await hit('open the native object selection pane', command('选择窗格'));
  await wait('.office-properties:not([hidden]) [data-slide-object="2"]', 'the selection pane lists the actual native drawing ID');
  await shot('checklist-pptx-61-native-object-pane');
  passed('PPTX-E036');

  const prior = await activeDocument();
  await hit('open actual native File commands', ribbon + ' .office-file-menu');
  await hit('save an independent PPTX', '[role=menuitem][aria-label="另存为"]');
  const filename = chooser + ' .path-picker-details input';
  await wait(filename, 'show the real native Save As destination picker');
  await valueOf(filename, copy);
  await hit('commit native Save As to the distinct presentation path', chooser + ' .path-picker-accept:not(:disabled)');
  await until(() => existsSync(alternate), 'create the real native copy');
  assert.deepEqual(readFileSync(path), initial);
  const clone = unzipSync(readFileSync(alternate));
  assert.match(Buffer.from(clone['ppt/slides/slide1.xml']).toString(), /Quay inspection completed\./u);
  assert.match(Buffer.from(clone['ppt/slides/slide1.xml']).toString(), /Dispatch handover/u);
  assert.match(Buffer.from(clone['ppt/slides/_rels/slide1.xml.rels']).toString(), /\.\.\/slideLayouts\/slideLayout2\.xml/u);
  assert.ok(clone['ppt/slides/slide2.xml']);
  capture(alternate, 'comparison-61-saved-as-native-presentation.pptx');
  await wait('.tab[data-active=true] button[aria-label=' + JSON.stringify(copy) + ']', 'rebind the current editor to the saved copy');
  await reopenSavedOffice(copy, page(1));
  await seen(page(1), title);
  await seen(page(1), placeholderTitle);
  const reopened = (await projection(await activeDocument())).slides[0];
  const nativeTitle = reopened.elements.find(node => node.id === titleId);
  assert.equal(nativeTitle.placeholder.type, 'title');
  assert.equal(nativeTitle.placeholderSources.layout.partPath, contentLayoutPart);
  assert.equal(nativeTitle.textBody.paragraphs[0].defaultRunProperties.fontSize, 32);
  assert.notEqual(await activeDocument(), prior);
  await shot('checklist-pptx-61-native-save-as-reopened');
  passed('PPTX-E031');
  await edit();
  await wait('.document-mode[aria-label="只读"]:not([aria-busy])', 'settle the saved first slide editor');
  await hit('select the first saved slide', '.office-nav [data-slide-number="1"]');
  await wait('.office-nav [data-slide-number="1"][aria-current="page"]', 'confirm the first saved slide is current');
  await hit('open slideshow controls', tab('放映'));
  await mouseClick(command('从当前页放映'));
  const stage = '.office-slideshow[open] .office-slideshow-viewport .slide-surface';
  await seen(stage, placeholderTitle);
  await seen(stage, title);
  await shot('pptx-107-first-slide-title-in-actual-show');
  await hit('leave the slideshow', '.office-slideshow[open] button[aria-label="关闭"]');
  await readable('return to the saved presentation reader');
  passed('PPTX-107 first-slide native layout, title editing, save and actual slideshow');

  const full = readTools + ' button[aria-label="全屏阅读"]';
  await wait(full, 'offer full-screen reading in the native presentation viewer');
  await mouseClick(full);
  await until(() => evaluate('document.fullscreenElement?.matches(".document-pane")'), 'the actual presentation view fills the screen');
  await seen(page(1), title);
  await hit('navigate during actual full-screen reading', readTools + ' button[aria-label="下一页"]');
  await until(() => evaluate(ui(readTools + ' input[aria-label="页码"]') + '?.value === "2"'), 'view the second native presentation page in full-screen');
  await shot('checklist-pptx-61-fullscreen-reading');
  await mouseClick(readTools + ' button[aria-label="退出全屏阅读"]');
  await until(() => evaluate('document.fullscreenElement === null'), 'leave actual full-screen presentation reading');
  passed('PPTX-E043');
  if (await evaluate('document.querySelectorAll(".dock").length === 1')) await toggleMax(false);
}
