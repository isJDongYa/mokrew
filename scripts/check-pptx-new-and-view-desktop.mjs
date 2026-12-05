import assert from 'node:assert/strict';
import { copyFileSync, existsSync, mkdirSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync } from 'fflate';

const name = 'New native dispatch.pptx';
const copy = 'Verified dispatch copy.pptx';
const title = 'Quay inspection completed.';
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
  const { host, project, activeDocument, openOffice, evaluate, valueOf, ui, click, hit, toggleMax, resize,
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
  await shot('checklist-pptx-61-native-blank-created');
  capture(path, 'pptx-61-native-blank-presentation.pptx');

  await toggleMax(true);
  await edit();
  await hit('open the presentation insertion tools', tab('插入'));
  await hit('draw the first editable native text object', command('文本框'));
  await mouseClick(page(1));
  const inline = '.document-inline-input';
  await wait(inline, 'enter the original blank presentation’s newly drawn shape');
  await call('Input.insertText', { text: title });
  const enter = { key: 'Enter', code: 'Enter', windowsVirtualKeyCode: 13 };
  await call('Input.dispatchKeyEvent', { type: 'keyDown', ...enter });
  await call('Input.dispatchKeyEvent', { type: 'keyUp', ...enter });
  await seen(page(1), title);
  assert.deepEqual(readFileSync(path), initial);
  passed('PPTX-E030');

  await hit('add an independent real page to the draft', command('新建幻灯片'));
  const firstPage = statusTools + ' input[aria-label="页码"]';
  const right = statusTools + ' button[aria-label="下一页"]:not(:disabled)';
  await hit('navigate from the existing slide to the next page using its status bar', right);
  await until(() => evaluate(ui(firstPage) + '?.value === "2" && ' + ui(statusTools + ' .pdf-total') + '?.textContent.trim() === "/ 2"'),
    'show actual current and total native page numbers in the editor footer');
  await shot('checklist-pptx-61-editor-status-page-number');
  passed('PPTX-E041');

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
  assert.ok(clone['ppt/slides/slide2.xml']);
  capture(alternate, 'comparison-61-saved-as-native-presentation.pptx');
  if (await evaluate('document.querySelectorAll(".dock").length === 1')) await toggleMax(false);
  const old = '.tab button.title[aria-label=' + JSON.stringify(name) + '] ~ .tab-close';
  if (await evaluate('Boolean(' + ui(old) + ')')) {
    await click(old);
    await until(() => evaluate('!' + ui(old)), 'close the previous Save As editor');
  }
  await host.runtime.dispatch('document.discard', { id: prior });
  await showFiles();
  await hit('open the saved presentation copy from the workspace', '.file-row[aria-label=' + JSON.stringify(copy) + ']');
  await wait('.tab[data-active=true] button[aria-label=' + JSON.stringify(copy) + ']', 'select the saved copy as the active tab');
  await seen(page(1), title);
  assert.notEqual(await activeDocument(), prior);
  await shot('checklist-pptx-61-native-save-as-reopened');
  passed('PPTX-E031');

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
