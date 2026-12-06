import assert from 'node:assert/strict';
import { copyFileSync, mkdirSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync } from 'fflate';

const file = 'pptx-06-embedded-pictures-and-links.pptx';
const originalTitle = 'Embedded artwork and links';
const overflowTitle = 'Embedded artwork and dispatch links';
const editedTitle = 'Embedded artwork and navigable links';
const approvedTitle = editedTitle + ' 复核通过';
const detailTitle = 'Picture size and selection';
const page = index => '.document-body .slide-surface[data-document-page="' + index + '"]:not([hidden])';
const ribbon = '.document-ribbon:not([hidden])';
const home = ribbon + ' [role=tab][aria-label="开始"]';
const view = ribbon + ' [role=tab][aria-label="视图"]';
const command = label => ribbon + ' button[aria-label=' + JSON.stringify(label) + ']:not(:disabled)';
const openProperties = command('属性窗格');
const pictureTab = ribbon + ' [role=tab][aria-label="图片格式"]';
const imageTools = command('下载图片源文件');
const properties = '.office-properties:not([hidden])';
const resizePane = '.word-properties-grip:not([hidden])';
const note = '.slide-dirty-status:not([hidden])';
const popup = '.office-group-popup';
const shape = (index, id) => page(index) + ' [data-slide-shape=' + JSON.stringify(id) + ']';
const activate = (index, id) => shape(index, id) + '.office-active-object';
const current = index => '.office-nav [data-slide-number="' + index + '"][aria-current="page"]';
const inline = '.document-inline-input';
const form = '.form-popover form';

export const pptxEditorControlFixtures = [file];

export async function checkPptxEditorControlsDesktop(context) {
  const { host, project, activeDocument, openOffice, reopenSavedOffice, saveDocument, evaluate, valueOf, ui, click, hit,
    toggleMax, resize, waitForForm, until, shot, readable, passed, savedChecklistSamples, call } = context;
  const wait = (selector, description) => until(() => evaluate('Boolean(' + ui(selector) + ')'), description);
  const gone = (selector, description) => until(() => evaluate('!' + ui(selector)), description);
  const seen = (selector, text) => until(() => evaluate(ui(selector) + '?.textContent.includes(' + JSON.stringify(text) + ')'), 'render ' + text);
  const read = () => host.runtime.dispatch('document.status', { id });
  const shaped = (index, phrase) => until(() => evaluate(`Array.from(document.querySelectorAll(${JSON.stringify(page(index) + ' [data-slide-shape]')}))
    .find(item => item.textContent.trim() === ${JSON.stringify(phrase)})?.dataset.slideShape`), 'paint native shape with text ' + phrase);
  const photo = index => until(() => evaluate(`Array.from(document.querySelectorAll(${JSON.stringify(page(index) + ' img')}))
    .find(img => img.naturalWidth > 0 && img.getBoundingClientRect().width > 0)?.closest('.slide-shape')?.dataset.slideTextObject`),
    'paint the authored slide image on page ' + index);
  const edit = () => hit('enter the native presentation editor', '.document-mode[aria-label="编辑"]');
  const tab = (label, selected = false) => ribbon + ' [role=tab][aria-label=' + JSON.stringify(label) + ']'
    + (selected ? '[aria-selected="true"]' : '');
  const showSlide = (index) => hit('navigate to native slide ' + index, '.office-nav [data-slide-number="' + index + '"]');
  const select = (index, id) => hit('select drawing object ' + id + ' on page ' + index, shape(index, id));
  const focus = selector => evaluate(ui(selector) + '.focus({preventScroll:true})');
  const key = async (value, modifiers = 0) => {
    const codes = { ArrowRight: 39, F2: 113, End: 35, Home: 36, Tab: 9, Escape: 27, Enter: 13, c: 67, v: 86 };
    const args = { key: value, code: value.length === 1 ? 'Key' + value.toUpperCase() : value, windowsVirtualKeyCode: codes[value], modifiers };
    await call('Input.dispatchKeyEvent', { type: 'keyDown', ...args });
    await call('Input.dispatchKeyEvent', { type: 'keyUp', ...args });
  };
  const replaceInOpenForm = async (old, value) => {
    await wait(form, 'display the actual replacement form');
    await evaluate(`(() => {
      const form = ${ui(form)};
      const inputs = form.querySelectorAll('input');
      inputs[0].value = ${JSON.stringify(old)};
      inputs[1].value = ${JSON.stringify(value)};
      form.requestSubmit();
    })()`);
    await waitForForm();
    await seen(page(1), value);
  };
  await resize(1580, 975);
  await openOffice(file, page(1));
  await seen(page(1), originalTitle);
  await photo(1);
  const original = unzipSync(readFileSync(join(project, file)));
  const id = await activeDocument();
  await edit();
  await wait(home, 'display the PPTX editor’s main ribbon');
  await hit('show the arrangement and editing ribbon groups', home);

  const save = '.office-quick-actions button[aria-label="保存"]:not(:disabled)';
  const savePoint = await evaluate(`(() => {
    const box = ${ui(save)}.getBoundingClientRect();
    return { x: box.x + box.width / 2, y: box.y + box.height / 2 };
  })()`);
  await call('Input.dispatchMouseEvent', { type: 'mouseMoved', ...savePoint, button: 'none' });
  await until(() => evaluate(`/保存 · (⌘S|Ctrl[+]S)/u.test(${ui('[role=tooltip]')}?.textContent ?? '')`), 'paint the operating system save shortcut in its tooltip');
  await shot('checklist-pptx-workbench-save-shortcut');
  passed('PPTX-E012');

  await focus(home);
  await key('ArrowRight');
  await wait(tab('插入', true), 'keyboard arrow selects the next enabled native ribbon tab');
  await until(() => evaluate(`(() => {
    const insert = ${ui(command('幻灯片页码'))};
    const deck = ${ui(page(1))};
    return insert?.closest('[role="group"]')?.getClientRects().length && deck?.getClientRects().length;
  })()`), 'show the Insert command group alongside the live page in the wide Dock');
  await shot('checklist-pptx-workbench-wide-insert-and-slide');
  passed('PPTX-E005', 'PPTX-V120');
  assert.equal(await evaluate('document.activeElement === ' + ui(tab('插入'))), true);
  await key('End');
  await wait(ribbon + ' [role=tab][tabindex="0"][aria-selected="true"]', 'keyboard End moves to the last available ribbon tab');
  await key('Home');
  assert.equal(await evaluate('document.activeElement === ' + ui(home)), true);
  await key('Tab');
  await until(() => evaluate('document.activeElement.closest(".document-ribbon") !== null'), 'Tab reaches another visible ribbon control');
  passed('PPTX-E014');

  await resize(710, 900);
  const menu = ribbon + ' .office-group-overflow:not([hidden])';
  const packed = ribbon + ' .office-group-slot[data-office-group="hidden"] [role=group][aria-label="编辑"]';
  await wait(packed, 'fold the editing group into the narrow Dock overflow');
  await hit('open folded native commands in the narrow editor', menu);
  await hit('choose the actual Editing group', '[role=menuitem][aria-label="编辑"]');
  await hit('reach replace text through the hidden group', popup + ' button[aria-label="替换文字"]');
  await replaceInOpenForm(originalTitle, overflowTitle);
  await shot('checklist-pptx-workbench-narrow-native-command');
  passed('PPTX-E007', 'PPTX-V121');

  await resize(1580, 975);
  await hit('find existing presentation commands', command('查找命令'));
  const search = '.office-command-search input[type=search]';
  await wait(search, 'paint the command search popover');
  await evaluate(`(() => {
    const field = ${ui(search)};
    field.value = '替换文字';
    field.dispatchEvent(new Event('input', { bubbles: true }));
  })()`);
  await hit('open the exact found native command', '.office-command-result[aria-label="替换文字"]:not(:disabled)');
  await replaceInOpenForm(overflowTitle, editedTitle);
  passed('PPTX-E013');

  await hit('switch to the known Home group to pin a native command', home);
  const findButton = command('替换文字');
  await wait(findButton, 'the real ribbon command can be pinned');
  await evaluate(ui(findButton) + '.dispatchEvent(new MouseEvent("contextmenu", { bubbles: true, cancelable: true }))');
  await hit('pin this presentation editing command', '[role=menuitem][aria-label="固定到快捷工具栏"]');
  const pin = '.office-pinned-actions button[aria-label="替换文字"][data-office-pinned]';
  await wait(pin, 'add the native command to the Quick Access Toolbar');
  await hit('change the native ribbon tab while retaining its pin', tab('插入'));
  await hit('open the same authoring command through its Quick Access entry', pin);
  await wait(form, 'the pinned command opens its original editable controls');
  await key('Escape');
  await gone(form, 'dismiss the pinned native action without modifying the deck');
  passed('PPTX-E004');

  const titleId = await shaped(1, editedTitle);
  await select(1, titleId);
  await focus(shape(1, titleId));
  const base = await read();
  const compose = text => call('Input.imeSetComposition', { text, selectionStart: text.length, selectionEnd: text.length });
  await key('F2');
  await wait(inline, 'the title uses the real inline slide editor');
  await compose('待取消');
  assert.match(await evaluate(ui(inline) + '.value'), /待取消/u);
  await compose('');
  await key('Escape');
  await gone(inline, 'cancel a provisional IME edit');
  await seen(page(1), editedTitle);
  assert.equal((await read()).revision, base.revision);
  passed('PPTX-E016');

  await focus(shape(1, titleId));
  await key('F2');
  await wait(inline, 'reopen the original, untouched native text');
  await call('Input.insertText', { text: ' ' });
  await compose('复核通过');
  assert.equal((await read()).revision, base.revision);
  await call('Input.insertText', { text: '复核通过' });
  await key('Enter');
  await seen(page(1), approvedTitle);
  const committed = await read();
  assert.equal(committed.revision, base.revision + 1);
  assert.equal(committed.cursor, base.cursor + 1);
  passed('PPTX-E015');

  await showSlide(2);
  await wait(current(2), 'recognize the second slide’s native selection');
  await seen(page(2), detailTitle);
  const pictureKey = await photo(2);
  const picture = pictureKey.split(':').at(-1);
  const heading = await shaped(2, detailTitle);
  await select(2, picture);
  await hit('select the picture-specific editing tools', pictureTab);
  await wait(imageTools, 'show picture-specific native commands');
  await select(2, heading);
  await gone(pictureTab, 'hide the picture tools when a different object type becomes active');
  assert.equal(await evaluate('Boolean(' + ui(activate(2, heading)) + ')'), true);
  await select(2, picture);
  await hit('return to the independent picture context', pictureTab);
  passed('PPTX-E006');

  await hit('collapse the actual editing ribbon', command('折叠功能区'));
  await wait(ribbon + ' .office-ribbon-body[hidden]', 'collapse the native ribbon body');
  await wait(current(2), 'retain the current page while the ribbon is collapsed');
  await wait(activate(2, picture), 'retain the selected native object while the ribbon is collapsed');
  await hit('expand the actual editing ribbon', command('展开功能区'));
  await wait(current(2), 'restore the ribbon without moving to another slide');
  passed('PPTX-E008');

  await hit('open the document View tools', view);
  if (!(await evaluate('Boolean(' + ui(properties) + ')'))) await hit('show the resizable properties panel', openProperties);
  await wait(resizePane, 'display the native pane resize handle');
  const rect = selector => evaluate(`(() => {
    const r = ${ui(selector)}.getBoundingClientRect();
    return { x:r.x+r.width/2, y:r.y+r.height/2, width:r.width };
  })()`);
  const oldPane = await rect(properties);
  const oldCanvas = await rect('.document-body');
  const { x, y } = await rect(resizePane);
  await call('Input.dispatchMouseEvent', { type: 'mouseMoved', x, y, button: 'none' });
  await call('Input.dispatchMouseEvent', { type: 'mousePressed', x, y, button: 'left', clickCount: 1 });
  await call('Input.dispatchMouseEvent', { type: 'mouseMoved', x: x - 80, y, buttons: 1, button: 'left' });
  await call('Input.dispatchMouseEvent', { type: 'mouseReleased', x: x - 80, y, button: 'left', clickCount: 1 });
  await until(async () => (await rect(properties)).width >= oldPane.width + 60
    && (await rect('.document-body')).width <= oldCanvas.width - 60, 'real divider drag expands the slide inspector and reduces available canvas width');
  await shot('checklist-pptx-workbench-independent-pane-width');
  passed('PPTX-E009');
  const checkBottomInspector = sideBySide => until(() => evaluate(`(() => {
    const inspector = ${ui(properties)};
    const pane = inspector.getBoundingClientRect();
    const canvas = document.querySelector('.office-center').getBoundingClientRect();
    const title = inspector.querySelector('.office-side-title').getBoundingClientRect();
    const content = inspector.querySelector('.office-side-content').getBoundingClientRect();
    const groups = [...inspector.querySelectorAll('.office-slide-geometry-group')].map(group => group.getBoundingClientRect());
    if (groups.length !== 2) return false;
    const [position, size] = groups;
    const controls = [...inspector.querySelectorAll('.office-slide-geometry-fields input, .office-slide-geometry-fields button, .slide-property-details summary')];
    const aligned = ${sideBySide} ? Math.abs(position.top - size.top) < 1 && position.right <= size.left
      : Math.abs(position.left - size.left) < 1 && position.bottom <= size.top;
    return pane.width > canvas.width && pane.top >= canvas.bottom - 1 && aligned
      && pane.height <= title.height + content.height + 2 && controls.length === 6
      && controls.every(control => {
        const box = control.getBoundingClientRect();
        const target = document.elementFromPoint(box.x + box.width / 2, box.y + box.height / 2);
        return control.contains(target) && box.top >= title.bottom - 1 && box.bottom <= pane.bottom;
      });
  })()`), 'show both groups and the aspect lock without scrolling the compact inspector');
  await resize(510, 900);
  await checkBottomInspector(true);
  await shot('checklist-pptx-workbench-bottom-properties');
  await resize(329, 720);
  await checkBottomInspector(false);
  await shot('checklist-pptx-workbench-narrow-bottom-properties');
  await resize(510, 900);
  await checkBottomInspector(true);
  await wait(activate(2, picture), 'keep the active image while the inspector reflows');
  await hit('open compact editor view controls', '.slide-status-tools button[aria-label="页面与缩放"]');
  await wait('.slide-view-overflow .slide-zoom-controls input[data-zoom]', 'keep the editor zoom field accessible in the compact status bar');
  await key('Escape');
  await gone('.slide-view-overflow', 'close the compact editor view options');
  assert.ok(await evaluate(`(() => {
    const status = document.querySelector('.document-pane .editor-status');
    return status.scrollWidth <= status.clientWidth + 1;
  })()`), 'keep the format and save status visible in the narrow editor');
  await resize(1580, 975);
  await until(async () => Math.abs((await rect(properties)).width - oldPane.width - 80) <= 3,
    'restore the chosen inspector width on returning to the wide Dock');
  await hit('close the slide inspector with an image still selected', properties + ' button[aria-label="关闭窗格"]');
  await gone(properties, 'close only the slide properties sidebar');
  await wait(activate(2, picture), 'preserve the target native image after closing the properties sidebar');
  passed('PPTX-E010');

  await hit('open the standard editing tools for the selected image', home);
  const originals = (await host.runtime.dispatch('document.preview', { id })).content.presentation.slides[1].elements.map(item => item.id);
  await focus(shape(2, picture));
  const modifier = process.platform === 'darwin' ? 4 : 2;
  await key('c', modifier);
  await key('v', modifier);
  const duplicate = await until(async () => {
    const result = (await host.runtime.dispatch('document.preview', { id })).content.presentation.slides[1];
    return result.elements.find(item => !originals.includes(item.id))?.id;
  }, 'find the new native drawing ID created by the command');
  await wait(activate(2, duplicate), 'show the newly duplicated native image selected before changing focus');
  await select(2, heading);
  await hit('undo the native duplicate after a separate selection', '.office-quick-actions button[aria-label="撤销"]:not(:disabled)');
  await gone(shape(2, duplicate), 'remove the duplicated native image through undo');
  await wait(activate(2, picture), 'undo restores the pre-transaction native image selection');
  await shot('checklist-pptx-workbench-undo-native-selection');
  passed('PPTX-E017');

  await select(2, heading);
  await hit('redo the identical native image duplicate', '.office-quick-actions button[aria-label="重做"]:not(:disabled)');
  await wait(activate(2, duplicate), 'redo restores the post-transaction selection including the exact duplicated native ID');
  await shot('checklist-pptx-workbench-redo-native-selection');
  passed('PPTX-E018');

  await readable('switch to the preview while the last edited object is on slide two');
  await until(() => evaluate(ui('select.slide-picker') + '?.value === "1"'), 'preview returns to the original reader anchor');
  await seen(page(1), approvedTitle);
  passed('PPTX-E002');
  await edit();
  await wait(current(2), 'restore the independent previous editor page');
  await wait(activate(2, duplicate), 'restore the independent interactive drawing selection');
  passed('PPTX-E003');

  await saveDocument();
  const bytes = readFileSync(join(project, file));
  const saved = unzipSync(bytes);
  assert.match(Buffer.from(saved['ppt/slides/slide1.xml']).toString(), /复核通过/u);
  assert.match(Buffer.from(saved['ppt/slides/slide2.xml']).toString(), new RegExp('id="' + duplicate + '"', 'u'));
  const changed = new Set(['[Content_Types].xml', 'ppt/slides/slide1.xml', 'ppt/slides/slide2.xml', 'ppt/slides/_rels/slide2.xml.rels']);
  for (const [name, value] of Object.entries(original)) if (!changed.has(name)) assert.deepEqual(saved[name], value, name);
  const copy = Object.keys(saved).find(name => name.endsWith('-paste1.png'));
  assert.ok(copy && readFileSync(join(project, file)).length > 0);
  assert.deepEqual(saved[copy], original[copy.replace('-paste1.png', '.png')]);
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples, { recursive: true });
    copyFileSync(join(project, file), join(savedChecklistSamples, 'pptx-06-native-workbench-controls.pptx'));
  }
  await reopenSavedOffice(file, page(1));
  await seen(page(1), approvedTitle);
  await edit();
  await showSlide(2);
  await wait(shape(2, duplicate), 'render the original native duplicate after saving and reopening the PPTX');
  await photo(2);
  await wait(pin, 'preserve the Quick Access pins after a fresh native document open');
  await toggleMax(false);
}
