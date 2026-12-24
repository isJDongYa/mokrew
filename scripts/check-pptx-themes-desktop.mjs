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
import { copyFileSync, mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync, zipSync } from 'fflate';
import { switchDesktopTheme } from './check-pptx-visual-theme-desktop.mjs';

const name = 'pptx-54-theme-gallery-and-font-replacement.pptx';
export const pptxThemeFixtures = [name];

export async function checkPptxColorPickerDesktop(context) {
  const { activeDocument, call, evaluate, hit, host, mouseClick, mousePoint, openOffice, passed, project,
    reopenSavedOffice, resize, saveDocument, savedChecklistSamples, shot, ui, until, valueOf } = context;
  const page = '.document-body .slide-surface[data-document-page="1"]:not([hidden])';
  const shape = id => page + ' [data-slide-shape=' + JSON.stringify(id) + ']';
  const ribbon = '.document-ribbon:not([hidden])';
  const popover = '.office-slide-color-popover';
  const background = '.office-slide-background-picker';
  const option = (panel, name) => panel + ' [data-slide-color-swatch=' + JSON.stringify(name) + ']';
  const command = label => ribbon + ' [aria-label=' + JSON.stringify(label) + ']:not(:disabled)';
  const show = '.office-slideshow[open]';
  const status = async () => host.runtime.dispatch('document.status', { id: await activeDocument() });
  const read = async () => (await host.runtime.dispatch('document.preview', { id: await activeDocument() })).content.presentation.slides[0];
  const drawing = async id => (await read()).elements.find(item => item.id === id);
  const key = async (key, windowsVirtualKeyCode) => {
    for (const type of ['keyDown', 'keyUp']) await call('Input.dispatchKeyEvent', { type, key, code: key, windowsVirtualKeyCode });
  };
  const stable = async () => {
    const current = await status();
    await until(() => evaluate(ui(page) + '?.dataset.documentRevision === ' + JSON.stringify(String(current.revision))), 'render the current PPTX revision');
  };
  const select = async id => {
    await hit('select native color target ' + id, shape(id));
    await until(() => evaluate('Boolean(' + ui(shape(id) + '.office-active-object') + ')'), 'focus the native shape');
  };
  const shapeTab = () => hit('open the shape format ribbon', ribbon + ' [data-office-tab="shape"]');
  const openPalette = async label => {
    await hit(label, command(label));
    await until(() => evaluate('Boolean(' + ui(popover) + ')'), 'open the themed color controls');
  };
  const style = (selector, property) => evaluate(`getComputedStyle(${ui(selector)}).getPropertyValue(${JSON.stringify(property)})`);
  const css = hex => evaluate(`(() => {
    const probe = document.createElement('i');
    probe.style.color = ${JSON.stringify(hex)};
    document.body.append(probe);
    const value = getComputedStyle(probe).color;
    probe.remove();
    return value;
  })()`);
  const history = label => hit(label, '.office-quick-actions button[aria-label=' + JSON.stringify(label) + ']:not(:disabled)');
  const file = join(project, name);
  const original = unzipSync(readFileSync(file));
  await resize(1600, 976);
  await openOffice(name, page);
  await hit('open the existing PPTX for editing', '.document-mode[aria-label="编辑"]');
  await stable();
  const { theme } = await read();
  const color = role => theme.colors[theme.colorMap?.[role] ?? role];
  const paintPath = shape('3') + ' > .office-slide-geometry > path';
  const baseFill = await style(paintPath, 'fill');
  await select('3');
  await shapeTab();
  await switchDesktopTheme(context, '深色', 'dark');
  await openPalette('形状填充选项');
  const hover = option(popover, 'theme:accent4');
  const point = await mousePoint(hover);
  const beforePreview = await status();
  const hoverColor = await css(color('accent4'));
  await call('Input.dispatchMouseEvent', { type: 'mouseMoved', ...point });
  await until(async () => await style(paintPath, 'fill') === hoverColor, 'hover the current slide theme color over the native fill');
  assert.equal((await status()).revision, beforePreview.revision);
  await key('Escape', 27);
  await until(async () => await style(paintPath, 'fill') === baseFill, 'cancel and restore the original authored fill');
  assert.equal((await status()).revision, beforePreview.revision);

  await openPalette('形状填充选项');
  await valueOf(popover + ' input[aria-label="透明度（%）"]', '35');
  const themeFill = option(popover, 'theme:accent3');
  const mixed = await style(themeFill + ' > span', 'background-color');
  assert.ok(mixed.startsWith('rgba('), mixed);
  assert.match(await style(themeFill, 'background-image'), /repeating-conic-gradient/u);
  await hit('apply a theme fill with 35 percent transparency', themeFill);
  await until(async () => (await drawing('3')).fill.scheme === 'accent3', 'store the authored theme slot');
  await stable();
  const nativeFill = (await drawing('3')).fill;
  assert.deepEqual([nativeFill.color, nativeFill.transparency], [color('accent3'), 35]);
  const shownFill = await style(paintPath, 'fill');
  const fillPixel = await evaluate(`(() => {
    const canvas = document.createElement('canvas');
    canvas.width = canvas.height = 1;
    const context = canvas.getContext('2d');
    context.fillStyle = ${JSON.stringify(shownFill)};
    context.fillRect(0, 0, 1, 1);
    return [...context.getImageData(0, 0, 1, 1).data];
  })()`);
  assert.equal(fillPixel[3], 166);
  for (const [index, offset] of [1, 3, 5].entries()) {
    assert.ok(Math.abs(fillPixel[index] - parseInt(nativeFill.color.slice(offset, offset + 2), 16)) <= 1, JSON.stringify(fillPixel));
  }
  await openPalette('形状填充选项');
  const current = await until(() => evaluate(ui(themeFill) + '?.getAttribute("aria-pressed") === "true"'), 'mark the current native theme slot');
  assert.equal(current, true);
  const dark = { border: await style(themeFill, 'border-color'), label: await style(popover + ' .office-slide-color-group-label', 'color'),
    sample: await style(themeFill + ' > span', 'background-color'), checker: await style(themeFill, 'background-image') };
  await shot('pptx-ui-019-theme-palette-dark');
  await hit('apply an explicit empty fill', popover + ' button[aria-label="无填充"]');
  await until(async () => (await drawing('3')).fill.kind === 'none', 'write a native no-fill entry');
  await history('撤销');
  await until(async () => (await drawing('3')).fill.scheme === 'accent3', 'restore the theme fill with one undo');
  await stable();
  await history('重做');
  await until(async () => (await drawing('3')).fill.kind === 'none', 'redo the no-fill entry');
  await history('撤销');
  await until(async () => (await drawing('3')).fill.scheme === 'accent3', 'restore the theme slot before changing the outline');
  await stable();

  await openPalette('形状轮廓选项');
  await hit('select a native outline theme slot', option(popover, 'theme:accent5'));
  await until(async () => (await drawing('3')).line.scheme === 'accent5', 'retain an outline scheme slot');
  await stable();
  await openPalette('形状轮廓选项');
  await valueOf(popover + ' input[aria-label="自定义颜色"]', '#5b28a4');
  await until(async () => {
    const line = (await drawing('3')).line;
    return line.color === '#5B28A4' && line.scheme === undefined;
  }, 'replace a theme outline with a literal custom color');
  await stable();
  await openPalette('形状轮廓选项');
  assert.ok(await evaluate('Boolean(' + ui(option(popover, 'recent:#5B28A4')) + ')'));
  assert.ok(await evaluate('Boolean(' + ui(option(popover, 'standard:#FF0000')) + ')'));
  await key('Escape', 27);

  await select('4');
  await hit('open the typography controls', ribbon + ' [role="tab"][aria-label="开始"]');
  const fontColor = () => drawing('4').then(shape => shape.textBody.paragraphs[0].runs[0]);
  await openPalette('文字颜色选项');
  await hit('apply a theme slot to native text', option(popover, 'theme:accent6'));
  await until(async () => (await fontColor()).textPaint?.scheme === 'accent6', 'store the actual text scheme slot');
  await stable();
  await openPalette('文字颜色选项');
  await hit('restore automatic text color', popover + ' button[aria-label="自动"]');
  await until(async () => (await fontColor()).textPaint?.scheme !== 'accent6', 'remove the direct color without removing the text');
  await stable();
  await history('撤销');
  await until(async () => (await fontColor()).textPaint?.scheme === 'accent6', 'restore the native font theme slot');
  await stable();

  await hit('open the design controls', ribbon + ' [role="tab"][aria-label="设计"]');
  await hit('open background formatting', command('设置背景格式'));
  await hit('stage a current-slide background theme color', option(background, 'theme:accent1'));
  await hit('apply the staged background color', background + ' button[aria-label="应用背景"]');
  await until(async () => (await read()).background.fill.scheme === 'accent1', 'store the background theme slot');
  await stable();
  const revision = (await status()).revision;
  await switchDesktopTheme(context, '浅色', 'light');
  await select('3');
  await shapeTab();
  await openPalette('形状填充选项');
  const light = await until(async () => {
    const border = await style(themeFill, 'border-color');
    const label = await style(popover + ' .office-slide-color-group-label', 'color');
    return border !== dark.border && label !== dark.label
      && { border, label, sample: await style(themeFill + ' > span', 'background-color'), checker: await style(themeFill, 'background-image') };
  }, 'repaint themed control borders, labels, and checker in the light workbench');
  assert.equal(light.sample, dark.sample);
  assert.notEqual(light.checker, dark.checker);
  assert.equal((await status()).revision, revision);
  assert.equal((await drawing('3')).fill.scheme, 'accent3');
  await shot('pptx-ui-019-theme-palette-light');
  await key('Escape', 27);

  await saveDocument();
  const saved = unzipSync(readFileSync(file));
  const changedParts = Object.keys(original).filter(part => !Buffer.from(original[part]).equals(Buffer.from(saved[part])));
  assert.deepEqual(changedParts, ['ppt/slides/slide1.xml']);
  const xml = Buffer.from(saved[changedParts[0]]).toString();
  assert.match(xml, /<a:schemeClr val="accent3"><a:alpha val="65000"/u);
  assert.match(xml, /<a:schemeClr val="accent6"/u);
  assert.match(xml, /<a:schemeClr val="accent1"/u);
  await reopenSavedOffice(name, page);
  assert.equal((await drawing('3')).fill.scheme, 'accent3');
  assert.equal((await fontColor()).textPaint.scheme, 'accent6');
  assert.equal((await read()).background.fill.scheme, 'accent1');
  await mouseClick('.document-reading-controls:not([hidden]) button[aria-label="从当前页放映"]');
  const stagePaint = show + ' [data-presentation-shape="3"] > .office-slide-geometry > path';
  await until(() => evaluate('Boolean(' + ui(stagePaint) + ')'), 'render the saved slide artwork on stage');
  await until(async () => await style(stagePaint, 'fill') === shownFill, 'paint the original alpha and theme RGB in the actual stage');
  await shot('pptx-ui-019-reopened-theme-colors-on-stage');
  await hit('close the actual show', show + ' button[aria-label="关闭"]');
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples, { recursive: true });
    copyFileSync(file, join(savedChecklistSamples, 'pptx-ui-019-theme-colors-reopened.pptx'));
    writeFileSync(join(savedChecklistSamples, 'pptx-ui-019-color-picker-proof.json'), JSON.stringify({
      nativeFill, shownFill, fillPixel, dark, light, background: (await read()).background.fill, text: (await fontColor()).textPaint, changedParts,
    }, null, 2) + '\n');
  }
  passed('PPTX-UI-019 native theme slots, color previews and cancel, alpha, custom and recent colors, dark and light, reopened show');
}

export async function checkPptxThemesDesktop(context) {
  const { openOffice, reopenSavedOffice, saveDocument, evaluate, until, hit, ui, resize, shot,
    waitForForm, project, savedChecklistSamples, passed, activeDocument, host, call, mouseClick, mousePoint } = context;
  const page = '.document-body .slide-surface[data-document-page="1"]:not([hidden])';
  const swatch = page + ' [data-slide-text-object="slide:3"]';
  const rPr = page + ' [data-slide-text-object="slide:4"] .slide-text-box span';
  const form = '.form-popover form';
  const action = label => '.document-ribbon:not([hidden]) button[aria-label=' + JSON.stringify(label) + ']:not(:disabled)';
  const edit = async () => {
    await hit('enter presentation editor', 'button.document-mode[aria-label="编辑"]');
    await until(() => evaluate('Boolean(' + ui('.document-mode[aria-label="只读"]:not([aria-busy])') + ')'), 'finish loading the editable deck');
    await hit('open design tab', '[role=tab][aria-label="设计"]');
  };
  const deck = async () => (await host.runtime.dispatch('document.preview', { id: await activeDocument() })).content.presentation;
  const agent = async selector => (await host.runtime.dispatch('document.preview', { id: await activeDocument(),
    view: 'pptx-agent-ast', selector })).content.pptx;
  const status = async () => host.runtime.dispatch('document.status', { id: await activeDocument() });
  const fills = value => until(() => evaluate(`(() => {
    const node = ${ui(swatch)};
    return node && (getComputedStyle(node).backgroundColor === ${JSON.stringify(value)}
      || Array.from(node.querySelectorAll('svg > path')).some(path => getComputedStyle(path).fill === ${JSON.stringify(value)}));
  })()`), 'visible native scheme swatch ' + value);
  const font = value => until(() => evaluate(`getComputedStyle(${ui(rPr)}).fontFamily.includes(${JSON.stringify(value)})`), 'canvas typeface ' + value);
  const ux = async (name, field, value) => {
    await hit(name, action(name));
    const selector = form + ' [aria-label=' + JSON.stringify(field) + ']';
    await evaluate(`(() => {
      const item = ${ui(selector)};
      item.value = ${JSON.stringify(value)};
      item.form.requestSubmit();
    })()`);
    await waitForForm();
  };
  await resize(1540, 976);
  await openOffice(name, '.slide-surface[data-document-page="1"]');
  await fills('rgb(178, 62, 53)');
  await font('Arial');
  await edit();
  assert.equal(await evaluate(ui(action('切换演示文稿主题')) + '.getAttribute("aria-description")'), '整份文稿（6 页）');
  assert.equal(await evaluate(ui(action('更换母版配色')) + '.getAttribute("aria-description")'), '母版 Dispatch master');
  await ux('切换演示文稿主题', '主题', 'ppt/theme/theme3.xml');
  await fills('rgb(68, 125, 132)');
  assert.ok((await deck()).masters.every(master => master.theme.partPath === 'ppt/theme/theme3.xml'));
  assert.equal((await agent({ scope: 'shape', page: 1, shapeId: '3' })).shape.fill.color, '#447D84');
  await shot('checklist-pptx-54-native-theme-switch');
  await ux('更换母版配色', '强调色 2', '#256a55');
  await fills('rgb(37, 106, 85)');
  const palette = (await deck()).masters[0].theme.partPath;
  assert.notEqual(palette, 'ppt/theme/theme3.xml');
  assert.equal((await agent({ scope: 'master', masterPartPath: 'ppt/slideMasters/slideMaster1.xml' })).master.theme.colors.accent2, '#256A55');
  await hit('open native deck typeface replacement', action('替换全稿字体'));
  await evaluate(`(() => {
    const replacement = ${ui(form + ' input[aria-label="新字体"]')};
    replacement.value = 'Georgia'; replacement.form.requestSubmit();
  })()`);
  await waitForForm();
  await font('Georgia');
  const typeface = await agent({ scope: 'text', page: 1, shapeId: '4' });
  assert.equal(typeface.paragraphs.items[0].runs.items[0].fontFamily, 'Georgia');
  await shot('checklist-pptx-54-native-theme-palette-font');
  await saveDocument();
  const file = join(project, name);
  const parts = unzipSync(readFileSync(file));
  assert.match(Buffer.from(parts[palette]).toString(), /<a:accent2><a:srgbClr val="256A55"\s*\/><\/a:accent2>/u);
  assert.match(Buffer.from(parts['ppt/theme/theme3.xml']).toString(), /<a:accent2><a:srgbClr val="447D84"/u);
  assert.match(Buffer.from(parts['ppt/slides/slide1.xml']).toString(), /<a:latin typeface="Georgia"/u);
  await reopenSavedOffice(name, '.slide-surface[data-document-page="1"]');
  await fills('rgb(37, 106, 85)');
  await font('Georgia');
  assert.equal((await deck()).masters[1].theme.colors.accent2, '#447D84');
  await shot('checklist-pptx-54-native-theme-reopened');
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples, { recursive: true });
    copyFileSync(file, join(savedChecklistSamples, 'pptx-54-theme-palette-font-desktop-reopened.pptx'));
  }
  await edit();
  const inherited = page + ' .office-slide-inherited-layer > .slide-shape';
  const background = '.office-slide-background-picker';
  const scope = background + ' select[aria-label="应用范围"]';
  const color = background + ' input[aria-label="背景颜色"]';
  const openPicker = async () => {
    const { revision } = await status();
    await until(() => evaluate(ui('.document-body[data-preview-document-revision]') + '?.dataset.previewDocumentRevision === ' + JSON.stringify(String(revision))),
      'paint the current native revision before opening the scope picker');
    await hit('open scoped background formatting', action('设置背景格式'));
    await until(() => evaluate('getComputedStyle(' + ui(background) + ').opacity === "1"'), 'show the stable background inspector');
  };
  const currentFill = () => evaluate('getComputedStyle(' + ui(page) + ').backgroundColor');
  const backgroundFills = async () => (await deck()).slides.map(slide => slide.background.fill.color);
  const selectPage = async (page, modifiers = 0) => {
    const row = '.office-nav [data-slide-number="' + page + '"]';
    const at = await mousePoint(row);
    await call('Input.dispatchMouseEvent', { type: 'mousePressed', ...at, button: 'left', buttons: 1, clickCount: 1, modifiers });
    await call('Input.dispatchMouseEvent', { type: 'mouseReleased', ...at, button: 'left', clickCount: 1, modifiers });
    await until(() => evaluate(ui(row) + '?.getAttribute("aria-current") === "page"'), 'use the requested thumbnail as the active slide');
  };
  const design = () => hit('return to the design ribbon', '[role=tab][aria-label="设计"]');
  const setColor = hex => evaluate(`(() => { const input = ${ui(color)};
    input.value = ${JSON.stringify(hex)}; input.dispatchEvent(new Event('input', {bubbles:true}));
  })()`);
  const apply = async (target, hex) => {
    await openPicker();
    await evaluate(ui(scope) + '.value = ' + JSON.stringify(target));
    await setColor(hex);
    await hit('apply the chosen scope to the native package', background + ' button[type=submit]');
    await until(() => evaluate('!' + ui(background)), 'close the background picker after application');
  };
  const quick = label => '.office-quick-actions button[aria-label=' + JSON.stringify(label) + ']:not(:disabled)';
  const history = async label => {
    await until(() => evaluate('Boolean(' + ui(quick(label)) + ')'), 'enable the requested history action after projection');
    await mouseClick(quick(label));
  };

  await hit('display the inheritance markers', action('显示继承标记'));
  const initialRevision = (await status()).revision;
  const markedShape = await evaluate(`(() => { const shape = ${ui(inherited)};
    return { outline: getComputedStyle(shape).outlineStyle, selectable: shape.hasAttribute('data-slide-shape') };
  })()`);
  assert.deepEqual(markedShape, { outline: 'dashed', selectable: false });
  assert.equal(await evaluate('getComputedStyle(' + ui(swatch) + ').outlineStyle'), 'none');
  await shot('pptx-ui-105-inherited-decoration-markers');
  const initialBackground = await currentFill();
  const originalScopes = await backgroundFills();
  await openPicker();
  await setColor('#F0CF9B');
  await until(async () => await currentFill() === 'rgb(240, 207, 155)', 'show the proposed background on the live canvas');
  assert.equal((await status()).revision, initialRevision);
  await shot('pptx-ui-105-background-before-commit');
  for (const type of ['keyDown', 'keyUp']) await call('Input.dispatchKeyEvent', { type, key: 'Escape', code: 'Escape', windowsVirtualKeyCode: 27 });
  await until(async () => await currentFill() === initialBackground && await evaluate('!' + ui(background)),
    'Escape restores the authored background and closes the preview');
  assert.equal((await status()).revision, initialRevision);
  await switchDesktopTheme(context, '浅色', 'light');
  await fills('rgb(37, 106, 85)');
  assert.equal(await currentFill(), initialBackground);
  assert.equal(await evaluate('getComputedStyle(' + ui(inherited) + ').outlineStyle'), 'dashed');
  assert.equal((await status()).revision, initialRevision);
  await shot('pptx-ui-105-inherited-decoration-light');

  await design();
  await apply('current', '#F0CF9B');
  await until(async () => (await backgroundFills())[0] === '#F0CF9B', 'edit the current page background only');
  assert.deepEqual(await backgroundFills(), ['#F0CF9B', ...originalScopes.slice(1)]);
  await history('撤销');
  await until(async () => (await backgroundFills())[0] === originalScopes[0], 'restore the inherited background of the current slide');
  await selectPage(1);
  await selectPage(3, 4);
  await design();
  await openPicker();
  const options = await evaluate(`[...${ui(scope)}.options].map(item => [item.value, item.text])`);
  assert.deepEqual(options, [['current', '当前第 3 页'], ['selected', '选中幻灯片（2 页）'], ['all', '整份文稿（6 页）']]);
  await shot('pptx-ui-105-selected-pages-scope');
  await hit('dismiss the inspected background scope', background + ' button[aria-label="取消"]');
  const batch = (await status()).cursor;
  await apply('selected', '#E3D8A7');
  const recolored = originalScopes.map((background, index) => [0, 2].includes(index) ? '#E3D8A7' : background);
  await until(async () => (await backgroundFills())[2] === '#E3D8A7', 'apply the native color to the two selected slides');
  assert.deepEqual(await backgroundFills(), recolored);
  assert.equal((await status()).cursor, batch + 1);
  await history('撤销');
  await until(async () => (await status()).cursor === batch, 'undo the entire selected-page change');
  assert.deepEqual(await backgroundFills(), originalScopes);
  await history('重做');
  await until(async () => (await status()).cursor === batch + 1, 'redo the entire selected-page change');
  assert.deepEqual(await backgroundFills(), recolored);
  await apply('all', '#CFDDEF');
  await until(async () => (await status()).cursor === batch + 2, 'apply the background to the full displayed range');
  assert.deepEqual(await backgroundFills(), originalScopes.map(() => '#CFDDEF'));
  await history('撤销');
  await until(async () => (await status()).cursor === batch + 1, 'undo the full presentation background in one action');
  assert.deepEqual(await backgroundFills(), recolored);
  await saveDocument();
  await reopenSavedOffice(name, page);
  assert.deepEqual(await backgroundFills(), recolored);
  await edit();
  await selectPage(1);
  await hit('open the Slide show ribbon', '[role=tab][aria-label="放映"]');
  await mouseClick(action('从当前页放映'));
  const show = '.office-slideshow[open]';
  await until(() => evaluate('getComputedStyle(' + ui(show + ' .office-slideshow-stage .slide-surface') + ').backgroundColor === "rgb(227, 216, 167)"'),
    'paint the saved page color in the real slide show');
  await shot('pptx-ui-105-scoped-background-reopened-show');
  await hit('close the background presentation', show + ' button[aria-label="关闭"]');
  if (savedChecklistSamples) {
    copyFileSync(file, join(savedChecklistSamples, 'pptx-54-scoped-background-reopened.pptx'));
    writeFileSync(join(savedChecklistSamples, 'background-scope-evidence.json'), JSON.stringify({
      markedShape, initialBackground, originalScopes, options, recolored,
    }, null, 2) + '\n');
  }
  passed('PPTX-E079', 'PPTX-E080', 'PPTX-E081');
}
export async function checkPptxColorMappingDesktop(context) {
  const { openOffice,reopenSavedOffice,saveDocument,evaluate,until,hit,ui,resize,shot,waitForForm,project,
    savedChecklistSamples,passed,activeDocument,host }=context;
  const path=join(project,name);
  const parts=unzipSync(readFileSync(path));
  const editPart=(part,modify)=>{parts[part]=Buffer.from(modify(Buffer.from(parts[part]).toString()))};
  const slide='ppt/slides/slide1.xml', master='ppt/slideMasters/slideMaster1.xml';
  const mapping=Buffer.from(parts[master]).toString().match(/<p:clrMap ([^>]+)\/>/u)[1];
  editPart(master,s=>s.replace('bg1="lt1"','bg1="accent6"').replace('accent1="accent1"','accent1="accent4"'));
  const local=mapping.replace('bg1="lt1"','bg1="accent5"');
  const front='<a:schemeClr val="accent1"><a:lumMod val="50000"/><a:lumOff val="20000"/><a:alpha val="80000"/><a:alphaMod val="50000"/><a:alphaOff val="10000"/></a:schemeClr>';
  const back='<a:schemeClr val="bg1"><a:lumOff val="20000"/><a:lumMod val="50000"/><a:alpha val="80000"/><a:alphaOff val="10000"/><a:alphaMod val="50000"/></a:schemeClr>';
  editPart(slide,s=>s.replace('<a:schemeClr val="accent1"/>',front)
    .replace('<p:spTree>','<p:bg><p:bgPr><a:solidFill>'+back+'</a:solidFill></p:bgPr></p:bg><p:spTree>')
    .replace(/(TextBox 3.*?<a:prstGeom.*?<\/a:prstGeom>)<a:noFill\/>/su,'$1<a:solidFill><a:srgbClr val="173148"/></a:solidFill>')
    .replace('</p:sld>','<p:clrMapOvr><a:overrideClrMapping '+local+'/></p:clrMapOvr></p:sld>'));
  writeFileSync(path,zipSync(parts));
  const page='.document-body .slide-surface[data-document-page="1"]:not([hidden])';
  const ribbon='.document-ribbon:not([hidden]) ';
  const btn=label=>ribbon+'button[aria-label='+JSON.stringify(label)+']';
  const read=async()=>(await host.runtime.dispatch('document.preview',{id:await activeDocument()})).content.presentation.slides[0];
  const record=[];
  const inspect=async (step,color,bg)=>{
    const s=await read();
    const mark=s.elements.find(e=>e.id==='3');
    const fixed=s.elements.find(e=>e.id==='4');
    const agent=(await host.runtime.dispatch('document.preview',{id:await activeDocument(),view:'pptx-agent-ast',
      selector:{scope:'shape',page:1,shapeId:'3'}})).content.pptx.shape;
    const {fill}=s.background;
    assert.deepEqual([mark.fill.scheme,mark.fill.color,mark.fill.transparency,fill.scheme,fill.color,fill.transparency,
      fixed.fill.color],['accent1',color,50,'bg1',bg,55,'#173148']);
    assert.deepEqual(agent.fill,mark.fill);
    const rgba=[...Buffer.from(color.slice(1),'hex'),128];
    const visible=await until(()=>evaluate(`(() => {
      const el = ${ui(page+' [data-slide-text-object="slide:3"]')};
      if(!el)return;
      const values=[getComputedStyle(el).backgroundColor,...Array.from(el.querySelectorAll('svg > path'),path=>getComputedStyle(path).fill)];
      const ctx=document.createElement('canvas').getContext('2d');
      const expected=${JSON.stringify(rgba)};
      for(const css of values){
        ctx.clearRect(0,0,1,1);
        ctx.fillStyle=css;
        ctx.fillRect(0,0,1,1);
        const pixels=Array.from(ctx.getImageData(0,0,1,1).data);
        if(pixels.every((c,i)=>Math.abs(c-expected[i])<=1))return {css,pixels};
      }
    })()`),'mapped colour on the live canvas '+color);
    record.push({step,visible,mark:mark.fill,background:fill,theme:s.theme.partPath,layout:s.layout.partPath,bounds:mark.bounds});
  };
  const history=async (label,expected)=>{
    await hit(label,'.office-quick-actions button[aria-label="'+label+'"]:not(:disabled)');
    await until(async()=>(await read()).elements.find(e=>e.id==='3').fill.color===expected,'history '+label);
  };
  await resize(1720,1020);
  await openOffice(name,page);
  await inspect('page override','#1B66AC','#2D7A8E');
  await hit('edit','.document-mode[aria-label="编辑"]');
  await hit('open design',ribbon+'[role=tab][aria-label="设计"]');
  await hit('switch theme',btn('切换演示文稿主题'));
  await evaluate('(()=>{const field='+ui('.form-popover [aria-label="主题"]')+';field.value="ppt/theme/theme3.xml";field.form.requestSubmit()})()');
  await waitForForm();
  await inspect('theme3','#318182','#2D7A8E');
  await history('撤销','#1B66AC');
  await history('重做','#318182');
  await inspect('redo theme','#318182','#2D7A8E');
  await hit('restore the master mapping',btn('恢复母版配色映射')+':not(:disabled)');
  await until(async()=>!(await read()).localColorMap,'remove the local colour mapping');
  await inspect('master','#725792','#C96009');
  await history('撤销','#318182');
  await inspect('undo','#318182','#2D7A8E');
  await history('重做','#725792');
  await inspect('redo mapping','#725792','#C96009');
  await saveDocument();
  const saved=unzipSync(readFileSync(path));
  const native=Buffer.from(saved[slide]).toString();
  assert.match(native,/<a:masterClrMapping/u);
  assert.doesNotMatch(native,/<a:overrideClrMapping/u);
  assert.ok(native.includes(front)&&native.includes(back));
  await reopenSavedOffice(name,page);
  await inspect('cold','#725792','#C96009');
  for(const item of record)assert.deepEqual([item.layout,item.bounds],[record[0].layout,record[0].bounds]);
  await shot('pptx-theme-mapping-restored');
  if(savedChecklistSamples) {
    copyFileSync(path,join(savedChecklistSamples,'restored-color-map.pptx'));
    writeFileSync(join(savedChecklistSamples,'color-map.json'),JSON.stringify(record,null,2)+'\n');
  }
  passed('PPTX-PL07 master and page colour maps and transform order');
}
export async function checkPptxPaletteGalleryDesktop(context) {
  const {pptxGuideDesktopDriver}=await import('./check-pptx-slide-guides-desktop.mjs');
  const g=pptxGuideDesktopDriver(context);
  const {project,hit,evaluate,ui,until,resize,passed,savedChecklistSamples,host,activeDocument,call,reopenSavedOffice,saveDocument,shot}=context;
  const path=join(project,name);
  const zip=unzipSync(readFileSync(path));
  const first='ppt/slides/slide1.xml';
  zip[first]=Buffer.from(Buffer.from(zip[first]).toString().replace(/(TextBox 3.*?<a:prstGeom.*?<\/a:prstGeom>)<a:noFill\/>/su,
    '$1<a:solidFill><a:srgbClr val="173148"/></a:solidFill>'));
  writeFileSync(path,zipSync(zip));
  await resize(1810,1010);
  await g.open(name);
  await g.tab('设计');
  const original=await g.status(),before=await g.deck();
  const inspect=async()=>{
    const deck=await g.deck();
    const page=deck.slides[0];
    const shape=page.elements.find(e=>e.id==='3');
    const fixed=page.elements.find(e=>e.id==='4');
    const read=(await host.runtime.dispatch('document.preview',{id:await activeDocument(),view:'pptx-agent-ast',
      selector:{scope:'shape',page:1,shapeId:'3'}})).content.pptx.shape;
    assert.deepEqual(read.fill,shape.fill);
    assert.equal(fixed.fill.color,'#173148');
    return {swatch:shape.fill.color,scheme:shape.fill.scheme,fixed:fixed.fill.color,fonts:page.theme.fonts,
      masters:deck.masters.map(m=>({part:m.partPath,theme:m.theme.partPath,colors:m.theme.colors}))};
  };
  const initial=await inspect();
  assert.equal(initial.swatch,'#B23E35');
  await g.tool('配色方案');
  const target='ppt/theme/theme3.xml';
  const panel='.pptx-color-schemes',item=panel+' [data-palette-part="'+target+'"]';
  const sample='.office-center .office-slide-theme-preview';
  await g.wait(item,'native theme colour row');
  const choices=await evaluate('Array.from('+ui(panel)+'.children,row=>[row.textContent,row.dataset.palettePart,row.querySelectorAll("i").length])');
  assert.equal(choices.length,before.themes.length);
  assert.ok(choices.every(([title,part,n])=>title&&part&&n===10));
  const box=await g.box(item);
  const move=()=>call('Input.dispatchMouseEvent',{type:'mouseMoved',x:box.left+13,y:box.top+10});
  await move();
  await g.wait(sample+'[data-theme-sample="'+target+'"]','hover preview of target colours only');
  assert.deepEqual(await inspect(),initial);
  assert.equal((await g.status()).revision,original.revision);
  await shot('colour-scheme-preview');
  await call('Input.dispatchMouseEvent',{type:'mouseMoved',x:4,y:5});
  await until(()=>evaluate('!'+ui(sample)),'remove transient palette');
  assert.deepEqual(await inspect(),initial);
  await hit('commit new colours',item);
  const wait=async(color)=>{
    await until(async()=>(await g.drawing('3')).fill.color===color,'recolour master '+color);
    await g.painted();
    return inspect();
  };
  const changed=await wait('#447D84');
  assert.deepEqual(changed.fonts,initial.fonts);
  assert.equal(changed.scheme,initial.scheme);
  assert.deepEqual(changed.masters.slice(1),initial.masters.slice(1));
  await g.history('撤销');
  assert.deepEqual(await wait(initial.swatch),initial);
  await g.history('重做');
  assert.deepEqual(await wait(changed.swatch),changed);
  await saveDocument();
  await reopenSavedOffice(name,'.slide-surface[data-document-page="1"]');
  assert.deepEqual(await inspect(),changed);
  if(savedChecklistSamples){
    copyFileSync(path,join(savedChecklistSamples,'palette-reopened.pptx'));
    writeFileSync(join(savedChecklistSamples,'palette.json'),JSON.stringify({initial,choices,changed},null,2)+'\n');
  }
  passed('U-E03 transient palette, current master only, native reference and explicit RGB, undo redo and reopen');
}
