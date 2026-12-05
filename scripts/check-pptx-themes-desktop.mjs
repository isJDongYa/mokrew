import assert from 'node:assert/strict';
import { copyFileSync, mkdirSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync } from 'fflate';

const name = 'pptx-54-theme-gallery-and-font-replacement.pptx';
export const pptxThemeFixtures = [name];

export async function checkPptxThemesDesktop(context) {
  const { openOffice, reopenSavedOffice, saveDocument, evaluate, until, hit, ui, resize, shot,
    waitForForm, project, savedChecklistSamples, passed, activeDocument, host } = context;
  const page = '.document-body .slide-surface[data-document-page="1"]:not([hidden])';
  const swatch = page + ' [data-slide-text-object="slide:3"]';
  const rPr = page + ' [data-slide-text-object="slide:4"] .slide-text-box span';
  const form = '.form-popover form';
  const action = label => '.document-ribbon:not([hidden]) button[aria-label=' + JSON.stringify(label) + ']:not(:disabled)';
  const deck = async () => (await host.runtime.dispatch('document.preview', { id: await activeDocument() })).content.presentation;
  const agent = async selector => (await host.runtime.dispatch('document.preview', { id: await activeDocument(),
    view: 'pptx-agent-ast', selector })).content.pptx;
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
  await hit('enter presentation editor', 'button.document-mode[aria-label="编辑"]');
  await hit('open design tab', '[role=tab][aria-label="设计"]');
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
  passed('PPTX-E079', 'PPTX-E080', 'PPTX-E081');
}
