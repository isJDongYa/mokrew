import assert from 'node:assert/strict';
import { copyFileSync, existsSync, mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync } from 'fflate';
import { createCanvas, loadImage } from '@napi-rs/canvas';

const name = 'pptx-56-native-background-picture-and-pattern.pptx';
export const pptxBackgroundFixtures = [name];

const close = (pixel, expected, tolerance = 4) => expected.every((value, index) => Math.abs(pixel[index] - value) <= tolerance);

export async function checkPptxBackgroundsDesktop(context) {
  const { openOffice, reopenSavedOffice, saveDocument, evaluate, until, hit, ui, resize, shot,
    waitForForm, project, savedChecklistSamples, passed, activeDocument, host, call } = context;
  const paper = page => '.document-body .slide-surface[data-document-page="' + page + '"]:not([hidden])';
  const pixmap = async bytes => {
    const image = await loadImage(bytes);
    const canvas = createCanvas(image.width, image.height);
    const ctx = canvas.getContext('2d');
    ctx.drawImage(image, 0, 0);
    return { width: image.width, height: image.height, ctx };
  };
  const colors = async (page, expected) => until(async () => {
    const bounds = await evaluate(`(() => {
      const element = ${ui(paper(page))};
      if (!element) return;
      const surface = element.getBoundingClientRect();
      const viewport = element.closest('.document-body').getBoundingClientRect();
      const left = Math.ceil(Math.max(surface.left, viewport.left)) + 8;
      const top = Math.ceil(Math.max(surface.top, viewport.top)) + 8;
      const right = Math.floor(Math.min(surface.right, viewport.right)) - 8;
      const bottom = Math.floor(Math.min(surface.bottom, viewport.bottom)) - 8;
      return { x: left, y: top, width: right - left, height: bottom - top };
    })()`);
    if (!bounds || bounds.width < 100 || bounds.height < 100 || bounds.x < 0 || bounds.y < 0) return false;
    const screenshot = await call('Page.captureScreenshot', { format: 'png' });
    const { ctx } = await pixmap(Buffer.from(screenshot.data, 'base64'));
    const bytes = ctx.getImageData(bounds.x, bounds.y, bounds.width, bounds.height).data;
    const counts = expected.map(() => 0);
    for (let at = 0; at < bytes.length; at += 16) {
      const pixel = bytes.subarray(at, at + 4);
      for (const [index, value] of expected.entries()) if (close(pixel, value, 9)) counts[index]++;
    }
    return counts.every(count => count > 300);
  }, 'slide ' + page + ' paints ' + expected.map(color => color.join(',')).join(' and '));
  const part = join(project, name);
  const alternate = join(project, 'alternate-background.png');
  writeFileSync(alternate, unzipSync(readFileSync(part))['ppt/media/alternate-background.png']);

  const action = label => '.document-ribbon:not([hidden]) button[aria-label=' + JSON.stringify(label) + ']:not(:disabled)';
  const deck = async () => (await host.runtime.dispatch('document.preview', { id: await activeDocument() })).content.presentation;
  const fill = async page => (await deck()).slides[page - 1].background.fill;
  const agent = async page => (await host.runtime.dispatch('document.preview', { id: await activeDocument(),
    view: 'pptx-agent-ast', selector: { scope: 'slide', page } })).content.pptx.slide;
  const tileReflected = () => until(() => evaluate(`(() => {
    const tile = ${ui(paper(2))};
    return tile?.dataset.slideBackground === 'tile'
      && decodeURIComponent(tile.style.backgroundImage).includes('scale(-1 1)');
  })()`), 'native texture is reflected in its painted repetition');
  const editDesign = async () => {
    await hit('edit presentation backgrounds', 'button.document-mode[aria-label="编辑"]');
    await until(() => evaluate('Boolean(' + ui('.document-mode[aria-label="只读"]:not([aria-busy])') + ')'), 'finish restoring the editable backgrounds');
    await hit('open design tab', '[role=tab][aria-label="设计"]');
  };
  const select = async page => {
    const thumbnail = '.office-nav [data-slide-number="' + page + '"]';
    await hit('select slide ' + page, thumbnail);
    await until(() => evaluate(ui(thumbnail) + '?.getAttribute("aria-current") === "page" && Boolean(' + ui(paper(page)) + ')'),
      'slide ' + page + ' is visible and active');
  };
  const form = async (label, fields) => {
    await hit(label, action(label));
    await evaluate(`(() => {
      const panel = document.querySelector('.form-popover form');
      const values = ${JSON.stringify(fields)};
      for (const control of panel.querySelectorAll('[aria-label]')) {
        const label = control.getAttribute('aria-label');
        if (Object.hasOwn(values, label)) control.value = values[label];
      }
      panel.requestSubmit();
    })()`);
    await waitForForm();
  };
  const pick = async label => {
    await hit(label, action(label));
    const picker = '.path-picker[open]';
    const address = ui(picker + ' .path-picker-toolbar input');
    const row = ui(picker + ' .path-picker-row[data-path=' + JSON.stringify(alternate) + ']');
    await until(() => evaluate('Boolean(' + address + ')'), 'desktop background image picker opens');
    await evaluate(`(() => { const address = ${address}; address.value = ${JSON.stringify(project)}; address.form.requestSubmit() })()`);
    await until(() => evaluate('Boolean(' + row + ')'), 'picker lists packaged test1 bitmap');
    await evaluate(`${row}.click(); ${ui(picker + ' .path-picker-accept')}.click()`);
    await until(() => evaluate('!' + ui(picker)), 'selected background bitmap opens');
  };

  await resize(1780, 1100);
  await openOffice(name, paper(1));
  await hit('show one complete slide', '.document-reading-controls button[aria-label="单页查看"]');
  await hit('fit the entire slide', '.document-reading-controls button[aria-label="适应整页"]');
  await colors(1, [[206,35,75], [37,129,91], [40,88,191], [230,185,59]]);
  await editDesign();
  await pick('图片填充');
  await until(async () => (await fill(1)).partPath !== 'ppt/media/background-quadrants.png', 'import becomes a slide image relationship');
  assert.equal((await agent(1)).authoredBackground.fill.mode, 'stretch');
  await colors(1, [[218,79,54], [15,124,106], [199,149,27], [18,60,113]]);
  await shot('checklist-pptx-56-native-background-picture');

  const output = savedChecklistSamples ?? project;
  mkdirSync(output, { recursive: true });
  await call('Page.setDownloadBehavior', { behavior: 'allow', downloadPath: output });
  const exported = join(output, 'Picture background-background.png');
  try {
    await hit('save rendered background as PNG', action('保存背景为图像'));
    await until(() => existsSync(exported), 'desktop downloads the selected background PNG');
  } finally { await call('Page.setDownloadBehavior', { behavior: 'default' }) }
  const image = await pixmap(readFileSync(exported));
  assert.deepEqual([image.width, image.height], [1280, 720]);
  assert.ok(close(image.ctx.getImageData(12, 12, 1, 1).data, [218,79,54,255]));
  assert.ok(close(image.ctx.getImageData(1268, 708, 1, 1).data, [18,60,113,255]));

  await select(2);
  await colors(2, [[170,40,80], [18,139,118], [56,66,173], [228,173,46]]);
  await form('调整纹理平铺', {
    '水平比例（%）': '200', '垂直比例（%）': '175', '水平偏移（pt）': '2', '垂直偏移（pt）': '-1',
    '对齐方式': 'ctr', '交替翻转': 'x',
  });
  assert.deepEqual((await fill(2)).tile, { scaleX: 200, scaleY: 175, offsetX: 25400, offsetY: -12700, alignment: 'ctr', flip: 'x' });
  assert.equal((await agent(2)).authoredBackground.fill.tile.scaleX, 200);
  await colors(2, [[170,40,80], [18,139,118], [56,66,173], [228,173,46]]);
  await tileReflected();
  await shot('checklist-pptx-56-native-background-texture');

  await select(3);
  await colors(3, [[66,35,91], [233,242,221]]);
  await form('图案填充', { '图案': 'ltDnDiag', '前景色': '#7a1943', '背景色': '#e0f3ea' });
  assert.equal((await fill(3)).preset, 'ltDnDiag');
  assert.equal((await agent(3)).authoredBackground.fill.foreground.color, '#7A1943');
  await colors(3, [[122,25,67], [224,243,234]]);
  await shot('checklist-pptx-56-native-background-pattern');
  await saveDocument();
  const beforeRemoval = unzipSync(readFileSync(part));
  assert.match(Buffer.from(beforeRemoval['ppt/slides/slide2.xml']).toString(), /<a:tile sx="200000" sy="175000" tx="25400" ty="-12700"/u);
  assert.match(Buffer.from(beforeRemoval['ppt/slides/slide3.xml']).toString(), /<a:pattFill prst="ltDnDiag"/u);
  if (savedChecklistSamples) copyFileSync(part, join(output, 'pptx-56-backgrounds-desktop-before-removal.pptx'));

  await reopenSavedOffice(name, paper(1));
  await select(1);
  const inserted = (await fill(1)).partPath;
  await colors(1, [[218,79,54], [15,124,106], [199,149,27], [18,60,113]]);
  await editDesign();
  await hit('remove the selected image background', action('移除背景图片'));
  await until(async () => (await deck()).slides[0].backgroundOrigin === 'layout', 'removing picture restores native layout background');
  assert.equal((await agent(1)).authoredBackground, undefined);
  const color = (await fill(1)).color;
  await colors(1, [Array.from(Buffer.from(color.slice(1), 'hex'))]);
  await saveDocument();
  const bytes = unzipSync(readFileSync(part));
  assert.equal(bytes[inserted], undefined);
  assert.ok(bytes['ppt/media/background-quadrants.png']);
  await reopenSavedOffice(name, paper(1));
  await colors(1, [Array.from(Buffer.from(color.slice(1), 'hex'))]);
  await shot('checklist-pptx-56-native-background-removed-reopened');
  await editDesign();
  await select(2);
  await colors(2, [[170,40,80], [18,139,118], [56,66,173], [228,173,46]]);
  assert.equal((await fill(2)).tile.flip, 'x');
  await tileReflected();
  await select(3);
  await colors(3, [[122,25,67], [224,243,234]]);
  await select(4);
  await colors(4, [[206,35,75], [37,129,91], [40,88,191], [230,185,59]]);
  if (savedChecklistSamples) copyFileSync(part, join(output, 'pptx-56-backgrounds-desktop-reopened.pptx'));
  passed('PPTX-E084', 'PPTX-E085', 'PPTX-E086', 'PPTX-E087', 'PPTX-E088');
}
