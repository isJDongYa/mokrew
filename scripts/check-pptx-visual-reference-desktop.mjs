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
import { createCanvas, loadImage } from '@napi-rs/canvas';
import { unzipSync } from 'fflate';

const file = 'pptx-75-master-font-transform-comparison.pptx';
const page = index => '.office-center > .document-body .slide-surface[data-document-page="' + index + '"]:not([hidden])';
const shape = (index,id) => page(index) + ' [data-slide-text-object="slide:' + id + '"]';
const ribbon = '.document-ribbon:not([hidden])';
const title = label => ribbon + ' [role=tab][aria-label=' + JSON.stringify(label) + ']';
const chrome = '.document-reading-controls:not([hidden])';
const form = '.form-popover';
const colors = ['rgb(203, 233, 242)', 'rgb(248, 238, 197)', 'rgb(203, 233, 242)', 'rgb(235, 222, 246)', 'rgb(246, 217, 230)', 'rgb(241, 228, 210)'];
const layouts = [6,14,6,15,6,7];
const authoredWidth = 12191695;
const authoredHeight = 6858000;
const group = { x: 2978150, y: 2413000, width: 5562600, height: 2571750,
  chX: 2914650, chY: 2400300, chWidth: 5562600, chHeight: 2071750 };
const children = [
  { id: 4, x: 2914650, y: 2400300, width: 2381250, height: 895350, rotation: 18 },
  { id: 5, x: 6248400, y: 4162425, width: 2228850, height: 809625, rotation: 0 },
];
export const pptxVisualReferenceFixtures = [file];

function spin(x, y, degrees) {
  const angle = degrees * Math.PI / 180;
  return [x * Math.cos(angle) - y * Math.sin(angle), x * Math.sin(angle) + y * Math.cos(angle)];
}

function childRectangle(child, angle) {
  const corners = [[-1,-1],[1,-1],[1,1],[-1,1]].map(([x,y]) => {
    const [dx,dy] = spin(x*child.width/2, y*child.height/2, child.rotation);
    const sourceX = child.x + child.width/2 + dx - group.chX;
    const sourceY = child.y + child.height/2 + dy - group.chY;
    const [rx,ry] = spin(group.width/2 - sourceX * group.width/group.chWidth, sourceY * group.height/group.chHeight - group.height/2, angle);
    return [group.x+group.width/2+rx, group.y+group.height/2+ry];
  });
  return [Math.min(...corners.map(c=>c[0]))/authoredWidth, Math.min(...corners.map(c=>c[1]))/authoredHeight,
    Math.max(...corners.map(c=>c[0]))/authoredWidth, Math.max(...corners.map(c=>c[1]))/authoredHeight];
}

export async function checkPptxVisualReferenceDesktop(context) {
  const { openOffice, saveDocument, reopenSavedOffice, evaluate, valueOf, ui, hit, resize, shot, until, passed,
    toggleMax, project, savedChecklistSamples, waitForForm, call } = context;
  const byPage = index => '.office-nav [data-slide-number="' + index + '"]';
  const layout = ribbon + ' button[aria-label="版式"]';
  const findVisible = selector => until(() => evaluate(`Boolean(${ui(selector)})`), 'render ' + selector);
  const jump = async (index, edit = false) => {
    if (edit) await hit('edit the selected native layout on page ' + index, byPage(index));
    else await valueOf(chrome + ' input[aria-label="页码"]', String(index));
    await findVisible(page(index));
  };
  const geometry = async (index,id) => evaluate(`(() => {
    const paper = ${ui(page(index))}.getBoundingClientRect();
    const bounds = ${ui(shape(index,id))}.getBoundingClientRect();
    return [(bounds.left-paper.left)/paper.width, (bounds.top-paper.top)/paper.height,
      (bounds.right-paper.left)/paper.width, (bounds.bottom-paper.top)/paper.height];
  })()`);
  const color = (index, expected) => until(() => evaluate(`getComputedStyle(${ui(page(index))}).backgroundColor === ${JSON.stringify(expected)}`), 'show the actual master paint for slide ' + index);
  const closeEnough = (actual, expected, description) => assert.ok(actual.every((n,i) => Math.abs(n-expected[i]) <= .0025),
    `${description} · observed ${actual.map(n=>n.toFixed(5))} · expected ${expected.map(n=>n.toFixed(5))}`);
  const paintChartOverlap = async () => {
    const clip = await evaluate(`(() => {
      const bounds = ${ui(shape(6,801))}.getBoundingClientRect();
      return {x:Math.floor(bounds.left+bounds.width*.55), y:Math.floor(bounds.top+bounds.height*.48), width:1,height:1,scale:1};
    })()`);
    const { data } = await call('Page.captureScreenshot', { format: 'png', clip, captureBeyondViewport: true, fromSurface: true });
    const picture = await loadImage(Buffer.from(data,'base64'));
    const pixels = createCanvas(1,1).getContext('2d');
    pixels.drawImage(picture,0,0);
    return [...pixels.getImageData(0,0,1,1).data];
  };
  const chartOrder = () => evaluate(`(() => {
    const chart = ${ui(shape(6,5))};
    const shade = ${ui(shape(6,801))};
    return [Boolean(chart?.querySelector('canvas.office-chart')), Boolean(chart?.compareDocumentPosition(shade) & Node.DOCUMENT_POSITION_FOLLOWING)];
  })()`);
  const chartPixels = () => evaluate(ui(shape(6,5) + ' canvas.office-chart') + '.toDataURL()');
  const font = () => evaluate(`(() => {
    const box = ${ui(shape(3,701) + ' .slide-text-box')};
    const span = box.querySelector('.slide-text-paragraph span');
    const style = getComputedStyle(span);
    const canvas = document.createElement('canvas').getContext('2d');
    canvas.font = style.fontSize + ' ' + style.fontFamily;
    return {family:style.fontFamily, size:parseFloat(style.fontSize), fixed:Math.abs(canvas.measureText('WWW').width-canvas.measureText('iii').width)<.05,
      clipped:box.hasAttribute('data-slide-text-clipped'), scroll:box.scrollHeight, height:box.clientHeight};
  })()`);
  const groupCoordinates = async angle => {
    for (const child of children) closeEnough(await geometry(4,child.id), childRectangle(child,angle), 'native child ' + child.id + ' at group angle ' + angle);
  };

  await resize(1600,980);
  await openOffice(file,page(1));
  for (let index=1; index<=6; index++) { await jump(index); await color(index,colors[index-1]); }
  const old = unzipSync(readFileSync(join(project,file)));
  await hit('edit the actual six-page native document', '.document-mode[aria-label="编辑"]');
  await hit('show the native layout assignment', title('开始'));
  for (let index=1; index<=6; index++) {
    await jump(index,true);
    await until(() => evaluate(ui(layout) + '?.dataset.layoutPart === '+ JSON.stringify('ppt/slideLayouts/slideLayout'+layouts[index-1]+'.xml')),
      'select the authored layout from the correct master on page '+index);
  }
  await jump(1,true);
  await until(() => evaluate(ui(layout) + '?.dataset.layoutPart === "ppt/slideLayouts/slideLayout6.xml"'), 'activate page one in the actual layout control');
  await hit('open the native layout thumbnails', layout);
  await hit('choose the target layout thumbnail', '.office-slide-layout-option[data-layout-part="ppt/slideLayouts/slideLayout14.xml"]');
  await color(1,colors[1]);
  closeEnough((await geometry(1,2)).slice(0,2), [1320000/authoredWidth,490000/authoredHeight], 'new master title placeholder');
  await shot('checklist-pptx-75-multiple-master-layouts');

  await jump(3,true);
  await until(async () => (await font()).clipped, 'show the measured text clipping indicator for the fixed family');
  const before = await font();
  assert.match(before.family, /Menlo/u);
  assert.equal(before.fixed,true);
  assert.ok(before.scroll > before.height + 15);
  await findVisible(shape(3,701) + ' .slide-text-overflow:not([hidden])');
  await shot('checklist-pptx-75-fixed-font-source-clipping');
  await hit('select the actual overflowing native shape', shape(3,701));
  await hit('open native text controls', title('开始'));
  const autoFit = ribbon + ' select[aria-label="文字自适应"]:not(:disabled)';
  await findVisible(autoFit);
  await valueOf(autoFit,'text-autofit');
  await until(async () => { const after=await font(); return after.size < before.size*.8 && !after.clipped && after.fixed; },
    'fit the same full fixed-font paragraph without clipping');

  await jump(4,true);
  await groupCoordinates(20);
  await shot('checklist-pptx-75-group-rotated-with-child');
  await hit('select the authored transformed parent group', page(4) + ' [data-slide-shape="7"]');
  await hit('open geometric object commands', ribbon + ' [data-office-tab=shape]');
  await hit('edit the actual native group rotation', ribbon + ' button[aria-label="旋转"]');
  await valueOf(form + ' input[aria-label="角度"]','-30');
  await hit('apply native group rotation',form + ' button[type=submit]');
  await waitForForm();
  await until(async () => { const actual=await geometry(4,4); return Math.abs(actual[0]-childRectangle(children[0],-30)[0])<=.0025; },
    'render the independently calculated rotated child coordinates');
  await groupCoordinates(-30);

  await jump(6,true);
  assert.deepEqual(await chartOrder(),[true,true]);
  const top=await paintChartOverlap();
  assert.deepEqual(top,[226,68,85,255]);
  await shot('checklist-pptx-75-shape-above-native-chart');
  const shade = page(6) + ' [data-slide-shape="801"]';
  await hit('select chart inspection shade', shade);
  await findVisible(shade + '.office-active-object');
  await hit('open native arrangement controls', ribbon + ' [data-office-tab=shape]');
  await hit('open native layer ordering menu', ribbon + ' button[aria-label="图层顺序"]:not(:disabled)');
  await hit('send the opaque shape beneath the native chart', '[role=menuitem][aria-label="置于底层"]:not(:disabled)');
  await until(async () => (await chartOrder())[1] === false,'render the actual native chart above the previously blocking shape');
  const chart=await paintChartOverlap();
  const intrinsic=await chartPixels();
  assert.notDeepEqual(chart,top);
  console.log('PPTX overlapping native chart RGBA',JSON.stringify({shapeOverChart:top,chartOverShape:chart}));
  await shot('checklist-pptx-75-native-chart-revealed');
  await saveDocument();
  const saved = unzipSync(readFileSync(join(project,file)));
  const touched = new Set(['ppt/slides/_rels/slide1.xml.rels','ppt/slides/slide3.xml','ppt/slides/slide4.xml','ppt/slides/slide6.xml']);
  for (const entry of Object.keys(old)) {
    if (touched.has(entry)) assert.notDeepEqual(saved[entry],old[entry],entry);
    else assert.deepEqual(saved[entry],old[entry],entry);
  }
  await reopenSavedOffice(file,page(1));
  await color(1,colors[1]);
  closeEnough((await geometry(1,2)).slice(0,2), [1320000/authoredWidth,490000/authoredHeight], 'reopened native master title');
  await jump(3);
  await until(async () => { const after=await font(); return !after.clipped && after.fixed && after.size < before.size*.8; }, 'reopen fixed-font fit from the saved paper');
  await jump(4);
  await groupCoordinates(-30);
  await jump(6);
  assert.deepEqual(await chartOrder(),[true,false]);
  assert.notDeepEqual(await paintChartOverlap(),top);
  assert.equal(await chartPixels(),intrinsic);
  await shot('checklist-pptx-75-visual-reference-native-reopen');
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples,{recursive:true});
    copyFileSync(join(project,file),join(savedChecklistSamples,'comparison-75-visual-geometry-native-reopen.pptx'));
  }
  passed('PPTX-V131','PPTX-V132','PPTX-V133','PPTX-V134');
  await toggleMax(false);
}
