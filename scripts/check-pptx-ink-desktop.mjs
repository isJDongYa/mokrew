import assert from 'node:assert/strict';
import { copyFileSync, mkdirSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync } from 'fflate';

const name = 'pptx-68-editable-ink-and-show-annotations.pptx';
const ribbon = '.document-ribbon:not([hidden])';
const canvas = '.document-body .slide-surface[data-document-page="1"]';
const show = '.office-slideshow[open]';
const stage = show + ' .office-slideshow-stage .slide-surface';
const command = label => ribbon + ' button[aria-label=' + JSON.stringify(label) + ']';
const quote = JSON.stringify;
export const pptxInkFixtures = [name];

export async function checkPptxInkDesktop(context) {
  const { hit, mouseClick, until, evaluate, ui, call, shot, openOffice, activeDocument, saveDocument,
    reopenSavedOffice, resize, project, host, toggleMax, passed, savedChecklistSamples } = context;
  const count = selector => evaluate('document.querySelectorAll(' + quote(selector) + ').length');
  const model = async () => (await host.runtime.dispatch('document.preview', { id: await activeDocument() })).content.presentation;
  const nativeInk = async () => (await model()).slides[0].elements.filter(shape => shape.type === 'ink');
  const edit = () => hit('open the native slide editor', '.document-mode[aria-label="编辑"]');
  const ribbonTab = tab => hit('open ' + tab + ' ribbon', ribbon + ' [role=tab][aria-label=' + quote(tab) + ']');
  const drag = async (selector, normalized, onMove) => {
    const rect = await until(() => evaluate(`(() => {
      const item = ${ui(selector)};
      const b = item?.getBoundingClientRect();
      return b && b.width > 0 && { left:b.left, top:b.top, width:b.width, height:b.height };
    })()`), 'measure the actual drawing canvas');
    const points = normalized.map(([x,y]) => ({ x: rect.left + rect.width * x, y: rect.top + rect.height * y }));
    await call('Input.dispatchMouseEvent', { type:'mousePressed', ...points[0], button:'left', buttons:1, clickCount:1 });
    for (const point of points.slice(1)) await call('Input.dispatchMouseEvent', { type:'mouseMoved', ...point, button:'left', buttons:1 });
    if (onMove) await onMove();
    await call('Input.dispatchMouseEvent', { type:'mouseReleased', ...points.at(-1), button:'left', clickCount:1 });
  };
  const capture = async filename => {
    if (!savedChecklistSamples) return;
    mkdirSync(savedChecklistSamples, { recursive: true });
    copyFileSync(join(project, name), join(savedChecklistSamples, filename));
  };
  const base = unzipSync(readFileSync(join(project, name)));
  await resize(1550, 956);
  await openOffice(name, canvas);
  const legacy = canvas + ' .office-slide-ink svg';
  await until(async () => await count(legacy + ' polyline') === 2, 'show both native colors and omit pen-up travel');
  assert.deepEqual(await evaluate(`Array.from(document.querySelectorAll(${quote(legacy + ' polyline')})).map(node => node.getAttribute('stroke'))`), ['#256383', '#a34732']);
  await shot('checklist-pptx-68-authored-legacy-ink');
  await edit();
  await ribbonTab('绘图');
  await hit('select native ink pen', command('墨迹笔'));
  await drag(canvas, [[.15,.70],[.21,.60],[.27,.73],[.34,.64]], () =>
    until(async () => await count(canvas + ' .office-slide-ink-layer [data-live-ink]') === 1, 'see the real pointer trail before lifting the pen'));
  const added = await until(async () => (await nativeInk()).find(shape => shape.id !== '70'), 'create the native InkML stroke');
  await until(async () => await count(canvas + ' [data-slide-shape=' + quote(added.id) + '] .office-slide-ink polyline') === 1, 'draw the native inserted stroke');
  await saveDocument();
  const pkg = unzipSync(readFileSync(join(project, name)));
  assert.deepEqual(pkg['ppt/ink/oldInk.xml'], base['ppt/ink/oldInk.xml']);
  assert.deepEqual(pkg['ppt/media/oldInk.png'], base['ppt/media/oldInk.png']);
  assert.ok(pkg[added.partPath]);
  await capture('pptx-68-ink-added-desktop-reopened.pptx');
  await reopenSavedOffice(name, canvas);
  await edit();
  await ribbonTab('绘图');
  await hit('select the ink eraser', command('墨迹橡皮擦'));
  await mouseClick(canvas + ' [data-slide-shape=' + quote(added.id) + '] .office-slide-ink');
  await until(async () => (await nativeInk()).length === 1, 'erase the selected native InkML stroke only');
  await saveDocument();
  await reopenSavedOffice(name, canvas);
  assert.deepEqual((await nativeInk()).map(shape => shape.id), ['70']);
  assert.deepEqual(unzipSync(readFileSync(join(project, name)))['ppt/ink/oldInk.xml'], base['ppt/ink/oldInk.xml']);
  assert.equal(await count(legacy + ' polyline'), 2);
  await capture('pptx-68-ink-erased-desktop-reopened.pptx');

  await edit();
  await ribbonTab('放映');
  await mouseClick(command('从当前页放映'));
  const path = stage + ' .office-slide-ink-layer polyline';
  const tally = () => count(path);
  await hit('enable the slideshow ink pen', show + ' button[aria-label="放映墨迹笔"]');
  await drag(stage, [[.15,.7],[.3,.74],[.4,.64]]);
  await until(async () => await tally() === 1, 'draw temporary ink on the actual slideshow canvas');
  const temporaryPoints = await evaluate(ui(path) + '.getAttribute("points")');
  assert.equal((await nativeInk()).length, 1, 'temporary show ink has not modified the draft');
  await hit('hide temporary presentation ink', show + ' button[aria-label="隐藏放映墨迹"]');
  await until(() => evaluate('getComputedStyle(' + ui(path) + ').visibility === "hidden"'), 'remove display of temporary marks');
  assert.equal(await count(stage + ' .office-slide-ink polyline'), 2);
  await hit('restore temporary presentation ink', show + ' button[aria-label="恢复放映墨迹"]');
  await until(() => evaluate('getComputedStyle(' + ui(path) + ').visibility === "visible"'), 'restore the identical marks');
  assert.equal(await evaluate(ui(path) + '.getAttribute("points")'), temporaryPoints);
  await hit('enter the presentation pointer tool', show + ' button[aria-label="放映焦点工具"]');
  const marker = stage + ' .office-slide-focus-marker:not([hidden])';
  const pointer = await evaluate(`(() => { const b = ${ui(stage)}.getBoundingClientRect(); return { x:b.x+b.width*.5, y:b.y+b.height*.48 }; })()`);
  await call('Input.dispatchMouseEvent', { type:'mouseMoved', ...pointer });
  await until(async () => await count(marker) === 1, 'draw a focus marker at the real pointer');
  await shot('checklist-pptx-68-presentation-annotations-and-focus');
  await hit('close the show without recording optional ink', show + ' button[aria-label="关闭"]');
  await until(async () => await count(show) === 0, 'exit the temporary marks session');
  assert.equal((await nativeInk()).length, 1);

  await hit('choose to keep ink from the slideshow entry', command('保留放映墨迹'));
  await mouseClick(command('从当前页放映'));
  await hit('enable the slideshow pen for the retaining run', show + ' button[aria-label="放映墨迹笔"]');
  await drag(stage, [[.62,.33],[.71,.47],[.8,.34]]);
  await until(async () => await tally() === 1, 'draw one mark to keep');
  await hit('persist ink via the native slideshow exit', show + ' button[aria-label="关闭"]');
  await until(async () => (await nativeInk()).length === 2, 'turn the retained mark into a native InkML stroke');
  await saveDocument();
  await reopenSavedOffice(name, canvas);
  assert.equal((await nativeInk()).length, 2);
  assert.equal(await count(canvas + ' .office-slide-ink polyline'), 3);
  await shot('checklist-pptx-68-retained-native-ink-reopened');
  await capture('pptx-68-slideshow-ink-desktop-reopened.pptx');
  await toggleMax(false);
  passed('PPTX-P193','PPTX-E210','PPTX-E211','PPTX-E311','PPTX-E312','PPTX-E314','PPTX-E323','PPTX-E324');
}
