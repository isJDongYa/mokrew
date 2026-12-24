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
import { copyFileSync, readFileSync, writeFileSync } from 'node:fs';
import { basename, join } from 'node:path';
import { pathToFileURL } from 'node:url';
import { strFromU8, unzipSync } from 'fflate';
import { pptxGuideDesktopDriver } from './check-pptx-slide-guides-desktop.mjs';
import { switchDesktopTheme } from './check-pptx-visual-theme-desktop.mjs';

const colorFixture = 'regressions/xsd-vendor-transitions/ms-pptx-guide-attributes.pptx';
const legacyFixture = 'pptx-10-saved-view-and-guides.pptx';
export const pptxGuideAppearanceFixtures = [colorFixture, legacyFixture];
const paper = '.office-center .document-body .slide-surface[data-document-page="1"]:not([hidden])';
const stage = '.office-slideshow[open] .office-slideshow-stage';
const guide = id => paper + ` [data-slide-guide-id="${id}"]`;
const readout = '.office-slide-gesture-readout';
const button = label => `button[aria-label=${JSON.stringify(label)}]`;
const menu = label => `[role^=menuitem][aria-label=${JSON.stringify(label)}]`;
const units = 12_700;

function checkPackage(source, saved, expected) {
  const before = unzipSync(source), after = unzipSync(saved);
  assert.deepEqual(Object.keys(before).sort(), Object.keys(after).sort());
  assert.deepEqual(Object.keys(before).filter(part => !Buffer.from(before[part]).equals(after[part])).sort(), expected.toSorted());
  return { before, after };
}

export async function checkPptxGuideAppearanceDesktop(context) {
  const { call, evaluate, hit, passed, project, reopenSavedOffice, resize, saveDocument, savedChecklistSamples, shot,
    toggleMax, tree, ui, until } = context;
  const { deck, status, drawing, wait, box, edit, open, tab, history, painted, nextFrame, cancel, guideRibbon, drag,
    present } = pptxGuideDesktopDriver(context);
  const guides = async () => (await deck()).viewProperties.guides;
  const guideModel = async id => (await guides()).find(item => item.id === id);
  const expect = (predicate, label) => until(async () => predicate(await guides()), label);
  const readPaint = (selector, axis) => evaluate(`getComputedStyle(${ui(selector)}).border${axis === 'x' ? 'Left' : 'Top'}Color`);
  const disabled = (label) => evaluate(`${ui(menu(label))}?.disabled === true`);
  const menuFor = async label => {
    await tab('视图');
    await hit(label, await guideRibbon(label));
  };
  const manage = async (label, action) => {
    await menuFor('管理参考线');
    await hit('open the actions for the targeted guide', menu(label));
    await hit(action, menu(action));
  };
  const paintColor = async (label, value) => {
    await manage(label, '参考线颜色');
    const form = '.form-popover form';
    const input = form + ' input[type=color]';
    await wait(input, 'open the real reference line color editor');
    await evaluate(`${ui(input)}.value = ${JSON.stringify(value)}; ${ui(form)}.requestSubmit()`);
    await until(() => evaluate(`!${ui(form)}`), 'commit the guide color from the application form');
    await painted();
  };
  const guidePoint = async id => {
    const [line, view] = await Promise.all([box(guide(id)), box(paper)]);
    return { x: line.left + .25, y: view.top + view.height * .47 };
  };
  const rightClick = async point => {
    await call('Input.dispatchMouseEvent', { type: 'mousePressed', ...point, button: 'right', buttons: 2, clickCount: 1 });
    await call('Input.dispatchMouseEvent', { type: 'mouseReleased', ...point, button: 'right', clickCount: 1 });
  };
  const verifyPosition = async (id, axis, target) => {
    const [surface, line, targetDeck] = await Promise.all([box(paper), box(guide(id)), deck()]);
    const screen = axis === 'x' ? (line.left - surface.left) / surface.width : (line.top - surface.top) / surface.height;
    const native = axis === 'x' ? targetDeck.slideSize.width : targetDeck.slideSize.height;
    assert.ok(Math.abs(screen - target / native) < .001);
    return screen;
  };

  await resize(1680, 1000);
  const name = basename(colorFixture);
  const file = join(project, name);
  const source = readFileSync(file);
  await open(name);
  const layout = (await deck()).slides[0].layout.partPath;
  const baseline = await guides();
  assert.deepEqual(baseline.map(item => [item.id, item.position, item.color]), [[101, 135 * units, '#B74762'], [102, 188.75 * units, '#526792']]);
  await switchDesktopTheme(context, '深色', 'dark');
  const authoredDark = [await readPaint(guide(101), 'x'), await readPaint(guide(102), 'y')];
  assert.deepEqual(authoredDark, ['rgb(183, 71, 98)', 'rgb(82, 103, 146)']);
  const authoredPosition = [await verifyPosition(101, 'x', 135 * units), await verifyPosition(102, 'y', 188.75 * units)];
  assert.equal(await evaluate(`document.querySelectorAll(${JSON.stringify(paper + ' [data-slide-guide-id]')}).length`), 2);
  await shot('pptx-054-native-guide-colors-dark');
  await switchDesktopTheme(context, '浅色', 'light');
  assert.deepEqual([await readPaint(guide(101), 'x'), await readPaint(guide(102), 'y')], authoredDark);
  await shot('pptx-054-native-guide-colors-light');

  await rightClick(await guidePoint(101));
  await wait(menu('复制参考线'), 'show the actual guide context menu at the pointer');
  const cursor = (await status()).cursor;
  await hit('duplicate the original guide from its context menu', menu('复制参考线'));
  const duplicated = await expect(items => items.length === 3 && items.at(-1), 'add a duplicate with a new native guide ID');
  const id = duplicated.id;
  assert.notEqual(id, 101);
  assert.equal(duplicated.color, '#B74762');
  assert.equal(duplicated.position, 147 * units);
  assert.equal((await status()).cursor, cursor + 1);
  await history('撤销');
  await expect(items => items.length === 2, 'undo the native guide duplication');
  await history('重做');
  await expect(items => items.some(item => item.id === id), 'restore the duplicate ID on redo');
  await painted();

  const originalLabel = 'Left inspection margin · 垂直 · 135 pt';
  const copyLabel = 'Left inspection margin · 垂直 · 147 pt';
  await paintColor(copyLabel, '#245e39');
  await expect(items => items.find(item => item.id === id)?.color === '#245E39', 'change only the duplicated guide color');
  await history('撤销');
  await expect(items => items.find(item => item.id === id)?.color === '#B74762', 'undo the guide color change');
  await history('重做');
  await expect(items => items.find(item => item.id === id)?.color === '#245E39', 'redo the guide color change');
  await painted();
  await manage(copyLabel, '使用工作台参考线颜色');
  await expect(items => items.some(item => item.id === id && item.color === undefined), 'restore the workbench-owned color');
  await painted();
  const defaultLight = await readPaint(guide(id), 'x');
  assert.equal(defaultLight, 'rgb(86, 99, 115)');
  await switchDesktopTheme(context, '深色', 'dark');
  const defaultDark = await readPaint(guide(id), 'x');
  assert.equal(defaultDark, 'rgb(97, 108, 122)');
  assert.equal(await readPaint(guide(101), 'x'), authoredDark[0]);
  await history('撤销');
  await expect(items => items.some(item => item.id === id && item.color === '#245E39'), 'retain the intended saved color after verifying the default');
  await painted();

  await manage(originalLabel, '锁定参考线');
  await expect(items => items.some(item => item.id === 101 && item.locked), 'commit an explicit guide lock');
  await history('撤销');
  await expect(items => items.some(item => item.id === 101 && !item.locked), 'undo the guide lock without changing coordinates');
  await history('重做');
  await expect(items => items.some(item => item.id === 101 && item.locked), 'redo the guide lock');
  await painted();
  await wait(guide(101) + '[data-slide-guide-locked]', 'draw the locked guide with a passive dashed line');
  for (const label of ['设置参考线位置', '删除参考线']) {
    await menuFor(label);
    await wait(menu(originalLabel), 'show the locked guide in the applicable menu');
    assert.equal(await disabled(originalLabel), true);
    await cancel();
  }
  const startPoint = await guidePoint(101);
  assert.equal(await evaluate(`Boolean(document.elementFromPoint(${startPoint.x}, ${startPoint.y})?.closest('[data-slide-guide-id="101"]'))`), false);
  const originalBounds = (await drawing('5')).bounds;
  const snap = paper + ' .office-slide-smart-guide[data-slide-snap="reference"][data-orientation="vertical"]';
  await drag('5', async action => {
    await action.to(135 * units, action.initial.y, 3);
    await wait(snap, 'snap an editable drawing to the locked guide');
    assert.equal(await readPaint(snap, 'x'), authoredDark[0]);
    assert.equal((await guideModel(101)).position, 135 * units);
    await shot('pptx-054-locked-guide-with-native-color-snapping');
  });
  const at = x => until(async () => (await drawing('5')).bounds.x === x, 'check the published object position');
  await at(135 * units);
  await history('撤销');
  await at(originalBounds.x);
  await history('重做');
  await at(135 * units);
  await painted();
  assert.deepEqual((await drawing('5')).bounds, { ...originalBounds, x: 135 * units });

  await manage(copyLabel, '删除参考线');
  await expect(items => items.length === 2, 'delete the unlocked duplicate');
  await history('撤销');
  await expect(items => items.some(item => item.id === id), 'restore the duplicate after deletion');
  await history('重做');
  await expect(items => items.length === 2, 'redo deleting the same duplicate');
  await history('撤销');
  await expect(items => items.some(item => item.id === id), 'choose to keep the colored copy in the saved document');
  await painted();

  await saveDocument();
  const saved = readFileSync(file);
  const native = checkPackage(source, saved, ['ppt/presentation.xml', 'ppt/viewProps.xml', 'ppt/slides/slide1.xml']);
  const notes = parts => strFromU8(parts['ppt/presentation.xml']).match(/<p15:notesGuideLst[^>]*>.*?<\/p15:notesGuideLst>/su)?.[0];
  assert.ok(notes(native.before));
  assert.equal(notes(native.before), notes(native.after), 'leave the independent notes guide XML byte-for-byte intact');
  const { createPptxDocumentSession } = await import(pathToFileURL(join(tree,
    'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime/session.js')).href);
  const independent = createPptxDocumentSession(file, saved);
  let schema;
  try {
    schema = await independent.validateSchema({});
    assert.ok(schema.checkedParts > 0, JSON.stringify(schema));
    assert.equal(schema.invalidParts, 0, JSON.stringify(schema));
    const applyGuides = update => {
      const view = independent.ast().presentation.viewProperties;
      return independent.apply({ ...view, guides: update(view.guides), kind: 'presentation.setViewProperties' });
    };
    assert.throws(() => applyGuides(items => items.filter(item => item.id !== 101)), /Unlock the PPTX guide/u);
    assert.throws(() => applyGuides(items => items.map(item => item.id === 101
      ? { ...item, position: item.position + units } : item)), /Unlock the PPTX guide/u);
    applyGuides(items => items.map(item => item.id === 101 ? { ...item, locked: false } : item));
    applyGuides(items => items.map(item => item.id === 101 ? { ...item, position: item.position + units } : item));
    const unlocked = createPptxDocumentSession(file, independent.serialize());
    try {
      assert.equal(unlocked.ast().presentation.viewProperties.guides[0].position, 136 * units);
      assert.equal(unlocked.ast().presentation.viewProperties.guides[0].locked, undefined);
    } finally {
      unlocked.close();
    }
  } finally {
    independent.close();
  }
  await reopenSavedOffice(name, paper);
  await edit();
  const cold = await guides();
  assert.deepEqual(cold.map(item => [item.id, item.color, Boolean(item.locked), item.position]), [
    [101, '#B74762', true, 135 * units], [102, '#526792', false, 188.75 * units], [id, '#245E39', false, 147 * units],
  ]);
  assert.equal((await deck()).slides[0].layout.partPath, layout);
  await wait(guide(101) + '[data-slide-guide-locked]', 'restore the saved locked guide while reopening');
  await shot('pptx-054-locked-and-colored-guides-reopened');
  await present();
  const projected = await until(() => evaluate(`(() => {
    const stage = ${ui(stage)};
    const screen = stage?.querySelector('.slide-surface')?.getBoundingClientRect();
    const drawing = stage?.querySelector('[data-presentation-shape="5"]')?.getBoundingClientRect();
    if (screen?.width && drawing?.width) return (drawing.left - screen.left) / screen.width;
  })()`), 'show the saved object without guide overlays on the actual stage');
  assert.ok(Math.abs(projected - 135 * units / (await deck()).slideSize.width) < .001);
  await hit('exit the reopened show', '.office-slideshow[open] ' + button('关闭'));
  await toggleMax(false);

  await open(legacyFixture);
  const legacyPath = join(project, legacyFixture);
  const legacySource = readFileSync(legacyPath);
  const legacyView = await guides();
  assert.equal(legacyView[0].id, undefined);
  await paintColor('垂直 · 144 pt', '#8c3c96');
  await expect(items => items[0].color === '#8C3C96' && items[0].id !== undefined, 'store a new native color on a legacy guide');
  await manage('水平 · 96.125 pt', '锁定参考线');
  await expect(items => items[1].locked && !items[1].color, 'lock the other legacy guide and keep its automatic color');
  await history('撤销');
  await expect(items => !items[1].locked, 'undo locking the other legacy guide');
  await history('重做');
  await expect(items => items[1].locked, 'redo locking the other legacy guide');
  await painted();
  await saveDocument();
  checkPackage(legacySource, readFileSync(legacyPath), ['ppt/presentation.xml']);
  await reopenSavedOffice(legacyFixture, paper);
  await edit();
  const legacyCold = await guides();
  assert.deepEqual(legacyCold.map(item => item.position), legacyView.map(item => item.position));
  assert.equal(legacyCold[0].color, '#8C3C96');
  assert.equal(legacyCold[1].color, undefined);
  assert.equal(legacyCold[1].locked, true);
  assert.equal(await readPaint(guide(legacyCold[1].id), 'y'), defaultDark);
  await present();
  await hit('exit the legacy file show without guide overlays', '.office-slideshow[open] ' + button('关闭'));
  if (savedChecklistSamples) {
    copyFileSync(file, join(savedChecklistSamples, 'pptx-054-colored-guides-reopened.pptx'));
    copyFileSync(legacyPath, join(savedChecklistSamples, 'pptx-054-legacy-guides-reopened.pptx'));
    writeFileSync(join(savedChecklistSamples, 'pptx-054-guide-appearance-proof.json'), JSON.stringify({
      authoredDark, authoredPosition, defaultLight, defaultDark, baseline, duplicated, cold, legacyCold,
      projected, originalBounds, layout, notesPreserved: true, checkedSchemaParts: schema.checkedParts,
      invalidSchemaParts: schema.invalidParts,
    }, null, 2) + '\n');
  }
  passed('PPTX-054 real guide color, duplication, lock, removal, locked snapping, and saved view/document interoperability');
  await toggleMax(false);
}
