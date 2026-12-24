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
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync } from 'fflate';
import { applyLiveWorkbenchTheme } from './check-pptx-visual-theme-desktop.mjs';

const geometry = 'pptx-18-canvas-geometry-and-groups.pptx';
const animation = 'pptx-19-object-clipboard-and-trigger.pptx';
const comments = 'pptx-52-native-review-anchors.pptx';

export const pptxThemeContinuityFixtures = [geometry, animation, comments];

const ribbon = '.document-ribbon:not([hidden])';
const pane = '.office-properties:not([hidden])';
const surface = index => '.document-body .slide-surface[data-document-page="' + index + '"]:not([hidden])';
const tab = label => ribbon + ' [role="tab"][aria-label=' + JSON.stringify(label) + ']';
const command = label => ribbon + ' button[aria-label=' + JSON.stringify(label) + ']';
const quick = label => '.office-quick-actions button[aria-label=' + JSON.stringify(label) + ']:not(:disabled)';
const editor = '.document-mode[aria-label="编辑"]';
const form = '.form-popover[style]';

export async function checkPptxThemeContinuityDesktop(context) {
  const { activeDocument, call, evaluate, hit, host, mouseClick, openOffice, passed, project, reopenSavedOffice, resize,
    saveDocument, savedChecklistSamples, shot, toggleMax, ui, until } = context;
  const visible = selector => evaluate(`Boolean(${ui(selector)}?.getClientRects().length)`);
  const key = async (key, windowsVirtualKeyCode) => {
    for (const type of ['keyDown', 'keyUp']) await call('Input.dispatchKeyEvent', { type, key, code: key, windowsVirtualKeyCode });
  };
  const status = async () => {
    const id = await activeDocument();
    const { revision, cursor, dirty } = await host.runtime.dispatch('document.status', { id });
    return { id, revision, cursor, dirty };
  };
  const presentation = async () => (await host.runtime.dispatch('document.preview', { id: await activeDocument() })).content.presentation;
  const enter = async name => {
    await openOffice(name, surface(1));
    if (await visible(editor)) await hit('open the native presentation for editing', editor);
    await until(() => visible(ribbon), 'mount the editing ribbon');
  };
  const nextFixture = async name => { await toggleMax(false); await enter(name) };
  const chooseTab = label => hit('open the ' + label + ' ribbon', tab(label));
  const apply = theme => applyLiveWorkbenchTheme(context, theme);
  const evidence = {};
  const compare = async (label, reflow, constant, stateExpression, surfaces) => {
    const plan = { ...reflow, ...constant };
    const selectors = surfaces ?? [...new Set(Object.values(plan).map(([selector]) => selector))];
    await evaluate(`window.pptxThemeNodes = ${JSON.stringify(selectors)}.map(selector => document.querySelector(selector));
      window.pptxThemeFocus = document.activeElement;`);
    const snapshot = () => evaluate(`(() => {
      const plan = ${JSON.stringify(plan)};
      const nodes = ${JSON.stringify(selectors)}.map(selector => document.querySelector(selector));
      const colors = {};
      for (const [name, [selector, property]] of Object.entries(plan)) {
        const target = document.querySelector(selector);
        if (!target?.getClientRects().length) throw new Error('Missing live appearance witness ' + selector);
        colors[name] = getComputedStyle(target)[property];
      }
      return { colors, focus: document.activeElement === window.pptxThemeFocus,
        sameElements: nodes.every((node, index) => node && node === window.pptxThemeNodes[index]),
        state: ${stateExpression} };
    })()`);
    const dark = await snapshot();
    assert.ok(dark.focus && dark.sameElements);
    const prior = await status();
    await shot('pptx-ui-038-' + label + '-dark');
    await apply('light');
    const light = await snapshot();
    assert.ok(light.focus && light.sameElements, JSON.stringify({ label, light }));
    assert.deepEqual(light.state, dark.state, label);
    assert.deepEqual(await status(), prior, label);
    for (const name of Object.keys(reflow)) assert.notEqual(light.colors[name], dark.colors[name], label + ' ' + name);
    for (const name of Object.keys(constant)) assert.equal(light.colors[name], dark.colors[name], label + ' ' + name);
    await shot('pptx-ui-038-' + label + '-light');
    await apply('dark');
    assert.deepEqual(await snapshot(), dark, label + ' dark restored');
    assert.deepEqual(await status(), prior, label);
    evidence[label] = { dark, light, document: prior };
  };

  await resize(1630, 990);
  await apply('dark');
  await enter(geometry);
  const slide = surface(1);
  const shape = slide + ' [data-slide-shape="4"]';
  const bounds = async () => (await presentation()).slides[0].elements.find(item => item.id === '4').bounds;
  const originalArchive = unzipSync(readFileSync(join(project, geometry)));
  const originalShape = await bounds();
  const initial = await status();
  await hit('select the authored shape for the pending edit', shape);
  await evaluate(ui(shape) + '.focus()');
  await key('ArrowRight', 39);
  await until(async () => {
    const { revision, dirty } = await status();
    return dirty && revision > initial.revision && await evaluate(`
      ${ui(slide)}?.dataset.documentRevision === ${JSON.stringify(String(revision))}
      && Boolean(${ui(shape + '.office-active-object')})`);
  }, 'paint the pending native revision before opening the layout gallery');
  const moved = await bounds();
  assert.ok(moved.x > originalShape.x);
  assert.equal((await status()).dirty, true);
  await chooseTab('开始');
  await mouseClick(command('版式'));
  const gallery = '.office-slide-layout-picker';
  const selectedLayout = gallery + ' .office-slide-layout-current';
  const thumb = '.office-nav [aria-current="page"] .slide-surface';
  await until(() => visible(selectedLayout), 'show the real current layout selection and its preview');
  await compare('live-layout', {
    menu: [gallery, 'backgroundColor'],
    selectedLayout: [selectedLayout, 'outlineColor'],
    ribbon: [ribbon, 'backgroundColor'],
    objectSelection: [shape + '.office-active-object', 'outlineColor'],
  }, {
    slideBackground: [slide, 'backgroundColor'],
    thumbnailBackground: [thumb, 'backgroundColor'],
  }, `({
    shape: ${ui(shape + '.office-active-object')}?.dataset.slideShape,
    slide: ${ui(slide)}?.dataset.documentPage,
    layout: ${ui(selectedLayout)}?.dataset.layoutPart,
    activeThumbnail: document.querySelector('.office-nav [aria-current="page"]')?.dataset.slideNumber,
  })`);
  assert.equal(evidence['live-layout'].dark.state.shape, '4');
  await key('Escape', 27);
  await until(async () => !await visible(gallery), 'dismiss the layout gallery by keyboard');
  await hit('undo the pending authored geometry edit', quick('撤销'));
  await until(async () => (await bounds()).x === originalShape.x, 'undo the exact shape position');
  await hit('redo the pending authored geometry edit', quick('重做'));
  await until(async () => (await bounds()).x === moved.x, 'redo the exact shape position');
  await saveDocument();
  await reopenSavedOffice(geometry, slide);
  assert.deepEqual(await bounds(), moved);
  const saved = unzipSync(readFileSync(join(project, geometry)));
  const changedParts = [...new Set([...Object.keys(originalArchive), ...Object.keys(saved)])].filter(part =>
    !originalArchive[part] || !saved[part] || !Buffer.from(saved[part]).equals(originalArchive[part]));
  assert.deepEqual(changedParts, ['ppt/slides/slide1.xml']);
  evidence.savedGeometry = { original: originalShape, moved, changedParts };

  await nextFixture(animation);
  await chooseTab('动画');
  await hit('show the modeless animation pane', command('动画窗格'));
  const row = pane + ' .slide-animation-current';
  await hit('choose the authored animation from the pane', pane + ' [data-animation-control="select"]');
  await until(() => visible(row), 'the right pane and corresponding slide target are selected');
  await hit('open options for the selected animation', row + ' button[aria-label="动画选项"]');
  const delay = form + ' input[aria-label="延迟（毫秒）"]';
  await until(() => visible(delay), 'open the animation timing form');
  await evaluate(ui(delay) + '.focus()');
  const effectsBefore = (await presentation()).slides[0].animations;
  await compare('live-animation', {
    row: [row, 'backgroundColor'],
    timing: [row + ' .office-slide-animation-bar', 'backgroundColor'],
    form: [form, 'backgroundColor'],
    input: [delay, 'backgroundColor'],
  }, {
    slideBackground: [slide, 'backgroundColor'],
  }, `({
    selectedEffect: ${ui(row)}?.dataset.slideAnimation,
    activeTarget: document.querySelector('.office-active-object[data-slide-shape]')?.dataset.slideShape,
    delay: ${ui(delay)}?.value,
  })`);
  assert.ok(evidence['live-animation'].dark.state.selectedEffect);
  await key('Escape', 27);
  await until(async () => !await visible(delay), 'dismiss the unchanged timing form');
  assert.deepEqual((await presentation()).slides[0].animations, effectsBefore);

  await nextFixture(comments);
  await chooseTab('审阅');
  await hit('open the modeless review pane', command('批注窗格'));
  const modern = pane + ' .slide-comment-card[data-slide-comment-kind="modern"]';
  const anchored = await until(() => evaluate(`Array.from(document.querySelectorAll(${JSON.stringify(modern)}))
    .find(card => card.textContent.includes("Check the heading on the transfer drawing."))?.dataset.slideComment`),
  'find the existing anchored review thread');
  const card = modern + '[data-slide-comment=' + JSON.stringify(anchored) + ']';
  await hit('focus the anchored comment and its slide', card + ' button[aria-label="定位批注"]');
  await until(() => visible(surface(2) + ' [data-slide-shape="2"].office-active-object'),
    'focus the original drawing on the second slide');
  await hit('open actions for the active comment', card + ' button[aria-label="更多批注操作"]');
  await hit('open a reply to the existing review thread', '.overlay-layer [role="menuitem"][aria-label="回复批注"]');
  const reply = form + ' textarea[aria-label="批注内容"]';
  await until(() => evaluate('document.activeElement === ' + ui(reply)), 'the review reply field owns its caret');
  const draft = 'Keep the pending reply';
  await call('Input.insertText', { text: draft });
  await evaluate(ui(reply) + '.setSelectionRange(5, 12)');
  await compare('live-comments', {
    card: [card, 'backgroundColor'],
    markerOrEdge: [card, 'borderLeftColor'],
    form: [form, 'backgroundColor'],
    reply: [reply, 'backgroundColor'],
  }, {
    slideBackground: [surface(2), 'backgroundColor'],
  }, `({
    slide: ${ui(surface(2))}?.dataset.documentPage,
    target: ${ui(surface(2) + ' .office-active-object')}?.dataset.slideShape,
    comment: ${ui(card)}?.dataset.slideComment,
    active: ${ui(card)}?.dataset.wordCommentActive,
    draft: ${ui(reply)}?.value,
    selection: [${ui(reply)}?.selectionStart, ${ui(reply)}?.selectionEnd],
  })`, [pane, form, reply]);
  assert.equal(evidence['live-comments'].dark.state.draft, draft);
  assert.deepEqual(evidence['live-comments'].dark.state.selection, [5, 12]);
  assert.equal(evidence['live-comments'].dark.state.slide, '2');
  assert.equal(evidence['live-comments'].dark.state.active, 'true');
  await key('Escape', 27);
  await until(async () => !await visible(reply), 'cancel the reply without creating an authored comment');
  assert.equal((await status()).dirty, false);

  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples, { recursive: true });
    writeFileSync(join(savedChecklistSamples, 'pptx-theme-continuity-proof.json'), JSON.stringify(evidence, null, 2) + '\n');
  }
  passed('PPTX-UI-038 live layout, animation and review surfaces');
}
