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
import { join } from 'node:path';
import { unzipSync } from 'fflate';
import { openSlidePathPointTool, pptxPathPointsFixtures } from './check-pptx-path-points-desktop.mjs';
import { pptxGuideDesktopDriver } from './check-pptx-slide-guides-desktop.mjs';
import { applyLiveWorkbenchTheme } from './check-pptx-visual-theme-desktop.mjs';

export { pptxPathPointsFixtures };
const [fixture] = pptxPathPointsFixtures;
const paper = '.office-center .document-body .slide-surface[data-document-page="1"]:not([hidden])';
const shape = paper + ' [data-slide-text-object="slide:4"]';
const vector = shape + ' > .office-slide-geometry';
const points = shape + ' > .office-slide-path-points';
const tangent = points + ' .office-slide-path-tangents line';
const point = address => points + ' [data-path-point=' + JSON.stringify(address) + ']';
const menu = label => '[role^=menuitem][aria-label=' + JSON.stringify(label) + ']';
const button = label => 'button[aria-label=' + JSON.stringify(label) + ']';
const nativePoint = ({ x, y }) => ({ x: Number(x), y: Number(y) });
const offset = (point, origin) => ({ x: point.x - origin.x, y: point.y - origin.y });
const length = ({ x,y }) => Math.hypot(x,y);
const fit = '.slide-status-tools ' + button('适应整页');
const zoom = '.slide-status-tools input[data-zoom]';
const stage = '.office-slideshow[open]';

function links(model) {
  const commands = model.paths[0].commands;
  const anchor = nativePoint(commands[1].points[2]);
  const before = offset(nativePoint(commands[1].points[1]), anchor);
  const after = offset(nativePoint(commands[2].points[0]), anchor);
  return { anchor, before, after, incoming: length(before), outgoing: length(after),
    cross: Math.abs(before.x * after.y - before.y * after.x) / (length(before) * length(after)) };
}

export async function checkPptxPathEditingDesktop(context) {
  const { call, evaluate, hit, mouseClick, mousePoint, passed, project, reopenSavedOffice, resize, saveDocument,
    savedChecklistSamples, shot, ui, until, valueOf } = context;
  const { deck, drawing, history, hitShape, mouse, nextFrame, open, painted, status, tab, wait } = pptxGuideDesktopDriver(context);
  const geometry = async () => (await drawing('4')).geometry;
  const native = async () => (await geometry()).source;
  const outline = selector => evaluate(`[...${ui(selector)}.querySelectorAll(':scope > path')].map(path => path.getAttribute('d'))`);
  const count = () => evaluate(`document.querySelectorAll(${JSON.stringify(tangent)}).length`);
  const focus = () => evaluate('document.activeElement?.dataset.pathPoint');
  const color = () => evaluate(`getComputedStyle(${ui(tangent)}).stroke`);
  const checked = label => evaluate(`${ui(menu(label))}?.getAttribute('aria-checked')`);
  const rightClick = async target => {
    await call('Input.dispatchMouseEvent', { type: 'mousePressed', ...target, button: 'right', buttons: 2, clickCount: 1 });
    await call('Input.dispatchMouseEvent', { type: 'mouseReleased', ...target, button: 'right', clickCount: 1 });
  };
  const activate = async label => {
    await wait(menu(label), 'open the real ' + label + ' path menu item');
    await mouseClick(menu(label));
  };
  const startAction = async address => rightClick(await mousePoint(point(address)));
  const setMode = async (label, expected, address) => {
    await startAction(address);
    assert.equal(await checked(expected), 'true');
    await activate(label);
  };
  const committed = async (before, label) => {
    await until(async () => (await status()).cursor === before.cursor + 1, label);
    await painted();
    return native();
  };
  const replay = async (before, after) => {
    await history('撤销');
    await painted();
    assert.deepEqual(await native(), before);
    await history('重做');
    await painted();
    assert.deepEqual(await native(), after);
  };
  const drag = async (address, dx, dy, label) => {
    const prior = await native(), before = await status(), earlier = await outline(vector);
    const start = await mousePoint(point(address));
    const end = { x: start.x + dx, y: start.y + dy };
    await mouse('mousePressed', start);
    await mouse('mouseMoved', end);
    await until(async () => (await outline(vector))[0] !== earlier[0], 'update both adjacent segments on the active canvas');
    const preview = await outline(vector);
    assert.equal((await status()).revision, before.revision);
    assert.deepEqual(await native(), prior);
    assert.equal(preview[1], earlier[1]);
    if (label) await shot(label);
    await mouse('mouseReleased', end);
    const current = await committed(before, 'commit one native point drag');
    assert.deepEqual(await outline(vector), preview);
    await replay(prior, current);
    return current;
  };
  const projectPoint = native => evaluate(`(() => {
    const svg = ${ui(vector)};
    const { width, height } = svg.viewBox.baseVal;
    const { x, y } = new DOMPoint(${native.x} * width / 100000, ${native.y} * height / 100000).matrixTransform(svg.getScreenCTM());
    return { x, y };
  })()`);

  await resize(1680, 990);
  await applyLiveWorkbenchTheme(context, 'dark');
  const sourceFile = join(project, fixture), source = unzipSync(readFileSync(sourceFile));
  await open(fixture);
  const baseline = await native();
  const layout = (await deck()).slides[0].layout.partPath;
  const selected = await hitShape('4');
  await mouse('mousePressed', selected);
  await mouse('mouseReleased', selected);
  await tab('绘图工具');
  await openSlidePathPointTool(context);
  await wait(point('0:0:0'), 'paint independent vertex controls in the desktop app');
  assert.equal(await count(), 1, 'an end vertex only shows the applicable handle');
  const beforeInsert = await status();
  const cubicMiddle = { x: 45125, y: 10500 };
  await rightClick(await projectPoint(cubicMiddle));
  await activate('增加顶点');
  const split = await committed(beforeInsert, 'split the cubic at the clicked edge');
  const first = split.paths[0].commands;
  assert.deepEqual(first.map(part => part.kind), ['moveTo', 'cubicBezTo', 'cubicBezTo', 'lnTo', 'quadBezTo', 'close']);
  assert.deepEqual(nativePoint(first[1].points[2]), cubicMiddle);
  assert.deepEqual(first[2].points[2], baseline.paths[0].commands[1].points[2]);
  assert.deepEqual(split.paths[1], baseline.paths[1]);
  assert.equal(await count(), 2, 'the selected anchor has two visible tangent links');
  assert.equal(await focus(), '0:1:2');
  const dark = await color();
  await shot('pptx-069-two-theme-tangent-links-dark');
  await applyLiveWorkbenchTheme(context, 'light');
  await wait(tangent, 'keep the selected tangent visible after changing appearance');
  const light = await color();
  assert.notEqual(light, dark);
  const stroke = await evaluate(`[${ui(tangent)}.getAttribute('vector-effect'),getComputedStyle(${ui(tangent)}).strokeWidth]`);
  assert.deepEqual(stroke, ['non-scaling-stroke', '1px']);
  await shot('pptx-069-two-theme-tangent-links-light');
  await replay(baseline, split);

  const vertex = '0:1:2', incoming = '0:1:1', outgoing = '0:2:0';
  await mouseClick(point(vertex));
  await valueOf(zoom, '10');
  await until(async () => await count() < 2, 'hide overlapping tangent handles at 10%');
  const short = await count();
  await valueOf(zoom, '200');
  await until(async () => await count() === 2, 'reveal both short tangent handles by zooming in');
  await mouseClick(fit);
  await nextFrame();

  const beforeSmooth = await status();
  await setMode('平滑点', '对称点', vertex);
  const smooth = await committed(beforeSmooth, 'apply smooth mode through the visible point menu');
  const smoothLinks = links(smooth);
  assert.ok(smoothLinks.cross < .001 && Math.abs(smoothLinks.incoming - smoothLinks.outgoing) > 1000);
  await replay(split, smooth);
  const pulledSmooth = await drag(incoming, -8, 16, 'pptx-069-smooth-tangent-live-preview');
  const afterSmooth = links(pulledSmooth);
  assert.ok(afterSmooth.cross < .001 && Math.abs(afterSmooth.outgoing - smoothLinks.outgoing) < 1);
  assert.notDeepEqual(afterSmooth.after, smoothLinks.after);
  const beforeSymmetry = await status();
  await setMode('对称点', '平滑点', vertex);
  const symmetric = await committed(beforeSymmetry, 'switch to symmetric topology');
  assert.ok(Math.abs(links(symmetric).incoming - links(symmetric).outgoing) < 1);
  await replay(pulledSmooth, symmetric);
  const pulledSymmetric = await drag(outgoing, 11, 9);
  const afterSymmetry = links(pulledSymmetric);
  assert.ok(afterSymmetry.cross < .001 && Math.abs(afterSymmetry.incoming - afterSymmetry.outgoing) < 1.5);
  const beforeCorner = await status();
  await setMode('角点', '对称点', vertex);
  const corner = await committed(beforeCorner, 'separate the corner tangents immediately');
  assert.ok(links(corner).cross > .075);
  await replay(pulledSymmetric, corner);
  const pulledCorner = await drag(incoming, -6, -14);
  assert.deepEqual(links(pulledCorner).after, links(corner).after);

  const numericBefore = await status();
  await startAction(vertex);
  await activate('精调出侧手柄');
  const xField = '.form-popover input[aria-label="路径 X"]';
  await wait(xField, 'open the contextual numeric handle control');
  const requested = Number(pulledCorner.paths[0].commands[2].points[0].x) + 900;
  await evaluate(`${ui(xField)}.value = ${JSON.stringify(String(requested))}`);
  await mouseClick('.form-popover button[type="submit"]');
  const precise = await committed(numericBefore, 'commit exact handle coordinates');
  assert.equal(precise.paths[0].commands[2].points[0].x, String(requested));
  await replay(pulledCorner, precise);

  const moved = await drag(vertex, 14, 20, 'pptx-068-corner-anchor-live-drag');
  assert.notDeepEqual(links(moved).anchor, links(precise).anchor);
  assert.deepEqual([links(moved).before, links(moved).after], [links(precise).before, links(precise).after]);
  const beforeDelete = await status();
  await startAction(vertex);
  await activate('删除顶点');
  const shortened = await committed(beforeDelete, 'delete the selected vertex through its physical context menu');
  assert.equal(shortened.paths[0].commands.length, first.length - 1);
  await until(async () => await focus() === '0:0:0', 'restore canvas focus to the neighboring vertex after deletion');
  const deleteFocus = await focus();
  await replay(moved, shortened);

  const afterDelete = await geometry();
  const resolved = afterDelete.paths[0].points;
  const a = resolved.find(p => p.step === 2 && !p.control), b = resolved.find(p => p.step === 3 && p.control);
  const c = resolved.find(p => p.step === 3 && !p.control);
  const edge = await projectPoint({ x: .25 * a.nativeX + .5 * b.nativeX + .25 * c.nativeX,
    y: .25 * a.nativeY + .5 * b.nativeY + .25 * c.nativeY });
  const beforeClick = await status();
  await mouse('mousePressed', edge, 1);
  await mouse('mouseReleased', edge, 1);
  const final = await committed(beforeClick, 'insert at the second edge by using Option with the pointer');
  assert.equal(final.paths[0].commands.length, first.length);
  assert.deepEqual(final.paths[1], baseline.paths[1]);
  await replay(shortened, final);
  await startAction('1:0:0');
  await wait(menu('删除顶点'), 'reach the deletion limit of the original open arc');
  assert.equal(await evaluate(`${ui(menu('删除顶点'))}.disabled`), true);
  await shot('pptx-070-minimum-vertex-protection');
  await call('Input.dispatchKeyEvent', { type: 'rawKeyDown', key: 'Escape', code: 'Escape', windowsVirtualKeyCode: 27 });
  await call('Input.dispatchKeyEvent', { type: 'keyUp', key: 'Escape', code: 'Escape', windowsVirtualKeyCode: 27 });
  const expected = await outline(vector);
  await saveDocument();
  const written = unzipSync(readFileSync(sourceFile));
  assert.deepEqual(Object.keys(written).sort(), Object.keys(source).sort());
  const parts = Object.keys(source).filter(part => !Buffer.from(source[part]).equals(written[part]));
  assert.deepEqual(parts, ['ppt/slides/slide1.xml']);
  await reopenSavedOffice(fixture, paper);
  assert.equal((await deck()).slides[0].layout.partPath, layout);
  assert.deepEqual(await native(), final);
  await wait(vector, 'paint both custom paths after reopening from the file tree');
  assert.deepEqual(await outline(vector), expected);
  await hit('start the actual slideshow after cold reopen', '.document-reading-controls:not([hidden]) ' + button('从当前页放映'));
  const audience = stage + ' [data-presentation-shape="4"] > .office-slide-geometry';
  await wait(audience, 'paint both authored custom paths in the audience window');
  assert.deepEqual(await outline(audience), expected);
  await shot('pptx-070-native-edited-path-in-slideshow');
  await hit('close the actual presentation', stage + ' ' + button('关闭'));
  if (savedChecklistSamples) {
    copyFileSync(sourceFile, join(savedChecklistSamples, 'pptx-068-070-edited-path-reopened.pptx'));
    writeFileSync(join(savedChecklistSamples, 'pptx-068-070-path-edit-proof.json'), JSON.stringify({
      layout, parts, dark, light, stroke, short, cubicMiddle, smoothLinks, afterSmooth, afterSymmetry, corner: links(corner),
      moved: links(moved), requested, deleteFocus, source: baseline.paths, saved: final.paths, audience: expected,
    }, null, 2) + '\n');
  }
  passed('PPTX-068 physical independent anchor drag previews both connected segments and commits exactly once');
  passed('PPTX-069 themed, thin one- and two-sided tangents, short-handle zoom and exact input, three coupling modes');
  passed('PPTX-070 menu and Option edge insertion, focused neighbor, native history, cold reopen and real slideshow');
}
