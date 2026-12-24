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
import { basename, join } from 'node:path';
import { unzipSync } from 'fflate';

const originalFixture = 'pptx-18-canvas-geometry-and-groups.pptx';
const shearFixture = 'regressions/group-transforms/pptx-18-non-uniform-group-shear.pptx';
const tableShearFixture = 'regressions/group-transforms/pptx-07-table-group-shear.pptx';
const styledGroupFixture = 'regressions/table-styles/pptx-87-style-presence-colored-default.pptx';
const actionGroupFixture = 'pptx-27-decorative-reading-order-and-group-layers.pptx';
export const pptxGroupingFixtures = [originalFixture, shearFixture, tableShearFixture, styledGroupFixture, actionGroupFixture];

export async function checkPptxGroupingDesktop(context) {
  const { activeDocument, call, evaluate, hit, host, mouseClick, mousePoint, openOffice, passed, project, reopenSavedOffice,
    resize, saveDocument, savedChecklistSamples, shot, toggleMax, ui, until } = context;
  const surface = '.document-body .slide-surface:not([hidden])';
  const paper = page => surface + '[data-document-page=' + JSON.stringify(String(page)) + ']';
  const drawing = (page, id) => paper(page) + ' [data-slide-text-object=' + JSON.stringify('slide:' + id) + ']';
  const control = label => 'button[aria-label=' + JSON.stringify(label) + ']:not(:disabled)';
  const deck = async () => (await host.runtime.dispatch('document.preview', { id: await activeDocument(), view: 'workbench' })).content.presentation;
  const read = name => readFileSync(join(project, name));
  const edit = async () => {
    const enter = control('编辑') + '.document-mode';
    if (await evaluate(`Boolean(${ui(enter)})`)) await hit('enter native edit mode', enter);
    await until(() => evaluate(`Boolean(${ui('.document-ribbon:not([hidden])')})`), 'open the native presentation editor');
  };
  const tab = label => hit('show ' + label + ' ribbon', '.document-ribbon:not([hidden]) [role=tab][aria-label=' + JSON.stringify(label) + ']');
  const tool = label => hit(label, '.document-ribbon:not([hidden]) ' + control(label));
  const reachable = selector => evaluate(`(() => {
    const target = ${ui(selector)};
    const box = target?.getBoundingClientRect();
    return Boolean(box?.width && target.contains(document.elementFromPoint(box.x + box.width / 2, box.y + box.height / 2)));
  })()`);
  const pointer = async (selector, label) => {
    await until(() => reachable(selector), label);
    await mouseClick(selector);
  };
  const arrange = async label => {
    await evaluate('new Promise(done => requestAnimationFrame(() => requestAnimationFrame(done)))');
    const inline = '.document-ribbon:not([hidden]) ' + control(label);
    if (await reachable(inline)) return pointer(inline, 'click the actual ' + label + ' control');
    const menu = '.document-ribbon:not([hidden]) ' + control('排列') + ':not(.office-group-trigger)';
    if (await reachable(menu)) {
      await pointer(menu, 'open the Arrange menu on Home');
      return pointer('[role="menuitem"][aria-label=' + JSON.stringify(label) + ']:not(:disabled)', 'choose ' + label);
    }
    const trigger = 'button.office-group-trigger[aria-label="排列"]';
    if (await reachable(trigger)) await pointer(trigger, 'open the compact Arrange ribbon');
    else {
      await pointer('.document-ribbon:not([hidden]) .office-group-overflow:not([hidden])', 'open the ribbon overflow');
      await pointer('[role=menuitem][aria-label="排列"]', 'open the Arrange group from the ribbon overflow');
    }
    await pointer('.office-group-popup ' + control(label), 'click the actual ' + label + ' control').catch(async cause => {
      await shot('checklist-pptx-grouping-arrangement-diagnostic');
      const current = await evaluate(`(() => {
        const buttons = [...document.querySelectorAll('button[aria-label=' + ${JSON.stringify(JSON.stringify(label))} + ']')];
        return {
          selected: [...document.querySelectorAll('.slide-surface:not([hidden]) .office-active-object')].map(node => node.dataset.slideShape),
          controls: buttons.map(node => ({
            disabled: node.disabled, inPopup: Boolean(node.closest('.office-group-popup')), box: node.getBoundingClientRect().toJSON(),
          })),
        };
      })()`);
      throw new Error(`Group control ${label} was not reachable ${JSON.stringify(current)}`, { cause });
    });
  };
  const select = async items => {
    await tab('视图');
    await tool('选择窗格');
    for (const [position, item] of items.entries()) {
      const selector = '.office-properties:not([hidden]) [data-slide-object=' + JSON.stringify(item.id) + '] ' + control(item.name);
      await until(() => evaluate('Boolean(' + ui(selector) + ')'), 'show the native member ' + item.id);
      const point = await mousePoint(selector);
      const modifiers = position ? 8 : 0;
      await call('Input.dispatchMouseEvent', { type: 'mousePressed', ...point, button: 'left', buttons: 1, clickCount: 1, modifiers });
      await call('Input.dispatchMouseEvent', { type: 'mouseReleased', ...point, button: 'left', clickCount: 1, modifiers });
    }
    await hit('close the selection pane', '.office-properties:not([hidden]) ' + control('关闭窗格'));
    await tab('开始');
  };
  const showPage = async page => {
    const nav = '.office-nav .office-nav-item[data-slide-number=' + JSON.stringify(String(page)) + ']';
    await pointer(nav, 'show native slide ' + page);
    await until(() => evaluate('Boolean(' + ui(nav + '[aria-current="page"]') + ' && ' + ui(paper(page)) + ')'),
      'make the rendered slide active ' + page);
  };
  const selectGroup = async (page, group) => {
    await pointer(drawing(page, group.children[0].id), 'select the group via its painted child');
    await until(() => evaluate(`${ui(drawing(page, group.id))}?.classList.contains('office-active-object')`),
      'select the actual group on the visible page');
    await tab('开始');
  };
  const measure = async (page, ids) => until(() => evaluate(`(() => {
    const surface = ${ui(paper(page))}?.getBoundingClientRect();
    const ids = ${JSON.stringify(ids)};
    const nodes = ${JSON.stringify(ids.map(id => drawing(page, id)))}.map(selector => document.querySelector(selector));
    if (!surface?.width || !surface.height || nodes.some(node => !node?.getClientRects().length)) return;
    return Object.fromEntries(nodes.map((node, index) => {
      const points = [[0,0],[100,0],[0,100],[100,100]].map(([x,y]) => {
        const dot = document.createElement('span');
        dot.style.cssText = 'position:absolute;display:block;width:0;height:0;margin:0;padding:0;border:0;left:' + x + '%;top:' + y + '%';
        node.append(dot);
        const box = dot.getBoundingClientRect();
        dot.remove();
        return [(box.x - surface.left) / surface.width, (box.y - surface.top) / surface.height];
      });
      return [ids[index], points];
    }));
  })()`), 'measure local corners mapped to the rendered page ' + page);
  const unchanged = (earlier, later) => {
    const deltas = Object.entries(earlier).flatMap(([id, points]) => points.map(([x, y], index) => {
      const location = later[id][index];
      return Math.hypot(x - location[0], y - location[1]);
    }));
    assert.ok(Math.max(...deltas) <= .0025, 'a drawing corner moved on the actual page: ' + JSON.stringify(deltas));
    return Math.max(...deltas);
  };
  const measureText = (page, ids) => until(() => evaluate(`(async () => {
    await document.fonts.ready;
    const surface = ${ui(paper(page))}?.getBoundingClientRect();
    const ids = ${JSON.stringify(ids)};
    const nodes = ${JSON.stringify(ids.map(id => drawing(page, id)))}.map(selector =>
      document.querySelector(selector)?.querySelector('.slide-text-paragraph'));
    if (!surface?.width || nodes.some(node => !node?.textContent)) return;
    return Object.fromEntries(nodes.map((node, index) => {
      const range = document.createRange();
      range.selectNodeContents(node);
      const b = range.getBoundingClientRect();
      return [ids[index], [[(b.left - surface.left) / surface.width, (b.top - surface.top) / surface.height],
        [(b.right - surface.left) / surface.width, (b.bottom - surface.top) / surface.height]]];
    }));
  })()`), 'measure the actual editable text on page ' + page);
  const hasFocus = (page, ids) => until(() => evaluate(`(() => {
    const showing = [...${ui(paper(page))}.querySelectorAll('[data-slide-shape].office-active-object')]
      .map(node => node.dataset.slideShape).sort();
    return showing.join(',') === ${JSON.stringify([...ids].sort().join(','))};
  })()`), 'focus all independent results of ungrouping');
  const replayGroup = async (page, id, grouped) => {
    for (const [label, expected] of [['撤销', !grouped], ['重做', grouped]]) {
      await hit(label + ' the native group transaction', '.office-quick-actions ' + control(label));
      await until(async () => {
        const projected = (await deck()).slides[page - 1].elements.some(item => item.id === id && item.type === 'group');
        const mounted = await evaluate(`Boolean(${ui(drawing(page, id))})`);
        return projected === expected && mounted === expected;
      }, 'restore the original group membership in the saved order');
    }
  };
  const partsChanged = (bytes, revised) => {
    const original = unzipSync(bytes), saved = unzipSync(revised);
    assert.deepEqual(Object.keys(saved).sort(), Object.keys(original).sort());
    return Object.keys(original).filter(name => !Buffer.from(original[name]).equals(saved[name]));
  };

  await resize(1560, 950);
  const base = read(originalFixture);
  await openOffice(originalFixture, paper(1));
  const firstPage = (await deck()).slides[0];
  const selected = ['4', '6'].map(id => firstPage.elements.find(item => item.id === id));
  await edit();
  const groupBefore = await measure(1, ['4', '6']);
  await select(selected);
  await arrange('组合');
  const grouped = await until(async () => (await deck()).slides[0].elements.find(item =>
    item.type === 'group' && item.children?.map(child => child.id).join(',') === '4,6'), 'publish the native group AST');
  await until(() => evaluate(`${ui(drawing(1, grouped.id))}?.querySelectorAll('[data-slide-text-object]').length === 2`), 'paint both children inside their new group');
  await until(() => evaluate(`document.activeElement === ${ui(drawing(1, grouped.id))}`), 'focus the newly grouped drawing');
  await replayGroup(1, grouped.id, true);
  const groupLive = await measure(1, ['4', '6']);
  const groupedDelta = unchanged(groupBefore, groupLive);
  await shot('checklist-pptx-grouping-live');
  await saveDocument();
  const groupedBytes = read(originalFixture);
  assert.deepEqual(partsChanged(base, groupedBytes), [firstPage.partPath]);
  await reopenSavedOffice(originalFixture, paper(1));
  const groupCold = await measure(1, ['4', '6']);
  const groupColdDelta = unchanged(groupBefore, groupCold);
  assert.deepEqual((await deck()).slides[0].elements.find(item => item.id === grouped.id).children.map(item => item.id), ['4', '6']);
  await shot('checklist-pptx-grouping-cold');

  await edit();
  // Shape 5 lies behind the empty space between the group's two children.
  const middle = drawing(1, '5');
  await pointer(middle, 'pick a shape behind the empty area of an unselected group');
  await until(() => evaluate(`${ui(middle)}?.classList.contains('office-active-object')`),
    'select only the underlying drawing');
  await selectGroup(1, grouped);
  await showPage(2);
  const sourceSlide = (await deck()).slides[1];
  const sourceGroup = sourceSlide.elements.find(item => item.id === '7');
  assert.equal(sourceGroup.rotation, 20);
  assert.equal(sourceGroup.flipHorizontal, true);
  const childIds = sourceGroup.children.map(item => item.id);
  const ungroupBefore = await measure(2, childIds);
  await shot('checklist-pptx-grouping-rotated-source');
  await selectGroup(2, sourceGroup);
  await arrange('取消组合');
  await until(async () => !(await deck()).slides[1].elements.some(item => item.id === sourceGroup.id), 'promote the same children in the native AST');
  await until(() => evaluate('!' + ui(drawing(2, sourceGroup.id))), 'remove the group container from the visible drawing tree');
  await hasFocus(2, childIds);
  await until(() => evaluate(`document.activeElement === ${ui(drawing(2, childIds[0]))}`), 'focus the first member after ungrouping');
  await replayGroup(2, sourceGroup.id, false);
  const ungroupLive = await measure(2, childIds);
  const ungroupedDelta = unchanged(ungroupBefore, ungroupLive);
  await shot('checklist-pptx-ungrouping-live');
  await saveDocument();
  const ungroupedBytes = read(originalFixture);
  assert.deepEqual(partsChanged(groupedBytes, ungroupedBytes), [sourceSlide.partPath]);
  await reopenSavedOffice(originalFixture, surface);
  await edit();
  await showPage(2);
  const ungroupCold = await measure(2, childIds);
  const ungroupColdDelta = unchanged(ungroupBefore, ungroupCold);
  assert.ok(childIds.every(id => (ungroupCold[id]?.length ?? 0) === 4));
  await shot('checklist-pptx-ungrouping-cold');
  await toggleMax(false);

  const shear = basename(shearFixture);
  const shearOriginal = read(shear);
  await openOffice(shear, paper(1));
  await edit();
  await showPage(2);
  await hit('use a fixed editor zoom for both text measurements', '.slide-status-tools ' + control('原始大小'));
  const distortedGroup = (await deck()).slides[1].elements.find(item => item.id === '7');
  const shearBefore = await measure(2, childIds);
  const beforeText = await measureText(2, childIds);
  await shot('checklist-pptx-ungrouping-shear-source');
  await selectGroup(2, distortedGroup);
  const grip = drawing(2, distortedGroup.id) + ' > .office-slide-resize-handles > [data-direction="e"]';
  await until(() => reachable(grip), 'reach the east grip on the mirrored group');
  const start = await mousePoint(grip);
  const end = { x: start.x + 100, y: start.y + 36 };
  await call('Input.dispatchMouseEvent', { type: 'mousePressed', ...start, button: 'left', buttons: 1, clickCount: 1 });
  await call('Input.dispatchMouseEvent', { type: 'mouseMoved', ...end, button: 'left', buttons: 1 });
  await evaluate('new Promise(done => requestAnimationFrame(() => requestAnimationFrame(done)))');
  const resizePreview = await measure(2, childIds);
  await call('Input.dispatchMouseEvent', { type: 'mouseReleased', ...end, button: 'left', clickCount: 1 });
  const groupBounds = async () => (await deck()).slides[1].elements.find(item => item.id === distortedGroup.id).bounds;
  const paintedCorners = async () => {
    const { revision } = await host.runtime.dispatch('document.status', { id: await activeDocument() });
    await until(() => evaluate(ui(paper(2)) + '?.dataset.documentRevision === ' + JSON.stringify(String(revision))),
      'paint the updated group geometry');
    await hasFocus(2, [distortedGroup.id]);
    return measure(2, childIds);
  };
  const original = distortedGroup.bounds;
  await until(async () => (await groupBounds()).width < original.width, 'narrow the tilted group on its local axis');
  assert.equal((await groupBounds()).height, original.height);
  const resizeLive = await paintedCorners();
  await hit('undo the group resize', '.office-quick-actions ' + control('撤销'));
  await until(async () => (await groupBounds()).width === original.width, 'restore the original group width');
  assert.deepEqual(await groupBounds(), original);
  unchanged(shearBefore, await paintedCorners());
  const resizeDelta = unchanged(resizePreview, resizeLive);
  await arrange('取消组合');
  const frameIds = await until(async () => {
    const page = (await deck()).slides[1];
    const frames = page.elements.filter(shape => shape.type === 'group' && shape.children?.length === 1);
    return frames.length === 2 && frames.map(item => item.id);
  }, 'replace the single original group with two exact native frames');
  await hasFocus(2, frameIds);
  const shearLive = await measure(2, childIds);
  const liveText = await measureText(2, childIds);
  const shearDelta = unchanged(shearBefore, shearLive);
  unchanged(beforeText, liveText);
  await shot('checklist-pptx-ungrouping-shear-live');
  const frame = (await deck()).slides[1].elements.find(item => frameIds.includes(item.id) && item.children[0].id === childIds[0]);
  await select([frame]);
  await hasFocus(2, [frame.id]);
  await evaluate('new Promise(done => requestAnimationFrame(() => requestAnimationFrame(done)))');
  const point = await mousePoint(drawing(2, childIds[0]));
  await call('Input.dispatchMouseEvent', { type: 'mousePressed', ...point, button: 'left', buttons: 1, clickCount: 1 });
  for (const fraction of [.5, 1]) {
    await call('Input.dispatchMouseEvent', { type: 'mouseMoved', x: point.x + 31 * fraction, y: point.y + 9 * fraction, button: 'left', buttons: 1 });
  }
  const previewOffset = await evaluate(ui(drawing(2, frame.id)) + '?.style.translate');
  await call('Input.dispatchMouseEvent', { type: 'mouseReleased', x: point.x + 31, y: point.y + 9, button: 'left', buttons: 0, clickCount: 1 });
  await until(async () => (await deck()).slides[1].elements.find(item => item.id === frame.id).bounds.x > frame.bounds.x,
    'drag the independent frame via its painted member').catch(async cause => {
    const after = (await deck()).slides[1].elements.filter(item => frameIds.includes(item.id));
    const target = await evaluate(`document.elementFromPoint(${point.x},${point.y})?.outerHTML.slice(0, 250)`);
    throw new Error(JSON.stringify({ frameId: frame.id, before: frame.bounds, after: after.map(({ id, bounds }) => ({ id, bounds })),
      previewOffset, target }), { cause });
  });
  const shearMoved = await until(async () => {
    const bounds = await measure(2, childIds);
    const delta = bounds[childIds[0]][0].map((value, index) => value - shearLive[childIds[0]][0][index]);
    return Math.hypot(...delta) > .01 && bounds;
  }, 'observe the independent movement on the actual canvas');
  unchanged({ [childIds[1]]: shearLive[childIds[1]] }, shearMoved);
  await hit('undo the independent frame move', '.office-quick-actions ' + control('撤销'));
  await until(async () => (await deck()).slides[1].elements.find(item => item.id === frame.id).bounds.x === frame.bounds.x,
    'restore the exact frame after testing independent movement');
  await saveDocument();
  const shearBytes = read(shear);
  assert.deepEqual(partsChanged(shearOriginal, shearBytes), ['ppt/slides/slide2.xml']);
  await reopenSavedOffice(shear, surface);
  await edit();
  await showPage(2);
  const shearCold = await measure(2, childIds);
  unchanged(shearBefore, shearCold);
  unchanged(beforeText, await measureText(2, childIds));
  await shot('checklist-pptx-ungrouping-shear-cold');
  await select([(await deck()).slides[1].elements.find(item => item.id === frameIds[0])]);
  await until(() => evaluate(`Boolean(document.querySelector('button[aria-label="取消组合"]:disabled'))`),
    'disable ungrouping the frame that preserves the native editable text');
  await toggleMax(false);

  const tableName = basename(tableShearFixture);
  const tableSource = read(tableName);
  await openOffice(tableName, paper(1));
  await edit();
  const tableGroup = (await deck()).slides[0].elements.find(item => item.id === '7');
  const tableIds = tableGroup.children.map(item => item.id);
  const tableBefore = await measure(1, tableIds);
  const cells = () => evaluate(`[...${ui(drawing(1, '5'))}.querySelectorAll('td')].map(cell => cell.innerText)`);
  const originalCells = await until(async () => { const text = await cells(); return text.length ? text : undefined; }, 'show native table cells');
  await selectGroup(1, tableGroup);
  await arrange('取消组合');
  const tableFrame = await until(async () => (await deck()).slides[0].elements.find(item =>
    item.type === 'group' && item.children?.[0].type === 'table'), 'separate table from its solid marker');
  await hasFocus(1, [tableFrame.id, '8']);
  const tableLive = await measure(1, tableIds);
  unchanged(tableBefore, tableLive);
  assert.deepEqual(await cells(), originalCells);
  await shot('checklist-pptx-ungrouping-table-live');
  await saveDocument();
  const tableBytes = read(tableName);
  assert.deepEqual(partsChanged(tableSource, tableBytes), ['ppt/slides/slide1.xml']);
  await reopenSavedOffice(tableName, paper(1));
  const tableCold = await measure(1, tableIds);
  unchanged(tableBefore, tableCold);
  assert.deepEqual(await cells(), originalCells);
  await shot('checklist-pptx-ungrouping-table-cold');
  await edit();
  await tab('放映');
  await tool('从头放映');
  const stage = '.office-slideshow[open]';
  const played = stage + ' .office-slideshow-viewport [data-presentation-shape="5"] td';
  await until(async () => {
    const text = await evaluate(`Array.from(document.querySelectorAll(${JSON.stringify(played)}), cell => cell.innerText)`);
    return JSON.stringify(text) === JSON.stringify(originalCells);
  }, 'play the original table cells from the reopened separated drawing');
  await shot('checklist-pptx-ungrouping-table-slideshow');
  await hit('leave the actual slideshow', stage + ' ' + control('关闭'));
  await toggleMax(false);

  const groupGuards = [];
  const documentStatus = async () => {
    const { revision, cursor, dirty } = await host.runtime.dispatch('document.status', { id: await activeDocument() });
    return { revision, cursor, dirty };
  };
  const guardedGroup = async (page, id) => (await deck()).slides[page - 1].elements.find(item => item.id === id);
  const feedback = () => evaluate(`${ui('#notice')}.textContent.match(/collective styling.*actions/i)?.input`);
  for (const { file, page, id, property } of [
    { file: styledGroupFixture, page: 3, id: '70', property: 'fill' },
    { file: actionGroupFixture, page: 1, id: '22', property: 'clickAction' },
  ]) {
    const name = basename(file);
    const source = read(name);
    await openOffice(name, surface);
    await edit();
    await showPage(page);
    const before = await guardedGroup(page, id);
    assert.ok(before[property]);
    const children = before.children.map(item => item.id);
    const groupBounds = await measure(page, [id, ...children]);
    const untouched = await documentStatus();
    await select([before]);
    await until(async () => !(await feedback()), 'clear feedback from any previous rejected edit');
    await arrange('取消组合');
    const message = await until(feedback, 'explain why the native group must stay intact');
    assert.deepEqual(await documentStatus(), untouched);
    assert.deepEqual(await guardedGroup(page, id), before);
    await hasFocus(page, [id]);
    unchanged(groupBounds, await measure(page, [id, ...children]));
    assert.deepEqual(read(name), source);
    await shot('pptx-031-ungroup-rejection-' + property);

    await reopenSavedOffice(name, surface);
    assert.deepEqual(await guardedGroup(page, id), before);
    assert.deepEqual(read(name), source);
    await edit();
    await showPage(page);
    await tab('放映');
    await tool('从当前页放映');
    const showing = stage + ' .office-slideshow-stage';
    const native = showing + ' [data-presentation-shape="' + id + '"]';
    await until(() => evaluate(`Boolean(${ui(native)})`), 'render the preserved group in the actual reopened slide show');
    const paintedMembers = await evaluate(`[...${ui(native)}.querySelectorAll('[data-presentation-shape]')]
      .map(node => node.dataset.presentationShape)`);
    assert.ok(children.every(child => paintedMembers.includes(child)));
    let destination;
    if (property === 'clickAction') {
      const link = before.clickAction;
      assert.equal(link.kind, 'slide');
      destination = (await deck()).slides.find(page => page.partPath === link.target)?.id;
      assert.ok(destination);
      await pointer(native + '[role=link]', 'activate the restored authored link on the group');
      await until(() => evaluate(`${ui(showing)}?.dataset.slideId === ${JSON.stringify(destination)}`),
        'follow the untouched native action to its authored destination');
    }
    await shot('pptx-031-ungroup-protected-playback-' + property);
    await hit('leave the protected group slideshow', stage + ' ' + control('关闭'));
    await toggleMax(false);
    groupGuards.push({ name, page, id, property, message, children, untouched, groupBounds, paintedMembers, destination });
  }
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples, { recursive: true });
    writeFileSync(join(savedChecklistSamples, 'pptx-18-grouped-desktop-cold.pptx'), groupedBytes);
    writeFileSync(join(savedChecklistSamples, 'pptx-18-ungrouped-desktop-cold.pptx'), ungroupedBytes);
    writeFileSync(join(savedChecklistSamples, 'pptx-18-affine-text-desktop-cold.pptx'), shearBytes);
    writeFileSync(join(savedChecklistSamples, 'pptx-07-affine-table-desktop-cold.pptx'), tableBytes);
    writeFileSync(join(savedChecklistSamples, 'grouping-proof.json'), JSON.stringify({
      groupBefore, groupLive, groupCold, groupedDelta, groupColdDelta, ungroupBefore, ungroupLive, ungroupCold, ungroupedDelta,
      resizePreview, resizeLive, resizeDelta,
      ungroupColdDelta, shearBefore, shearLive, shearDelta, shearMoved, shearCold, frameIds, beforeText, liveText,
      tableBefore, tableLive, tableCold, tableFrameId: tableFrame.id, originalCells,
      groupId: grouped.id, childIds, authoredRotation: sourceGroup.rotation, mirror: sourceGroup.flipHorizontal,
    }, null, 2) + '\n');
    writeFileSync(join(savedChecklistSamples, 'pptx-031-group-protection-proof.json'), JSON.stringify(groupGuards, null, 2) + '\n');
  }
  console.log('PPTX E109 position witness: exact native transform, independent affine frames, and cold text/table positions');
  passed('PPTX-E108', 'PPTX-E109', 'PPTX-V133');
  passed('PPTX-031 native collective styling and action preserve the group, history, and reopened show');
}
