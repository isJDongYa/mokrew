import assert from 'node:assert/strict';
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { basename, join } from 'node:path';
import { unzipSync } from 'fflate';

const originalFixture = 'pptx-18-canvas-geometry-and-groups.pptx';
const shearFixture = 'regressions/group-transforms/pptx-18-non-uniform-group-shear.pptx';
export const pptxGroupingFixtures = [originalFixture, shearFixture];

export async function checkPptxGroupingDesktop(context) {
  const { activeDocument, call, evaluate, hit, host, mouseClick, mousePoint, openOffice, passed, project, reopenSavedOffice,
    resize, saveDocument, savedChecklistSamples, shot, toggleMax, ui, until } = context;
  const surface = '.document-body .slide-surface:not([hidden])';
  const paper = page => surface + '[data-document-page=' + JSON.stringify(String(page)) + ']';
  const drawing = (page, id) => paper(page) + ' [data-slide-text-object=' + JSON.stringify('slide:' + id) + ']';
  const control = label => 'button[aria-label=' + JSON.stringify(label) + ']:not(:disabled)';
  const deck = async () => (await host.runtime.dispatch('document.preview', { id: await activeDocument(), view: 'workbench' })).content.presentation;
  const status = async () => host.runtime.dispatch('document.status', { id: await activeDocument() });
  const read = name => readFileSync(join(project, name));
  const edit = () => hit('enter native edit mode', control('编辑') + '.document-mode');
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
    const inline = '.document-ribbon:not([hidden]) ' + control(label);
    if (await reachable(inline)) return pointer(inline, 'click the actual ' + label + ' control');
    const trigger = 'button.office-group-trigger[aria-label="排列"]';
    await pointer(trigger, 'open the compact Arrange ribbon');
    return pointer('.office-group-popup ' + control(label), 'click the actual ' + label + ' control');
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
  const distortedGroup = (await deck()).slides[1].elements.find(item => item.id === '7');
  const shearBefore = await measure(2, childIds);
  const originalRevision = (await status()).revision;
  await selectGroup(2, distortedGroup);
  await arrange('取消组合');
  await until(() => evaluate(`document.body.innerText.includes('would skew shape 4')`), 'show the rejected shear operation');
  assert.equal((await status()).revision, originalRevision);
  assert.equal((await status()).dirty, false);
  assert.deepEqual(read(shear), shearOriginal);
  const shearAfter = await measure(2, childIds);
  const shearDelta = unchanged(shearBefore, shearAfter);
  await shot('checklist-pptx-ungrouping-shear-protected');
  await toggleMax(false);
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples, { recursive: true });
    writeFileSync(join(savedChecklistSamples, 'pptx-18-grouped-desktop-cold.pptx'), groupedBytes);
    writeFileSync(join(savedChecklistSamples, 'pptx-18-ungrouped-desktop-cold.pptx'), ungroupedBytes);
    writeFileSync(join(savedChecklistSamples, 'grouping-proof.json'), JSON.stringify({
      groupBefore, groupLive, groupCold, groupedDelta, groupColdDelta, ungroupBefore, ungroupLive, ungroupCold, ungroupedDelta,
      ungroupColdDelta, shearBefore, shearAfter, shearDelta, groupId: grouped.id, childIds, authoredRotation: sourceGroup.rotation,
      mirror: sourceGroup.flipHorizontal, untouchedRevision: originalRevision,
    }, null, 2) + '\n');
  }
  console.log('PPTX E109 position witness: exact native transform and atomic shear rejection');
  passed('PPTX-E108', 'PPTX-V133');
}
