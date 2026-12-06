import assert from 'node:assert/strict';
import { copyFileSync, mkdirSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync, strFromU8 } from 'fflate';

const name = 'pptx-64-native-boolean-shapes.pptx';
export const pptxShapeMergeFixtures = [name];

export async function checkPptxShapeMergeDesktop(context) {
  const { openOffice, reopenSavedOffice, saveDocument, evaluate, until, shot, passed, hit, valueOf, call,
    resize, project, savedChecklistSamples, ui, toggleMax, activeDocument, host } = context;
  const surface = '.document-body .slide-surface';
  const page = index => surface + '[data-document-page="' + index + '"]:not([hidden])';
  const shape = (index,id) => page(index) + ' [data-slide-text-object="slide:' + id + '"]';
  const native = (index,id) => shape(index,id) + ' > .office-slide-geometry[data-geometry=custom]';
  const ribbon = '.document-ribbon:not([hidden]) ';
  const caption = label => 'button[aria-label=' + JSON.stringify(label) + ']';
  const original = unzipSync(readFileSync(join(project,name)));
  const cases = [
    { page:1, ids:[5,4], label:'联合', mode:'union', fill:'rgb(199, 143, 73)', at:[[.78,.5],[.16,.5]] },
    { page:2, ids:[4,5], label:'相交', mode:'intersect', fill:'rgb(36, 95, 131)', at:[[.12,.5],[.5,.5]] },
    { page:3, ids:[4,5], label:'相减', mode:'subtract', fill:'rgb(35, 126, 114)', at:[[.1,.5],[.5,.5]] },
  ];
  const exists = (selector,label) => until(() => evaluate('Boolean(' + ui(selector) + ')'),label);
  const read = async () => (await host.runtime.dispatch('document.preview', {
    id: await activeDocument(), view: 'workbench',
  })).content.presentation;
  const readOutline = async (slideId, shapeId) => (await host.runtime.dispatch('document.preview', {
    id: await activeDocument(), view: 'pptx-agent-ast',
    selector: { scope: 'shape', slideId, shapeId, pathIndex: 0, limit: 2 },
  })).content.pptx.shape;
  async function jump(index, editable) {
    if (editable) {
      const row = '[data-slide-number="' + index + '"]';
      await hit('jump with native slide thumbnails', row);
      await exists(row + '[aria-current="page"]', 'the current playback and editing page match');
    } else {
      await exists('.slide-picker','slide selector in read mode');
      await valueOf('.slide-picker',String(index));
    }
    await exists(page(index),'boolean shape fixture page ' + index);
    await evaluate('document.fonts.ready.then(() => new Promise(resolve => requestAnimationFrame(() => resolve(true))))');
  }
  async function clickShape(index,id,rx,ry,additive) {
    const at = await evaluate(`(() => {
      const box = ${ui(shape(index,id))}.getBoundingClientRect();
      return { x:box.x+box.width*${rx}, y:box.y+box.height*${ry} };
    })()`);
    assert.equal(await evaluate('document.elementFromPoint(' + at.x + ',' + at.y + ')?.closest("[data-slide-shape]")?.dataset.slideShape'),String(id));
    const modifiers = additive ? 8 : 0;
    await call('Input.dispatchMouseEvent',{type:'mousePressed',...at,button:'left',buttons:1,modifiers,clickCount:1});
    await call('Input.dispatchMouseEvent',{type:'mouseReleased',...at,button:'left',modifiers,clickCount:1});
    await exists(shape(index,id) + '.office-active-object','selected shape has native canvas selection');
  }
  async function pathState(entry, expectedOrder) {
    const selector = native(entry.page,entry.ids[0]);
    await exists(selector + ' > path','combined native freeform draws in document');
    const data = await evaluate(`(() => {
      const svg = ${ui(selector)};
      const path = svg.querySelector(':scope > path');
      const { width,height } = svg.viewBox.baseVal;
      const rect = svg.getBoundingClientRect();
      return { d:path.getAttribute('d'), fill:getComputedStyle(path).fill,
        interior:path.isPointInFill(new DOMPoint(width*.5,height*.5)),
        left:path.isPointInFill(new DOMPoint(width*.15,height*.5)), width:rect.width, height:rect.height };
    })()`);
    assert.equal(data.fill,entry.fill);
    assert.equal(data.interior,entry.mode !== 'subtract');
    if (entry.mode === 'subtract') assert.equal(data.left,true);
    assert.ok(data.width > 130 && data.height > 95,JSON.stringify(data));
    assert.match(data.d,/[CQ]/u);
    assert.equal(await evaluate(ui(shape(entry.page,entry.ids[1])) + ' === null'),true);
    const actualOrder = await evaluate(`Array.from(${ui(page(entry.page))}.querySelectorAll('[data-slide-text-object^="slide:"]'),
      node => node.dataset.slideTextObject.slice(6))`);
    assert.deepEqual(actualOrder, expectedOrder, 'the actual drawing tree retains the native sibling order');
    return [data.d,data.fill,data.interior,data.left];
  }

  await resize(1536,950);
  await openOffice(name,surface);
  await hit('enter editable native geometry',caption('编辑') + '.document-mode');
  const measured = [];
  const unedited = await read();
  const orders = cases.map(entry => unedited.slides[entry.page - 1].elements.filter(item => item.id !== String(entry.ids[1])).map(item => item.id));
  for (const entry of cases) {
    await jump(entry.page,true);
    if (entry.page === 1) {
      await clickShape(entry.page,entry.ids[0],...entry.at[0],false);
      await clickShape(entry.page,entry.ids[1],...entry.at[1],true);
    } else {
      if (!await evaluate('Boolean(' + ui('.office-slide-object-list') + ')')) {
        await hit('open View ribbon',ribbon + '[role=tab][data-office-tab=view]');
        await hit('open the selection pane for overlapping objects',ribbon + caption('选择窗格'));
      }
      for (const [index,id] of entry.ids.entries()) {
        const selector = '.office-slide-object-row[data-slide-object="' + id + '"] .office-nav-item';
        await exists(selector,'native object row ' + id);
        await evaluate(ui(selector) + ".dispatchEvent(new MouseEvent('click',{bubbles:true,shiftKey:" + (index > 0) + '}))');
        await exists(shape(entry.page,id) + '.office-active-object','selected object from selection pane');
      }
    }
    await hit('shape format for native merge',ribbon + '[role=tab][data-office-tab=shape]');
    await hit('open Merge Shapes menu',ribbon + caption('合并形状'));
    await hit('merge using ' + entry.mode,'[role=menuitem][aria-label=' + JSON.stringify(entry.label) + ']:not([aria-disabled=true])');
    const live = await pathState(entry, orders[entry.page - 1]);
    const ast = await readOutline(unedited.slides[entry.page - 1].id, String(entry.ids[0]));
    assert.equal(ast.geometry.kind, 'custom');
    assert.equal(ast.geometry.path.steps.items[0].kind, 'moveTo');
    assert.equal(ast.geometry.path.steps.nextOffset, 2);
    measured.push(live);
    await shot('checklist-pptx-64-' + entry.mode);
  }
  await saveDocument();
  const saved = unzipSync(readFileSync(join(project,name)));
  for (const [part,data] of Object.entries(original)) if (!/^ppt\/slides\/slide[123]\.xml$/u.test(part)) {
    assert.deepEqual(saved[part],data,part);
  }
  for (const entry of cases) {
    const markup = strFromU8(saved['ppt/slides/slide' + entry.page + '.xml']);
    assert.match(markup,/<a:custGeom(?: xmlns:a="[^"]+")?>/u);
    assert.match(markup,/<a:(?:quadBezTo|cubicBezTo)>/u);
    assert.doesNotMatch(markup,new RegExp('<p:cNvPr id="' + entry.ids[1] + '"','u'));
  }
  await reopenSavedOffice(name,surface);
  await hit('single slide mode for readback','.document-reading-controls:not([hidden]) .page-mode-controls button:nth-of-type(2)');
  for (const [index,entry] of cases.entries()) {
    await jump(entry.page,false);
    assert.deepEqual(await pathState(entry, orders[index]),measured[index]);
    await shot('checklist-pptx-64-' + entry.mode + '-saved-reopened');
  }
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples,{recursive:true});
    copyFileSync(join(project,name),join(savedChecklistSamples,'pptx-64-shape-merges-desktop-reopened.pptx'));
  }
  passed('PPTX-E171','PPTX-E172','PPTX-E173','PPTX-C023');
  await toggleMax(false);
}
