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
import { unzipSync, strFromU8 } from 'fflate';

const name = 'pptx-43-native-contours-and-fills.pptx';
export const pptxShapeAdjustmentsFixtures = [name];

export async function checkPptxShapeAdjustmentsDesktop(context) {
  const { openOffice, reopenSavedOffice, saveDocument, evaluate, until, shot, passed, hit,
    resize, project, savedChecklistSamples, ui, call, toggleMax } = context;
  const surface = '.document-body .slide-surface';
  const page = surface + '[data-document-page="1"]:not([hidden])';
  const shape = id => page + ' [data-slide-text-object="slide:' + id + '"]';
  const outline = id => shape(id) + ' > .office-slide-geometry > path';
  const handle = id => shape(id) + '.office-active-object > .office-slide-adjustment-handles [data-adjustment-handle="0"]';
  const filePath = join(project,name);
  const original = unzipSync(readFileSync(filePath));
  const caption = label => 'button[aria-label=' + JSON.stringify(label) + ']';
  const currentPath = id => evaluate(ui(outline(id)) + '?.getAttribute("d")');
  const exists = (selector,label) => until(() => evaluate('Boolean(' + ui(selector) + ')'),label);
  async function select(id) {
    await hit('select shape ' + id,shape(id) + '[data-slide-shape]');
    await exists(handle(id),'selected shape exposes its native handle');
  }

  await resize(1536,950);
  await openOffice(name,surface);
  const beforeRound = await currentPath(5), beforeCustom = await currentPath(4);
  assert.match(beforeRound,/A 340006/u);
  await hit('enter adjustment edit mode',caption('编辑') + '.document-mode');
  await select(5);
  const frame = await evaluate(`(() => {
    const rect = ${ui(handle(5))}.getBoundingClientRect();
    return { x:rect.x + rect.width / 2, y:rect.y + rect.height / 2, width:${ui(shape(5))}.getBoundingClientRect().width };
  })()`);
  assert.ok(frame.width > 120);
  assert.equal(await evaluate('document.elementFromPoint(' + frame.x + ',' + frame.y + ') === ' + ui(handle(5))),true);
  await shot('checklist-pptx-43-shape-adjustment-handle');
  const start = { x:frame.x,y:frame.y };
  const moved = { x:frame.x + frame.width * .17,y:frame.y };
  await call('Input.dispatchMouseEvent',{ type:'mousePressed', ...start, button:'left', buttons:1,clickCount:1 });
  await call('Input.dispatchMouseEvent',{ type:'mouseMoved', ...moved, button:'left', buttons:1,clickCount:1 });
  await until(async () => (await currentPath(5)) !== beforeRound,'vector outline changes while dragging before the click is released');
  await shot('checklist-pptx-43-adjustment-live-drag');
  await call('Input.dispatchMouseEvent',{ type:'mouseReleased', ...moved, button:'left',clickCount:1 });
  await until(() => evaluate('Boolean(' + ui('.tab[data-active=true] .tab-dirty:not([hidden])') + ')'),'native drag commit is dirty');
  const editedRound = await currentPath(5);
  assert.notEqual(editedRound,beforeRound);
  await select(4);
  await evaluate(ui(handle(4)) + '.focus()');
  await call('Input.dispatchKeyEvent',{ type:'keyDown',key:'ArrowRight',code:'ArrowRight',windowsVirtualKeyCode:39 });
  await call('Input.dispatchKeyEvent',{ type:'keyUp',key:'ArrowRight',code:'ArrowRight',windowsVirtualKeyCode:39 });
  await until(async () => (await currentPath(4)) !== beforeCustom,'keyboard moves authored curve adjustment within its native bounds');
  const editedCustom = await currentPath(4);
  await saveDocument();
  const saved = unzipSync(readFileSync(filePath));
  for (const [part,bytes] of Object.entries(original)) if (part !== 'ppt/slides/slide1.xml') assert.deepEqual(saved[part],bytes,part);
  const markup = strFromU8(saved['ppt/slides/slide1.xml']);
  assert.match(markup,/<a:prstGeom prst="roundRect"><a:avLst><a:gd(?: xmlns:a=[^ ]+)? name="adj" fmla="val (?:4\d{4}|50000)"\/>/u);
  assert.match(markup,/<a:custGeom><a:avLst><a:gd name="adjX" fmla="val 80000"\/>/u);
  await reopenSavedOffice(name,surface);
  await exists(outline(4),'custom curve outline is rendered after reopen');
  assert.equal(await currentPath(5),editedRound);
  assert.equal(await currentPath(4),editedCustom);
  await shot('checklist-pptx-43-adjustments-saved-reopened');
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples,{recursive:true});
    copyFileSync(filePath,join(savedChecklistSamples,'pptx-43-adjustments-desktop-reopened.pptx'));
  }
  passed('PPTX-E169');
  await toggleMax(false);
}
