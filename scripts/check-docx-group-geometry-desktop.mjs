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

const strict = 'docx-75-locked-canvas-strict.docx';
const group = 'docx-75-gantry-word-group.docx';
const paper = '.document-body .office-page[data-document-page="1"]:not(.word-measure):not([hidden])';
const surface = paper + ' [data-word-shape-group="75"]';
const addition = 'The coordinate tree remained intact after the native document edit.';

export const wordGroupGeometryFixtures = [strict,group];

export async function checkDocxGroupGeometry(context) {
  const { openOffice, reopenSavedOffice, saveDocument, evaluate, until, shot, hit, click, valueOf, toggleMax, project,
    savedChecklistSamples, ui, call, waitForForm, passed } = context;
  await context.resize(1780,1000);
  const model = id => surface + ' [data-diagram-model="' + id + '"]';
  const within = (left,right) => Math.abs(left-right)<1.5;
  const shown = word => until(() => evaluate(ui(paper) + '?.innerText.includes(' + JSON.stringify(word) + ')'),'paint ' + word);
  const cases = [
    [strict,'Locked canvas survey map',true,'DOCX-P259'],
    [group,'Gantry floor group coordinates',false,'DOCX-P246'],
  ];
  async function verify(locked,label,shotName) {
    const source = model('104') + ' img';
    await hit('Use actual size for the native quarter-turn geometry','.word-zoom-controls button[aria-label="原始大小"]');
    await until(() => evaluate(ui(source) + '?.naturalWidth === 64'),'draw the group child image at its native location');
    assert.equal(await evaluate(ui(surface) + '.hasAttribute("data-word-locked-canvas")'),locked);
    assert.equal(await evaluate(ui(surface) + '.getAttribute("aria-label")'),label + ' · source coordinate geometry');
    await evaluate(ui(surface) + '.scrollIntoView({ block:"center" })');
    await until(() => evaluate('Math.abs(' + ui(surface) + '.getBoundingClientRect().width - 200 * 4 / 3) < 1.5'),
      'fit the real paper after maximizing its document Dock');
    await shot(shotName);
    await evaluate('new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve)))');
    const pos = await evaluate(`(() => {
      const box = node => {
        const r = node.getBoundingClientRect();
        return {x:r.x,y:r.y,w:r.width,h:r.height};
      };
      const root=${ui(surface)}, nested=${ui(model('102'))};
      const matrix = new DOMMatrix(getComputedStyle(nested).transform);
      const result = { frame:box(root), marker:box(${ui(model('101'))}), ellipse:box(${ui(model('103'))}),
        image:box(${ui(source)}), matrix:[matrix.a,matrix.b,matrix.c,matrix.d],
        mode:getComputedStyle(root).overflowX, specified:[root.style.width,root.style.height] };
      return result;
    })()`);
    const { frame,marker,ellipse,image,matrix } = pos;
    assert.deepEqual(pos.specified,['200pt','100pt']);
    assert.ok(frame.w > 100 && frame.h > 50 && within(frame.w,frame.h * 2),JSON.stringify(pos));
    assert.ok(within(marker.x,frame.x + frame.w * 0.125) && within(marker.y,frame.y + frame.h * 0.125));
    assert.ok(within(marker.w,frame.w * 0.25) && within(marker.h,frame.h * 0.25));
    assert.deepEqual(matrix,[0,-1,-1,0],JSON.stringify(pos));
    assert.ok(within(ellipse.x + ellipse.w / 2,frame.x + frame.w * 0.6 + frame.h * 0.045));
    assert.ok(within(ellipse.y + ellipse.h / 2,frame.y + frame.h * 0.375 + frame.w * 0.09));
    assert.ok(within(image.w,frame.h * 0.45 * 0.3) && within(image.h,frame.w * 0.3 * 0.3));
    assert.equal(pos.mode,'visible');

    const screenshot = await call('Page.captureScreenshot',{ format:'png' });
    const bitmap = await loadImage(Buffer.from(screenshot.data,'base64'));
    const canvas = createCanvas(bitmap.width,bitmap.height);
    const painter = canvas.getContext('2d');
    painter.drawImage(bitmap,0,0);
    const pixel = (x,y) => [...painter.getImageData(Math.round(x),Math.round(y),1,1).data].slice(0,3);
    const hasColor = (x,y,wanted) => pixel(x,y).every((value,index) => Math.abs(value-wanted[index])<=2);
    const center = marker => [marker.x + marker.w / 2,marker.y + marker.h / 2];
    assert.ok(hasColor(...center(marker),[40,100,122]),JSON.stringify({ pos, pixel:pixel(...center(marker)), viewport:[bitmap.width,bitmap.height] }));
    assert.ok(hasColor(ellipse.x + ellipse.w / 2,ellipse.y + ellipse.h / 2,[175,84,48]));
    assert.ok(hasColor(image.x + image.w / 2,image.y + image.h / 2,[45,100,114]));
    if (locked) {
      const y = frame.y + .725 * frame.h;
      assert.ok(hasColor(frame.x + 5,y,[163,74,56]));
      assert.ok(hasColor(frame.x - 5,y,[163,74,56]));
    }
  }
  for (const [name,label,locked,id] of cases) {
    const file=join(project,name);
    const source=unzipSync(readFileSync(file));
    await openOffice(name,paper);
    await shown(label);
    await verify(locked,label,'checklist-docx-75-original-' + (locked ? 'locked' : 'wpg'));
    await hit('open the Word editor','.document-mode[aria-label="编辑"]');
    await hit('open the Word Insert ribbon','[role=tab][aria-label="插入"]');
    await hit('insert a native paragraph beside the drawing','.document-ribbon button[aria-label="插入段落"]');
    await until(() => evaluate('Boolean(' + ui('.form-popover textarea') + ')'),'the native paragraph form is visible');
    await valueOf('.form-popover textarea',addition);
    await click('.form-popover button[type=submit]');
    await waitForForm();
    await saveDocument();
    await reopenSavedOffice(name,paper);
    await shown(addition);
    await verify(locked,label,'checklist-docx-75-reopened-' + (locked ? 'locked' : 'wpg'));
    const changed=unzipSync(readFileSync(file));
    assert.deepEqual(Object.keys(changed).sort(),Object.keys(source).sort());
    assert.deepEqual(Object.keys(source).filter(key=>!Buffer.from(source[key]).equals(Buffer.from(changed[key]))),['word/document.xml']);
    if (!locked) assert.match(Buffer.from(changed['word/document.xml']).toString(),/<mc:Fallback>[\s\S]*?original-group-preview/u);
    if (savedChecklistSamples) {
      mkdirSync(savedChecklistSamples,{recursive:true});
      copyFileSync(file,join(savedChecklistSamples,name.replace('.docx','-saved-desktop.docx')));
    }
    await toggleMax(false);
    passed(id);
  }
}
