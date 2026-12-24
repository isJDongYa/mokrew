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

const name = 'pptx-51-ole-embedded-linked-and-fallback.pptx';
export const pptxOleFallbackFixtures = [name];
export async function checkPptxOleFallbackDesktop(context) {
  const { openOffice, reopenSavedOffice, saveDocument, evaluate, until, shot, passed, hit, valueOf, toggleMax,
    resize, project, savedChecklistSamples, ui } = context;
  const surface = '.document-body .slide-surface';
  const slide = index => surface + '[data-document-page="' + index + '"]:not([hidden])';
  const shape = (index,id) => slide(index) + ' [data-slide-text-object="slide:' + id + '"]';
  const image = (index,id) => shape(index,id) + ' .office-slide-object-preview[data-object-preview-status=ready] > img';
  const caption = label => 'button[aria-label=' + JSON.stringify(label) + ']';
  const ribbon = '.document-ribbon:not([hidden]) ';
  const filePath = join(project,name);
  const original = unzipSync(readFileSync(filePath));
  const exists = (selector,label) => until(() => evaluate('Boolean(' + ui(selector) + ')'),label);
  const graphical = async (index,id) => {
    const selector = image(index,id);
    await exists(selector,'decoded fallback for embedded object ' + id);
    return evaluate(`(() => {
      const node = ${ui(selector)};
      const canvas = new OffscreenCanvas(node.naturalWidth,node.naturalHeight);
      const ctx = canvas.getContext('2d');
      ctx.drawImage(node,0,0);
      return { size:[node.naturalWidth,node.naturalHeight], pixels:[...ctx.getImageData(0,0,1,1).data],
        alt:node.alt, display:node.getBoundingClientRect().toJSON() };
    })()`);
  };
  async function jump(index) {
    await valueOf('.slide-picker',String(index));
    await exists(slide(index),'OLE fixture page ' + index);
    await evaluate('document.fonts.ready.then(() => new Promise(resolve => requestAnimationFrame(() => resolve(true))))');
  }
  async function single() {
    await hit('single-slide reader','.document-reading-controls:not([hidden]) .page-mode-controls button:nth-of-type(2)');
  }
  const properties = () => evaluate(`Object.fromEntries([...document.querySelectorAll('.office-property')]
    .map(row=>[row.firstElementChild.textContent,row.lastElementChild.textContent]))`);
  await resize(1536,950);
  await openOffice(name,surface);
  await single();
  await jump(1);
  const workbook = await graphical(1,4);
  const incident = await graphical(1,5);
  assert.deepEqual(workbook.size,[496,262]);
  assert.deepEqual(incident.size,[496,262]);
  assert.deepEqual(workbook.pixels,[230,239,244,255]);
  assert.deepEqual(incident.pixels,[233,243,237,255]);
  assert.equal(workbook.alt,'Valve workbook');
  assert.equal(incident.alt,'Archived incident report');
  assert.ok(workbook.display.width > 100 && incident.display.x > workbook.display.right);
  await shot('checklist-pptx-51-embedded-object-previews');
  await jump(2);
  const external = await graphical(2,4);
  assert.deepEqual(external.pixels,workbook.pixels);
  const absent = shape(2,5) + ' [data-object-preview-status=missing] .office-slide-object-status';
  const unavailable = shape(2,6) + ' [data-object-preview-status=decode-error] .office-slide-object-status';
  await exists(absent,'object-by-object missing-preview status');
  await exists(unavailable,'object-by-object unsupported-decoder status');
  assert.equal(await evaluate(ui(absent) + '.textContent'),'没有可用后备图');
  assert.equal(await evaluate(ui(unavailable) + '.textContent'),'无法显示后备图');
  assert.equal(await evaluate("performance.getEntriesByType('resource').some(entry=>entry.name.includes('example.invalid'))"),false);
  await shot('checklist-pptx-51-linked-and-unavailable-preview');
  await jump(1);
  await hit('enable editing for selected object',caption('编辑') + '.document-mode');
  await hit('select compatibility object',shape(1,4) + '[data-slide-shape]');
  await hit('show view controls',ribbon + '[role=tab][data-office-tab="view"]');
  await hit('open properties pane',ribbon + caption('属性窗格'));
  await until(async () => (await properties())['源程序标识'] === 'Excel.Sheet.12','embedded compatibility properties');
  const inspector = await properties();
  assert.equal(inspector['兼容对象'],'嵌入对象');
  assert.equal(inspector['对象来源'],'ppt/embeddings/valve-workbook.xlsx');
  assert.equal(inspector['预览图'],'image/png');
  assert.equal(inspector['关系 ID'],'rIdWorkbook');
  assert.equal(inspector['后备图尺寸（EMU）'],'4960000 × 2620000');
  await shot('checklist-pptx-51-selected-object-compatibility-properties');
  const x = '.document-pane input[aria-label="左（pt）"]:not(:disabled)';
  const authored = await evaluate(ui(shape(1,4)) + '.style.left');
  await valueOf(x,'100');
  await until(() => evaluate(ui(shape(1,4)) + '?.style.left !== ' + JSON.stringify(authored)),
    'actual native reposition leaves the thumbnail attached to the frame');
  await saveDocument();
  const saved = unzipSync(readFileSync(filePath));
  for (const [part,bytes] of Object.entries(original)) if (part !== 'ppt/slides/slide1.xml') assert.deepEqual(saved[part],bytes,part);
  assert.match(strFromU8(saved['ppt/slides/slide1.xml']),/<a:off x="1270000" y="1800000"\/>/u);
  await reopenSavedOffice(name,surface);
  await single();
  await jump(1);
  const moved = await graphical(1,4), same = await graphical(1,5);
  assert.deepEqual(moved.pixels,workbook.pixels);
  assert.deepEqual(same.pixels,incident.pixels);
  assert.ok(moved.display.x > workbook.display.x + 20 && Math.abs(same.display.x - incident.display.x) < 1);
  await shot('checklist-pptx-51-object-fallback-saved-reopened');
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples,{recursive:true});
    copyFileSync(filePath,join(savedChecklistSamples,'pptx-51-ole-fallback-desktop-reopened.pptx'));
  }
  passed('PPTX-R047','PPTX-E247','PPTX-V022');
  await toggleMax(false);
}
