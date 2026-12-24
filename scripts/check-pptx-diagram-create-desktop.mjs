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
import { unzipSync } from 'fflate';
import { createCanvas, loadImage } from '@napi-rs/canvas';

const name = 'pptx-72-native-list-and-picture-to-smartart.pptx';
export const pptxDiagramCreateFixtures = [name];
const list = ['Read intake pressure', 'Compare the morning log', 'Approve the outlet gate'];
const captions = ['Intake status indicator', 'Discharge runner & valves'];
const images = ['ppt/media/intakeCaption.png', 'ppt/media/dischargeCaption.png'];

export async function checkPptxDiagramCreateDesktop(context) {
  const { openOffice, reopenSavedOffice, saveDocument, evaluate, until, hit, ui, resize, shot,
    waitForForm, project, savedChecklistSamples, passed, activeDocument, host, call } = context;
  const page = number => '.document-body .slide-surface[data-document-page="' + number + '"]:not([hidden])';
  const shape = (number, id) => page(number) + ' [data-slide-shape="' + id + '"]';
  const diagram = (number, id) => page(number) + ' [data-slide-diagram="' + id + '"]';
  const button = label => '.document-ribbon:not([hidden]) button[aria-label=' + JSON.stringify(label) + ']:not(:disabled)';
  const tab = label => hit(label, '[role=tab][aria-label=' + JSON.stringify(label) + ']');
  const edit = () => hit('enter editable presentation mode', 'button.document-mode[aria-label="编辑"]');
  const model = async () => (await host.runtime.dispatch('document.preview', { id: await activeDocument() })).content.presentation;
  const readDiagram = async (page,shapeId,selector = {}) => {
    const result=await host.runtime.dispatch('document.preview',{ id:await activeDocument(),view:'pptx-agent-ast',
      selector:{scope:'diagram',page,shapeId:String(shapeId),...selector} });
    assert.equal(result.content.revision,result.document.astRevision);
    return result.content.pptx;
  };
  const expected = (source, labels) => until(() => evaluate(`(() => {
    const graphic = ${ui(source)};
    return graphic && ${JSON.stringify(labels)}.every(text => graphic.textContent.includes(text));
  })()`), 'native diagram paints ' + labels.join(', '));
  const rasterize = () => until(async () => {
    const box = await evaluate(`(() => {
      const node = ${ui(diagram(2, 72))};
      const sources = Array.from(node?.querySelectorAll('.office-slide-geometry image') ?? []);
      return sources.length === 2 && sources.every(item => item.getAttribute('href')?.startsWith('data:image/png;base64,'))
        ? node.getBoundingClientRect().toJSON() : false;
    })()`);
    if (!box) return false;
    const shot = await call('Page.captureScreenshot', { format: 'png' });
    const bitmap = await loadImage(Buffer.from(shot.data, 'base64'));
    const canvas = createCanvas(bitmap.width, bitmap.height);
    const pixels = canvas.getContext('2d');
    pixels.drawImage(bitmap, 0, 0);
    const rgba = pixels.getImageData(Math.ceil(box.x), Math.ceil(box.y), Math.floor(box.width) - 2, Math.floor(box.height) - 2).data;
    const counts = [0, 0];
    for (let index = 0; index < rgba.length; index += 32) {
      for (const [slot, [r, g, b]] of [[30,82,104], [218,79,54]].entries()) {
        if (rgba[index] === r && rgba[index + 1] === g && rgba[index + 2] === b) counts[slot]++;
      }
    }
    return counts.every(value => value > 75);
  }, 'both embedded picture sources paint their original RGB samples alongside the captions');
  const fitReader = async () => {
    const singlePage = '.document-reading-controls button[aria-label="单页查看"]';
    if (await evaluate('Boolean(' + ui(singlePage) + ')')) await hit('show one presentation page', singlePage);
    await hit('fit the entire slide canvas', '.document-reading-controls button[aria-label="适应整页"]');
  };
  const readerPage = async number => {
    const picker = ui('.document-reading-controls .slide-picker');
    await until(() => evaluate('Boolean(' + picker + ')'), 'the reader slide navigation input is present');
    await evaluate(`${picker}.value = ${JSON.stringify(String(number))}; ${picker}.dispatchEvent(new Event('change', { bubbles: true }))`);
  };

  await resize(1740, 1060);
  await openOffice(name, page(1));
  await fitReader();
  await edit();
  await hit('select the source bulleted list', shape(1, 71));
  await tab('插入');
  await hit('convert the selected list to editable SmartArt', button('将列表转换为图示'));
  await expected(diagram(1, 71), list);
  assert.deepEqual((await readDiagram(1,71,{limit:2})).nodes.items.map(item=>item.text),list.slice(0,2));
  const rows = await evaluate(`Array.from(${ui(diagram(1, 71))}.querySelectorAll('[data-shape-preset="roundRect"]'),
    node => node.getBoundingClientRect().left)`);
  assert.ok(rows[0] < rows[1] && rows[1] < rows[2]);
  await shot('checklist-pptx-72-native-list-created-smartart');

  await hit('select the pictures slide', '.office-nav [data-slide-number="2"]');
  await hit('select the first captioned photograph', shape(2, 72));
  await until(() => evaluate('Boolean(' + ui(shape(2, 73)) + ')'), 'second picture selection is visible');
  await evaluate(`${ui(shape(2, 73))}.dispatchEvent(new MouseEvent('click', { bubbles: true, shiftKey: true }))`);
  await tab('插入');
  await hit('convert both captioned pictures to native SmartArt', button('将带说明的图片转换为图示'));
  await expected(diagram(2, 72), captions);
  assert.deepEqual((await readDiagram(2,72)).nodes.items.map(item=>item.text),captions);
  await rasterize();
  assert.equal((await model()).slides[1].elements.length, 1);
  await shot('checklist-pptx-72-native-pictures-with-captions');
  await saveDocument();
  const file = join(project, name);
  const bytes = unzipSync(readFileSync(file));
  assert.match(Buffer.from(bytes['ppt/slides/slide1.xml']).toString(), /<dgm:relIds[^>]+r:dm="/u);
  assert.match(Buffer.from(bytes['ppt/slides/slide2.xml']).toString(), /<dgm:relIds[^>]+r:dm="/u);
  const structure = (await model()).slides[1].elements[0];
  const drawing = structure.diagram.parts.drawing.replace(/\/([^/]+)$/u, '/_rels/$1.rels');
  assert.match(Buffer.from(bytes[drawing]).toString(), /intakeCaption\.png/u);
  assert.match(Buffer.from(bytes[drawing]).toString(), /dischargeCaption\.png/u);
  await reopenSavedOffice(name, '.slide-surface');
  await fitReader();
  await readerPage(1);
  await expected(diagram(1, 71), list);
  assert.deepEqual((await readDiagram(1,71)).nodes.items.map(item=>item.text),list);
  await shot('checklist-pptx-72-native-list-smartart-cold');
  await readerPage(2);
  await expected(diagram(2, 72), captions);
  await rasterize();
  assert.deepEqual((await readDiagram(2,72)).nodes.items.map(item=>item.text),captions);
  await shot('checklist-pptx-72-native-pictures-smartart-cold');
  const native = (await model()).slides[1].elements[0].diagram;
  assert.deepEqual(native.drawing.filter(item => item.fill?.kind === 'image').map(item => item.fill.resourceId), images);

  await edit();
  await hit('choose the previously saved pictures diagram slide', '.office-nav [data-slide-number="2"]');
  await hit('select the now native diagram', shape(2, 72));
  await tab('图示设计');
  await hit('edit the reusable native picture caption', button('编辑图示文字'));
  const caption = native.nodes.find(node => node.text === captions[1]);
  await evaluate(`(() => {
    const form = document.querySelector('.form-popover form');
    form.querySelector('[aria-label="节点"]').value = ${JSON.stringify(caption.id)};
    form.querySelector('[aria-label="文字"]').value = 'Outlet runner verified';
    form.requestSubmit();
  })()`);
  await waitForForm();
  await expected(diagram(2, 72), ['Outlet runner verified']);
  assert.equal((await readDiagram(2,72,{nodeId:caption.id})).nodes.items[0].text,'Outlet runner verified');
  await saveDocument();
  await reopenSavedOffice(name, '.slide-surface');
  await fitReader();
  await readerPage(2);
  await expected(diagram(2, 72), ['Outlet runner verified']);
  await rasterize();
  assert.equal((await readDiagram(2,72,{nodeId:caption.id})).nodes.items[0].text,'Outlet runner verified');
  await shot('checklist-pptx-72-native-picture-caption-edited-cold');
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples, { recursive: true });
    copyFileSync(file, join(savedChecklistSamples, 'pptx-72-native-new-smartart-desktop-reopened.pptx'));
  }
  passed('PPTX-E220', 'PPTX-E263');
}
