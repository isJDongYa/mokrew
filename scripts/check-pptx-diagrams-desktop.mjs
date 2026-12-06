import assert from 'node:assert/strict';
import { copyFileSync, mkdirSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync } from 'fflate';
import { createCanvas, loadImage } from '@napi-rs/canvas';

const name = 'pptx-60-smartart-process-and-hierarchy.pptx';
export const pptxDiagramFixtures = [name];

export async function checkPptxDiagramsDesktop(context) {
  const { openOffice, reopenSavedOffice, saveDocument, evaluate, until, hit, ui, resize, shot,
    waitForForm, project, savedChecklistSamples, passed, activeDocument, host, call } = context;
  const paper = page => '.document-body .slide-surface[data-document-page="' + page + '"]:not([hidden])';
  const diagram = page => paper(page) + ' [data-slide-diagram="31"]';
  const button = caption => '.document-ribbon:not([hidden]) button[aria-label=' + JSON.stringify(caption) + ']:not(:disabled)';
  const active = () => hit('enter native diagram editing', 'button.document-mode[aria-label="编辑"]');
  const deck = async () => (await host.runtime.dispatch('document.preview', { id: await activeDocument() })).content.presentation;
  const readDiagram = async nodeId => {
    const response = await host.runtime.dispatch('document.preview',{ id:await activeDocument(),view:'pptx-agent-ast',
      selector:{scope:'diagram',page:1,shapeId:'31',nodeId,limit:1,detail:true} });
    assert.equal(response.content.revision,response.document.astRevision);
    return response.content.pptx;
  };
  const visibleText = (page, value) => until(() => evaluate(`${ui(diagram(page))}?.textContent.includes(${JSON.stringify(value)})`),
    'the authored SmartArt drawing displays ' + value);

  await resize(1720, 990);
  await openOffice(name, paper(1));
  await hit('single complete slide', '.document-reading-controls button[aria-label="单页查看"]');
  await hit('fit the complete slide', '.document-reading-controls button[aria-label="适应整页"]');
  await visibleText(1, 'Prior review');
  await visibleText(1, 'Intake check');
  const cached = (await deck()).slides[0].elements.find(item => item.id === '31').diagram;
  assert.ok(cached.connections.length);
  assert.match(cached.layout.id, /process/iu);
  const cards = await until(() => evaluate(`(() => {
    const nodes = Array.from(${ui(diagram(1))}.querySelectorAll('[data-shape-preset="roundRect"]'));
    return nodes.length === 3 ? nodes.map(node => node.getBoundingClientRect().toJSON()) : false;
  })()`), 'real right-facing process diagram has three measurable cards');
  assert.ok(cards[0].right < cards[1].left && cards[1].right < cards[2].left);
  assert.ok(Math.abs(cards[0].y - cards[1].y) < 1 && cards[0].height > 90);
  const screenshot = await call('Page.captureScreenshot', { format: 'png' });
  const raster = await loadImage(Buffer.from(screenshot.data, 'base64'));
  const canvas = createCanvas(raster.width, raster.height);
  const pixels = canvas.getContext('2d');
  pixels.drawImage(raster, 0, 0);
  for (const card of cards) {
    const center = pixels.getImageData(Math.floor(card.x + card.width * .24), Math.floor(card.y + card.height * .24), 1, 1).data;
    assert.deepEqual([...center], [178, 62, 53, 255], 'process card pixels use the actual native scheme fill');
  }
  await shot('checklist-pptx-60-smartart-native-process');

  await active();
  await hit('select native SmartArt', paper(1) + ' [data-slide-shape="31"]');
  await hit('contextual SmartArt ribbon', '[role=tab][aria-label="图示设计"]');
  await hit('edit semantic diagram label', button('编辑图示文字'));
  const selected = cached.nodes.find(node => node.text === 'Gate review');
  assert.equal((await readDiagram(selected.id)).nodes.items[0].text,'Gate review');
  const edit = 'Gate handover & review';
  await evaluate(`(() => {
    const form = document.querySelector('.form-popover form');
    form.querySelector('[aria-label="节点"]').value = ${JSON.stringify(selected.id)};
    form.querySelector('[aria-label="文字"]').value = ${JSON.stringify(edit)};
    form.requestSubmit();
  })()`);
  await waitForForm();
  await visibleText(1, edit);
  assert.equal((await readDiagram(selected.id)).nodes.items[0].text,edit);
  await shot('checklist-pptx-60-current-smartart-node-edit');
  await evaluate(`navigator.clipboard.writeText = async value => { window.testDiagramClipboard = value };`);
  await hit('extract text from selected SmartArt', button('提取图示文字'));
  await until(() => evaluate(`window.testDiagramClipboard === ${JSON.stringify('Intake check\n' + edit + '\nDispatch')}`),
    'text panel copies the semantic nodes in native sequence');
  await saveDocument();

  const file = join(project, name);
  const zip = unzipSync(readFileSync(file));
  for (const part of ['data1', 'drawing1']) assert.match(Buffer.from(zip['ppt/diagrams/' + part + '.xml']).toString(), /Gate handover &amp; review/u);
  await reopenSavedOffice(name, paper(1));
  await visibleText(1, edit);
  assert.equal((await readDiagram(selected.id)).nodes.items[0].text,edit);
  await shot('checklist-pptx-60-smartart-node-edit-cold');
  await active();
  await hit('select the hierarchy slide', '.office-nav [data-slide-number="2"]');
  await visibleText(2, 'Gauge audit');
  const hierarchy = (await deck()).slides[1].elements.find(item => item.id === '31').diagram;
  assert.ok(hierarchy.drawing.length > 10);
  const locations = await evaluate(`Array.from(${ui(diagram(2))}.querySelectorAll('.slide-text-box'))
    .filter(node => node.textContent.trim()).map(node => node.getBoundingClientRect().top)`);
  assert.ok(new Set(locations.map(Math.round)).size >= 3, 'hierarchy resolves native cards to multiple levels');
  await shot('checklist-pptx-60-smartart-native-hierarchy');
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples, { recursive: true });
    copyFileSync(file, join(savedChecklistSamples, 'pptx-60-smartart-desktop-reopened.pptx'));
  }
  passed('PPTX-P189', 'PPTX-P190', 'PPTX-P191', 'PPTX-R045', 'PPTX-E213', 'PPTX-E222');
}
