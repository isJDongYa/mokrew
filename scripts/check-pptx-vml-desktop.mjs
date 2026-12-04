import assert from 'node:assert/strict';
import { copyFileSync, mkdirSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync } from 'fflate';
import { createCanvas, loadImage } from '@napi-rs/canvas';

const name = 'pptx-63-legacy-vml-static-control.pptx';
export const pptxVmlFixtures = [name];

export async function checkPptxVmlDesktop(context) {
  const { openOffice, activeDocument, reopenSavedOffice, saveDocument, evaluate, until, hit,
    ui, call, resize, shot, waitForForm, project, savedChecklistSamples, host, passed } = context;
  const file = join(project, name);
  const original = unzipSync(readFileSync(file));
  const paper = '.document-body .slide-surface[data-document-page="1"]:not([hidden])';
  const fallback = paper + ' [data-legacy-vml] img';
  const title = paper + ' [data-slide-text-object="slide:2"]';
  const read = async () => (await host.runtime.dispatch('document.preview', { id: await activeDocument() })).content.presentation.slides[0].legacy;
  const ready = () => until(() => evaluate(`(() => {
    const image = ${ui(fallback)};
    const area = ${ui(paper)};
    if (image?.naturalWidth !== 160 || image.naturalHeight !== 80 || !area) return false;
    const surface = area.getBoundingClientRect();
    const rect = image.getBoundingClientRect();
    return {
      x: rect.x, y: rect.y, width: rect.width, height: rect.height,
      left: (rect.x - surface.x) / surface.width,
      top: (rect.y - surface.y) / surface.height,
    };
  })()`), 'the old control’s static intrinsic bitmap is painted');

  await resize(1540, 980);
  await openOffice(name, paper);
  await hit('single legacy slide', '.document-reading-controls button[aria-label="单页查看"]');
  await hit('fit legacy page', '.document-reading-controls button[aria-label="适应整页"]');
  const box = await ready();
  assert.ok(Math.abs(box.left - 1295400 / 12_192_000) < .005);
  assert.ok(Math.abs(box.top - 1905000 / 6_858_000) < .005);
  const data = (await call('Page.captureScreenshot', { format: 'png' })).data;
  const decoded = await loadImage(Buffer.from(data, 'base64'));
  const canvas = createCanvas(decoded.width, decoded.height);
  const pixels = canvas.getContext('2d');
  pixels.drawImage(decoded, 0, 0);
  const sample = x => [...pixels.getImageData(Math.floor(box.x + x * box.width), Math.floor(box.y + .67 * box.height), 1, 1).data];
  assert.deepEqual(sample(.20), [30,82,104,255]);
  assert.deepEqual(sample(.80), [43,152,107,255]);
  const tree = await call('Accessibility.getFullAXTree', {});
  assert.ok(tree.nodes.some(node => node.role?.value === 'image' && node.name?.value === 'Intake status indicator'));
  assert.equal(await evaluate(`Boolean(${ui(paper + ' [data-legacy-vml][data-slide-shape]')})`), false);
  const legacy = await read();
  assert.deepEqual(legacy.controls[0].persistence.properties.at(-1), { name: 'Status', value: 'Ready & sealed' });
  await shot('checklist-pptx-63-vml-static-fallback');

  await hit('open native editor', 'button.document-mode[aria-label="编辑"]');
  await hit('open native replace', '.document-ribbon:not([hidden]) button[aria-label="替换文字"]');
  await evaluate(`(() => {
    const form = ${ui('.form-popover form')};
    const [search, replacement] = form.querySelectorAll('input');
    search.value = 'Legacy intake panel';
    replacement.value = 'Reviewed intake panel';
    form.requestSubmit();
  })()`);
  await waitForForm();
  await until(() => evaluate(`${ui(title)}?.textContent.includes('Reviewed intake panel')`), 'regular native text changes alongside the fallback');
  await saveDocument();
  const saved = unzipSync(readFileSync(file));
  for (const path of Object.keys(original)) if (path !== 'ppt/slides/slide1.xml') assert.deepEqual(saved[path], original[path], path);
  await reopenSavedOffice(name, paper);
  await ready();
  assert.deepEqual(await read(), legacy);
  await shot('checklist-pptx-63-vml-native-reopened');
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples, { recursive: true });
    copyFileSync(file, join(savedChecklistSamples, 'pptx-63-legacy-vml-desktop-reopened.pptx'));
  }
  passed('PPTX-P112', 'PPTX-P113', 'PPTX-P196', 'PPTX-P197');
}
