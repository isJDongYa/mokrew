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

const name = 'pptx-84-explicit-vml-group-clip-and-drawingml-overflow.pptx';
export const pptxVmlGroupClipFixtures = [name];

export async function checkPptxVmlGroupClipDesktop(context) {
  const { openOffice, activeDocument, reopenSavedOffice, saveDocument, evaluate, until, hit,
    ui, call, resize, shot, waitForForm, project, savedChecklistSamples, host, passed } = context;
  const file = join(project, name);
  const original = unzipSync(readFileSync(file));
  const paper = '.document-body .slide-surface[data-document-page="1"]:not([hidden])';
  const fallback = paper + ' [data-legacy-vml] img';
  const group = paper + ' [data-slide-text-object="slide:841"]';
  const standardChild = paper + ' [data-slide-text-object="slide:842"]';
  const title = paper + ' [data-slide-text-object="slide:2"]';
  const read = async () => (await host.runtime.dispatch('document.preview', { id: await activeDocument() })).content.presentation.slides[0].legacy;
  const fit = async () => {
    const single = '.document-reading-controls button[aria-label="单页查看"]';
    if (await evaluate('Boolean(' + ui(single) + ')')) await hit('show the focused clip witness slide', single);
    await hit('fit the full clip witness slide', '.document-reading-controls button[aria-label="适应整页"]');
  };
  const pixels = () => until(async () => {
    const page = await evaluate(`(() => {
      const img = ${ui(fallback)}, group = ${ui(group)}, child = ${ui(standardChild)};
      if (!img?.complete || img.naturalWidth !== 160 || !group || !child) return;
      const clips = [...${ui(paper)}.querySelectorAll('[data-legacy-vml-group-clip]')];
      if (clips.length !== 2 || !clips[0].contains(clips[1]) || clips.some(clip => getComputedStyle(clip).clipPath === 'none')) return;
      return { image: img.getBoundingClientRect().toJSON(), child: child.getBoundingClientRect().toJSON(),
        group: group.getBoundingClientRect().toJSON() };
    })()`);
    if (!page) return false;
    const screenshot = await call('Page.captureScreenshot', { format: 'png' });
    const image = await loadImage(Buffer.from(screenshot.data, 'base64'));
    const canvas = createCanvas(image.width, image.height);
    const pixel = canvas.getContext('2d');
    pixel.drawImage(image, 0, 0);
    const rgba = (x, y) => [...pixel.getImageData(Math.floor(x), Math.floor(y), 1, 1).data];
    const sample = (box, x, y) => rgba(box.x + box.width * x, box.y + box.height * y);
    const close = (actual, expected) => actual.every((channel, index) => Math.abs(channel - expected[index]) <= 2);
    const outsideGroup = page.child.left + page.child.width * .85;
    return outsideGroup > page.group.right && close(sample(page.image, .20, .67), [30,82,104,255])
      && close(sample(page.image, .80, .67), [250,250,250,255])
      && close(sample(page.image, .02, .025), [250,250,250,255])
      && close(rgba(outsideGroup, page.child.top + page.child.height / 2), [186,73,51,255]);
  }, 'both native VML masks cut only the authored group, and DrawingML overflow remains visible');

  await resize(1580, 1000);
  await openOffice(name, paper);
  await fit();
  await pixels();
  const legacy = await read();
  assert.equal(legacy.preview[0].legacyVmlClips.length, 2);
  assert.match(legacy.preview[0].legacyVmlClips[1].outlines[0], / C /u);
  await shot('checklist-pptx-84-explicit-group-clip');

  await hit('open native editor', 'button.document-mode[aria-label="编辑"]');
  const zoom = '.slide-status-tools input[data-zoom]';
  await until(()=>evaluate(`Boolean(${ui(zoom)} && ${ui(fallback)}?.complete)`), 'load editable slide and zoom controls');
  await context.valueOf('.slide-status-tools input[data-zoom]','135%');
  await until(()=>evaluate(`parseFloat(${ui(zoom)}.value) === 135`), 'set a 135 percent zoom');
  const hits = await evaluate(`(() => {
    const img = ${ui(fallback)}, child = ${ui(standardChild)}, group = ${ui(group)};
    const sample = (node,x,y) => {
      node.scrollIntoView({block:'center',inline:'center',behavior:'instant'});
      const box = node.getBoundingClientRect();
      const px = box.left + box.width*x, py = box.top + box.height*y;
      if (px < 0 || px >= innerWidth || py < 0 || py >= innerHeight) return;
      return document.elementsFromPoint(px,py).some(t=>node.contains(t));
    };
    // Test the browser's mask itself even when legacy content is locked.
    const previous=img.style.pointerEvents;
    img.style.pointerEvents='auto';
    try {
      return {inside:sample(img,.20,.67),cut:sample(img,.80,.67),corner:sample(img,.02,.025),
        overflow:sample(child,.85,.5),beyond:child.getBoundingClientRect().left+child.getBoundingClientRect().width*.85>group.getBoundingClientRect().right};
    } finally {img.style.pointerEvents=previous}
  })()`);
  assert.deepEqual(hits,{inside:true,cut:false,corner:false,overflow:true,beyond:true});
  await hit('restore the full frame after checking hit targets', '.slide-status-tools button[aria-label="适应整页"]');
  await hit('change the adjacent native title', '.document-ribbon:not([hidden]) button[aria-label="替换文字"]');
  await evaluate(`(() => {
    const form = ${ui('.form-popover form')};
    const [search, replace] = form.querySelectorAll('input');
    search.value = 'Legacy intake panel';
    replace.value = 'Verified clipped intake';
    form.requestSubmit();
  })()`);
  await waitForForm();
  await until(() => evaluate(`${ui(title)}?.textContent.includes('Verified clipped intake')`), 'the unrelated adjacent AST edit renders');
  await saveDocument();
  const after = unzipSync(readFileSync(file));
  for (const [part, content] of Object.entries(original)) {
    if (part !== 'ppt/slides/slide1.xml') assert.deepEqual(after[part], content, part);
  }
  await reopenSavedOffice(name, paper);
  await fit();
  await pixels();
  assert.deepEqual(await read(), legacy);
  await shot('checklist-pptx-84-explicit-group-clip-reopened');
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples, { recursive: true });
    copyFileSync(file, join(savedChecklistSamples, 'pptx-84-native-vml-clip-desktop-reopened.pptx'));
  }
  passed('PPTX-P139');
}
