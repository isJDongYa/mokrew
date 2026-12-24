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
import { copyFileSync, mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { createCanvas, loadImage } from '@napi-rs/canvas';
import { unzipSync } from 'fflate';

const name = 'pptx-24-picture-colour-and-luminance.pptx';
const sourcePart = 'ppt/slides/slide2.xml';
const editedTitle = 'Archived monitor plates reviewed';
const paper = page => `.office-center > .document-body .slide-surface[data-document-page="${page}"]:not([hidden])`;
const node = id => paper(2) + ` [data-slide-text-object="slide:${id}"]`;
const image = id => node(id) + ' .slide-picture-frame > img';
const projection = { left:-8, top:12.5, right:18, bottom:5 };
const processed = '8';
const control = '5';
const alternative = '11';
const coordinates = [[20,20],[140,20],[260,20],[20,180],[140,180],[260,180],[380,180]];
const expectedUnadjusted = [[255,0,255,255],[255,0,255,127],[244,8,249,255],[32,32,32,255],
  [96,96,96,255],[160,160,160,255],[224,224,224,255]];
const closePixel = (actual, expected, tolerance = 1) => expected.every((channel,index) => Math.abs(channel - actual[index]) <= tolerance);

export const pptxPictureAuthorPropertiesFixtures = [name];

export async function checkPptxPictureAuthorPropertiesDesktop(context) {
  const { openOffice, reopenSavedOffice, activeDocument, saveDocument, evaluate, until, hit, valueOf, ui, shot, resize,
    host, project, savedChecklistSamples, passed, waitForForm, call } = context;
  const originalFile = join(project, name);
  const initialBytes = readFileSync(originalFile);
  const initialPackage = unzipSync(initialBytes);
  const metadata = async () => (await host.runtime.dispatch('document.preview', { id:await activeDocument() })).content.presentation;

  async function showSlide() {
    const single = '.document-reading-controls button[aria-label="单页查看"]';
    const fit = '.document-reading-controls button[aria-label="适应整页"]';
    const picker = '.document-reading-controls select.slide-picker';
    if (await evaluate(`Boolean(${ui(single)})`)) await hit('show one complete source picture slide', single);
    if (await evaluate(`Boolean(${ui(fit)})`)) await hit('fit the picture witness inside the reader', fit);
    await until(() => evaluate(`Boolean(${ui(picker)})`), 'show the native presentation page picker');
    await valueOf(picker, '2');
    await until(() => evaluate(`(() => {
      const picture = ${ui(node(processed))};
      const page = ${ui(paper(2))};
      if (!picture || !page) return false;
      const canvas = page.closest('.document-body').getBoundingClientRect();
      const box = picture.getBoundingClientRect();
      return box.width > 300 && box.top >= canvas.top && box.bottom <= canvas.bottom;
    })()`), 'display the complete authored photo canvas');
  }

  function raster(id) {
    return evaluate(`(() => {
      const bitmap = ${ui(image(id))};
      if (!bitmap || !bitmap.complete || bitmap.naturalWidth !== 480) return [];
      const canvas = document.createElement('canvas');
      canvas.width = bitmap.naturalWidth;
      canvas.height = bitmap.naturalHeight;
      const graphics = canvas.getContext('2d');
      graphics.drawImage(bitmap, 0, 0);
      return ${JSON.stringify(coordinates)}.map(([x,y]) => Array.from(graphics.getImageData(x,y,1,1).data));
    })()`);
  }

  async function verifyPictures(phase) {
    const deck = await metadata();
    const slide = deck.slides[1];
    const plate = slide.elements.find(element => element.id === processed);
    const peer = slide.elements.find(element => element.id === control);
    const proof = slide.elements.find(element => element.id === alternative);
    assert.deepEqual(plate.crop, projection);
    assert.deepEqual([plate.bounds.width,plate.bounds.height],[peer.bounds.width,peer.bounds.height]);
    assert.deepEqual(peer.crop, { left:0, top:0, right:0, bottom:0 });
    assert.equal(plate.resourceId, peer.resourceId);
    assert.equal(plate.resourceId, proof.resourceId);
    assert.equal(plate.transparency, 40);
    assert.equal(peer.transparency, undefined);
    assert.deepEqual(plate.pictureEffects, [
      { kind:'alphaModFix', amount:80 },
      { kind:'clrChange', useAlpha:false, from:{ color:'#FF00FF' }, to:{ color:'#22BBAA', transparency:70 } },
      { kind:'lum', brightness:14, contrast:-20 },
      { kind:'alphaModFix', amount:75 },
    ]);
    assert.deepEqual(proof.pictureEffects, [
      { kind:'grayscl' }, { kind:'duotone', colors:[{ color:'#163B50' },{ color:'#E3C064' }] },
      { kind:'hsl', hue:30, saturation:-12, luminance:8 }, { kind:'tint', hue:20, amount:15 },
      { kind:'biLevel', threshold:65 }, { kind:'clrRepl', to:{ color:'#35667F' } },
      { kind:'fillOverlay', blend:'mult', fill:{ kind:'solid', color:'#F0DDB2', transparency:15 } },
    ]);
    const query = { id:await activeDocument(), view:'pptx-agent-ast' };
    const selector = { scope:'shape', page:2, shapeId:processed };
    const { snapshot } = (await host.runtime.dispatch('document.preview', { ...query, selector: { ...selector, limit: 1 } })).content;
    const agent = (await host.runtime.dispatch('document.preview', { ...query,
      selector:{ ...selector, snapshot, offset:1, limit:2 } })).content.pptx.shape;
    assert.deepEqual(agent.crop, projection);
    assert.equal(agent.transparency, 40);
    assert.deepEqual(agent.pictureEffects, { total:4, offset:1, nextOffset:3, items:plate.pictureEffects.slice(1,3) });

    const adjusted = await until(async () => {
      const pixels = await raster(processed);
      return pixels[0]?.[3] === 153 && closePixel(pixels[0], [85,207,194,153]) && pixels;
    }, 'native alpha modulation, colour change and brightness render in their authored order');
    assert.ok(closePixel(adjusted[1], [85,207,194,77], 2));
    assert.ok(adjusted[2][2] - adjusted[2][1] > 120, 'nearby magenta retains its distinct color');
    assert.equal(adjusted[2][3], 153);
    for (const [index, expected] of [83,135,186,237].entries()) {
      assert.ok(closePixel(adjusted[index + 3], [expected,expected,expected,153]));
    }
    const unchanged = await until(async () => {
      const pixels = await raster(control);
      return pixels.length === expectedUnadjusted.length && pixels;
    }, 'the shared embedded raster renders independently on the control');
    assert.deepEqual(unchanged, expectedUnadjusted);

    const { ratios, source, outer } = await evaluate(`(() => {
      const visible = ${ui(image(processed))};
      const position = visible.getBoundingClientRect();
      const outer = visible.parentElement.getBoundingClientRect();
      const source = ${ui(image(control))}.parentElement.getBoundingClientRect();
      return { source:source.toJSON(), outer:outer.toJSON(), ratios:[
        (position.x-outer.x)/outer.width,(position.y-outer.y)/outer.height,position.width/outer.width,position.height/outer.height,
      ] };
    })()`);
    assert.ok(Math.abs(outer.width - source.width) < .15 && Math.abs(outer.height - source.height) < .15);
    const expectedRatios = [8 / 90, -12.5 / 82.5, 100 / 90, 100 / 82.5];
    assert.ok(ratios.every((value,index) => Math.abs(value - expectedRatios[index]) < .002), JSON.stringify(ratios));
    const png = await call('Page.captureScreenshot', { format:'png' });
    const bitmap = await loadImage(Buffer.from(png.data, 'base64'));
    const canvas = createCanvas(bitmap.width, bitmap.height);
    const graphics = canvas.getContext('2d');
    graphics.drawImage(bitmap, 0, 0);
    const sample = (rect, x, y) => Array.from(graphics.getImageData(Math.round(rect.x + rect.width * x),
      Math.round(rect.y + rect.height * y), 1, 1).data);
    const canvasPixels = [sample(outer,.04,.08), sample(source,.04,.08), sample(outer,.15,.08), sample(outer,.414,.08)];
    assert.deepEqual(canvasPixels[0], [255,255,255,255]);
    assert.deepEqual(canvasPixels[1], [255,0,255,255]);
    assert.ok(closePixel(canvasPixels[2], [153,226,218,255], 3), JSON.stringify(canvasPixels));
    assert.ok(closePixel(canvasPixels[3], [204,241,237,255], 3), JSON.stringify(canvasPixels));
    await shot(`pptx-24-authored-picture-properties-${phase}`);
    return { crop:plate.crop, transparency:plate.transparency, pictureEffects:plate.pictureEffects, colourModes:proof.pictureEffects,
      adjusted, unchanged, canvasPixels, ratios, nodeId:plate.meta.nodeId, sharedResource:plate.resourceId };
  }

  await resize(1760, 1030);
  await openOffice(name, paper(1));
  await showSlide();
  const source = await verifyPictures('source');
  await hit('enter native presentation editing on the photo witness', 'button.document-mode[aria-label="编辑"]');
  await hit('select the picture witness slide for title editing', '.office-nav [data-slide-number="2"]');
  const ribbon = '.document-ribbon:not([hidden])';
  await hit('open the Home ribbon for the independent text edit', ribbon + ' [role=tab][aria-label="开始"]');
  await hit('replace the independent authored title', ribbon + ' button[aria-label="替换文字"]');
  const form = '.form-popover form';
  await until(() => evaluate(`Boolean(${ui(form)})`), 'the native replace dialog is ready');
  await evaluate(`(() => {
    const form = ${ui(form)};
    const [before, after] = form.querySelectorAll('input');
    before.value = 'Archived monitor plates';
    after.value = ${JSON.stringify(editedTitle)};
    form.requestSubmit();
  })()`);
  await waitForForm();
  await until(async () => (await metadata()).slides[1].elements.find(shape => shape.id === '13').text === editedTitle,
    'the source slide has the edited title in the current AST');
  assert.deepEqual(readFileSync(originalFile), initialBytes);

  await saveDocument();
  await reopenSavedOffice(name, paper(1));
  assert.equal((await metadata()).slides[1].elements.find(shape => shape.id === '13').text, editedTitle);
  await showSlide();
  const reopened = await verifyPictures('cold-reopened');
  assert.deepEqual(reopened, source);
  const output = unzipSync(readFileSync(originalFile));
  assert.deepEqual(Object.keys(output).sort(), Object.keys(initialPackage).sort());
  const changes = Object.keys(initialPackage).filter(part => !Buffer.from(initialPackage[part]).equals(output[part])).sort();
  assert.deepEqual(changes, [sourcePart]);
  const pictures = markup => (Buffer.from(markup).toString().match(/<p:pic\b[^>]*>[\s\S]*?<\/p:pic>/gu) ?? [])
    .map(picture => picture.replace(/\s+\/>/gu, '/>'));
  const originalPictures = pictures(initialPackage[sourcePart]);
  assert.equal(originalPictures.length, 3);
  assert.deepEqual(pictures(output[sourcePart]), originalPictures);
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples, { recursive:true });
    copyFileSync(originalFile, join(savedChecklistSamples, 'pptx-24-authored-picture-properties-reopened.pptx'));
    writeFileSync(join(savedChecklistSamples, 'pptx-24-authored-picture-properties-proof.json'),
      JSON.stringify({ source, reopened, changes, unchangedPictures:originalPictures.length, editedTitle }, null, 2) + '\n');
  }
  passed('PPTX-P174','PPTX-P175','PPTX-P176');
}
