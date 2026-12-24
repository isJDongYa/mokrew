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
import { copyFileSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import { createCanvas, loadImage } from '@napi-rs/canvas';
import { unzipSync } from 'fflate';

export const nativePictureFixtures = ['docx-23-valve-marker-pictures.docx'];

export async function checkDocxNativePictures({
  resize, openOffice, reopenSavedOffice, evaluate, until, shot, passed, hit, click, call, mousePoint, mouseClick, ui,
  project, mediaFixture, savedChecklistSamples, waitForForm, pathPicker, pickerAddress, pickerRow, waitForFolder, saveDocument, toggleMax
}) {
  const [name] = nativePictureFixtures;
  const picture = id => '[data-word-picture="' + id + '"]';
  const image = id => picture(id) + ' > .word-picture-surface > img';
  const inline = picture('1');
  const anchored = picture('2');
  const show = selector => evaluate(`${ui(selector)}.scrollIntoView({ block: 'center', inline: 'center' })`);
  const rasterPixel = async (selector, x, y) => {
    await show(selector);
    await evaluate('new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve)))');
    const point = await evaluate(`(() => {
      const rect = ${ui(selector)}.getBoundingClientRect();
      return { x: Math.round(rect.left + rect.width * ${x}), y: Math.round(rect.top + rect.height * ${y}), width: window.innerWidth, height: window.innerHeight };
    })()`);
    const capture = await call('Page.captureScreenshot', { format: 'png' });
    const image = await loadImage(Buffer.from(capture.data, 'base64'));
    const canvas = createCanvas(1, 1);
    const context = canvas.getContext('2d');
    context.drawImage(image, Math.round(point.x * image.width / point.width), Math.round(point.y * image.height / point.height), 1, 1, 0, 0, 1, 1);
    return [...context.getImageData(0, 0, 1, 1).data].slice(0, 3);
  };
  const colorMatches = (actual, expected) => actual.every((channel, index) => Math.abs(channel - expected[index]) <= 5);
  const contentReady = id => until(() => evaluate(`${ui(image(id))}?.naturalWidth > 0`), 'Word picture has loaded its media');
  const select = async selector => {
    await show(selector);
    await mouseClick(selector);
    await until(() => evaluate(`Boolean(${ui(selector + '[data-selected]')}) && Boolean(${ui('[role=tab][aria-label="图片格式"][aria-selected="true"]')})`),
      'picture format tab follows the selected native drawing');
  };
  const form = async (label, values) => {
    await hit('open ' + label, 'button[aria-label="' + label + '"]:not(:disabled)');
    await evaluate(`(() => {
      const form = ${ui('.form-popover form')};
      for (const [name, value] of Object.entries(${JSON.stringify(values)})) form.querySelector('[aria-label="' + name + '"]').value = value;
      form.requestSubmit();
    })()`);
    await waitForForm();
  };
  const loadFile = async filename => {
    const directory = join(project, 'files');
    await until(() => evaluate('Boolean(' + pickerAddress + ')'), 'Word picture picker opens');
    await evaluate(`(() => { const address = ${pickerAddress}; address.value = ${JSON.stringify(directory)}; address.form.requestSubmit() })()`);
    await waitForFolder(directory);
    await evaluate(`${pickerRow(join(directory, filename))}.click(); ${pathPicker}.querySelector('.path-picker-accept').click()`);
    await until(() => evaluate('!' + pathPicker), 'Word image file chosen and imported');
  };
  await resize(1536, 960);
  await openOffice(name, inline);
  await contentReady('1');
  await contentReady('2');
  assert.equal(await evaluate(`${ui(image('1'))}.alt`), 'North inlet color reference');
  assert.equal(await evaluate(`${ui(image('2'))}.alt`), 'South bypass anchored reference');
  passed('DOCX-P251');
  assert.ok(await evaluate(`(() => {
    const frame = ${ui(inline)};
    return frame.parentElement.tagName === 'P'
      && frame.previousElementSibling.textContent === 'Check the reference '
      && frame.nextElementSibling.textContent === ' before closing the access panel.'
      && Math.abs(parseFloat(frame.style.width) - 169.92) < .01
      && Math.abs(parseFloat(frame.style.height) - 106.2) < .02
      && frame.style.verticalAlign === '5pt';
  })()`));
  passed('DOCX-P242');
  const green = await rasterPixel(inline, .1, .2);
  assert.ok(colorMatches(green, [33, 146, 103]), JSON.stringify(green));
  passed('DOCX-P250');
  await click('button.document-mode[aria-label="编辑"]');
  await until(() => evaluate('Boolean(' + ui(inline + ' .word-picture-resize') + ')'), 'picture edits and handles are available');
  await select(inline);
  await form('裁剪数值', { '左侧（%）': '50' });
  await contentReady('1');
  const amber = await rasterPixel(inline, .1, .2);
  assert.ok(colorMatches(amber, [230, 165, 44]), JSON.stringify(amber));
  passed('DOCX-E172', 'DOCX-R056');
  const startWidth = await evaluate(`parseFloat(${ui(inline)}.style.width)`);
  const handle = await mousePoint(inline + ' .word-picture-resize');
  await call('Input.dispatchMouseEvent', { type: 'mousePressed', ...handle, button: 'left', buttons: 1, clickCount: 1 });
  const destination = { x: handle.x + 44, y: handle.y + 27 };
  await call('Input.dispatchMouseEvent', { type: 'mouseMoved', ...destination, button: 'left', buttons: 1 });
  assert.ok(await evaluate(`parseFloat(${ui(inline)}.style.width) > ${startWidth + 12}`));
  await call('Input.dispatchMouseEvent', { type: 'mouseReleased', ...destination, button: 'left', clickCount: 1 });
  await until(() => evaluate(`parseFloat(${ui(inline)}.style.width) > ${startWidth + 12} && Boolean(${ui(inline + '[data-selected]')})`),
    'picture width stays larger after the drag is saved to the model');
  await click('.office-quick-actions button[aria-label="撤销"]');
  await until(() => evaluate(`parseFloat(${ui(inline)}.style.width) === ${startWidth}`), 'picture resize undo restores the actual extent');
  await click('.office-quick-actions button[aria-label="重做"]');
  await until(() => evaluate(`parseFloat(${ui(inline)}.style.width) > ${startWidth + 12}`), 'picture resize redo restores the actual extent');
  passed('DOCX-E171');
  await form('旋转图片', { '角度（°）': '12.5' });
  await until(() => evaluate(`${ui(inline + ' .word-picture-surface')}?.style.transform === 'rotate(12.5deg)'`), 'rotated drawing is rendered');
  passed('DOCX-E173');
  await form('替代文本', { '图片说明': 'North inlet green & amber reference' });
  await until(() => evaluate(`${ui(image('1'))}?.alt === 'North inlet green & amber reference'`), 'updated alternative text comes from native AST');
  passed('DOCX-E177');
  await shot('checklist-docx-picture-properties');

  await select(inline);
  const inlineWidth = () => evaluate('parseFloat(' + ui(inline) + '.style.width)');
  const beforeCrop = await inlineWidth();
  const dragCrop = async () => {
    await hit('open the picture crop frame', 'button[aria-label="裁剪图片"]');
    const grip = inline + ' [data-word-crop-handle="left"]';
    await until(() => evaluate('Boolean(' + ui(grip) + ')'), 'the page displays the crop frame around the source picture');
    const handle = await mousePoint(grip);
    const target = { x: handle.x - 26, y: handle.y - 6 };
    await call('Input.dispatchMouseEvent', { type: 'mousePressed', ...handle, button: 'left', buttons: 1, clickCount: 1 });
    await call('Input.dispatchMouseEvent', { type: 'mouseMoved', ...target, button: 'left', buttons: 1 });
    await call('Input.dispatchMouseEvent', { type: 'mouseReleased', ...target, button: 'left', clickCount: 1 });
    assert.ok(await evaluate('parseFloat(' + ui(inline + ' .word-picture-crop-box') + '.style.left) < 50'));
  };
  await dragCrop();
  await hit('cancel an unapplied crop', 'button[aria-label="取消裁剪"]');
  assert.equal(await inlineWidth(), beforeCrop);
  await dragCrop();
  await shot('docx-picture-crop-frame');
  await hit('apply the visual crop', 'button[aria-label="应用裁剪"]');
  await until(async () => await inlineWidth() > beforeCrop + 5, 'visual crop updates the native picture extent');
  const leftCrop = () => evaluate('(() => { const image = ' + ui(image('1')) + ';'
    + 'return Math.round(-100_000 * parseFloat(image.style.left) / parseFloat(image.style.width)); })()');
  const croppedLeft = await leftCrop();
  assert.ok(croppedLeft >= 0 && croppedLeft < 50_000);
  await hit('undo the visual crop', '.office-quick-actions button[aria-label="撤销"]');
  await until(async () => await leftCrop() === 50_000 && Math.abs(await inlineWidth() - beforeCrop) < .01, 'one undo restores the crop and extent');
  await hit('redo the visual crop', '.office-quick-actions button[aria-label="重做"]');
  await until(async () => await leftCrop() === croppedLeft, 'one redo restores the visual crop');

  // Redo remounts the drawing before the media request has finished.
  await contentReady('1');
  const originalData = await evaluate(`${ui(image('1'))}.src`);
  await select(anchored);
  await hit('replace a floating picture from the fixture media', 'button[aria-label="替换图片"]');
  await loadFile('monalisa-500x500.jpg');
  const replacementReady = () => evaluate(`(() => {
    const image = ${ui(image('2'))};
    return image?.naturalWidth === 500 && image.naturalHeight === 500
      && (image.currentSrc.startsWith('blob:') || image.currentSrc.startsWith('data:image/jpeg'));
  })()`);
  await until(replacementReady, 'only the selected drawing loads the replacement JPEG');
  await contentReady('1');
  assert.equal(await evaluate(`${ui(image('1'))}.src`), originalData);

  const gate = '(Array.from(document.querySelectorAll("p[data-paragraph]")).find(node => node.textContent === "Gate mark: north inlet approved"))';
  const at = await evaluate(`(() => {
    const paragraph = ${gate};
    paragraph.scrollIntoView({ block: 'center' });
    const walker = document.createTreeWalker(paragraph, NodeFilter.SHOW_TEXT);
    while (walker.nextNode()) if (walker.currentNode.data === 'north inlet approved') {
      const range = document.createRange();
      range.setStart(walker.currentNode, 6);
      range.collapse(true);
      const bounds = range.getBoundingClientRect();
      return { x: bounds.left, y: bounds.top + bounds.height / 2 };
    }
  })()`);
  await call('Input.dispatchMouseEvent', { type: 'mousePressed', ...at, button: 'left', buttons: 1, clickCount: 1 });
  await call('Input.dispatchMouseEvent', { type: 'mouseReleased', ...at, button: 'left', clickCount: 1 });
  assert.deepEqual(await evaluate(`(() => {
    const selection = window.getSelection();
    return [selection.anchorNode?.data, selection.anchorOffset, ${gate}.classList.contains('office-active-object')];
  })()`), ['north inlet approved', 6, true]);
  await hit('open the Word Insert ribbon', '[role=tab][aria-label="插入"]');
  await hit('insert a picture at the selected caret', 'button[aria-label="图片"]');
  await loadFile('monalisa-500x500.png');
  await until(() => evaluate(`(() => {
    const picture = ${gate}.querySelector('[data-word-picture]');
    return picture?.previousElementSibling?.textContent === 'north ' && picture?.nextElementSibling?.textContent === 'inlet approved';
  })()`), 'picture appears in the same paragraph between the exact text fragments');
  passed('DOCX-E169');
  await saveDocument();
  const output = unzipSync(readFileSync(join(project, name)));
  const xml = Buffer.from(output['word/document.xml']).toString();
  assert.equal(Number(/<a:srcRect l="(\d+)" t="5000" r="12500" b="10000"/u.exec(xml)?.[1]), croppedLeft);
  assert.match(xml, /<a:xfrm rot="750000">/u);
  assert.match(xml, /descr="North inlet green &amp; amber reference"/u);
  const original = unzipSync(readFileSync(join(mediaFixture, '__echoink_document_fixtures__', 'docx', name)));
  const anchor = xml => xml.match(/<wp:anchor\b[^>]*>[\s\S]*?<\/wp:anchor>/u)[0].replace(/<a:blip\b[^>]*>/u, '<a:blip>').replace(/\s+\/>/gu, '/>');
  assert.equal(anchor(xml), anchor(Buffer.from(original['word/document.xml']).toString()));
  assert.deepEqual(output['word/media/image1.png'], original['word/media/image1.png']);
  assert.deepEqual(Buffer.from(output['word/media/monalisa-500x500.jpg']), readFileSync(join(project, 'files', 'monalisa-500x500.jpg')));
  passed('DOCX-E170');
  if (savedChecklistSamples) copyFileSync(join(project, name), join(savedChecklistSamples, 'docx-23-desktop-saved.docx'));
  await reopenSavedOffice(name, inline);
  await contentReady('1');
  assert.equal(await leftCrop(), croppedLeft);
  assert.equal(await evaluate(`${ui(image('1'))}.alt`), 'North inlet green & amber reference');
  await until(replacementReady, 'the saved JPEG decodes again in the normal reader');
  assert.ok(await evaluate(`parseFloat(${ui(inline)}.style.width) > ${startWidth + 12}
    && ${ui(inline + ' .word-picture-surface')}?.style.transform === 'rotate(12.5deg)'
    && ${gate}.querySelector('[data-word-picture]')?.previousElementSibling?.textContent === 'north '`));
  await shot('docx-23-pictures-reopened');
  await toggleMax(false);
  await resize(1280, 900);
}

export const floatingPictureFixtures = ['docx-24-gantry-clearance-anchors.docx'];

export async function checkDocxFloatingPictures({
  resize, openOffice, reopenSavedOffice, evaluate, until, shot, passed, hit, click, call, ui, project, mediaFixture,
  savedChecklistSamples, saveDocument, toggleMax
}) {
  const [name] = floatingPictureFixtures;
  const fixture = (id, plane) => '[data-word-picture="' + id + '"]' + (plane ? '[data-word-wrap="' + plane + '"]' : '');
  const outline = fixture('1');
  const blue = fixture('2');
  const red = fixture('3');
  const green = fixture('4');
  const gray = fixture('5');
  const paragraph = prefix => `(Array.from(document.querySelectorAll('p[data-paragraph]')).find(p => p.textContent.startsWith(${JSON.stringify(prefix)})))`;
  const wrapText = paragraph('Observe the opening');
  const destination = paragraph('Transfer the survey marker');
  const reveal = selector => evaluate(`${ui(selector)}.scrollIntoView({ block: 'center', inline: 'center' })`);
  const nextFrame = () => evaluate('new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve)))');
  const coordinate = async (selector, x, y) => {
    await reveal(selector);
    await nextFrame();
    return evaluate(`(() => {
      const b = ${ui(selector)}.getBoundingClientRect();
      return { x: Math.round(b.left + b.width * ${x}), y: Math.round(b.top + b.height * ${y}) };
    })()`);
  };
  const rgb = async (selector, x, y) => {
    const point = await coordinate(selector, x, y);
    const viewport = await evaluate('[innerWidth, innerHeight]');
    const capture = await call('Page.captureScreenshot', { format: 'png' });
    const image = await loadImage(Buffer.from(capture.data, 'base64'));
    const ctx = createCanvas(1, 1).getContext('2d');
    ctx.drawImage(image, Math.round(point.x * image.width / viewport[0]), Math.round(point.y * image.height / viewport[1]), 1, 1, 0, 0, 1, 1);
    return [...ctx.getImageData(0, 0, 1, 1).data].slice(0, 3);
  };
  const color = (actual, expected) => assert.ok(expected.every((channel, i) => Math.abs(channel - actual[i]) < 7), JSON.stringify(actual));
  const clickAt = async (selector, x = .5, y = .5) => {
    const point = await coordinate(selector, x, y);
    await call('Input.dispatchMouseEvent', { type: 'mousePressed', ...point, button: 'left', buttons: 1, clickCount: 1 });
    await call('Input.dispatchMouseEvent', { type: 'mouseReleased', ...point, button: 'left', clickCount: 1 });
  };
  const choose = async (selector, x = .5, y = .5) => {
    await clickAt(selector, x, y);
    await until(() => evaluate(`Boolean(${ui(selector + '[data-selected]')})`), 'select the visible floating image');
  };
  const hasMiddleWords = () => evaluate(`(() => {
    const rect = ${ui(outline)}.getBoundingClientRect();
    return [...${wrapText}.querySelectorAll('.word-wrap-line')].some(line => {
      const region = line.getBoundingClientRect();
      if (region.top < rect.top + 5 || region.bottom > rect.top + rect.height * .65) return false;
      return [...line.querySelectorAll('.word-wrap-interval')].some(part => {
        if (!part.textContent.trim()) return false;
        const range = document.createRange();
        range.selectNodeContents(part);
        return [...range.getClientRects()].some(box => box.width > 5
          && box.left > rect.left + rect.width * .29 && box.right < rect.left + rect.width * .71);
      });
    });
  })()`);
  const wrap = async (label, type, plane) => {
    await hit('Word picture wrap menu', 'button[aria-label="文字环绕"]');
    await hit(label, '[role="menuitem"][aria-label="' + label + '"]');
    const frame = ui(type === 'inline' ? outline + ':not([data-word-floating-anchor])' : fixture('1', type));
    await until(() => evaluate(plane ? `${frame}?.parentElement.dataset.wordFloatPlane === ${JSON.stringify(plane)}` : `Boolean(${frame})`),
      'native picture wraps as ' + type);
  };
  await resize(1536, 960);
  await openOffice(name, fixture('1', 'tight'));
  await until(() => evaluate(`${ui(outline + ' img')}?.naturalWidth > 0 && ${ui(blue + ' img')}?.naturalWidth > 0`), 'the Word anchor pictures have loaded');
  assert.ok(await evaluate(`(() => {
    const frame = ${ui(outline)}.getBoundingClientRect();
    const paper = ${ui(outline)}.closest('.office-page').getBoundingClientRect();
    const text = ${wrapText}.getBoundingClientRect();
    return Math.abs(frame.left + frame.width/2 - paper.left - paper.width/2) < 2 && Math.abs(frame.top - text.top) < 2;
  })()`));
  passed('DOCX-P243');
  const originalText = await evaluate(`${wrapText}.textContent`);
  assert.ok(originalText.startsWith('Observe the opening before moving') && originalText.endsWith('before reopening the route.'));
  assert.equal(await hasMiddleWords(), false);
  assert.ok(await evaluate(`[...${wrapText}.querySelectorAll('.word-wrap-line')].some(row => row.querySelectorAll('.word-wrap-interval').length === 2)`));
  passed('DOCX-P244');
  assert.equal(await evaluate(`${ui(gray)}.parentElement.dataset.wordFloatPlane`), 'behind');
  assert.equal(await evaluate(`${ui(blue)}.parentElement.dataset.wordFloatPlane`), 'front');
  color(await rgb(blue, .34, .5), [197, 57, 71]);
  color(await rgb(blue, .7, .5), [57, 137, 77]);
  passed('DOCX-P245');

  await click('button.document-mode[aria-label="编辑"]');
  await until(() => evaluate('Boolean(' + ui(outline + ' .word-picture-resize') + ')'), 'native floating picture editing is visible');
  await choose(outline, .15, .5);
  await wrap('穿越型', 'through');
  assert.equal(await hasMiddleWords(), true);
  assert.equal(await evaluate(`${wrapText}.textContent`), originalText);
  await shot('checklist-docx-concave-wrap');
  await wrap('上下型', 'top-bottom');
  assert.ok(await evaluate(`(() => {
    const box = ${ui(outline)}.getBoundingClientRect();
    const first = ${wrapText}.querySelector('.word-wrap-interval');
    return first && first.getBoundingClientRect().top >= box.bottom - 1;
  })()`));
  await wrap('四周型', 'square');
  assert.equal(await hasMiddleWords(), false);
  await wrap('衬于文字下方', 'none', 'behind');
  assert.equal(await evaluate(`${ui(outline)}.parentElement.dataset.wordFloatPlane`), 'behind');
  await wrap('浮于文字上方', 'none', 'front');
  assert.equal(await evaluate(`${ui(outline)}.parentElement.dataset.wordFloatPlane`), 'front');
  await wrap('嵌入型', 'inline');
  assert.equal(await evaluate(`${ui(outline)}.closest('p') === ${wrapText}`), true);
  for (let step = 0; step < 5; step++) {
    const undo = '.office-quick-actions button[aria-label="撤销"]';
    const sequence = ['none', 'none', 'square', 'top-bottom', 'through'];
    await hit('undo wrap removal', undo + ':not(:disabled)');
    const frame = ui(fixture('1', sequence[step]));
    await until(() => evaluate(step < 2
      ? `${frame}?.parentElement.dataset.wordFloatPlane === ${JSON.stringify(step ? 'behind' : 'front')}` : `Boolean(${frame})`),
    'restore previous wrapping from native history');
    await nextFrame();
  }
  assert.equal(await hasMiddleWords(), true);
  passed('DOCX-E174', 'DOCX-R053');

  await choose(blue, .12, .5);
  await hit('raise selected blue picture by exactly one layer', 'button[aria-label="上移一层"]:not(:disabled)');
  await until(() => evaluate(`Number(${ui(blue)}.style.zIndex) > Number(${ui(red)}.style.zIndex)
    && Number(${ui(blue)}.style.zIndex) < Number(${ui(green)}.style.zIndex)`), 'only neighboring foreground pictures exchange layers');
  color(await rgb(blue, .34, .5), [36, 117, 196]);
  color(await rgb(blue, .7, .5), [57, 137, 77]);
  passed('DOCX-E176');
  const oldAnchor = await evaluate(`${ui(blue)}.dataset.wordFloatingAnchor`);
  const newAnchor = await evaluate(`${destination}.dataset.paragraph`);
  const start = await coordinate(blue + ' .word-picture-anchor-handle', .5, .5);
  const end = await evaluate(`(() => { const b = ${destination}.getBoundingClientRect(); return {x: b.left + 22, y: b.top + b.height / 2}; })()`);
  await call('Input.dispatchMouseEvent', { type: 'mousePressed', ...start, button: 'left', buttons: 1, clickCount: 1 });
  await call('Input.dispatchMouseEvent', { type: 'mouseMoved', ...end, button: 'left', buttons: 1 });
  await until(() => evaluate(`${destination}.hasAttribute('data-word-anchor-target')`), 'the actual target paragraph receives the anchor preview');
  await call('Input.dispatchMouseEvent', { type: 'mouseReleased', ...end, button: 'left', clickCount: 1 });
  await until(() => evaluate(`${ui(blue)}.dataset.wordFloatingAnchor === ${JSON.stringify(newAnchor)}`), 'drag changes the original owning paragraph');
  assert.equal(await evaluate(`${ui(red)}.dataset.wordFloatingAnchor`), oldAnchor);
  await shot('docx-24-reanchored-in-native-paper');
  const history = direction => '.office-quick-actions button[aria-label="' + direction + '"]:not(:disabled)';
  await hit('undo only the picture anchor drag', history('撤销'));
  await until(() => evaluate(`${ui(blue)}.dataset.wordFloatingAnchor === ${JSON.stringify(oldAnchor)}`), 'the original paragraph owns the picture again');
  await hit('redo the picture anchor drag', history('重做'));
  await until(() => evaluate(`${ui(blue)}.dataset.wordFloatingAnchor === ${JSON.stringify(newAnchor)}`), 'redo restores the destination anchor');
  await saveDocument();
  const saved = unzipSync(readFileSync(join(project, name)));
  const original = unzipSync(readFileSync(join(mediaFixture, '__echoink_document_fixtures__', 'docx', name)));
  assert.deepEqual(saved['word/_rels/document.xml.rels'], original['word/_rels/document.xml.rels']);
  const xml = Buffer.from(saved['word/document.xml']).toString();
  assert.match(xml, /<wp:wrapThrough wrapText="bothSides">/u);
  const anchors = [...xml.matchAll(/<wp:anchor\b[^>]*>[\s\S]*?<\/wp:anchor>/gu)].map(match => match[0]);
  const moved = anchors.find(anchor => /<wp:docPr id="2"(?:\s|\/)/u.test(anchor));
  assert.match(moved, /^<wp:anchor\b[^>]*relativeHeight="200"(?:\s|>)/u);
  if (savedChecklistSamples) copyFileSync(join(project, name), join(savedChecklistSamples, 'docx-24-desktop-saved.docx'));
  await reopenSavedOffice(name, fixture('1', 'through'));
  await until(() => evaluate(`${ui(blue + ' img')}?.naturalWidth > 0 && ${ui(blue)}.dataset.wordFloatingAnchor === ${JSON.stringify(newAnchor)}
    && ${ui(red)}.dataset.wordFloatingAnchor === ${JSON.stringify(oldAnchor)}`), 'edited source paragraph owns the same native drawing after reopening');
  assert.equal(await hasMiddleWords(), true);
  await shot('docx-24-native-anchor-reopened');
  passed('DOCX-E175', 'DOCX-E521');
  await toggleMax(false);
  await resize(1280, 900);
}
