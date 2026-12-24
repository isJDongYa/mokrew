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
import * as processes from 'node:child_process';
import * as files from 'node:fs';
import { join } from 'node:path';
import test from 'node:test';
import { installed } from '../document-check.mjs';
import { checkedEdit } from './support/history.mjs';
import { canvas, raster } from './support/raster.mjs';
import { engine, fixtures, out, parse, sample, save, sha } from './support/runtime.mjs';

const { create } = await installed('growth.document.pdf/dist/format.js');
const { decodePdfEmbeddedStreamData: decode } = await engine('filters/pdfEmbeddedStreamData');
const original = 'pdf-87-native-replacement-font.pdf', headline = 'LEFT RED TIDE RIGHT', footer = 'Unchanged footer';
const find = (page, text) => page.textItems.find(row => row.text === text);
const select = (row, operation = 'setTextStyle', start = 0, end = row.text.length) =>
  ({ operation, pageNumber: 1, target: row.editTarget, start, end });
const attributes = ({ text, x, y, fontSize }) => [text, x, y, fontSize];

async function open(t, file = original, bytes = sample(file)) {
  const driver = create({ context: async () => canvas }, files, processes);
  await driver.open({ id: file, name: file, path: join(out, file), bytes, history: [], cursor: 0, cleanCursor: 0 });
  t.after(() => driver.close(file));
  const doc = driver.get(file).native;
  const project = (view, edit) => driver.project(file, { view, edit, page: 1, pageLimit: 1 });
  const page = async () => (await project('workbench')).pages[0];
  return { doc, page, project, bytes };
}

async function proof(label, bytes, crop = false) {
  const path = join(out, label + '.pdf');
  files.writeFileSync(path, bytes);
  const native = await raster(path, parse(files.readFileSync(path)), 1, 96 / 72);
  const independent = processes.execFileSync(process.env.MOKREW_TEST_PDFTOPPM ?? 'pdftoppm',
    [...(crop ? ['-cropbox'] : []), '-r', '96', '-f', '1', '-l', '1', '-singlefile', '-png', path],
    { maxBuffer: 32 * 1024 * 1024, timeout: 30000 });
  files.writeFileSync(join(out, label + '-native.png'), native);
  files.writeFileSync(join(out, label + '-poppler.png'), independent);
  const image = await canvas.loadImage(independent);
  const ctx = canvas.createCanvas(image.width, image.height).getContext('2d');
  ctx.drawImage(image, 0, 0);
  const rendered = { native: sha(native), independent: sha(independent) };
  save(label, { file: sha(bytes), rendered });
  return { rendered, ctx, width: image.width, height: image.height };
}

function publish({ doc, bytes }) {
  const saved = Buffer.from(doc.save());
  assert.deepEqual(saved.subarray(0, bytes.length), bytes);
  return saved;
}

test('Editable Chinese glyphs embed exactly while permissions and missing glyphs reject atomically', async t => {
  const session = await open(t), { doc, bytes } = session;
  const start = find(await session.page(), headline), initial = doc.ast();
  const font = type => sample('font-87/HarborFixture' + type + '.ttf');
  const change = (type, text = '中文') => ({
    ...select(start, 'replaceTextWithFont', 5, 13), replacement: { text, fontBase64: font(type).toString('base64') },
  });
  assert.throws(() => doc.apply(change('Restricted')), /restricted/u);
  assert.throws(() => doc.apply(change('PreviewOnly')), /read-only/u);
  assert.throws(() => doc.apply(change('Editable', '中界')), /U\+754C/u);
  assert.strictEqual(doc.ast(), initial);
  assert.deepEqual(Buffer.from(doc.serialize()), bytes);
  assert.equal(checkedEdit(doc, change('Editable')).revision, 1);
  const saved = publish(session), reopened = await open(t, original, saved);
  const { model } = reopened.doc.ast();
  const type0 = [...model.objects.values()].find(({ value }) => value.entries?.Subtype?.value === 'Type0').value.entries;
  const cid = model.resolve(type0.DescendantFonts[0]).entries;
  const descriptor = model.resolve(cid.FontDescriptor).entries;
  assert.deepEqual(decode(model.objects, model.resolve(descriptor.FontFile2)), font('Editable'));
  assert.deepEqual([...decode(model.objects, model.resolve(cid.CIDToGIDMap))], [0, 0, 0, 2, 0, 3]);
  const page = await reopened.page(), chinese = find(page, '中文');
  assert.ok(chinese.width > 45);
  const neighbors = page.textItems.filter(row => row !== chinese);
  assert.deepEqual(neighbors.map(row => row.text), ['LEFT ', ' RIGHT', footer]);
  assert.equal(neighbors[0].x, start.x);
  assert.equal(neighbors[1].y, start.y);
  const region = ({ ctx }) => ctx.getImageData(Math.floor((chinese.x + 1) * 4 / 3),
    Math.floor((220 - chinese.y - chinese.fontSize) * 4 / 3), 65, 36).data;
  const before = region(await proof('font-original', bytes)), after = region(await proof('font-edited', saved));
  assert.ok(after.reduce((n, r, i) => n + Number(i % 4 === 0 && r > 150 && after[i + 1] < 100), 0) > 150);
  assert.notDeepEqual(before, after);
  assert.deepEqual(files.readFileSync(join(fixtures, original)), bytes);
});

test('Style only the selected run, undo byte-for-byte, then lower a second run on reopen', async t => {
  const file = 'pdf-50-canal-native-links-bookmarks-and-text.pdf';
  const session = await open(t, file), { doc, bytes } = session;
  const [head, line] = (await session.page()).textItems;
  const pick = { ...select(line, 'setTextStyle', 6, 14), style: {
    family: 'Times', size: 12, bold: true, italic: true, underline: true, strike: true, rise: 'super',
    spacing: .23, color: [198 / 255, 41 / 255, 59 / 255], opacity: .65,
  } };
  assert.throws(() => doc.apply({ ...pick, start: 20 }), /字符范围/u);
  const oversized = { ...pick, style: { ...pick.style, size: 24 } };
  assert.throws(() => doc.apply(oversized), { code: 'PDF_TEXT_COLLISION' });
  assert.deepEqual(Buffer.from(doc.serialize()), bytes);
  assert.equal(doc.apply({ ...oversized, style: { ...oversized.style, fitOriginal: true } }).changed, true);
  const fitted = await session.page();
  const middle = find(fitted, 'RED TIDE');
  assert.equal(middle.fontSize, 24);
  // Advance includes trailing character spacing. Fit the last glyph's ink against the old boundary.
  const [, advance, glyphWidth] = middle.advances.at(-1);
  const end = middle.x + middle.width - advance + glyphWidth;
  assert.ok(glyphWidth > 0 && Math.abs(end - find(fitted, ' LOWER').x) <= 0.01);
  assert.equal(doc.undo(), true);
  assert.deepEqual(Buffer.from(doc.serialize()), bytes);
  assert.equal(doc.apply(pick).changed, true);
  const first = Buffer.from(doc.serialize());
  assert.deepEqual(first.subarray(0, bytes.length), bytes);
  assert.ok(first.toString('latin1').includes('/Times-BoldItalic'));
  assert.equal(doc.undo(), true);
  assert.deepEqual(Buffer.from(doc.serialize()), bytes);
  assert.equal(doc.redo(), true);
  assert.deepEqual(Buffer.from(doc.serialize()), first);

  const reopened = await open(t, file, first), items = (await reopened.page()).textItems;
  assert.equal(items.slice(1).map(row => row.text).join(''), line.text);
  const [stillHead, prefix, selected, suffix] = items;
  assert.equal(prefix.x, line.x);
  assert.equal(selected.text, 'RED TIDE');
  assert.equal(selected.fontSize, 12);
  assert.ok(selected.y > line.y + 4);
  assert.equal(suffix.y, line.y);
  assert.ok(selected.width > 0 && selected.x + selected.width < suffix.x);
  assert.deepEqual(attributes(stillHead), attributes(head));
  checkedEdit(reopened.doc, { ...select(stillHead, 'setTextStyle', 3, 11), style: { rise: 'sub' } });
  const second = publish(reopened), printed = await open(t, file, second);
  assert.ok(find(await printed.page(), 'Portrait').y < head.y - 3);
  const red = ({ ctx, width, height }) => {
    const pixels = ctx.getImageData(Math.floor(width * .03), Math.floor(height * .39),
      Math.floor(width * .71), Math.floor(height * .16)).data;
    return pixels.reduce((n, r, i) => n + Number(i % 4 === 0 && r > 160 && pixels[i + 1] < 155 && r - pixels[i + 1] > 57), 0);
  };
  const before = red(await proof('style-original', bytes, true)), after = red(await proof('style-edited', second, true));
  assert.ok(after > before + 20);
  assert.deepEqual(files.readFileSync(join(fixtures, file)), bytes);
});

test('Copy the selected style through the workbench then clear only the local footer formatting', async t => {
  const session = await open(t), { doc, page, project } = session;
  const initial = await page(), clear = row => select(row, 'clearTextStyle');
  assert.throws(() => doc.apply(clear(find(initial, footer))), /已单独应用格式/u);
  const style = { family: 'Times', size: 23, bold: true, italic: true, underline: true,
    strike: true, spacing: .11, color: [.18, .4, .78], opacity: .8 };
  checkedEdit(doc, { ...select(find(initial, headline)), style });
  const formatted = await page();
  const brush = await project('text-style-source', select(find(formatted, headline)));
  assert.deepEqual(brush, { ...style, risePoints: 0 });
  checkedEdit(doc, { ...select(find(formatted, footer)), style: brush });
  const brushed = publish(session), reopened = await open(t, original, brushed), applied = await reopened.page();
  const strokes = page => page.renderOps.filter(op => op.type === 'stroke').length;
  assert.equal(find(applied, footer).fontSize, 23);
  assert.ok(strokes(applied) >= 4);
  checkedEdit(reopened.doc, { ...select(find(applied, footer)), style: { size: 20 } });
  const resized = find(await reopened.page(), footer);
  assert.equal(resized.fontSize, 20);
  checkedEdit(reopened.doc, clear(resized));
  const cleared = publish(reopened), final = await (await open(t, original, cleared)).page();
  assert.ok(strokes(final) < strokes(applied));
  assert.deepEqual(attributes(find(final, footer)), attributes(find(initial, footer)));
  assert.deepEqual(attributes(find(final, headline)), attributes(find(applied, headline)));
  const split = await open(t, original, brushed);
  checkedEdit(split.doc, select(find(await split.page(), headline), 'clearTextStyle', 5, 8));
  const partial = publish(split), retained = await open(t, original, partial);
  const fragments = await retained.page();
  for (const word of ['LEFT ', ' TIDE RIGHT']) {
    const target = select(find(fragments, word));
    assert.deepEqual(await retained.project('text-style-source', target), brush);
  }
  const middle = find(fragments, 'RED');
  assert.equal(middle.fontSize, find(initial, headline).fontSize);
  assert.deepEqual(middle.color, find(initial, headline).color);
  assert.deepEqual(attributes(find(fragments, footer)), attributes(find(applied, footer)));
  assert.equal(strokes(fragments), strokes(applied) + 2);
  assert.throws(() => retained.doc.apply(clear(middle)), /已单独应用格式/u);
  await proof('partial', partial);
  const before = await proof('brushed', brushed), after = await proof('cleared', cleared);
  for (const key of ['native', 'independent']) assert.notEqual(before.rendered[key], after.rendered[key]);
  assert.deepEqual(files.readFileSync(join(fixtures, original)), session.bytes);
});

test('The layout preview locates every overflowing range and matches the saved justified lines', async t => {
  const session = await open(t), { doc, project, bytes } = session;
  const initial = await session.page(), first = find(initial, headline);
  const layout = { text: 'NORTH DOCK EAST WEST SOUTH BAY', width: 218, height: 100, lineHeight: 29, indent: 16, align: 'justify' };
  const command = overrides => ({ ...select(first, 'reflowTextBlock'), layout: { ...layout, ...overrides } });
  const preview = overrides => project('text-block-layout', command(overrides));
  const overflow = await preview({ height: 26 });
  assert.equal(overflow.overflow, true);
  assert.ok(overflow.unfitted.length);
  for (const part of overflow.unfitted) {
    assert.equal(layout.text.slice(part.start, part.end), overflow.lines[part.line].text);
  }
  assert.throws(() => doc.apply(command({ height: 26 })), /超出了选定文字块/u);
  assert.deepEqual(Buffer.from(doc.serialize()), bytes);
  const plan = await preview(), right = await preview({ align: 'right' }), center = await preview({ align: 'center' });
  assert.equal(plan.overflow, false);
  assert.ok(plan.lines.length >= 2 && plan.lines.length <= 3);
  assert.equal(plan.lines[0].x, 16);
  assert.equal(plan.lines[0].width, 202);
  assert.equal(plan.lines[1].y, -29);
  assert.ok(right.lines.every(line => Math.abs(line.x + line.width - 218) < .05));
  assert.ok(center.lines.every((line, i) => Math.abs(line.x - (218 - line.width + (i ? 0 : 16)) / 2) < .05));
  save('layout-plans', { overflow, plan, right, center });
  assert.equal(checkedEdit(doc, command()).revision, 1);
  const saved = publish(session), result = await (await open(t, original, saved)).page();
  assert.deepEqual(attributes(find(result, footer)), attributes(find(initial, footer)));
  const lines = result.textItems.filter(row => row.text !== footer);
  assert.equal(lines.map(row => row.text).join(' ').replace(/\s+/gu, ' ').trim(), layout.text);
  assert.ok(lines.some(row => Math.abs(row.y - (first.y - 29)) < .05));
  assert.ok(lines.some(row => Math.abs(row.x - (first.x + 16)) < .05));
  assert.match(saved.toString('latin1'), /\]\s+TJ\b/u);
  await proof('layout', saved);
  assert.deepEqual(files.readFileSync(join(fixtures, original)), bytes);
});

test('A sampled size fits a single glyph and keeps the neighboring run in place', async t => {
  const file = 'pdf-ui-visual-native-backgrounds-20261210.pdf';
  const session = await open(t, file), { doc, project } = session;
  const line = async editor => (await editor.page()).textItems.filter(item => Math.abs(item.y - 264) < .01);
  const before = await line(session);
  const style = await project('text-style-source', select(before[1], 'setTextStyle', 0, 4));
  assert.equal(style.size, 23);
  const selection = select(before[0], 'setTextStyle', 0, 1);
  assert.throws(() => doc.apply({ ...selection, style }), { code: 'PDF_TEXT_COLLISION' });
  assert.throws(() => doc.apply({ ...selection, style: { fitOriginal: true } }), /字号/u);
  checkedEdit(doc, { ...selection, style: { ...style, fitOriginal: true } });
  const saved = publish(session), reopened = await open(t, file, saved);
  const painted = await line(reopened);
  const geometry = run => [run.text, run.x, run.y, run.width, run.fontSize];
  assert.equal(painted[0].text, 'P');
  assert.equal(painted[0].fontSize, 23);
  assert.equal(painted[1].text, 'lain ');
  assert.equal(painted[1].fontSize, 20);
  assert.ok(Math.abs(painted[0].x + painted[0].width - painted[1].x) < .001);
  assert.ok(Math.abs(painted[1].x - 63.34) < .001);
  assert.deepEqual(painted.slice(2).map(geometry), before.slice(1).map(geometry));
  checkedEdit(reopened.doc, select(painted[0], 'clearTextStyle', 0, 1));
  const cleared = await line(await open(t, file, publish(reopened)));
  assert.equal(cleared[0].fontSize, 20);
  assert.equal(cleared[0].width, painted[0].width);
  assert.deepEqual(cleared.slice(1).map(geometry), painted.slice(1).map(geometry));
  assert.deepEqual(files.readFileSync(join(fixtures, file)), session.bytes);
  files.writeFileSync(join(out, 'single-letter-brush.pdf'), saved);
  save('single-letter-geometry', { source: before.map(geometry), painted: painted.map(geometry), cleared: cleared.map(geometry) });
});
