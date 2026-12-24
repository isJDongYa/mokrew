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
import { installed, packageFile } from '../document-check.mjs';
import { canvas } from './support/raster.mjs';
import { cues, reservoir, tones } from './support/reservoir-fixtures.mjs';
import { compile, engine, out, parse, sample, save, sha } from './support/runtime.mjs';
import { ffmpeg } from './support/sampled-sounds.mjs';

const { create } = await installed('growth.document.pdf/dist/format.js');
const { effectivePdfVersion } = await installed('document/dist/pdf/document/pdfVersion.js');
const { extractPdfSyntax } = await engine('document/pdfDocumentHeader');
const { decodePdfEmbeddedStreamData: decode } = await engine('filters/pdfEmbeddedStreamData');
const folder = 'arlington-rich-media-views/';
const manifest = JSON.parse(sample(folder + 'manifest.json'));
const file = folder + manifest.filename;

function inspectClip(bytes) {
  const result = processes.execFileSync('ffprobe', ['-v', 'error', '-show_entries', 'stream=codec_name,width,height',
    '-of', 'json', 'pipe:0'], { input: bytes, timeout: 10000 });
  assert.deepEqual(JSON.parse(result).streams[0], { codec_name: 'flv1', width: 128, height: 72 });
  const data = ffmpeg(['-i', 'pipe:0', '-pix_fmt', 'rgb24', '-f', 'rawvideo', 'pipe:1'], bytes);
  assert.equal(data.length, 16 * 128 * 72 * 3);
  const colors = Array.from({ length: 16 }, (_, frame) => {
    const index = frame < 8 ? 0 : 1;
    const start = ((frame * 72 + 36) * 128 + 64) * 3;
    const rgb = [...data.subarray(start, start + 3)];
    assert.ok(rgb.every((channel, j) => Math.abs(channel - tones[index][j]) <= 5));
    return rgb;
  });
  const timestamps = [];
  for (let pos = bytes.readUInt32BE(5) + 4; pos < bytes.length;) {
    const size = bytes.readUIntBE(pos + 1, 3), end = pos + size + 11;
    assert.equal(bytes.readUInt32BE(end), size + 11);
    const payload = bytes.subarray(pos + 11, end);
    if (bytes[pos] === 18 && payload.toString('utf8', 3, 13) === 'onCuePoint') {
      const cue = cues[timestamps.length];
      assert.ok(payload.includes(cue.name));
      assert.ok(payload.includes(cue.kind.toLowerCase()));
      const time = bytes.readUIntBE(pos + 4, 3) + bytes[pos + 7] * 2 ** 24;
      assert.equal(payload.readDoubleBE(payload.indexOf('time') + 5) * 1000, time);
      timestamps.push(time);
    }
    pos = end + 4;
  }
  assert.deepEqual(timestamps, [500, 1500]);
  return { colors, timestamps, frames: 16 };
}

async function image(name, png, points) {
  const bitmap = await canvas.loadImage(png);
  const context = canvas.createCanvas(bitmap.width, bitmap.height).getContext('2d');
  context.drawImage(bitmap, 0, 0);
  for (const [x, y, index] of points) {
    const pixel = context.getImageData(Math.floor(x * bitmap.width), Math.floor(y * bitmap.height), 1, 1);
    assert.deepEqual([...pixel.data], [...tones[index], 255]);
  }
  files.writeFileSync(join(out, name + '.png'), png);
  return sha(png);
}

async function inspect(driver, id, path, selected) {
  const bytes = files.readFileSync(path), ast = parse(bytes), { model } = ast;
  assert.deepEqual(compile(ast), bytes);
  assert.equal(effectivePdfVersion(model), '1.7');
  assert.ok(extractPdfSyntax(model).extensions.some(row => row.prefix === 'ADBE' && row.baseVersion === '1.7' && row.level === 3));
  processes.execFileSync(packageFile('sand.process/qpdf/bin/qpdf'), ['--check', path], { timeout: 15000 });
  const signal = AbortSignal.timeout(30000);
  await driver.open({ id, name: manifest.filename, path, bytes, history: [], cursor: 0, cleanCursor: 0 });
  const { annotationIndex } = await driver.project(id, { page: 1 }, signal);
  const { id: annotationId, specialized } = annotationIndex.find(item => item.subtype === 'RichMedia');
  const { controls, views, configurations, assets } = specialized;
  const instance = configurations[0].instances[0];
  assert.equal(controls.view.ref, views[selected].ref);
  assert.deepEqual(views.map(view => view.states[0].instanceRef), [instance.ref, instance.ref]);
  assert.deepEqual(views.map(view => view.states[0].type), ['string', 'stream']);
  assert.equal(instance.flash.binding, 'None');
  assert.deepEqual(instance.flash.variables, [
    { name: 'source', value: 'reservoir-timeline.flv' }, { name: 'legend', value: 'Reservoir inspection' },
  ]);
  assert.equal(instance.flash.settings.type, 'stream');
  assert.deepEqual(instance.flash.cuePoints, cues.map(cue => ({ ...cue, actionType: 'GoTo' })));
  assert.deepEqual(assets.map(asset => [asset.format, !!asset.playback]), [['SWF', false], ['FLV', false]]);
  const [swf, flv] = assets.map(asset => decode(model.objects, model.objects.get(asset.ref.replace(':', ' ')).value));
  assert.deepEqual({ swf: sha(swf), flv: sha(flv) }, manifest.assetSha256);
  assert.equal(swf.toString('ascii', 0, 3), 'FWS');
  assert.equal(swf.readUInt32LE(4), swf.length);
  const clip = inspectClip(flv);
  const render = viewRef => driver.project(id, { view: 'rich-media-view', page: 1, annotationId, viewRef }, signal);
  const captures = [];
  for (const [i, view] of views.entries()) {
    const node = model.objects.get(view.ref.replace(':', ' ')).value.entries;
    const state = model.resolve(node.Params[0].entries.Data);
    assert.deepEqual(JSON.parse(typeof state === 'string' ? state : decode(model.objects, state).toString()),
      { record: cues[i].name, time: cues[i].timeMs });
    const snapshot = await render(view.ref);
    assert.deepEqual([snapshot.name, snapshot.width, snapshot.height], [cues[i].name, 128, 72]);
    const png = Buffer.from(snapshot.image, 'base64');
    captures.push(await image(id + '-view-' + i, png, [[.37, .48, i]]));
  }
  await assert.rejects(render('1:0'), /快照/u);
  const poppler = page => processes.execFileSync(process.env.MOKREW_TEST_PDFTOPPM ?? 'pdftoppm',
    ['-r', '72', '-f', String(page), '-singlefile', '-png', path], { timeout: 15000 });
  const native = async page => Buffer.from((await driver.render(id, page, signal)).bytes);
  const posters = {};
  for (const [name, renderer] of [['native', native], ['poppler', poppler]]) {
    posters[name] = [
      await image(id + '-' + name, await renderer(1), [[.25, .6, 0]]),
      await image(id + '-' + name + '-controls', await renderer(2), [[.25, .52, 0], [.69, .52, 1]]),
    ];
  }
  return { annotationId, next: views[1].ref, presentation: { clip, captures, posters } };
}

test('Choosing a saved media view changes the initial capture and preserves the timed cues and page poster', async t => {
  const driver = create({ context: async () => canvas }, files, processes);
  t.after(() => driver.release());
  const original = sample(file), built = reservoir();
  assert.equal(sha(original), manifest.sha256);
  assert.deepEqual({ swf: sha(built.swf), flv: sha(built.flv) }, manifest.assetSha256);
  const observations = [];
  for (const [label, bytes] of [['archive', original], ['generated', built.bytes]]) {
    const input = join(out, label + '.pdf'), output = join(out, label + '-saved.pdf');
    files.writeFileSync(input, bytes, { flag: 'wx' });
    const before = await inspect(driver, label, input, 0);
    const select = viewRef => driver.apply(label, {
      operation: 'setRichMediaInitialView', annotationId: before.annotationId, pageNumber: 1, viewRef,
    });
    assert.throws(() => select('1:0'), /owned/u);
    assert.equal(select(before.next).changed, true);
    assert.equal(driver.undo(label), true);
    assert.equal(driver.redo(label), true);
    const saved = Buffer.from(await driver.serialize(label, false));
    assert.notEqual(sha(saved), sha(bytes));
    assert.deepEqual(saved.subarray(0, bytes.length), bytes);
    files.writeFileSync(output, saved, { flag: 'wx' });
    const after = await inspect(driver, label + '-saved', output, 1);
    assert.deepEqual(after, before);
    assert.deepEqual(files.readFileSync(input), bytes);
    observations.push(after.presentation);
    save(label, { source: sha(bytes), saved: sha(saved), ...after });
  }
  assert.deepEqual(observations[1], observations[0]);
  assert.deepEqual(sample(file), original);
});
