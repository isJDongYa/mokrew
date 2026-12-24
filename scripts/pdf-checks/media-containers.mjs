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
import { fileURLToPath } from 'node:url';
import { installed } from '../document-check.mjs';
import { canvas } from './support/raster.mjs';
import { compile, fixtures, out, parse, sample, save, sha, verifier } from './support/runtime.mjs';

const { create } = await installed('growth.document.pdf/dist/format.js');
const inspect = fileURLToPath(new URL('./support/media-containers.py', import.meta.url));
const run = (tool, args) => JSON.parse(processes.execFileSync(tool, args, { encoding: 'utf8', timeout: 15000 }));

async function open(t, name, label) {
  const driver = create({ context: async () => canvas }, files, processes);
  const input = sample(name), path = join(fixtures, name);
  t.after(async () => {
    await driver.release();
    assert.deepEqual(files.readFileSync(path), input);
  });
  const load = (id, path, bytes) => driver.open({ id, name, path, bytes, history: [], cursor: 0, cleanCursor: 0 });
  await load('initial', path, input);
  const project = async id => (await driver.project(id, { page: 1 })).annotationIndex;
  const apply = edit => assert.equal(driver.apply('initial', edit).changed, true);
  const output = join(out, label + '.pdf');
  async function reopen() {
    const bytes = Buffer.from(await driver.serialize('initial', false));
    assert.deepEqual(bytes.subarray(0, input.length), input);
    files.writeFileSync(output, bytes);
    const saved = files.readFileSync(output);
    assert.deepEqual(compile(parse(saved)), bytes);
    await load('reopened', output, saved);
    save(label + '-hashes', { source: sha(input), result: sha(saved) });
  }
  return { driver, project, input, path, apply, reopen, output };
}

async function paint(driver, id, points, tolerance) {
  const { bytes } = await driver.render(id, 1, AbortSignal.timeout(8000));
  files.writeFileSync(join(out, id + '-' + points.length + '-posters.png'), bytes);
  const image = await canvas.loadImage(bytes);
  const context = canvas.createCanvas(image.width, image.height).getContext('2d');
  context.drawImage(image, 0, 0);
  return points.map(([x, y, expected]) => {
    const px = Math.round(x * image.width / 480), py = Math.round((420 - y) * image.height / 420);
    const pixel = [...context.getImageData(px, py, 1, 1).data];
    assert.equal(pixel[3], 255);
    assert.ok(expected.every((v, i) => Math.abs(pixel[i] - v) <= tolerance), JSON.stringify({ x, y, expected, pixel }));
    return pixel;
  });
}

test('Video and audio Screen renditions restore their exact resources after undo and save', async t => {
  const { driver, project, apply, reopen, output } = await open(t, 'pdf-70-embedded-audio-and-video.pdf', 'clips');
  const clips = [
    { filename: 'clip-70-harbor.mp4', mimeType: 'video/mp4', mediaKind: 'video',
      format: { codec_name: 'h264', codec_type: 'video', width: 96, height: 64 } },
    { filename: 'clip-70-harbor.wav', mimeType: 'audio/wav', mediaKind: 'audio',
      format: { codec_name: 'pcm_s16le', codec_type: 'audio', sample_rate: '16000' } },
  ];
  const payloads = clips.map(item => sample(item.filename));
  const command = (index, bytes = payloads[index]) => {
    const { filename, mimeType, mediaKind } = clips[index];
    return { operation: 'addEmbeddedMedia', pageNumber: 1, filename, mimeType, mediaKind,
      x: 30 + 200 * index, y: 230, width: 160, height: 90, dataBase64: bytes.toString('base64') };
  };
  const assets = async id => {
    const rows = await project(id);
    assert.deepEqual(rows.map(row => row.subtype), ['Screen', 'Screen']);
    const items = rows.map(row => row.specialized.renditions[0].rendition.asset);
    for (const [i, item] of items.entries()) {
      assert.equal(item.filename, clips[i].filename);
      assert.equal(item.playback.mimeType, clips[i].mimeType);
      const resource = await driver.asset(id, item.playback.resourceId);
      assert.equal(resource.mimeType, clips[i].mimeType);
      assert.deepEqual(Buffer.from(resource.bytes), payloads[i]);
    }
    assert.equal(await driver.asset(id, 'embedded-media:1:0'), undefined);
    return items;
  };
  assert.deepEqual(await project('initial'), []);
  assert.throws(() => driver.apply('initial', command(0, payloads[1])), /支持/u);
  assert.deepEqual(await project('initial'), []);
  apply(command(0));
  apply(command(1));
  const audio = (await assets('initial'))[1];
  assert.equal(driver.undo('initial'), true);
  assert.equal(await driver.asset('initial', audio.playback.resourceId), undefined);
  assert.equal(driver.redo('initial'), true);
  await assets('initial');
  await reopen();
  await assets('reopened');
  const extracted = run(verifier, [inspect, output, out]);
  assert.deepEqual(extracted, clips.map((item, i) => ({
    name: item.filename, mime: item.mimeType, digest: sha(payloads[i]), rect: [30 + i * 200, 230, 190 + i * 200, 320],
  })));
  save('clips-extracted', extracted);
  for (const [i, { format }] of clips.entries()) {
    const path = join(out, 'extracted-' + i + '.bin');
    assert.deepEqual(files.readFileSync(path), payloads[i]);
    const report = run('ffprobe', ['-v', 'error', '-show_entries', 'stream=codec_name,codec_type,width,height,sample_rate',
      '-of', 'json', path]);
    assert.deepEqual(report.streams[0], format);
    save('clip-' + i, report);
  }
  await paint(driver, 'reopened', [[50, 244, [31, 66, 110]], [250, 244, [41, 92, 97]]], 3);
});

function details(items) {
  const get = type => items.find(row => row.subtype === type).specialized;
  const rich = get('RichMedia'), { controls } = rich;
  const instance = rich.configurations[0].instances[0];
  assert.deepEqual([rich.assets[0].filename, rich.assets[0].format, instance.asset.format, instance.scene],
    ['triangle.gltf', 'glTF', 'glTF', 0]);
  assert.deepEqual([controls.activation, controls.deactivation, controls.navigation, controls.toolbar], ['XA', 'PI', true, false]);
  assert.deepEqual([controls.view.snapshot.width, controls.view.snapshot.height], [2, 2]);
  const { renditions } = get('Screen');
  assert.deepEqual(renditions.map(row => [row.condition, row.operation, row.rendition.asset.detected]), [['A', 0, 'MP4'], ['PV', 0, 'WAV']]);
  assert.deepEqual(renditions[0].rendition.controls, { volume: 65, controls: true, automatic: false, repeat: 2 });
  const movie = get('Movie'), sound = get('Sound');
  assert.deepEqual([movie.asset.mimeType, movie.asset.format, movie.asset.embedded], ['video/x-nut', undefined, true]);
  assert.deepEqual(movie.aspect, [40, 24]);
  assert.deepEqual([movie.rotation, movie.poster.width, movie.poster.height], [90, 2, 2]);
  assert.deepEqual(movie.controls, { rate: 1.25, volume: .5, mode: 'Repeat', showControls: true, synchronous: false,
    start: [2, 8], duration: [4, 8] });
  assert.deepEqual([sound.icon, sound.sampleRate, sound.channels, sound.bits, sound.encoding, sound.stream.embedded],
    ['Speaker', 8000, 1, 8, 'Raw', true]);
  const models = items.filter(row => row.subtype === '3D').map(row => row.specialized);
  assert.deepEqual(models.map(row => row.asset.detected), ['U3D', 'PRC', 'STEP']);
  assert.deepEqual(models.map(row => row.initial.name), Array(3).fill('Harbor oblique'));
  assert.deepEqual(models[0].displayBox, [28, 225, 139, 279]);
  assert.deepEqual(models[1].displayBox, [160, 222, 280, 282]);
  assert.deepEqual(models[0].initial.cameraToWorld, [1, 0, 0, 0, 1, 0, 0, 0, 1, 7, 4, 40]);
  // CS defaults to ANF. The stored N and F only take effect with explicit XNF clipping.
  for (const model of models) assert.deepEqual(model.initial.projection, { type: 'P', fieldOfView: 35 });
  assert.equal(models[0].controls.toolbar, true);
  assert.equal(get('PrinterMark').markName, 'RegistrationTarget');
  assert.deepEqual(get('Watermark'), { matrix: [1, 0, 0, 1, 4, 5], horizontal: .03, vertical: .08 });
  assert.deepEqual([get('Projection').measurementType, get('Projection').type], ['LD3', '3DM']);
  const trap = get('TrapNet');
  assert.deepEqual(trap.annotationStates, [null, 'Normal']);
  assert.equal(trap.processColorModel, 'DeviceCMYK');
  assert.deepEqual(trap.separationColorNames, ['SpotOrange']);
  assert.deepEqual(trap.regions, [{ process: 'Internal', zone: [0, 0, 1, 0, 1, 1, 0, 1] }]);
  assert.deepEqual([trap.styles, trap.versions.length, trap.fonts.length], ['Harbor trap', 1, 1]);
  return items.map(row => row.specialized);
}

test('Moving a TrapNet preserves passive poster pixels, containers and 3D view declarations', async t => {
  const { driver, project, apply, input, path, reopen, output } = await open(t, 'pdf-68-passive-media-and-print-annotations.pdf', 'posters');
  const points = x => [
    [70, 328, [28, 129, 191]], [205, 328, [51, 110, 110]], [344, 328, [41, 120, 71]],
    [70, 252, [115, 82, 176]], [205, 252, [115, 82, 176]], [344, 252, [115, 82, 176]],
    [70, 176, [219, 108, 45]], [205, 176, [51, 130, 69]], [58, 60, [171, 122, 31]],
    [70, 100, [143, 59, 105]], [x, 100, [130, 71, 56]],
  ];
  const source = await project('initial'), initial = details(source);
  const before = run(verifier, [inspect, path]);
  assert.deepEqual(source.map(row => '/' + row.subtype), before.names);
  const pixels = await paint(driver, 'initial', points(205), 4);
  assert.deepEqual(Buffer.from(await driver.serialize('initial', true)), input);
  apply({ operation: 'moveAnnotation', pageNumber: 1, annotationId: source.at(-1).id, x: 296, y: 70 });
  apply({ operation: 'setCatalogMetadata', language: 'en-GB' });
  await reopen();
  const after = run(verifier, [inspect, output]), rect = [296, 70, 416, 130];
  assert.deepEqual(after, { ...before, lang: 'en-GB', rects: [...before.rects.slice(0, -1), rect] });
  const saved = await project('reopened');
  assert.deepEqual(details(saved), initial);
  assert.deepEqual(saved.at(-1).rect, rect);
  assert.deepEqual(await paint(driver, 'reopened', points(344), 4), pixels);
  save('poster-streams', { before, after });
});
