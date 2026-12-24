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
import { compile, engine, out, parse, sample, save, sha } from './support/runtime.mjs';
import { clips, ffmpeg, settings, soundLibrary } from './support/sampled-sounds.mjs';

const { create } = await installed('growth.document.pdf/dist/format.js');
const { effectivePdfVersion } = await installed('document/dist/pdf/document/pdfVersion.js');
const { decodePdfEmbeddedStreamData: decode } = await engine('filters/pdfEmbeddedStreamData');
const folder = 'arlington-legacy-sound/';
const manifest = JSON.parse(sample(folder + 'manifest.json'));
const file = folder + manifest.filename;

function expectedPcm(clip, input) {
  if (!clip.format) {
    const samples = [-2048, 2047, -1, 0, 1234, -1185, 60, -4];
    const pcm = Buffer.alloc(64 * 2 * samples.length);
    for (let i = 0; i < pcm.length; i += 2) pcm.writeInt16LE(samples[i / 2 % samples.length] * 16, i);
    return pcm;
  }
  return ffmpeg(['-f', clip.format, ...(clip.encoding ? settings(clip) : []), '-i', 'pipe:0',
    '-c:a', 'pcm_s16le', '-f', 's16le', 'pipe:1'], input);
}

function verifyWave(clip, input, wave) {
  const result = processes.execFileSync('ffprobe', ['-v', 'error', '-f', 'wav', '-show_entries',
    'stream=sample_rate,channels,codec_name', '-of', 'json', 'pipe:0'], { timeout: 15000, input: wave });
  const { streams } = JSON.parse(result);
  assert.deepEqual(streams, [{ codec_name: 'pcm_s16le', sample_rate: String(clip.rate), channels: clip.channels }]);
  const pcm = ffmpeg(['-f', 'wav', '-i', 'pipe:0', '-f', 's16le', 'pipe:1'], wave);
  assert.deepEqual(pcm, expectedPcm(clip, input));
  return { name: clip.label, ...streams[0], source: sha(input), waveform: sha(wave), pcm: sha(pcm), samples: pcm.length / 2 };
}

async function posters(bytes, moved, count) {
  const image = await canvas.loadImage(bytes);
  const context = canvas.createCanvas(image.width, image.height).getContext('2d');
  context.drawImage(image, 0, 0);
  const scale = image.width / 530;
  assert.ok(Math.abs(scale - image.height / 335) < .01);
  function check(x, y) {
    const [r, g, b] = context.getImageData(Math.round(x * scale), Math.round((335 - y) * scale), 1, 1).data;
    assert.ok(b > 103 && g > 67 && r < 71, JSON.stringify({ x, y, r, g, b }));
  }
  check(...(moved ? [177, 266] : [171, 260]));
  for (let i = 0; i < count; i++) check((i % 2 ? 218 : 24) + 157, 251 - Math.floor(i / 2) * 51);
}

async function inspect(driver, id, path, moved) {
  const bytes = files.readFileSync(path), ast = parse(bytes), { model } = ast;
  assert.deepEqual(compile(ast), bytes);
  assert.equal(effectivePdfVersion(model), '1.7');
  processes.execFileSync(packageFile('sand.process/qpdf/bin/qpdf'), ['--check', path], { timeout: 15000 });
  await driver.open({ id, name: manifest.filename, path, bytes, history: [], cursor: 0, cleanCursor: 0 });
  const view = await driver.project(id, { page: 1 });
  const sounds = view.annotationIndex.filter(item => item.subtype === 'Sound');
  assert.equal(sounds.length, clips.length + 1);
  assert.deepEqual(sounds[0].rect, moved ? [27, 243, 203, 279] : [24, 237, 200, 273]);
  const annotations = model.resolve(model.getPages()[0].dict.entries.Annots).map(ref => model.resolve(ref).entries);
  const audio = [];
  for (const [i, clip] of clips.entries()) {
    const source = model.resolve(annotations[i].Sound);
    const data = decode(model.objects, source);
    assert.deepEqual(manifest.attachmentData[i], { name: clip.label, sha256: sha(data) });
    assert.equal(annotations[i].Contents, clip.label);
    assert.equal(annotations[i].AS.value, 'Ready');
    if (clip.encoding) assert.deepEqual([source.dict.entries.E.value, source.dict.entries.B], [clip.encoding, clip.bits]);
    else assert.equal(source.dict.entries.F.entries.F, clip.format === 'au' ? 'telephone.au' : 'stereo.aiff');
    const resource = await driver.asset(id, sounds[i].specialized.stream.playback.resourceId);
    assert.equal(resource.mimeType, 'audio/wav');
    const wave = Buffer.from(resource.bytes);
    audio.push(verifyWave(clip, data, wave));
    files.writeFileSync(join(out, id + '-' + (i + 1) + '.wav'), wave);
  }
  const outside = sounds.at(-1).specialized.stream;
  assert.equal(outside.embedded, false);
  assert.equal(outside.playback, undefined);
  const remote = annotations[clips.length].Sound;
  assert.equal(await driver.asset(id, 'embedded-media:' + remote.objectNumber + ':' + remote.generationNumber), undefined);
  const native = Buffer.from((await driver.render(id, 1, AbortSignal.timeout(15000))).bytes);
  const result = processes.spawnSync(process.env.MOKREW_TEST_PDFTOPPM ?? 'pdftoppm',
    ['-r', '72', '-singlefile', '-png', path], { timeout: 15000 });
  assert.equal(result.status, 0, result.error?.message ?? result.stderr.toString());
  const reference = result.stdout, popplerDiagnostics = result.stderr.toString().trim().split(/\r?\n/u).filter(Boolean);
  for (const line of popplerDiagnostics) assert.match(line, /^Syntax Error: Bad (?:'Filter' attribute in stream|Annot Sound)$/u);
  // Poppler does not display file-backed audio. Check these two with the native reader and the WAV comparison above.
  await posters(native, moved, 7);
  await posters(reference, moved, 5);
  files.writeFileSync(join(out, id + '-native.png'), native);
  files.writeFileSync(join(out, id + '-poppler.png'), reference);
  return { sha: sha(bytes), popplerDiagnostics, native: sha(native), reference: sha(reference), audio, first: sounds[0].id };
}

test('Seven inline and file-backed sound annotations keep their PCM samples through a move and reopen', async t => {
  const driver = create({ context: async () => canvas }, files, processes);
  t.after(() => driver.release());
  const source = sample(file), built = soundLibrary();
  assert.equal(sha(source), manifest.sha256);
  const body = data => data.toString('latin1').split('\nxref\n')[0];
  assert.equal(sha(body(built)), sha(body(source).replace('/Creator (Echo Ink test1)', '/Creator (mokrew test1)')));
  const runs = [];
  for (const [label, bytes] of [['archive', source], ['generated', built]]) {
    const input = join(out, label + '.pdf'), output = join(out, label + '-saved.pdf');
    files.writeFileSync(input, bytes, { flag: 'wx' });
    const before = await inspect(driver, label, input, false);
    const command = { operation: 'moveAnnotation', pageNumber: 1, annotationId: before.first, x: 27, y: 243 };
    assert.equal(driver.apply(label, command).changed, true);
    assert.equal(driver.undo(label), true);
    assert.equal(driver.redo(label), true);
    const saved = Buffer.from(await driver.serialize(label, false));
    assert.deepEqual(saved.subarray(0, bytes.length), bytes);
    files.writeFileSync(output, saved, { flag: 'wx' });
    const after = await inspect(driver, label + '-saved', output, true);
    assert.deepEqual(after.audio, before.audio);
    assert.deepEqual(after.popplerDiagnostics, before.popplerDiagnostics);
    for (const key of ['sha', 'native', 'reference']) assert.notEqual(after[key], before[key]);
    assert.deepEqual(files.readFileSync(input), bytes);
    save(label, { before, after });
    runs.push([before, after].map(({ native, reference, audio }) => ({ native, reference, audio })));
  }
  assert.deepEqual(runs[0], runs[1]);
  assert.deepEqual(sample(file), source);
});
