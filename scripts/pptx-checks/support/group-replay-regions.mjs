// Coordinates refer to the archived 1728 x 1080 display, before cropping.
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { createCanvas, loadImage } from '@napi-rs/canvas';
import { sha256 } from '../../pptx-external-agent-roundtrip.mjs';

const page = [318, 263, 1044, 584], rotationBox = [1564, 419, 53, 20];
const probe = [681, 459, 9, 9], title = [524, 336, 49, 29];

function pageDelta(left, right) {
  let different = 0, over5 = 0, minX = Infinity, minY = Infinity, maxX = -1, maxY = -1;
  for (let i = 0; i < left.length; i += 4) {
    let delta = 0;
    for (let c = i; c < i + 3; c++) delta = Math.max(delta, Math.abs(left[c] - right[c]));
    if (delta > 0) different++;
    if (delta <= 5) continue;
    over5++;
    const x = page[0] + (i / 4) % page[2], y = page[1] + Math.floor(i / 4 / page[2]);
    minX = Math.min(minX, x); minY = Math.min(minY, y);
    maxX = Math.max(maxX, x); maxY = Math.max(maxY, y);
  }
  assert.ok(over5 > 15000);
  return { different, over5, boundsOver5: [minX, minY, maxX, maxY] };
}

function movement(get, label) {
  const strip = get([318, 580, 62, 1]);
  const edge = strip.findIndex((v, i) => i % 4 === 0 && v >= 242);
  assert.ok(edge >= 0);
  const paperX = 318 + edge / 4;
  const data = get([345, 275, 958, 539]);
  function center(r, g, b) {
    let n = 0, x = 0, y = 0;
    for (let i = 0; i < data.length; i += 4) {
      if (Math.abs(data[i] - r) > 5 || Math.abs(data[i + 1] - g) > 5 || Math.abs(data[i + 2] - b) > 5) continue;
      n++; x += 345 + (i / 4) % 958 - paperX; y += 275 + Math.floor(i / 4 / 958);
    }
    assert.ok(n > 33000, label);
    return { n, pageX: x / n, screenY: y / n };
  }
  return { label, paperX, mint: center(220, 238, 235), sand: center(232, 188, 128) };
}

function overlap(get, label, pages) {
  const raw = get(page), patch = get(probe), outer = get(title);
  const initial = ['overlap-s1', 'overlap-b-undo'].includes(label);
  const rgb = initial ? [232, 188, 128] : [220, 238, 235];
  for (let i = 0; i < patch.length; i += 4) {
    for (let c = 0; c < 3; c++) assert.ok(Math.abs(patch[i + c] - rgb[c]) <= 1, label);
  }
  let darkTitlePixels = 0;
  for (let i = 0; i < outer.length; i += 4) {
    if (outer[i] < 80 && outer[i + 1] < 100 && outer[i + 2] < 130) darkTitlePixels++;
  }
  if (label === 'overlap-front') assert.ok(darkTitlePixels > 400);
  if (['overlap-s1', 'overlap-s2', 'overlap-bo1-cold'].includes(label)) assert.equal(darkTitlePixels, 0);
  pages.set(label, raw);
  return { rgb: patch.subarray(0, 3).toString('hex'), darkTitlePixels, pageRgbaSha256: sha256(raw) };
}

export async function checkGroupRegions(folder, { frames, measurements: ref, images }) {
  const labels = frames.map(frame => frame.label);
  assert.equal(new Set(labels).size, ref.frames);
  for (const { label, slot, sha256: hash, start, end } of frames) {
    assert.match(label, /^[a-z0-9-]+$/);
    assert.match(hash, /^[0-9a-f]{64}$/);
    assert.equal(slot, frames[0].slot);
    assert.ok(start <= end);
  }
  const operations = Object.keys(ref.edits);
  assert.equal(operations.length, 10);
  for (const op of operations) {
    const index = labels.indexOf(op);
    assert.ok(index >= 0);
    assert.deepEqual(labels.slice(index, index + 3), [op, op + '-undo', op + '-redo']);
    assert.deepEqual(ref.edits[op], labels.slice(index, index + 3));
    for (const [i, key] of [[1, 'cmd+z'], [2, 'cmd+y']]) {
      assert.ok(frames[index + i].actions.some(([type, ...keys]) => type === 'key' && keys.includes(key)));
    }
  }

  assert.deepEqual([ref.page, ref.rotationBox, ref.probe, ref.title], [page, rotationBox, probe, title]);
  const pages = new Map(), rotations = new Map(), children = new Map();
  for (const [label, { asset, pixels, sha256: hash }] of Object.entries(images)) {
    assert.ok(labels.includes(label));
    assert.match(asset, /^[a-z0-9-]+\/[a-z0-9-]+\.png$/);
    const [left, top, width, height] = pixels;
    assert.ok(left >= 0 && top >= 0 && left + width <= 1728 && top + height <= 1080);
    const bytes = readFileSync(join(folder, asset));
    assert.equal(sha256(bytes), hash);
    const image = await loadImage(bytes);
    assert.deepEqual([image.width, image.height], [width, height]);
    const context = createCanvas(width, height).getContext('2d');
    context.drawImage(image, 0, 0);
    function get([x, y, w, h]) {
      assert.ok(x >= left && y >= top && x + w <= left + width && y + h <= top + height, label);
      return Buffer.from(context.getImageData(x - left, y - top, w, h).data);
    }
    if (Object.hasOwn(ref.overlap, label)) assert.deepEqual(overlap(get, label, pages), ref.overlap[label]);
    if (Object.keys(ref.rotation).some(op => ref.edits[op].includes(label))) rotations.set(label, sha256(get(rotationBox)));
    if (label.startsWith('kid-')) children.set(label, movement(get, label));
  }
  assert.equal(pages.size, 7);
  assert.ok(pages.get('overlap-s2').equals(pages.get('overlap-bo1-cold')));
  const delta = pageDelta(pages.get('overlap-s1'), pages.get('overlap-s2'));
  assert.deepEqual(delta, ref.orderDelta);
  assert.equal(rotations.size, 6);
  for (const [op, values] of Object.entries(ref.rotation)) {
    const series = ref.edits[op].map(key => rotations.get(key));
    assert.deepEqual(series, values);
    assert.equal(series[0], series[2]);
    assert.notEqual(series[0], series[1]);
  }
  assert.equal(children.size, 6);
  for (const op of ['kid-5', 'kid-6']) {
    const series = ref.edits[op].map(key => children.get(key));
    assert.deepEqual(series, ref.movement[op]);
    const [edit, undo, redo] = series;
    for (const color of ['mint', 'sand']) {
      const dx = op === 'kid-5' && color === 'mint' ? -6 : 0;
      const dy = op === 'kid-6' && color === 'sand' ? 6 : 0;
      for (const row of [edit, redo]) {
        assert.ok(Math.abs(row[color].pageX - undo[color].pageX - dx) < 2, row.label);
        assert.ok(Math.abs(row[color].screenY - undo[color].screenY - dy) < 2, row.label);
      }
    }
  }
  const regions = Object.keys(images).length;
  assert.equal(regions, 63);
  return { metadataFrames: frames.length, edits: operations.length, regions, overlapPages: pages.size,
    rotationFields: rotations.size, childMeasurements: [...children.values()], delta };
}
