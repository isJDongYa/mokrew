// Audit captured P047 frames in place. Reads pixels only, never opens an office
// application. The patches below are specific to the 1728 x 1080 lab display.
import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { createCanvas, loadImage } from '@napi-rs/canvas';

const [folder, out] = process.argv.slice(2);
assert(folder && out, 'Pass the directory containing steps.jsonl and an output JSON file.');
const trace = readFileSync(join(folder, 'steps.jsonl'), 'utf8').trim().split('\n').map(line => JSON.parse(line));
const hashes = new Map();
const sha = bytes => createHash('sha256').update(bytes).digest('hex');
const file = label => readFileSync(join(folder, label + '.png'));
for (const {label, sha256, slot} of trace) {
  assert.match(label, /^[a-z0-9-]+$/);
  assert(!hashes.has(label));
  assert.equal(slot, trace[0].slot);
  assert.equal(sha(file(label)), sha256, label);
  hashes.set(label, sha256);
}
const edits = {};
for (const op of ['wm-save-a','wm-copy-a','mw-save-b','mw-copy-b','wm-save-c','wm-copy-c',
  'overlap-b','ungroup','kid-5','kid-6']) {
  const index = trace.findIndex(step => step.label === op);
  const [edit, undo, redo] = trace.slice(index, index + 3);
  assert.equal(undo.label, op + '-undo');
  assert.equal(redo.label, op + '-redo');
  for (const [step, key] of [[undo,'cmd+z'], [redo,'cmd+y']])
    assert(step.actions.some(([type,...keys]) => type === 'key' && keys.includes(key)));
  edits[op] = [edit, undo, redo].map(({label}) => label);
}
const context = createCanvas(1728, 1080).getContext('2d');
async function frame(label) {
  const raw = file(label);
  assert.equal(sha(raw), hashes.get(label));
  const img = await loadImage(raw);
  assert.equal(img.width, 1728); assert.equal(img.height, 1080);
  context.drawImage(img, 0, 0);
  return (x, y, w, h) => Buffer.from(context.getImageData(x, y, w, h).data);
}
const page = [318,263,1044,584], probe = [681,459,9,9], title = [524,336,49,29];
const overlap = {}, pages = new Map();
for (const label of ['overlap-s1','overlap-b','overlap-b-undo','overlap-b-redo','overlap-s2','overlap-front','overlap-bo1-cold']) {
  const get = await frame(label), raw = get(...page);
  const patch = get(...probe), sample = patch.subarray(0, 3);
  const initial = ['overlap-s1', 'overlap-b-undo'].includes(label);
  const expected = initial ? [232,188,128] : [220,238,235];
  for (let i = 0; i < patch.length; i += 4) {
    for (let c = 0; c < 3; c++) assert(Math.abs(patch[i+c] - expected[c]) <= 1, label);
  }
  const outer = get(...title);
  let ink = 0;
  for (let i = 0; i < outer.length; i += 4)
    if (outer[i] < 80 && outer[i+1] < 100 && outer[i+2] < 130) ink++;
  if (label === 'overlap-front') assert(ink > 400);
  if (['overlap-s1','overlap-s2','overlap-bo1-cold'].includes(label)) assert.equal(ink, 0);
  overlap[label] = {rgb: sample.toString('hex'), darkTitlePixels: ink, pageRgbaSha256: sha(raw)};
  pages.set(label, raw);
}
assert(pages.get('overlap-s2').equals(pages.get('overlap-bo1-cold')));
function compare(a,b) {
  let different = 0, over5 = 0;
  let x0 = Infinity, y0 = Infinity, x1 = -1, y1 = -1;
  for (let i = 0; i < a.length; i += 4) {
    const delta = Math.max(...[0,1,2].map(c => Math.abs(a[i+c] - b[i+c])));
    if (delta) different++;
    if (delta <= 5) continue;
    const x = page[0] + i/4 % page[2], y = page[1] + Math.floor(i/4 / page[2]);
    x0 = Math.min(x0,x); y0 = Math.min(y0,y);
    x1 = Math.max(x1,x); y1 = Math.max(y1,y);
    over5++;
  }
  return {different, over5, boundsOver5: over5 ? [x0,y0,x1,y1] : null};
}
const orderDelta = compare(pages.get('overlap-s1'), pages.get('overlap-s2'));
assert(orderDelta.over5 > 15000);
const rotationBox = [1564,419,53,20], rotation = {};
for (const op of ['wm-save-a','wm-copy-a']) {
  const fields = [];
  for (const label of edits[op]) fields.push(sha((await frame(label))(...rotationBox)));
  assert.equal(fields[0], fields[2]);
  assert.notEqual(fields[0], fields[1]);
  rotation[op] = fields;
}
// A External undo scrolls the workspace horizontally. Anchor to the paper edge,
// not the screen origin. Track fill regions, excluding selection handles.
const movement = {};
for (const op of ['wm-save-c','wm-copy-c','kid-5','kid-6']) {
  const series = [];
  for (const label of edits[op]) {
    const get = await frame(label);
    const edge = get(310,580,70,1).findIndex((v,i) => i%4 === 0 && v >= 242);
    assert(edge >= 0);
    const paperX = 310 + edge/4;
    const data = get(345,275,958,539);
    const center = ([r,g,b]) => {
      let x = 0, y = 0, n = 0;
      for (let i = 0; i < data.length; i += 4) {
        if (Math.abs(data[i]-r)>5 || Math.abs(data[i+1]-g)>5 || Math.abs(data[i+2]-b)>5) continue;
        n++; x += 345 + (i/4)%958 - paperX; y += 275 + Math.floor(i/4/958);
      }
      assert(n > 33000, label);
      return {n, pageX: x/n, screenY: y/n};
    };
    series.push({label, paperX, mint: center([220,238,235]), sand: center([232,188,128])});
  }
  const [done, undo, redo] = series;
  for (const color of ['mint','sand']) {
    const dx = op.endsWith('-c') ? 13 : op === 'kid-5' && color === 'mint' ? -6 : 0;
    const dy = op === 'kid-6' && color === 'sand' ? 6 : 0;
    for (const row of [done, redo]) {
      assert(Math.abs(row[color].pageX - undo[color].pageX - dx) < 2, row.label);
      assert(Math.abs(row[color].screenY - undo[color].screenY - dy) < 2, row.label);
    }
  }
  movement[op] = series;
}
const result = {frames: hashes.size, edits, page, probe, title, overlap, orderDelta, rotationBox, rotation, movement};
writeFileSync(out, JSON.stringify(result, null, 2) + '\n');
console.log(JSON.stringify({frames: hashes.size, edits: Object.keys(edits).length, orderDelta}));

