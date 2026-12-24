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
// AB-02. Compare unscaled captures against the reviewed window and page
// regions. Report opaque pixel differences even if page detection failed.
import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { readFileSync, readdirSync, writeFileSync } from 'node:fs';
import { basename, join } from 'node:path';
import { gunzipSync, gzipSync } from 'node:zlib';
import { PNG } from 'pngjs';
import { sha256 } from '../pptx-external-agent-roundtrip.mjs';

const [controls, reference, reviewed, out] = process.argv.slice(2);
assert(controls && reference && reviewed && out, 'Pass controls, file catalog, reviewed .json.gz and new .json.gz');
const records = JSON.parse(readFileSync(reference));
const expected = JSON.parse(gunzipSync(readFileSync(reviewed)));
const ids = readdirSync(controls).filter(s => /^P\d{3}$/u.test(s)).sort();
assert.ok(ids.length);
assert.deepEqual(ids, expected.rows.map(r => r.id));
const border = 0x272828ff;

function capture(folder, record, expected) {
  assert.equal(basename(record.file), record.file);
  assert.match(record.file, /\.pptx$/u);
  assert.equal(sha256(readFileSync(join(folder, record.file))), expected);
  const file = record.file.replace(/\.pptx$/u, '-editor.png');
  const bytes = readFileSync(join(folder, file));
  const digest = sha256(bytes);
  assert.equal(digest, record.shots.editor);
  const {width, height, data} = PNG.sync.read(bytes);
  assert(width===3370 && height===2098);
  // The dark desktop shows a two-device-pixel rectangular frame around
  // the paper. Require one complete rectangle, including both side edges.
  const pixel = (x,y) => data.readUInt32BE(4*(y*width+x));
  const lines = [];
  for (let y=300; y<1980; y++) {
    if (pixel(1570,y)!==border || pixel(1430,y)!==border) continue;
    let x=1570, end=x+1;
    while(x>400 && pixel(x-1,y)===border)x--;
    while(end<3010 && pixel(end,y)===border)end++;
    if(end-x>=900)lines.push({x,y,end});
  }
  const candidates = [];
  for(const top of lines)for(const bottom of lines) {
    if(top.x!==bottom.x || top.end!==bottom.end || bottom.y-top.y<500)continue;
    const {x,y,end}=top;
    if (pixel(x,y-1)===border || pixel(x,bottom.y+1)===border) continue;
    let complete=true;
    // Corner pixels use a different shade where the strokes intersect.
    for(let i=y+2;i<bottom.y-1 && complete;i++){
      for(const dx of [x-2,x-1,end,end+1])if(pixel(dx,i)!==border)complete=false;
    }
    for(let i=x;i<end && complete;i++){
      if(pixel(i,y+1)!==border || pixel(i,bottom.y-1)!==border)complete=false;
    }
    if(complete)candidates.push([x,y+2,end,bottom.y-1]);
  }
  const frame = candidates.length===1 ? candidates[0] : null;
  return { file, sha256:digest, pid:record.pid, frame, width, height, data };
}

function compare(a,b,box) {
  const [left,top,right,bottom]=box, digests=[createHash('sha256'),createHash('sha256')];
  let pixels=0,peak=0,minimumX=right,minimumY=bottom,maximumX=0,maximumY=0;
  const regions=new Map();
  for(let y=top;y<bottom;y++){
    const start=(a.width*y+left)*4,end=(a.width*y+right)*4;
    const x1=a.data.subarray(start,end),x2=b.data.subarray(start,end);
    digests[0].update(x1);digests[1].update(x2);
    if(x1.equals(x2))continue;
    for(let i=0;i<x1.length;i+=4){
      if(x1.readUInt32BE(i)===x2.readUInt32BE(i))continue;
      const x=left+i/4;
      pixels++;
      for(let k=0;k<4;k++)peak=Math.max(peak,Math.abs(x1[i+k]-x2[i+k]));
      minimumX=Math.min(x,minimumX);minimumY=Math.min(y,minimumY);
      maximumX=Math.max(x,maximumX);maximumY=Math.max(y,maximumY);
      const key=Math.floor(x/64)*64+','+Math.floor(y/64)*64;
      regions.set(key,(regions.get(key)??0)+1);
    }
  }
  const dig=digests.map(d=>d.digest('hex'));
  assert.equal(pixels===0,dig[0]===dig[1]);
  return {box, digests:dig, pixels, peak, bounds:pixels?[minimumX,minimumY,maximumX+1,maximumY+1]:null,
    nonempty64pxTiles:Object.fromEntries(regions)};
}


function audit(id) {
  const dir = join(controls, id);
  const { input, output, file, close, save, verify } = JSON.parse(readFileSync(join(dir,'done.json')));
  for (const event of [close,save,verify]) {
    assert.ok(event.new && event.quit && event.birth < event.end);
    assert.ok(Number.isInteger(event.pid));
  }
  assert.equal(new Set([close.pid,save.pid,verify.pid]).size, 3);
  assert.ok(close.end <= save.birth && save.end <= verify.birth);
  assert.equal(input, records[id].source.sha256);
  assert.equal(output, records[id].result.sha256);
  assert.equal(basename(file), file);
  assert.equal(sha256(readFileSync(join(dir,file))), output);
  const a = capture(dir, close, input);
  const b = capture(dir, verify, output);
  const paired = a.frame && b.frame && a.frame.every((v,i) => v === b.frame[i]);
  const metadata = ({data, ...record}) => record;
  const union = !paired && a.frame && b.frame &&
    a.frame.map((v,i) => (i<2 ? Math.min : Math.max)(v, b.frame[i]));
  return {
    id, input, output, original:metadata(a), reopened:metadata(b),
    page:paired ? compare(a,b,a.frame) : null,
    union:union ? compare(a,b,union) : null,
    workspace:compare(a,b,[588,300,2588,1980]),
    thumbnailPane:compare(a,b,[0,398,572,1980]),
  };
}

const rows = ids.map(id => {
  const row = audit(id);
  console.log(id, row.page?.pixels ?? 'unmatched', row.workspace.pixels, row.thumbnailPane.pixels);
  return row;
});
const summary={pairs:rows.length};
for(const k of ['page','workspace','thumbnailPane']){
  const equal=rows.filter(v=>v[k]?.pixels===0).length;
  const different=rows.filter(v=>v[k]?.pixels>0).length;
  summary[k]={equal,different,unmatched:rows.length-equal-different};
}
writeFileSync(out,gzipSync(JSON.stringify({summary,rows})+'\n'),{flag:'wx'});
console.log(JSON.stringify(summary));
assert.deepEqual(summary, expected.summary);
for (const [i,row] of rows.entries()) assert.deepEqual(row, expected.rows[i], row.id);
