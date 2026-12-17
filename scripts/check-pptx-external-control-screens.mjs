// AB-02, local External controls only. Read archived screenshots at their
// original size. Do not crop, normalize, resample or rewrite the captures.
import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { readFileSync, readdirSync, writeFileSync } from 'node:fs';
import { basename, join } from 'node:path';
import { gzipSync } from 'node:zlib';
import { PNG } from 'pngjs';

const [controls, reference, out] = process.argv.slice(2);
assert(controls && reference && out, 'controller directory, handoff-controls-external.json, new .json.gz');
const records = JSON.parse(readFileSync(reference));
const sha = data => createHash('sha256').update(data).digest('hex');
const rows = [];
const border = 0x272828ff;

function capture(folder, record, expected) {
  assert(record.new && record.quit && record.birth < record.end);
  assert.equal(basename(record.file), record.file);
  assert.equal(sha(readFileSync(join(folder, record.file))), expected);
  const file = record.file.replace(/\.pptx$/u, '-editor.png');
  const bytes = readFileSync(join(folder, file));
  assert.equal(sha(bytes), record.shots?.editor ?? record.editor);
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
  return { file, sha256:sha(bytes), pid:record.pid, frame, width, height, data };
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

for(const id of readdirSync(controls).filter(s=>/^P\d{3}$/u.test(s)).sort()) {
  const dir=join(controls,id),record=JSON.parse(readFileSync(join(dir,'done.json')));
  assert.equal(record.input,records[id].source.sha256);
  assert.equal(record.output,records[id].result.sha256);
  assert.equal(sha(readFileSync(join(dir,basename(record.file)))),record.output);
  const a=capture(dir,record.close,record.input),b=capture(dir,record.verify,record.output);
  assert.notEqual(a.pid,b.pid);
  assert(record.close.end<=record.save.birth && record.save.end<=record.verify.birth);
  const frame=a.frame && b.frame && a.frame.every((u,i)=>u===b.frame[i]);
  const omit=({data,...meta})=>meta;
  const row={id,input:record.input,output:record.output,original:omit(a),reopened:omit(b),
    page:frame?compare(a,b,a.frame):null,
    union:!frame && a.frame && b.frame?compare(a,b,a.frame.map((u,i)=>(i<2?Math.min:Math.max)(u,b.frame[i]))):null,
    workspace:compare(a,b,[588,300,2588,1980]),
    thumbnailPane:compare(a,b,[0,398,572,1980])};
  rows.push(row);
  console.log(id,JSON.stringify(a.frame),JSON.stringify(b.frame),row.page?.pixels,row.workspace.pixels,row.thumbnailPane.pixels);
}
const summary={pairs:rows.length};
for(const k of ['page','workspace','thumbnailPane']){
  const equal=rows.filter(v=>v[k]?.pixels===0).length;
  const different=rows.filter(v=>v[k]?.pixels>0).length;
  summary[k]={equal,different,unmatched:rows.length-equal-different};
}
writeFileSync(out,gzipSync(JSON.stringify({summary,rows})+'\n'),{flag:'wx'});
console.log(JSON.stringify(summary));
