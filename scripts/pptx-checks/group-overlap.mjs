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
// P047. Derive the overlap, reorder a child, then independently raise the
// title. Sample actual Agent previews throughout the child edit history.
import assert from 'node:assert/strict';
import { writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { test } from 'node:test';
import { createCanvas, loadImage } from '@napi-rs/canvas';
import { changedParts, sha256 } from '../pptx-external-agent-roundtrip.mjs';
import { decks, session } from './support/deck.mjs';
import { writeCopy } from './support/native-edits.mjs';

const { build, read, output }=decks('group-overlap');
const { createPptxDocumentSession:open }=await session();
const fixture='pptx-02-shapes-groups-and-layering.pptx';
const slide='ppt/slides/slide3.xml';
const original=read(fixture);
const record={source:sha256(original),build,steps:[],probes:[]};
assert.equal(record.source,'0c67e332f5ed34bf305363d9a7eef9c6bf6bc16ded0c76911fd72bada6d1cb7e');

function details(doc) {
  const {slides,slideSize}=doc.ast().presentation;
  const objects=slides[2].elements;
  assert.equal(slides[2].id,'258');
  const group=objects.find(s=>s.id==='8');
  const title=objects.find(s=>s.id==='2');
  assert.equal(title.text,'Contiguous object group');
  const child=s=>({id:s.id,bounds:s.bounds,fill:s.fill.color,text:s.text});
  return {
    slideSize,outer:objects.map(s=>s.id),bounds:group.bounds,childBounds:group.childBounds,
    rotation:group.rotation,children:group.children.map(child),title:title.bounds,
  };
}

async function frame(doc,label) {
  const {bytes,metadata:m}=doc.preview({view:'pptx-agent-page',selector:{page:3,width:1440}});
  assert.equal(m.failureCount,0);
  assert.equal(m.sha256,sha256(bytes));
  const image=await loadImage(bytes);
  assert.deepEqual([image.width,image.height],[m.width,m.height]);
  const ctx=createCanvas(m.width,m.height).getContext('2d');
  ctx.drawImage(image,0,0);
  writeFileSync(join(output,label+'.png'),bytes);
  return {ctx,m};
}

function compareTitle(lower,upper,{title,slideSize,children}) {
  const {width,height}=upper.m;
  assert.deepEqual([width,height],[lower.m.width,lower.m.height]);
  const pixels=frame=>frame.ctx.getImageData(0,0,width,height).data;
  const prior=pixels(lower),next=pixels(upper);
  const inside=(v,begin,extent,scale)=>v>=Math.floor(begin*scale)&&v<Math.ceil((begin+extent)*scale);
  const color=(data,i)=>'#'+Buffer.from(data.subarray(i,i+3)).toString('hex').toUpperCase();
  let changed=0,ink=0;
  for(let i=0;i<prior.length;i+=4) {
    if(prior[i]===next[i]&&prior[i+1]===next[i+1]&&prior[i+2]===next[i+2]&&prior[i+3]===next[i+3]) continue;
    assert.ok(inside(i/4%width,title.x,title.width,width/slideSize.width));
    assert.ok(inside(Math.floor(i/4/width),title.y,title.height,height/slideSize.height));
    if(color(prior,i)===children.at(-1).fill&&color(next,i)==='#18354B') ink++;
    changed++;
  }
  assert.ok(ink>0&&changed>=ink);
  record.title={lower:lower.m.sha256,upper:upper.m.sha256,changed,ink};
}

// Independently map the centre of the upper half of the intersection through
// the group rotation. Require the entire sample to have the top child's fill.
async function probe(doc,label) {
  const {slideSize,rotation,bounds,childBounds,children}=details(doc);
  assert.deepEqual(bounds,childBounds);
  assert.equal(rotation,27);
  const x=Math.max(...children.map(s=>s.bounds.x));
  const y=Math.max(...children.map(s=>s.bounds.y));
  const width=Math.min(...children.map(s=>s.bounds.x+s.bounds.width))-x;
  const height=Math.min(...children.map(s=>s.bounds.y+s.bounds.height))-y;
  assert.ok(width>0&&height>0);
  const cx=bounds.x+bounds.width/2,cy=bounds.y+bounds.height/2;
  const dx=x+width/2-cx,dy=y+height/4-cy;
  const angle=rotation*Math.PI/180,c=Math.cos(angle),s=Math.sin(angle);
  const {ctx,m}=await frame(doc,label);
  const px=Math.round(m.width*(cx+dx*c-dy*s)/slideSize.width);
  const py=Math.round(m.height*(cy+dx*s+dy*c)/slideSize.height);
  const actual=ctx.getImageData(px-4,py-4,9,9).data;
  const top=children.at(-1);
  const color=Buffer.from(top.fill.slice(1)+'ff','hex');
  for(let i=0;i<actual.length;i+=4) assert.deepEqual(Buffer.from(actual.subarray(i,i+4)),color,label);
  record.probes.push({label,image:m.sha256,px,py,top:top.id,fill:top.fill,pixels:81});
  return m.sha256;
}

async function produce(bytes,filename,command,expected,checkPixels=false) {
  const doc=open(fixture,bytes);
  const sample=stage=>checkPixels?probe(doc,stage):undefined;
  try {
    const lower=command.shapeId==='2'?await frame(doc,'title-below'):undefined;
    const before=details(doc),desired=structuredClone(before);
    expected(desired);
    const initial=doc.ast(),prior=await sample('before');
    assert.ok(doc.preflight(command).changed);
    assert.equal(initial,doc.ast());
    assert.ok(doc.apply(command).changed);
    const live=doc.ast();
    assert.deepEqual(details(doc),desired);
    const after=await sample('applied');
    if(checkPixels) assert.notEqual(prior,after);
    assert.ok(doc.undo());
    assert.equal(doc.ast(),initial);
    assert.deepEqual(details(doc),before);
    assert.equal(await sample('undo'),prior);
    assert.ok(doc.redo());
    assert.equal(doc.ast(),live);
    assert.deepEqual(details(doc),desired);
    assert.equal(await sample('redo'),after);
    const dest=join(output,filename);
    const result=writeCopy(doc,dest,'incremental',slide);
    assert.deepEqual(changedParts(bytes,result),[slide]);
    const cold=open(dest,result);
    try {
      assert.deepEqual(details(cold),desired);
      assert.equal(checkPixels?await probe(cold,'reopened'):undefined,after);
      if(lower) compareTitle(lower,await frame(cold,'title-above'),desired);
    } finally { cold.close(); }
    record.steps.push({filename,command,prior:sha256(bytes),output:sha256(result),before,after:desired});
    return result;
  } finally { doc.close(); }
}

test('P047 overlapping children retain their own layer order after moving the title',async()=>{
  const set=(shapeId,transformProperty,value)=>({
    kind:'presentation.setShapeTransform',slideId:'258',shapeId,transformProperty,value,
  });
  const reorder=(shapeId,position)=>({kind:'presentation.reorderShape',slideId:'258',shapeId,position});
  const x=3200400;
  const seed=await produce(original,'s0.pptx',set('6','x',x),group=>{
    assert.deepEqual(group.children.map(o=>o.id),['5','6']);
    assert.equal(group.children[1].bounds.x,5191125);
    group.children[1].bounds.x=x;
  });
  const rotated=await produce(seed,'s1.pptx',set('8','rotation',27),group=>{
    assert.equal(group.rotation,0);
    group.rotation=27;
  });
  const reversed=await produce(rotated,'s2.pptx',reorder('5',1),group=>{
    assert.deepEqual(group.children.map(o=>o.id),['5','6']);
    group.children.reverse();
  },true);
  await produce(reversed,'front.pptx',reorder('2',4),group=>{
    assert.deepEqual(group.outer,['7','2','3','4','8']);
    group.outer=['7','3','4','8','2'];
  });
  assert.deepEqual(record.probes.map(row=>row.top),['6','5','6','5','5']);
  assert.deepEqual(read(fixture),original);
  writeFileSync(join(output,'diagnostic.json'),JSON.stringify(record,null,2));
});
