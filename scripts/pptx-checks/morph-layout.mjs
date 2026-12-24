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
// A fixed geometry provider checks actual player keyframes and cleanup.
// Both installed builds carry the restored player.
import assert from 'node:assert/strict';
import { readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { sha256 as hash } from '../pptx-external-agent-roundtrip.mjs';
import { comparisonBuilds } from './support/comparison-builds.mjs';

const { baseline:base, candidate, builds, load, runtime, read, output } = comparisonBuilds('morph-layout');
const player = 'growth.document.pptx/dist/ui/slide-transition-player.js';
const code = root => readFileSync(join(root,'node_modules/@mokrew',player));
assert.deepEqual(code(base),code(candidate),'Expected the restored transition player in both trees');
const versions = await Promise.all([base,candidate].map(tree => load(tree,player)));
const { createPptxDocumentSession } = await runtime(base,'session');
const report = [];
class Run {
  constructor(data, shape) {
    this.data=data;
    this.length=data.length;
    this.shape=shape;
  }
  replaceWith(next) {
    this.segment.firstChild=next;
    next.original=this;
    next.changed();
  }
}
globalThis.Text=Run;
globalThis.window={matchMedia:()=>({matches:false})};

function probe({playSlideTransition}, first, second, test) {
  const frames=[], ends=[], measures=[], original=[], ranges=[];
  const preview = test === 'editor';
  let dirty=true, readGroups=0, finished=0;
  const read = (which,shape,offset,count) => {
    if (dirty) readGroups++;
    dirty=false;
    measures.push(which);
    const hidden = which==='source' && (test==='all-hidden'||(test==='some-hidden' && offset===0));
    const zeroWidth = hidden || (test==='target-zero' && which==='target' && offset===0);
    const destination = which==='target';
    return { x:offset*6.25+(destination?12:7), y:shape*14+(destination?7:22),
      width:zeroWidth ? 0 : count*(destination ? 6.25 : 8.75), height:destination?14:12 };
  };
  const document = {
    createRange() {
      let node,a,b;
      const range={
        setStart(n,index) { node=n; a=index },
        setEnd(n,index) { assert.equal(node,n); b=index },
        getBoundingClientRect() { return read('source',node.shape,a,b-a) }
      };
      ranges.push(range);
      return range;
    },
    createElement:()=>new Element()
  };
  class Element {
    ownerDocument=document;
    style={};
    children=[];
    dataset={};
    classList={contains:token=>token===this.className,add:()=>{}};
    changed() {dirty=true}
    append(child) {
      this.children.push(child);
      if(typeof child!=='string')child.parentElement=this;
    }
    after(layer) {this.parentElement.append(layer)}
    setAttribute() {}
    remove() {this.parentElement.children=this.parentElement.children.filter(item=>item!==this)}
    replaceWith(node) {assert.equal(node,this.original); node.segment.firstChild=node; this.changed()}
    getBoundingClientRect() {
      return read('target',this.parentElement.original.shape,Number(this.dataset.morphToken),this.textContent.length);
    }
    animate(keyframes,timing) {
      const record={shape:this.parentElement.original?.shape,token:this.dataset.morphToken,
        content:this.textContent,keyframes,timing};
      frames.push(record);
      const listeners = {};
      return {
        addEventListener(type,fn) {listeners[type]=fn; if(type==='finish')ends.push(fn)},
        cancel() {record.canceled=(record.canceled??0)+1; listeners.cancel?.()}
      };
    }
  }
  function surface(slide) {
    const root=new Element();
    root.className='slide-surface';
    const shapes=slide.elements.map(shape=>{
      const data=shape.text;
      const node=new Run(data,Number(shape.id));
      const segment={firstChild:node,textContent:data,matches:()=>false,hasAttribute:()=>false};
      node.segment=segment;
      original.push(node);
      return {dataset:{presentationShape:shape.id},closest:()=>root,querySelector:()=>null,
        querySelectorAll:()=>[{children:[segment]}]};
    });
    root.querySelectorAll=()=>shapes;
    return root;
  }
  const source=surface(first), target=surface(second), root=new Element();
  root.className=preview?'editor':'office-slideshow-viewport';
  root.append(target);
  const authored=test==='character'?{...second.transition,morphOption:'byChar'}:second.transition;
  const close=playSlideTransition(target,authored,second.transitionFallback,{
    surface:source,source:first.elements,destination:second.elements,preview,finished:()=>finished++
  });
  assert.equal(typeof close,'function');
  assert.equal(ends.length,1);
  assert.equal(target.dataset.transitionPlayback,test==='character'?'character':'word');
  assert.ok(frames.every(({timing})=>timing.duration===1250 && timing.easing==='ease-out'));
  const content=original.map(node=>{
    const item=node.segment.firstChild;
    if(item===node)return node.data;
    return item.children.map(x=>typeof x==='string'?x:x.textContent).join('');
  });
  assert.deepEqual(content,original.map(node=>node.data));
  if(test==='cancel')close(); else ends[0]();
  close();
  assert.equal(target.dataset.transitionPlayback,undefined);
  assert.equal(finished,1);
  assert.ok(original.every(node=>node.segment.firstChild===node));
  assert.ok(frames.every(record=>record.canceled===1));
  if(!preview)assert.deepEqual(root.children,[target]);
  return {frames,readGroups,ranges:ranges.length,reads:measures.length};
}

for (const file of ['pptx-47-transition-directions-and-morph.pptx','pptx-48-timing-contexts-and-transition-gallery.pptx']) {
  const bytes=read(file);
  const doc=createPptxDocumentSession(file,bytes);
  try {
    const [,first,second]=doc.ast().presentation.slides;
    assert.equal(second.transition.morphOption,'byWord');
    for(const test of ['words','character','editor','some-hidden','all-hidden','target-zero','cancel']) {
      const [a,b]=versions.map(version=>probe(version,first,second,test));
      assert.deepEqual(b.frames,a.frames,test);
      assert.equal(b.reads,a.reads);
      assert.equal(b.ranges,a.ranges);
      assert.equal(b.readGroups,a.readGroups);
      if(test==='some-hidden')assert.ok(b.frames.length>1&&b.frames.length<49);
      else if(test==='all-hidden')assert.equal(b.frames.length,1);
      else if(test==='target-zero')assert.ok(b.frames.length>1&&b.frames.length<49);
      else if(test==='character')assert.ok(b.frames.length>49);
      else assert.equal(b.frames.length,49);
      if(['words','character','cancel'].includes(test))assert.deepEqual([a.readGroups,b.readGroups],[2,2]);
      if(test==='editor')assert.deepEqual([a.readGroups,b.readGroups],[2,2]);
      report.push({file,source:hash(bytes),test,instances:a.frames.length,framesSha256:hash(JSON.stringify(b.frames)),
        ranges:[a.ranges,b.ranges],geometryReadGroups:[a.readGroups,b.readGroups],reads:a.reads});
    }
  } finally {doc.close()}
}
writeFileSync(join(output,'report.json'),JSON.stringify({builds,report},null,2));
console.log('Morph cases checked',report.length);
