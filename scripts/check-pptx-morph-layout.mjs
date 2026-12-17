// R-12. Run the actual player against a deterministic geometry provider. This
// checks write/read ordering and keyframes, not browser paint or wall clocks.
// node scripts/check-pptx-morph-layout.mjs oldTree newTree fixtureDirectory [--confirm-restored]
import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { readFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { pathToFileURL } from 'node:url';

const [base, candidate, fixtures, option] = process.argv.slice(2);
assert.ok(option === undefined || option === '--confirm-restored');
const restored = option === '--confirm-restored';
assert.ok(base && candidate && fixtures, 'expected old tree, new tree, PPTX fixture directory');
const load = (tree, path) => import(pathToFileURL(resolve(tree,'node_modules/@mokrew',path)));
const player = 'growth.web/dist/ui/slide-transition-player.js';
if(restored) assert.deepEqual(readFileSync(resolve(base,'node_modules/@mokrew',player)),
  readFileSync(resolve(candidate,'node_modules/@mokrew',player)), 'the restored player must match the tested original byte for byte');
const versions = await Promise.all([base,candidate].map(tree => load(tree,player)));
const { createPptxDocumentSession } = await load(base,'growth.document.pptx/dist/engine/pptxRuntime/session.js');
const hash = bytes => createHash('sha256').update(bytes).digest('hex');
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
  const bytes=readFileSync(join(fixtures,file));
  const doc=createPptxDocumentSession(file,bytes);
  try {
    const [,first,second]=doc.ast().presentation.slides;
    assert.equal(second.transition.morphOption,'byWord');
    for(const test of ['words','character','editor','some-hidden','all-hidden','target-zero','cancel']) {
      const [a,b]=versions.map(version=>probe(version,first,second,test));
      assert.deepEqual(b.frames,a.frames,test);
      assert.equal(b.reads,a.reads);
      assert.equal(b.ranges,restored?a.ranges:1);
      if(restored)assert.equal(b.readGroups,a.readGroups);
      if(test==='some-hidden')assert.ok(b.frames.length>1&&b.frames.length<49);
      else if(test==='all-hidden')assert.equal(b.frames.length,1);
      else if(test==='target-zero')assert.ok(b.frames.length>1&&b.frames.length<49);
      else if(test==='character')assert.ok(b.frames.length>49);
      else assert.equal(b.frames.length,49);
      if(['words','character','cancel'].includes(test))assert.deepEqual([a.readGroups,b.readGroups],[2,restored?2:1]);
      if(test==='editor')assert.deepEqual([a.readGroups,b.readGroups],[2,2]);
      report.push({file,source:hash(bytes),test,instances:a.frames.length,framesSha256:hash(JSON.stringify(b.frames)),
        ranges:[a.ranges,b.ranges],geometryReadGroups:[a.readGroups,b.readGroups],reads:a.reads});
    }
  } finally {doc.close()}
}
console.log(JSON.stringify(report,null,2));
