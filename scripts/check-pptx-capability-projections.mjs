// Compare the complete AST response for every drawing in the numbered
// local corpus. Run against two built trees, without starting a UI or External.
import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { readdirSync, readFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { pathToFileURL } from 'node:url';

const [before,after,fixtures]=process.argv.slice(2);
const sha=data=>createHash('sha256').update(data).digest('hex');
const trees=await Promise.all([before,after].map(async path=>{
  const folder=resolve(path,'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime');
  const {createPptxDocumentSession}=await import(pathToFileURL(join(folder,'session.js')));
  return {createPptxDocumentSession,lock:readFileSync(join(path,'tree-lock.sha256'),'utf8').trim()};
}));
assert.notEqual(trees[0].lock,trees[1].lock);
const report={versions:trees.map(t=>t.lock),samples:[],types:{},nested:0,checks:0,blocked:0,invalid:0};
const capture=(session,selector)=>{
  const state=session.state(),root=session.ast();
  try {
    return session.preview({view:'pptx-agent-ast',selector}).pptx;
  } finally {
    assert.equal(session.ast(),root);
    assert.deepEqual(session.state(),state);
  }
};
function check(both,selector){
  const [a,b]=both.map(s=>capture(s,selector));
  assert.deepEqual(a,b);
  assert.equal(JSON.stringify(a),JSON.stringify(b));
  report.checks++;
  return b;
}
function reject(both,selector,error){
  for(const s of both)assert.throws(()=>capture(s,selector),error);
  report.invalid++;
}
function* shapes(list,groupPath=[]){
  for(const item of list){
    yield {item,groupPath};
    if(item.children)yield* shapes(item.children,[...groupPath,item.id]);
  }
}
for(const name of readdirSync(fixtures).filter(n=>/^pptx-\d\d-.*\.pptx$/.test(n)).sort()){
  const input=readFileSync(join(fixtures,name));
  const pair=trees.map(t=>t.createPptxDocumentSession(name,Buffer.from(input)));
  const projections=createHash('sha256');
  let count=0;
  try{
    // The driver enumerates the live AST independently of the selector.
    for(const slide of pair[0].ast().presentation.slides){
      const items=[...shapes(slide.elements)];
      const ids=new Map();
      for(const {item}of items)ids.set(item.id,(ids.get(item.id)??0)+1);
      for(const {item,groupPath}of items){
        const selector={scope:'capabilities',slideId:slide.id,shapeId:item.id,groupPath};
        if(ids.get(item.id)>1){
          reject(pair,selector,/重复/);continue;
        }
        const result=check(pair,selector);
        assert.deepEqual(result.shape.groupPath,groupPath);
        if(groupPath.length)report.nested++;
        if(result.capabilities.editing==='blocked')report.blocked++;
        report.types[item.type]=(report.types[item.type]??0)+1;
        count++;
        projections.update(JSON.stringify(result));
        if(item.type==='chart'&&item.series?.length){
          const point=check(pair,{...selector,pointIndex:0,seriesIndex:0});
          projections.update(JSON.stringify(point));
          reject(pair,{...selector,plotIndex:99999},/绘图区/);
          reject(pair,{...selector,seriesIndex:99999},/系列/);
        }
      }
    }
    if(name.startsWith('pptx-85-')){
      const target={scope:'capabilities',slideId:'258',shapeId:'71',groupPath:['79','78']};
      const original=check(pair,target);
      assert.equal(original.capabilities.editing,'partial');
      reject(pair,{...target,groupPath:['78']},/组合路径/);
      reject(pair,{...target,seriesIndex:0},/图表/);
      for(const shapeId of ['79','78','71']){
        for(const s of pair)s.apply({kind:'presentation.setShapeLocks',slideId:target.slideId,shapeId,locks:{noSelect:true}});
        const sealed=check(pair,target);
        assert.equal(sealed.capabilities.reason,'noSelect');
        assert(sealed.capabilities.operations.every(o=>o.status==='blocked'));
        for(const s of pair)s.undo();
        assert.deepEqual(check(pair,target),original);
        for(const s of pair)s.redo();
        assert.deepEqual(check(pair,target),sealed);
        for(const s of pair)s.undo();
        assert.deepEqual(check(pair,target),original);
      }
      report.lockTargets=['79','78','71'];
    }
    report.samples.push({name,input:sha(input),count,projections:projections.digest('hex')});
  } finally {for(const s of pair)s.close()}
}
assert(report.samples.length>=80 && report.nested && report.blocked && report.lockTargets);
console.log(JSON.stringify(report));
