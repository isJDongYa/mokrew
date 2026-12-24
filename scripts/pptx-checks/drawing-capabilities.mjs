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
import { readdirSync, writeFileSync } from 'node:fs';
import { createHash } from 'node:crypto';
import { join } from 'node:path';
import { buildId, documentSamples, installed } from '../document-check.mjs';
import { session } from './support/deck.mjs';

const { fixtures, sample, output } = documentSamples('pptx', 'drawing-capabilities');
const { createPptxDocumentSession: open } = await session();
const { readPptxAgentView } = await installed('growth.document.pptx/dist/engine/pptxRuntime/ast/agentView.js');
const sha = data => createHash('sha256').update(data).digest('hex');
const report = { build:buildId(), samples:[], types:{}, nested:0, checks:0, blocked:0, invalid:0, lockTargets:[] };

function capture(doc,selector) {
  const state=doc.state(), root=doc.ast();
  try {
    const response=doc.preview({view:'pptx-agent-ast',selector});
    const direct=readPptxAgentView(root,selector);
    assert.equal(direct.kind,'pptx.ast-selection');
    assert.equal(response.kind,direct.kind);
    assert.equal(response.revision,state.revision);
    const projected=response.pptx, expected=direct.pptx;
    assert.deepEqual(projected,expected);
    assert.equal(JSON.stringify(projected),JSON.stringify(expected));
    report.checks++;
    return projected;
  } finally {
    assert.equal(doc.ast(),root);
    assert.deepEqual(doc.state(),state);
  }
}

function reject(doc,selector,error) {
  assert.throws(()=>capture(doc,selector),error);
  assert.throws(()=>readPptxAgentView(doc.ast(),selector),error);
  report.invalid++;
}

function* shapes(list,groupPath=[]){
  for(const item of list){
    yield {item,groupPath};
    if(item.children)yield* shapes(item.children,[...groupPath,item.id]);
  }
}
for(const name of readdirSync(fixtures).filter(n=>/^pptx-\d\d-.*\.pptx$/.test(n)).sort()){
  const input=sample(name);
  const doc=open(name,input);
  const projections=createHash('sha256');
  let count=0;
  try{
    // The driver enumerates the live AST independently of the selector.
    for(const slide of doc.ast().presentation.slides){
      const items=[...shapes(slide.elements)];
      const ids=new Map();
      for(const {item}of items)ids.set(item.id,(ids.get(item.id)??0)+1);
      for(const {item,groupPath}of items){
        const selector={scope:'capabilities',slideId:slide.id,shapeId:item.id,groupPath};
        if(ids.get(item.id)>1){
          reject(doc,selector,/重复/);continue;
        }
        const result=capture(doc,selector);
        assert.deepEqual(result.shape.groupPath,groupPath);
        if(groupPath.length)report.nested++;
        if(result.capabilities.editing==='blocked')report.blocked++;
        report.types[item.type]=(report.types[item.type]??0)+1;
        count++;
        projections.update(JSON.stringify(result));
        if(item.type==='chart'&&item.series?.length){
          const point=capture(doc,{...selector,pointIndex:0,seriesIndex:0});
          projections.update(JSON.stringify(point));
          reject(doc,{...selector,plotIndex:99999},/绘图区/);
          reject(doc,{...selector,seriesIndex:99999},/系列/);
        }
      }
    }
    if(name.startsWith('pptx-85-')){
      const target={scope:'capabilities',slideId:'258',shapeId:'71',groupPath:['79','78']};
      const original=capture(doc,target);
      assert.equal(original.capabilities.editing,'partial');
      reject(doc,{...target,groupPath:['78']},/组合路径/);
      reject(doc,{...target,seriesIndex:0},/图表/);
      for(const shapeId of ['79','78','71']){
        doc.apply({kind:'presentation.setShapeLocks',slideId:target.slideId,shapeId,locks:{noSelect:true}});
        const sealed=capture(doc,target);
        assert.equal(sealed.capabilities.reason,'noSelect');
        assert(sealed.capabilities.operations.every(o=>o.status==='blocked'));
        assert.ok(doc.undo());
        assert.deepEqual(capture(doc,target),original);
        assert.ok(doc.redo());
        assert.deepEqual(capture(doc,target),sealed);
        assert.ok(doc.undo());
        assert.deepEqual(capture(doc,target),original);
      }
      report.lockTargets=['79','78','71'];
    }
    report.samples.push({name,input:sha(input),count,projections:projections.digest('hex')});
  } finally {doc.close()}
}
assert(report.samples.length>=84 && report.nested && report.blocked && report.lockTargets.length===3);
writeFileSync(join(output, 'capabilities.json'), JSON.stringify(report,null,2)+'\n');
console.log(report.samples.length, 'files,', report.checks, 'capability reads,', report.invalid, 'rejections');
