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
import { writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { createHash } from 'node:crypto';
import { unzipSync } from 'fflate';
import { decks, session } from './support/deck.mjs';

const { read, output, build } = decks('command-targets');
const { createPptxDocumentSession: open } = await session();
const sha = data => createHash('sha256').update(data).digest('hex');
const report = { build, checks:[] };
const inputs = {
  P047: 'pptx-02-shapes-groups-and-layering.pptx',
  P130: 'pptx-85-nested-connected-drawing-groups.pptx',
  P078: 'pptx-31-native-chart-workbooks-and-series-ranges.pptx',
  P138: 'regressions/chart-ownership/pptx-07-shared-chart-workbook.pptx',
};

function find(items,id){
  for(const item of items){
    if(item.id===id)return item;
    if(item.children){
      const child=find(item.children,id);
      if(child)return child;
    }
  }
}
for(const [key,page,id,path] of [['P047',2,'8',[]],['P130',2,'71',['79','78']],['P078',1,'6',[]],['P138',1,'5',[]]]){
  const name=key+'.pptx',input=read(inputs[key]);
  const doc=open(name,input),result={key,input:sha(input),guards:{}};
  try{
    const shape=(d=doc)=>find(d.ast().presentation.slides[page].elements,id);
    const source=shape();
    const where={slideId:doc.ast().presentation.slides[page].id,shapeId:id};
    const expectedTarget={...where,groupPath:path,nodeId:source.meta.nodeId};
    const chart=source.type==='chart',x=source.bounds.x+12700;
    const edit=chart?{kind:'presentation.setChartData',...where,series:source.series.map(({index,values})=>
      ({index,values:values.map((v,i)=>!index&&i===1?71:v)}))}
      :{kind:'presentation.setShapeTransform',...where,bounds:{...source.bounds,x}};
    const command={...edit,expectedTarget};
    const reject=(label,cmd,re)=>{
      const original=doc.ast(),state=doc.state();
      const errors=[];
      for(const method of ['preflight','apply']){
        assert.throws(()=>doc[method](cmd),err=>{
          errors.push([err.name,err.message]);return !re||re.test(err.message);
        },label);
        assert.strictEqual(original,doc.ast());assert.deepEqual(state,doc.state());
      }
      assert.deepEqual(errors[0],errors[1]);result.guards[label]=errors[0];
    };
    reject('changed-parent',{...command,expectedTarget:{...expectedTarget,groupPath:[...path,'98765']}},/父组/u);
    reject('wrong-node',{...command,expectedTarget:{...expectedTarget,nodeId:'other'}},/定位/u);
    reject('missing',{...edit,shapeId:'98765'});
    const lock={kind:'presentation.setShapeLocks',...where,locks:{noSelect:true}};
    reject('lock-in-batch',{kind:'document.batch',commands:[lock,command]},/noSelect/u);
    const target={...lock,shapeId:path[0]??id};
    assert(doc.apply(target).changed);
    reject(path.length?'parent-lock':'direct-lock',command,/noSelect/u);
    assert(doc.undo());
    if(chart){
      reject('wrong-scope',{...command,dataScope:'other'},/scope/u);
      reject('missing-series',{...command,series:[]},/every existing series/u);
      const bad=structuredClone(command);bad.series[0].values[1]=Infinity;
      reject('non-finite',bad);
    }else{
      assert(doc.apply({...lock,locks:{noMove:true}}).changed);
      reject('move-lock',command,/noMove/u);assert(doc.undo());
      const bad=structuredClone(command);bad.bounds.x=NaN;
      reject('non-finite',bad);
    }
    const original=doc.ast(),state=doc.state();
    const trial=doc.preflight(command);
    assert.strictEqual(original,doc.ast());assert.deepEqual(state,doc.state());assert(trial.changed);
    const submitted=structuredClone(command);
    const accepted=doc.apply(submitted);
    assert(accepted.changed);assert.equal(accepted.revision,state.revision+1);
    assert.deepEqual(accepted.changedParts,trial.changedParts);
    submitted.expectedTarget.groupPath.push('other');
    if(chart)submitted.series[0].values[1]=-1;
    else submitted.bounds.x=-1;
    const check=d=>assert.equal(chart?shape(d).series[0].values[1]:shape(d).bounds.x,chart?71:x);
    check(doc);
    const current=doc.ast();
    assert(doc.undo());assert.strictEqual(doc.ast(),original);assert(doc.redo());assert.strictEqual(doc.ast(),current);
    const saved=doc.save(),reopened=open(name,saved);
    try{check(reopened)}finally{reopened.close()}
    result.preflight=sha(JSON.stringify(trial));
    result.edited=accepted.changedParts;
    result.parts=sha(JSON.stringify(Object.entries(unzipSync(saved)).map(([n,b])=>[n,sha(b)])));
    assert.equal(sha(input),result.input);
    writeFileSync(join(output,name),saved);
    report.checks.push(result);
  }finally{doc.close()}
}
writeFileSync(join(output,'targets.json'),JSON.stringify(report,null,2)+'\n');
console.log(report.checks.map(c=>[c.key,Object.keys(c.guards).length]));
