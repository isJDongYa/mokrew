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
import { readFileSync, writeFileSync, readdirSync } from 'node:fs';
import { join } from 'node:path';
import { test } from 'node:test';
import { applyWithHistory as edit } from './native-edits.mjs';
import { sha256 as sha } from '../../pptx-external-agent-roundtrip.mjs';
import { donors, open, readOoxmlArchive, validateOoxmlSchema, verifyWrites } from './declaration-imports.mjs';
const out = process.argv[2];

const chart=slide=>slide.elements.find(shape=>shape.type==='chart');
const checks=(archive,plan,path=plan.part)=>validateOoxmlSchema(archive,[{path,contentType:'application/xml'}],
    plan.family==='S'?'strict':'transitional');

function check(slide,plan,variant){
  const shape=chart(slide);
  assert.equal(shape.chartType,plan.kind);
  const revision=variant?'B':'A';
  const {series}=shape;
  assert.equal(series.length,plan.kind==='stock'?4:['pie','pie-3d','of-pie','doughnut'].includes(plan.kind)?1:2);
  for(const [i,item] of series.entries()){
    assert.equal(item.name,'Audit '+revision+i);
    assert.deepEqual(item.categories,[revision+'1','',revision+'3']);
    assert.deepEqual(item.values,[0,1,2].map(j=>(i+1)*10+j+variant));
    const source=item.sources.categories;
    assert.equal(source.kind,'multiLvlStrRef');
    assert.equal(source.formula,'Sheet1!$A$2:$B$4');
    assert.deepEqual(source.cache.levels,[[{index:0,value:revision+'1'},{index:2,value:revision+'3'}],[{index:0,value:revision+'-group'}]]);
  }
  if(plan.kind==='doughnut')assert.equal(shape.plotOptions.holeSize,variant?90:1);
  if(!['pie','pie-3d','of-pie','doughnut'].includes(plan.kind)){
    const axis=shape.axes.find(a=>a.type==='value');
    assert.equal(axis.logBase,variant?1000:2);
    assert.equal(axis.majorUnit,variant?1e-5:2.5);
    assert.deepEqual(axis.displayUnits,{builtIn:variant?'thousands':'millions',label:'Field '+revision});
    if(plan.kind.endsWith('-3d')){
      const third=shape.axes.find(a=>a.type==='series');
      assert.equal(third.tickLabelSkip,variant+1);
      assert.equal(third.tickMarkSkip,variant+2);
    }
  }
  return {owner:slide.partPath,shape:shape.id,part:shape.partPath};
}

function save(doc, plan, label, expectations) {
  return verifyWrites(out, doc, plan, label, (slides, archive) => {
    const targets=expectations.map(({index,variant,partBytes})=>{
      const item=check(slides[index],plan,variant);
      assert.deepEqual(archive.get(item.part),partBytes);
      const result=checks(archive,plan,item.part);
      assert.equal(result.checkedParts,1);
      assert.equal(result.invalidParts,0);
      return {...item,variant};
    });
    return targets;
  });
}

for(const file of readdirSync(out).filter(file=>file.endsWith('-plan.json')).sort()){
  const plan=JSON.parse(readFileSync(join(out,file)));
  test(plan.id+' '+plan.kind+' chart hosts and paired imports',()=>{
    const input = donors(plan, out);
    const [control,source]=input.map(bytes=>open(plan.name,bytes));
    const [original,entries]=input.map(bytes=>readOoxmlArchive(bytes));
    try{
      const sourceSlides=source.ast().presentation.slides;
      const index=sourceSlides.findIndex(s=>s.partPath===plan.owner);
      assert.ok(index>0);
      const position=sourceSlides.length;
      const a=check(control.ast().presentation.slides[index],plan,0);
      const b=check(sourceSlides[index],plan,1);
      assert.deepEqual(a,b);
      assert.equal(a.part,plan.part);
      const summary={id:plan.id,cases:{}};
      const scenarios=JSON.parse(readFileSync(join(out,plan.id+'-probes.json')));
      const archive=new Map(entries);
      for(const [carrier,probes] of Object.entries(scenarios)){
        summary.cases[carrier]=probes.map(({xml,valid},caseIndex)=>{
          archive.set(plan.part,Buffer.from(xml));
          const result=checks(archive,plan);
          assert.equal(result.checkedParts,1);
          assert.equal(result.invalidParts,valid?0:1,carrier+' #'+caseIndex+': '+JSON.stringify(result.issues.slice(0,1)));
          if(!valid)assert.ok(result.issues.some(i=>i.part===plan.part&&i.xpath));
          return {hash:sha(xml),valid,...(!valid?{xpath:result.issues[0].xpath}:{})};
        });
      }
      edit(source,{kind:'presentation.setSlideHidden',slideId:sourceSlides[0].id,hidden:!sourceSlides[0].hidden});
      const donor=entries.get(plan.part);
      summary.adjacent=save(source,plan,'adjacent',[{index,variant:1,partBytes:donor}]);
      edit(control,{kind:'presentation.importSlides',theme:'source',position,slideNumbers:[index+1],dataBase64:input[1].toString('base64')});
      const projected=check(control.ast().presentation.slides[position],plan,1);
      assert.notEqual(projected.part,a.part);
      summary.imports=save(control,plan,'import',[{index,variant:0,partBytes:original.get(plan.part)},
        {index:position,variant:1,partBytes:donor}]);
      writeFileSync(join(out,plan.id+'-result.json'),JSON.stringify(summary)+'\n');
    } finally {control.close();source.close()}
  });
}
