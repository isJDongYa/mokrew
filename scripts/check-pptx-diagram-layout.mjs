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
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { sha256 as sha } from './pptx-external-agent-roundtrip.mjs';
import { applyWithHistory as edit, archiveModes, writeCopy } from './pptx-checks/support/native-edits.mjs';
import { checkCatalogImports } from './pptx-checks/support/catalog-imports.mjs';
import { open, readOoxmlArchive, validateOoxmlSchema } from './pptx-checks/support/declaration-imports.mjs';

const iterator={axis:'none',ptType:'all',hideLastTrans:'true',st:'1',cnt:'0',step:'1'};
const base={type:'h',for:'self',forName:'',ptType:'all'};
const ref={refType:'none',refFor:'self',refForName:'',refPtType:'all'};
const model=slide=>slide.elements.find(s=>s.diagram).diagram;

function check(diagram,plan){
  const tree=diagram.layout.tree;
  const byName=new Map(tree.children.map(node=>[node.name,node]));
  for(const {tag,algorithm,name,value,unknown} of plan.params){
    const node=byName.get(tag);
    assert.equal(node.algorithms.length,1,tag);
    assert.deepEqual(node.algorithms[0],{type:algorithm,parameters:[{type:name,value,
      ...(unknown?{diagnostic:'unknown-diagram-parameter-value'}:{})}]});
  }
  const group=byName.get('groups');
  const loops=group.children.filter(n=>n.kind==='forEach').map(n=>n.iterator);
  assert.deepEqual(loops.slice(0,2),[iterator,plan.iterator]);
  assert.deepEqual(loops.slice(2).map(loop=>loop.axis),plan.values['DS-089']);
  const condition={func:'cnt',op:'gt',val:'0'};
  assert.deepEqual(group.children.filter(n=>n.kind==='choose').map(n=>n.children[0].iterator),
    [{...condition,...iterator},{...condition,...plan.iterator}]);
  assert.deepEqual(group.presentationOf,[iterator,plan.iterator]);
  assert.deepEqual(group.rules,[base,plan.constraint]);
  assert.deepEqual(group.constraints,[{...base,...ref},{...plan.constraint,...plan.reference}]);
  const values=[{idx:'1',val:'0'},{idx:'2',val:'1.25'},{idx:'3',val:'-0.5'}];
  assert.deepEqual(group.shapes.map(shape=>shape.adjustments),[[],values.slice(0,1),values]);
  const ids=new Set([...diagram.nodes,...diagram.connections].map(node=>node.id));
  for(const [before,after] of Object.entries(plan.replacements)){
    assert.ok(ids.has(after),after);
    assert.ok(!ids.has(before),before);
  }
  assert.ok(diagram.connections.every(item=>ids.has(item.sourceId)&&ids.has(item.destinationId)));
  return {data:diagram.parts.data,layout:diagram.parts.layout,drawing:diagram.parts.drawing};
}

function save(out,doc,plan,label,source,position){
  const result=[];
  for(const archiveMode of archiveModes){
    const file=plan.id+'-'+label+'-'+archiveMode+'.pptx',path=join(out,file);
    const bytes=writeCopy(doc,path,archiveMode);
    const cold=open(path,bytes);
    try{
      const archive=readOoxmlArchive(bytes);
      const slides=cold.ast().presentation.slides;
      const target=check(model(slides[position]),plan);
      const origin=model(slides[plan.page-1]);
      if(label==='import'){
        assert.notEqual(target.layout,origin.parts.layout);
        assert.notEqual(target.data,origin.parts.data);
        assert.ok(!origin.layout.tree.children.some(x=>x.name==='groups'));
      } else assert.equal(slides.at(-1).hidden,doc.ast().presentation.slides.at(-1).hidden);
      for(const path of Object.values(plan.parts))assert.deepEqual(archive.get(path),source.get(path),path);
      const parts=[{path:target.layout,contentType:'application/xml'},{path:target.data,contentType:'application/xml'}];
      const checkSchema=validateOoxmlSchema(archive,parts,plan.family==='S'?'strict':'transitional');
      assert.equal(checkSchema.checkedParts,2);
      assert.equal(checkSchema.invalidParts,0,JSON.stringify(checkSchema.issues.slice(0,2)));
      result.push({file,sha256:sha(bytes),target,page:slides[position].partPath});
    }finally{cold.close()}
  }
  return result;
}

checkCatalogImports('diagram-layout', ['P192', 'P106'], 'diagram-layout-parts', (out, plan, original) => {
  const {id} = plan;
  const donor=readFileSync(join(out,id+'.pptx'));
  assert.equal(sha(original),plan.source);
  assert.equal(sha(donor),plan.donor);
  const entries=readOoxmlArchive(donor);
  const source=open(plan.name,donor),destination=open(plan.name,original);
  const summary={id,probes:[],adjacent:[],imports:[]};
  try{
    const slides=source.ast().presentation.slides,other=slides.at(-1);
    assert.notEqual(other.id,slides[plan.page-1].id);
    assert.deepEqual(check(model(slides[plan.page-1]),plan),plan.parts);
    for(const {part,file,case:name} of plan.probes){
      const archive=new Map(entries);
      archive.set(part,readFileSync(join(out,file)));
      const result=validateOoxmlSchema(archive,[{path:part,contentType:'application/xml'}],plan.family==='S'?'strict':'transitional');
      assert.equal(result.invalidParts,1,name);
      assert.ok(result.issues.some(issue=>issue.part===part&&issue.xpath),name);
      summary.probes.push({name,part,xpath:result.issues[0].xpath});
    }
    edit(source,{kind:'presentation.setSlideHidden',slideId:other.id,hidden:!other.hidden});
    summary.adjacent=save(out,source,plan,'adjacent',entries,plan.page-1);
    const position=destination.ast().presentation.slides.length;
    edit(destination,{kind:'presentation.importSlides',theme:'source',position,slideNumbers:[plan.page],
      dataBase64:donor.toString('base64')});
    check(model(destination.ast().presentation.slides[position]),plan);
    summary.imports=save(out,destination,plan,'import',readOoxmlArchive(original),position);
    return summary;
  }finally{source.close();destination.close()}
});
