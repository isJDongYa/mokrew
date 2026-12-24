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
import { buildId, installed } from './document-check.mjs';
import assert from 'node:assert/strict';
import {readFileSync,writeFileSync,mkdirSync} from 'node:fs';
import {createHash} from 'node:crypto';
import {join} from 'node:path';
import {strFromU8,strToU8,unzipSync,zipSync} from 'fflate';
const { createPptxDocumentSession: open } = await installed('growth.document.pptx/dist/engine/pptxRuntime/session.js');
const [root,dir]=process.argv.slice(2);
mkdirSync(dir,{recursive:true});
const sha=b=>createHash('sha256').update(b).digest('hex');
const report={build:buildId(),sources:{}};
function load(file){
 const b=readFileSync(join(root,file));report.sources[file]=sha(b);
 return b;
}
const save=(file,b)=>{writeFileSync(join(dir,file),b);return sha(readFileSync(join(dir,file)))};
const page=d=>d.ast().presentation.slides[0];
const read=(d,selector)=>d.preview({view:'pptx-agent-ast',selector}).pptx;
const shape=(d,id)=>page(d).elements.find(s=>s.id===id);
const paint=(d,key)=>save(key+'.png',d.preview({view:'pptx-agent-page',selector:{page:1,width:1280}}).bytes);
const cycle=(d,query,cmd,tag)=>{
 const prior=query(d);
 const initial=paint(d,tag+'-before');
 const state=d.state(),ast=d.ast();
 const pre=d.preflight(cmd);
 assert.equal(d.ast(),ast);assert.deepEqual(d.state(),state);
 d.apply(cmd);
 const changed=query(d),after=paint(d,tag+'-after');
 assert.ok(d.undo());assert.deepEqual(query(d),prior);assert.equal(paint(d,tag+'-undo'),initial);
 assert.ok(d.redo());assert.deepEqual(query(d),changed);assert.equal(paint(d,tag+'-redo'),after);
 const saved=save(tag+'.pptx',d.serialize());
 d.close();
 const cold=open(tag+'.pptx',readFileSync(join(dir,tag+'.pptx')));
 assert.deepEqual(query(cold),changed);assert.equal(paint(cold,tag+'-reopen'),after);
 cold.close();
 return {prior,changed,initial,after,saved,affected:pre.changedNodeIds,operations:pre.structuralChanges,parts:pre.changedParts};
};
{
 const name='regressions/drawing-order/pptx-02-multi-shape-compatibility-order.pptx';
 const original=load(name),d=open(name,original);
 const inspect=d=>{
  const snapshot=d.preview().snapshot;
  const order=page(d).elements.map(e=>e.id);
  const hits=read(d,{scope:'region',page:1,snapshot,detail:true,region:{x:4510000,y:3150000,width:110,height:110}}).hits.items;
  const markers=d.ast().source.opaqueMarkup.filter(v=>v.partPath===page(d).partPath&&v.parent.includes('mc:AlternateContent'))
   .map(v=>[v.kind,v.parent]).sort((a,b)=>a[1].localeCompare(b[1]));
  return {order,hits:hits.map(h=>({id:h.shapeId,layer:h.layer,cover:h.framesAbove.map(s=>s.shapeId)})),markers};
 };
 const cmd={kind:'presentation.reorderShape',slideId:'256',shapeId:'6',position:4};
 assert.throws(()=>d.preflight({...cmd,shapeId:'7',position:5}),/cannot split/u);
 const r=cycle(d,inspect,cmd,'order');
 const fallback=b=>strFromU8(unzipSync(b)['ppt/slides/slide1.xml']).match(/<mc:Fallback[\s\S]*?<\/mc:Fallback>/u)[0];
 const old=fallback(original);
 assert.ok(old.includes('Fallback lower rectangle'));
 assert.equal(fallback(readFileSync(join(dir,'order.pptx'))),old);
 assert.ok(r.affected.includes('pptx:shape:256:6'));
 assert.deepEqual(r.changed.order,['9','2','3','4','6','5','7','8']);
 assert.deepEqual(r.prior.hits.map(s=>s.id),['6','5']);
 assert.deepEqual(r.changed.hits.map(s=>s.id),['5','6']);
 assert.ok(r.prior.hits[1].cover.includes('6') && r.changed.hits[1].cover.includes('5'));
 assert.notEqual(r.initial,r.after);
 report.order={...r,fallback:sha(old)};
 const hidden=cycle(open(name,original),inspect,{kind:'presentation.setShapeHidden',slideId:'256',shapeId:'6',hidden:true},'hidden');
 assert.deepEqual(hidden.changed.hits.map(s=>s.id),['5']);
 const alpha=cycle(open(name,original),inspect,{kind:'presentation.setShapeStyle',slideId:'256',shapeId:'6',fill:{color:'#235799',opacity:0}},'alpha');
 assert.deepEqual(alpha.changed.hits.map(s=>s.id),['6','5']);
 assert.notEqual(alpha.initial,alpha.after);
 report.hidden=hidden;report.alpha=alpha;
 console.log('Order',r.affected,r.changed.hits,alpha.changed.hits);
}
{
 const name='pptx-67-smartart-native-layout-palette-style.pptx';
 const raw=load(name),d=open(name,raw);
 const target={slideId:'256',shapeId:'31'};
 const diagram=shape(d,'31').diagram;
 const node=diagram.nodes.find(n=>n.editable&&n.text);
 const cmd={kind:'presentation.setDiagramNodeText',...target,nodeId:node.id,text:'Recorded pressure'};
 const inspect=d=>{
  const item=read(d,{scope:'diagram',page:1,shapeId:'31',detail:true,nodeId:node.id});
  const model=shape(d,'31').diagram;
  return {id:node.id,text:item.nodes.items[0].text,editable:item.nodes.items[0].editable,parts:model.parts,
    edges:model.connections.length,drawing:model.drawing?.map(s=>s.text),reason:model.readOnlyReason};
 };
 const {layout,data,drawing}=diagram.parts;
 const r=cycle(d,inspect,cmd,'diagram');
 const old=unzipSync(raw),current=unzipSync(readFileSync(join(dir,'diagram.pptx')));
 assert.equal(r.changed.text,cmd.text);
 assert.equal(r.changed.edges,r.prior.edges);
 for(const p of [data,drawing])assert.ok(strFromU8(current[p]).includes(cmd.text));
 assert.equal(sha(old[layout]),sha(current[layout]));
 const altered=unzipSync(raw);
 altered[layout]=strToU8(strFromU8(altered[layout]).replace(diagram.layout.id,'urn:unsupported:custom'));
 const extension=zipSync(altered);
 const other=open(name,extension);
 const original=inspect(other);
 assert.equal(original.reason,'unsupported-diagram-layout');
 assert.equal(original.editable,false);
 const before=other.state();
 assert.throws(()=>other.apply(cmd),/read.only|editable|unsupported/u);
 assert.deepEqual(before,other.state());
 const keep=cycle(other,inspect,{kind:'presentation.setShapeName',...target,name:'Retained extension'},'opaque');
 const preserved=unzipSync(readFileSync(join(dir,'opaque.pptx')));
 for(const path of Object.values(diagram.parts))assert.equal(sha(preserved[path]),sha(altered[path]));
 report.diagram=r;report.opaque={...keep,prepared:save('extension.pptx',extension)};
 console.log('Diagram',r.changed.text,r.parts,original.reason);
}
save('objects.json',JSON.stringify(report,null,2));
