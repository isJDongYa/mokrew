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
import {createHash} from 'node:crypto';
import {mkdirSync,readFileSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {strFromU8,strToU8,unzipSync,zipSync} from 'fflate';
const { createPptxDocumentSession: open } = await installed('growth.document.pptx/dist/engine/pptxRuntime/session.js');
const [root,dir]=process.argv.slice(2);
mkdirSync(dir,{recursive:true});
const sha=b=>createHash('sha256').update(b).digest('hex');
const name='pptx-43-native-contours-and-fills.pptx',bytes=readFileSync(join(root,name));
const report={build:buildId(),name,original:sha(bytes),cycles:[],arrows:[]};
const save=(file,b)=>{writeFileSync(join(dir,file),b);return sha(readFileSync(join(dir,file)))};
const part='ppt/slides/slide1.xml',slideId='256';
const page=d=>d.ast().presentation.slides[0];
const native=(d,id)=>page(d).elements.find(s=>s.id===id);
const read=(d,selector)=>d.preview({view:'pptx-agent-ast',selector}).pptx;
const get=(d,shapeId)=>read(d,{scope:'shape',page:1,shapeId,detail:true}).shape;
const picture=(d,tag)=>{
 const painted=d.preview({view:'pptx-agent-page',selector:{page:1,width:1200}});
 return {image:save(tag+'.png',painted.bytes),limitations:painted.metadata.limitations};
};
const cmd=(kind,shapeId,data)=>({kind:'presentation.'+kind,slideId,shapeId,...data});
function change(d,action,probe) {
 const before=probe(d);
 d.apply(action); const after=probe(d);
 assert.ok(d.undo());assert.deepEqual(probe(d),before);
 assert.ok(d.redo());assert.deepEqual(probe(d),after);
 return after;
}
const control=open(name,bytes);
const normal=picture(control,'normal');
const neighbor=native(control,'6').geometry;
assert.equal(get(control,'4').geometry.unavailable,undefined);
for(const [key,formula] of [['self','val bend'],['loop','val extra']]){
 const parts=unzipSync(bytes);
 let source=strFromU8(parts[part]).replace('+- adjX 10000 0',formula);
 if(key==='loop')source=source.replace('</a:gdLst>','<a:gd name="extra" fmla="+- bend 2000 0"/></a:gdLst>');
 parts[part]=strToU8(source);
 const input=zipSync(parts);
 const d=open(name,input);
 const prepared=save(key+'-input.pptx',input);
 const probe=d=>{
  const shape=native(d,'4'),reason=get(d,'4').geometry.unavailable;
  assert.equal(reason.reason,'guide-cycle');
  assert.equal(reason.appearance,'rect');
  assert.equal(shape.geometry.handles.length,0);
  assert.deepEqual(native(d,'6').geometry,neighbor);
  return {reason,bounds:shape.bounds,paths:shape.geometry.paths.map(p=>p.d)};
 };
 const initial=probe(d);
 const first=picture(d,key);
 assert.notEqual(first.image,normal.image);
 assert.ok(first.limitations.includes('guide-cycle:4'));
 const state=d.state();
 assert.throws(()=>d.apply(cmd('setShapePathPoint','4',{path:0,step:1,point:0,x:33000})),/cyclic geometry guide/u);
 assert.deepEqual(d.state(),state);
 d.apply(cmd('setShapeLocks','4',{locks:{noResize:false}}));
 const changed=change(d,cmd('setShapeTransform','4',{bounds:{...initial.bounds,width:initial.bounds.width+91440}}),probe);
 assert.notDeepEqual(initial.paths,changed.paths);
 const saved=save(key+'-saved.pptx',d.serialize());
 d.close();
 const raw=readFileSync(join(dir,key+'-saved.pptx'));
 assert.ok(strFromU8(unzipSync(raw)[part]).includes('fmla="'+formula+'"'));
 const cold=open(name,raw);
 assert.deepEqual(probe(cold),changed);
 const last=picture(cold,key+'-saved');
 assert.ok(last.limitations.includes('guide-cycle:4'));
 cold.close();
 report.cycles.push({key,prepared,saved,initial,first,changed,last});
}
const base=native(control,'6').bounds;
control.apply(cmd('setShapePreset','6',{preset:'rightArrow'}));
control.apply(cmd('setShapeStyle','6',{fill:{color:'#CA2252'}}));
const sample=(tag,w,h)=>{
 const d=open(name,control.serialize());
 const geometry=current=>{
  const {geometry:g,bounds}=native(current,'6');
  return {bounds,preset:g.preset,path:g.paths[0].d,axes:g.handles.map(p=>[p.x,p.y])};
 };
 const expected=change(d,cmd('setShapeTransform','6',{bounds:{...base,width:w,height:h}}),geometry);
 const saved=save(tag+'.pptx',d.serialize());d.close();
 const doc=open(name,readFileSync(join(dir,tag+'.pptx')));
 assert.deepEqual(geometry(doc),expected);
 assert.equal(expected.preset,'rightArrow');
 return {doc,expected,saved,geometry,tag};
};
const narrow=sample('narrow',1143000,571500),wide=sample('wide',2286000,381000);
for(const item of [narrow,wide,wide,narrow,wide,narrow]){
 const {doc,expected,tag,geometry,saved}=item;
 assert.equal(get(doc,'6').geometry.preset,'rightArrow');
 const pic=picture(doc,'arrow-'+report.arrows.length);
 assert.deepEqual(geometry(doc),expected);
 report.arrows.push({tag,expected,saved,...pic});
}
assert.notEqual(wide.expected.path,narrow.expected.path);
for(const i of [0,1])assert.equal(new Set(report.arrows.filter(a=>a.tag===report.arrows[i].tag).map(a=>a.image)).size,1);
assert.notEqual(report.arrows[0].image,report.arrows[1].image);
console.log('arrows',narrow.expected.path,wide.expected.path);
for(const d of [narrow.doc,wide.doc,control])d.close();
save('geometry.json',JSON.stringify(report,null,2));
