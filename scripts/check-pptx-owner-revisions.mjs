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
import {join,basename,resolve} from 'node:path';
import {readFileSync,writeFileSync,mkdirSync} from 'node:fs';
const { createPptxDocumentSession: open } = await installed('growth.document.pptx/dist/engine/pptxRuntime/session.js');
const { pptxSlideRemoval: removal } = await installed('growth.document.pptx/dist/engine/pptxRuntime/ast/slideRemoval.js');
import {unzipSync} from 'fflate';
const digest=bytes=>createHash('sha256').update(bytes).digest('hex');
const build=buildId();
const fixtures=join(process.env.MOKREW_TEST1_DIR,'__echoink_document_fixtures__','pptx');
export const inputs={
  alternate:'regressions/drawing-order/pptx-02-multi-shape-compatibility-order.pptx',
  copy:'pptx-19-object-clipboard-and-trigger.pptx',
  remove:'pptx-05-hidden-slides-and-notes.pptx',
  picture:'regressions/pptx-88-picture-anchors-and-shared-assets.pptx',
  preserved:'pptx-23-picture-editing-and-shared-assets.pptx',
};
const link=id=>({kind:'presentation.setShapeAction',slideId:'256',shapeId:'2',action:{kind:'slide',targetSlideId:id}});
const deletion={kind:'presentation.deleteSlide',slideId:'259'};
const slide=(p,id='256')=>p.slides.find(s=>s.id===id);
const shape=(page,id)=>page.elements.find(s=>s.id===id);
const picture=(s,id)=>shape(s.presentation.slides[0],id);
export function command(test,ast){
  const page=slide(ast.presentation);
  if(test==='alternate'){
    const bounds=shape(page,'7').bounds;
    return {kind:'presentation.setShapeTransform',slideId:page.id,shapeId:'7',bounds:{...bounds,x:bounds.x+127000}};
  }
  if(test==='copy')return {kind:'presentation.duplicateSlide',slideId:'256',name:'Dispatch copy'};
  if(test==='remove')return {kind:'document.batch',commands:[link('260'),deletion]};
  if(test==='picture'||test==='preserved')return {kind:'presentation.replaceImage',slideId:'256',shapeId:'6',imageResourceId:otherPicture(ast)};
  throw new Error('Unknown sample');
}
const digestGroup=raw=>Object.fromEntries(Object.entries(unzipSync(raw)).map(([n,v])=>[n,digest(v)]));
const source=(seed,part)=>seed.source.opaqueMarkup.filter(v=>v.partPath===part&&v.parent.includes('mc:AlternateContent'))
  .map(({kind,name,parent,position,fingerprint,lexical})=>({kind,name,parent,position,fingerprint,lexical:digest(lexical)}));
const otherPicture=ast=>ast.resourcePaths.find(path=>path.endsWith('.png') && path!==picture(ast,'5').resourceId);
function jump(p,page){
  const action=shape(page,'2').clickAction;
  assert.equal(action.kind,'slide');
  const targets=p.slides.filter(s=>s.partPath===action.target);
  assert.equal(targets.length,1);
  if(action.targetSlideId)assert.equal(action.targetSlideId,targets[0].id);
  return targets[0].id;
}
const owner=(p,page)=>({
  id:page.id,part:page.partPath,notes:page.notes?.partPath,note:page.notes?.text,
  jump:jump(p,page),picture:shape(page,'9').resourceId,
  shapes:page.elements.map(v=>({id:v.id,node:v.meta.nodeId})),
  animations:page.animations.map(t=>({id:t.id,target:t.targetShapeId,node:shape(page,t.targetShapeId).meta.nodeId,trigger:t.trigger})),
});
const graph=p=>({slides:p.slides.map(t=>t.id),sections:p.sections.map(v=>v.slideIds),shows:p.customShows.map(v=>v.slideIds),jump:jump(p,slide(p))});
const pics=a=>['5','6','8'].map(id=>{const s=picture(a,id);return {id,path:s.resourceId,crop:s.crop,bounds:s.bounds}});
export function prepare(test){
  const path=join(fixtures,inputs[test]),raw=readFileSync(path);
  if(!['copy','remove'].includes(test))return raw;
  const s=open(basename(path),raw);
  try{
    assert.ok(s.apply(link(test==='copy'?'257':'259')).changed);
    return s.serialize();
  }finally{s.close()}
}
export function checkState(test,before,after){
  const a=before.presentation,b=after.presentation,left=slide(a),right=slide(b);
  if(test==='alternate'){
    const markers=source(before,left.partPath);
    assert.deepEqual(source(after,right.partPath),markers);
    for(const id of ['5','6'])assert.ok(markers.some(x=>x.parent.includes('mc:Choice')&&x.parent.includes('sp#'+id+'/')));
    assert.ok(markers.some(v=>v.kind==='inactive-compatibility-branch'));
    assert.equal(shape(right,'7').bounds.x,shape(left,'7').bounds.x+127000);
    return {part:left.partPath,markers,prior:shape(left,'7').bounds,next:shape(right,'7').bounds};
  }
  if(test==='copy'){
    const original=owner(a,left),copy=owner(b,b.slides.at(-1));
    assert.equal(b.slides.length,a.slides.length+1);
    assert.equal(original.jump,'257');
    assert.deepEqual(owner(b,right),original);
    assert.ok(original.note&&original.picture&&original.animations.length===2);
    assert.equal(copy.note,original.note);
    assert.equal(copy.jump,original.jump);
    assert.notEqual(copy.id,original.id);
    assert.deepEqual(copy.shapes.map(v=>v.id),original.shapes.map(v=>v.id));
    assert.deepEqual(copy.animations.map(v=>v.target),original.animations.map(v=>v.target));
    for(const item of copy.animations)assert.equal(item.node,'pptx:shape:'+copy.id+':'+item.target);
    assert.ok(copy.shapes.every(v=>!original.shapes.some(old=>old.node===v.node)));
    return {original,copy};
  }
  if(test==='remove'){
    const old=graph(a),current=graph(b),reason=removal(a,slide(a,'259'));
    assert.ok(!reason.allowed);
    for(const key of ['section','customShow','action'])assert.ok(reason.impacts.some(x=>x.source===key));
    assert.equal(old.jump,'259');assert.equal(current.jump,'260');
    const prune=ids=>ids.filter(v=>v!=='259');
    assert.deepEqual(current.slides,prune(old.slides));
    assert.deepEqual(current.sections,old.sections.map(prune));
    assert.deepEqual(current.shows,old.shows.map(prune));
    return {old,reason,current};
  }
  const old=pics(before),now=pics(after);
  assert.equal(old[0].path,old[1].path);
  assert.equal(old[0].path,old[2].path);
  assert.notEqual(now[1].path,old[1].path);
  assert.ok(otherPicture(before));
  assert.deepEqual(now[0],old[0]);assert.deepEqual(now[2],old[2]);
  assert.equal(now[0].crop.left,12.5);
  return {old,now};
}
async function run(test,out){
  const name=inputs[test],raw=prepare(test),filename=basename(name);
  const path=join(out,test+'-input.pptx');
  writeFileSync(path,raw);
  const s=open(filename,readFileSync(path)),a=s.ast(),edit=command(test,a);
  const result={test,name,source:digest(readFileSync(join(fixtures,name))),initial:digest(raw),build,edit,files:[]};
  if(test==='remove'){
    assert.throws(()=>s.apply(deletion),error=>{
      result.blocked=error.message;
      return /Cannot delete PPTX slide 259: .*action 256\/2, 1 blocked/u.test(error.message);
    });
    assert.equal(s.ast(),a);
  }
  const originalIssues=(await s.validateSchema({})).issues;
  if(test==='preserved'){
    assert.equal(originalIssues.length,1);
    assert.equal(originalIssues[0].origin,'inherited');
    assert.match(originalIssues[0].xpath,/pic\[1\].*hlinkClick$/u);
  }else assert.deepEqual(originalIssues,[]);
  const record=s.apply(edit);
  assert.ok(record.changed);
  const b=s.ast();
  result.live=checkState(test,a,b);
  assert.ok(s.undo());assert.equal(s.ast(),a);
  assert.ok(s.redo());assert.equal(s.ast(),b);
  for(const archiveMode of ['incremental','full']){
    const file=test+'-'+archiveMode+'.pptx',saved=s.serialize({archiveMode});
    writeFileSync(join(out,file),saved);
    const cold=open(filename,readFileSync(join(out,file)));
    const proof=checkState(test,a,cold.ast());
    if(test==='copy')assert.notEqual(proof.original.notes,proof.copy.notes);
    if(test==='picture'||test==='preserved'){
      const bytes=unzipSync(saved),src=unzipSync(raw);
      for(const item of proof.old)assert.equal(digest(bytes[item.path]),digest(src[item.path]));
      assert.equal(digest(bytes[proof.now[1].path]),digest(src[otherPicture(a)]));
      assert.notEqual(digest(bytes[proof.now[1].path]),digest(src[proof.old[1].path]));
    }
    const old=digestGroup(raw),fresh=digestGroup(saved);
    const diff=[...new Set([...Object.keys(old),...Object.keys(fresh)])].filter(n=>old[n]!==fresh[n]);
    if(test==='alternate')assert.deepEqual(diff,[proof.part]);
    const schema=await cold.validateSchema({});
    assert.deepEqual(schema.issues,originalIssues);
    assert.equal(schema.invalidParts,test==='preserved'?1:0);
    if(test==='picture'||test==='preserved'){
      const prior=proof.now[0].path;
      const deletion={kind:'presentation.deleteShape',shapeId:'8',slideId:'256'};
      const live=cold.ast();
      assert.ok(cold.apply(deletion).changed);
      assert.ok(cold.undo());assert.equal(cold.ast(),live);
      assert.ok(cold.redo());
      const pruned=join(out,test+'-'+archiveMode+'-retained.pptx');
      writeFileSync(pruned,cold.serialize({archiveMode}));
      const remaining=readFileSync(pruned);
      const again=open(name,remaining);
      const target=picture(again.ast(),'5');
      assert.equal(target.resourceId,prior);
      assert.deepEqual((await again.validateSchema({})).issues,originalIssues);
      assert.equal(picture(again.ast(),'8'),undefined);
      assert.deepEqual(target.crop,proof.old[0].crop);
      assert.equal(digest(again.readPreviewResource(prior).bytes),digest(unzipSync(raw)[prior]));
      proof.lastUse={path:prior,sha:digest(remaining),crop:target.crop,media:digest(again.readPreviewResource(prior).bytes)};
      again.close();
    }
    result.files.push({file,sha:digest(saved),proof,diff,invalid:schema.invalidParts,issues:schema.issues});
    cold.close();
  }
  s.close();
  assert.equal(result.source,digest(readFileSync(join(fixtures,name))));
  writeFileSync(join(out,test+'.json'),JSON.stringify(result,null,2)+'\n');
}
if(import.meta.main){
  const out=resolve(process.argv[2]);mkdirSync(out,{recursive:true});
  for(const test of Object.keys(inputs)){
    try{await run(test,out);console.log(test,'ok')}
    catch(e){process.exitCode=1;console.error(test,e.stack.slice(0,600))}
  }
}
