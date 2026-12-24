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
import { installed, treeLock } from '../document-check.mjs';
import assert from 'node:assert/strict';
import { canvas } from './support/raster.mjs';
import * as files from 'node:fs';
import * as processes from 'node:child_process';
import { join } from 'node:path';
import { read, engine, compile, parse, out, sample, sha, save, setup } from './support/runtime.mjs';

const {createPdf2DocumentSession:open}=await engine('editing/pdfDocumentSession');
const {pdfAffectedPages:affected,pdfChangeLinks:links}=await engine('document/pdfChangeImpact');
const {applyPdfDocumentAstMutation:mutate}=await engine('document/pdfDocumentAst');
const {create} = await installed('growth.document.pdf/dist/format.js');
const build=sha(files.readFileSync(treeLock));
const file='pdf-57-canal-shared-image-occurrences.pdf',pic='picture-57-emerald-plum.png';
const data=sample(file),image=sample(pic);
const driver=create({context:async()=>canvas},files,processes);
const target={product:'standard',version:'2.0',platform:'macos',language:'zh-CN',fonts:'local',purpose:'display'};
const objects=a=>read(a,{scope:'objects'}).items.map(x=>x.item);
const command=(a,operation,values)=>{
  const selected=objects(a)[1];
  return {operation,pageNumber:1,imageName:selected.name,target:selected.editTarget,...values};
};
const place=a=>command(a,'setImagePlacement',{...objects(a)[1].editablePlacement,x:350});
const replace=a=>command(a,'replaceImageOccurrence',{mimeType:'image/png',dataBase64:image.toString('base64'),fit:'contain'});
const crop=a=>command(a,'setImageCrop',{left:.25,right:.25,top:0,bottom:0});
const shot=(id,page,scale,tile)=>driver.project(id,{view:'pdf-display-tile',target,page,scale,tile});
const load=async(id,bytes)=>{
  await driver.open({id,name:file,path:join(out,id+'.pdf'),bytes,history:[],cursor:0,cleanCursor:0});
  return driver.get(id).native;
};
const report={build,file,source:sha(data),pic,image:sha(image),trials:[],files:{}};
const write=(name,bytes)=>{
  files.writeFileSync(join(out,name),bytes);
  report.files[name]=sha(bytes);
};
function closeEnough(rect,expected) {
  assert.ok(isRectangle(rect)&&rect.every((v,i)=>Math.abs(v-expected[i])<.00001),JSON.stringify({rect,expected}));
}
function isRectangle(box){return box?.length===4&&box.every(Number.isFinite)}
for(const scale of [1,2]){
  for(const [purpose,page,x,y,width,hit,diff] of [
    ['old',1,281,144,14,false,true],['new',1,381,144,14,false,true],
    ['other',1,60,144,14,true,false],['clipped',1,253,144,10,true,false],
    ['sample-edge',1,273,144,2,false,false],['page2',2,281,144,14,true,false],
    ['exchange',1,282,145,16,false,true],['retained',1,61,144,13,true,false]
  ]){
    const id=purpose+'-'+scale;
    const exchange=['exchange','retained'].includes(purpose);
    const doc=await load(id,data);
    const frame={x:x*scale,y:y*scale,width:width*scale,height:18*scale};
    const query=()=>shot(id,page,scale,frame);
    const clipped=doc.apply(crop(doc.ast())).affectedPages[0].region;
    closeEnough(clipped.before,[250,180,350,240]);
    closeEnough(clipped.after,[275,180,325,240]);
    const old=await query(),before=sha(old.bytes);
    assert.equal(old.cacheHit,false);
    assert.equal((await query()).cacheHit,true);
    const oldRoot=doc.ast(),edit=exchange?replace(oldRoot):place(oldRoot);
    const predicted=doc.stage(edit);
    assert.equal(doc.ast(),oldRoot);
    const result=doc.apply(edit);
    assert.deepEqual(predicted.affectedPages,result.affectedPages);
    assert.deepEqual(result.affectedPages.map(s=>[s.before,s.after]),[[1,1]]);
    const change=result.affectedPages[0].region;
    assert.equal(change.extent,'image');
    assert.equal(change.paddingPixels,2);
    closeEnough(change.before,[275,180,325,240]);
    if(!exchange)closeEnough(change.after,[375,180,425,240]);
    const current=await query(),after=sha(current.bytes);
    assert.equal(current.cacheHit,hit,id);
    assert.equal(before!==after,diff,id);
    assert.equal(current.revision,result.revision);
    assert.ok(doc.undo());
    assert.equal(sha((await query()).bytes),before);
    assert.ok(doc.redo());
    assert.equal(sha((await query()).bytes),after);
    const compiled=doc.serialize();
    const cold=await load('open-'+id,compiled);
    const reopened=await shot('open-'+id,page,scale,frame);
    assert.equal(reopened.cacheHit,false);
    assert.equal(sha(reopened.bytes),after);
    assert.deepEqual(objects(cold.ast()).map(v=>v.editablePlacement),objects(doc.ast()).map(v=>v.editablePlacement));
    if(scale===1 && ['exchange','old','new'].includes(purpose)){
      write(id+'.pdf',compiled);
      write(id+'-before.png',old.bytes);
      write(id+'-after.png',current.bytes);
    }
    report.trials.push({id,page,scale,frame,change,before,after,reopened:sha(reopened.bytes),cacheHit:current.cacheHit});
  }
}
save('areas',report);
console.log('Verified',report.trials.length,'tile decisions and cold rasters');

const note={operation:'addTextAnnotation',pageNumber:1,text:'Active witness',x:210,y:100,width:20,height:20};
const batch=edit=>({operation:'batch',edits:[edit,note]});
const doc=open(file,data),first=doc.ast();
const result=doc.apply(batch(replace(first)));
const edited=doc.ast();
assert.equal(result.affectedPages.length,1);
assert.equal(result.affectedPages[0].region.extent,'crop');
assert.equal(doc.cursor,1);
const inventory=(root,mode)=>read(root,{scope:'compilation',mode,inventory:true,limit:100});
const plans={incremental:inventory(edited,'incremental'),full:inventory(edited,'full')};
const keys=(list,action)=>list.objects.filter(x=>x.disposition===action).map(x=>x.key).sort();
assert.deepEqual(keys(plans.incremental,'reuse'),[1,2,4,6,7,8].map(n=>n+' 0'));
assert.deepEqual(keys(plans.incremental,'encode'),['10 0','11 0','3 0','5 0','9 0']);
assert.equal(keys(plans.full,'encode').length,11);
assert.deepEqual(read(edited,{scope:'compilation'}).objects.map(x=>x.key).sort(),keys(plans.incremental,'encode'));
assert.ok(doc.undo());assert.equal(doc.ast(),first);
assert.ok(doc.redo());assert.equal(doc.ast(),edited);
const refs=(root,k)=>(root.model.objectReferences.incoming.get(k)??[]).map(v=>[v.fromKey,...v.path]);
assert.deepEqual(refs(edited,'9 0'),[['3 0','Resources','XObject','MokrewImage1']]);
assert.deepEqual(refs(edited,'10 0'),[['3 0','Annots','0']]);
assert.deepEqual(refs(edited,'11 0'),[['10 0','AP','N']]);
const coldKeys=a=>objects(a).map(im=>im.resourceId.split(':').slice(1,3).join(' '));
for(const mode of ['incremental','full']){
  const bytes=compile(edited,{mode});
  const cold=parse(bytes);
  assert.deepEqual(cold.model.objectReferences.unresolved,[]);
  assert.equal(read(cold,{scope:'annotations'}).items.length,1);
  const [a,b,c]=coldKeys(cold);
  assert.equal(a,c);assert.notEqual(a,b);
  if(mode==='incremental'){
    assert.equal(sha(bytes.subarray(0,data.length)),sha(data));
    assert.deepEqual(coldKeys(cold),['7 0','9 0','7 0']);
    assert.equal(sha(bytes),sha(doc.serialize()));
  }
  write(mode+'.pdf',bytes);
}
const ref=objectNumber=>({kind:'ref',objectNumber,generationNumber:0});
const entry=(n,value)=>({ref:ref(n),value});
const value=(root,n)=>root.objectNodes.get(n+' 0').value;
const dict=(root,n,changes)=>({kind:'dict',entries:{...value(root,n).entries,...changes}});
const base=parse(compile(edited));
const old=mutate(base,{objects:[
  entry(3,dict(base,3,{Resources:ref(12),Annots:ref(13),Contents:ref(14)})),
  entry(12,value(base,3).entries.Resources),entry(13,[ref(10)]),entry(14,[ref(5)]),
  entry(15,[ref(3),ref(4)]),entry(2,dict(base,2,{Kids:ref(15)}))]});
const page=old.pages[0].dict.entries;
const transferred=mutate(old,{objects:[
  entry(3,dict(old,3,{Annots:[],Contents:[ref(6)],Resources:old.pages[1].resources})),
  entry(10,dict(old,10,{P:ref(4)})),
  entry(4,dict(old,4,{Annots:page.Annots,Contents:page.Contents,Resources:page.Resources}))]});
const inspect=(a,b,n)=>{
  const changes=[{nodeId:'pdf:object:'+n+':0',kind:'replace-object',objectNumber:n,generationNumber:0}];
  const incoming=links(a,b,changes)[0];
  const pages=(x,y)=>affected(x,y,changes).map(p=>p.after).sort();
  return {n,incoming,old:pages(a,a),current:pages(b,b),both:pages(a,b)};
};
const graph=[12,13,14,5,9,10,11,15,7].map(n=>inspect(old,transferred,n));
for(const v of graph){
  if([7,15].includes(v.n))assert.deepEqual([v.old,v.current],[[1,2],[1,2]],JSON.stringify(v));
  else assert.deepEqual([v.old,v.current],[[1],[2]],JSON.stringify(v));
  assert.deepEqual(v.both,[1,2]);
}
for(const n of [12,13,14]){
  const edge=graph.find(x=>x.n===n).incoming;
  assert.equal(edge.before.incoming[0].ref,'3 0');
  assert.equal(edge.after.incoming[0].ref,'4 0');
}
assert.deepEqual(refs(old,'10 0'),[['13 0','0']]);
assert.deepEqual(refs(old,'3 0').sort(),[['10 0','P'],['15 0','0']]);
assert.deepEqual(refs(old,'7 0').map(x=>x[0]).sort(),['12 0','2 0']);
for(const [label,root] of [['old',old],['transferred',transferred]]){
  const bytes=compile(root),cold=parse(bytes);
  assert.deepEqual(cold.model.objectReferences.unresolved,[]);
  for(const r of graph)assert.deepEqual(refs(cold,r.n+' 0').sort(),refs(root,r.n+' 0').sort());
  write(label+'.pdf',bytes);
}
const isolated=mutate(edited,{objects:[entry(12,{kind:'dict',entries:{Obsolete:true}})]});
const dropped=inventory(isolated,'full');
assert.deepEqual(keys(dropped,'release'),['12 0']);
write('omitted.pdf',compile(isolated,{mode:'full'}));
const signed='comparison-30-certified-first-revision.pdf';
const blocked=inventory(parse(sample(signed)),'full');
assert.ok(blocked.total>0 && !blocked.canCompile && blocked.blockers.some(b=>b.code==='signature'));
assert.equal(keys(blocked,'refuse').length,blocked.total);
assert.throws(()=>compile(parse(sample(signed)),{mode:'full'}),/signature/);
save('graph',{build,file,source:sha(data),signed,signedDigest:sha(sample(signed)),plans,graph,dropped,blocked,files:report.files});
console.log('Checked both graphs, isolated streams, object inventory and blocked output');

await setup(async ctx=>{
  const {id,path}=await ctx.open(file);
  const list=async origin=>{
    const items=[],pages=[];
    let cursor;
    do {
      const collected=(await ctx.tool('document_read',{...origin,pdf:{
        scope:'compilation',inventory:true,limit:4,...(cursor?{cursor}:{})}})).content;
      items.push(...collected.objects);
      pages.push({revision:collected.revision,origin:collected.origin,count:collected.objects.length});
      cursor=collected.nextCursor;
      assert.ok(items.length<=11);
    }while(cursor);
    return {keys:items.map(x=>[x.key,x.disposition]).sort(),pages};
  };
  const baseline=await list({id});
  assert.equal(baseline.keys.length,8);
  assert.ok(baseline.keys.every(x=>x[1]==='reuse'));
  const source=await ctx.tool('document_read',{id,pdf:{scope:'objects',page:1}});
  const selected=source.content.items[1].item;
  const edit=batch({operation:'replaceImageOccurrence',pageNumber:1,imageName:selected.name,target:selected.editTarget,
    mimeType:'image/png',dataBase64:image.toString('base64'),fit:'contain'});
  await ctx.tool('document_edit',{id,revision:source.document.revision,edit});
  const dirty=await list({id});
  assert.deepEqual(dirty.keys,plans.incremental.objects.map(x=>[x.key,x.disposition]).sort());
  assert.deepEqual((await list({path})).keys,baseline.keys);
  await ctx.send('document.command',{id,direction:'undo'});
  assert.deepEqual((await list({id})).keys,baseline.keys);
  await ctx.send('document.command',{id,direction:'redo'});
  assert.deepEqual((await list({id})).keys,dirty.keys);
  await ctx.send('document.save',{id});
  const saved=await list({path});
  assert.equal(saved.keys.length,11);assert.ok(saved.keys.every(x=>x[1]==='reuse'));
  const actual=files.readFileSync(path);
  assert.deepEqual(coldKeys(parse(actual)),['7 0','9 0','7 0']);
  write('agent.pdf',actual);
  save('agent',{build,baseline,dirty,saved,digest:sha(actual)});
});
console.log('Verified paginated Agent AST inventory on active and saved branches');
