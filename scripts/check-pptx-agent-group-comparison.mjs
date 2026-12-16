// Read-only P047 handoff comparison. All projected values are obtained via
// the authorized document_read tool on this exact RunningTree.
// MOKREW_DOCUMENT_TREE=<tree> node scripts/check-pptx-agent-group-comparison.mjs
//   <returned-guest-folder> <external-no-edit.pptx> <new-output-folder> strict
// The baseline option is pinned to 239 and checks a known failure profile.
// Temporary edits are confined to throwaway copies of w2 and m2.
import assert from 'node:assert/strict';
import {createHash} from 'node:crypto';
import {mkdirSync,mkdtempSync,readFileSync,writeFileSync,rmSync} from 'node:fs';
import {join,resolve} from 'node:path';
import {pathToFileURL} from 'node:url';
const [guest,control,output,run]=process.argv.slice(2);
assert(guest&&control&&output&&['baseline','strict'].includes(run));
const area=resolve(output);
mkdirSync(area,{recursive:true});
const tree=resolve(process.env.MOKREW_DOCUMENT_TREE);
const {RunningTree}=await import(pathToFileURL(join(tree,'node_modules/@mokrew/tree/dist/startup.js')));
const sha=b=>createHash('sha256').update(b).digest('hex');
const lock=readFileSync(join(tree,'tree-lock.sha256'),'utf8').trim();
const old='40834a24bd252f8ba4507aad14770d5af582afb301cfc83283a481e4ac721821';
if(run==='baseline')assert.equal(lock,old);
const wanted={
 w2:'0c67e332f5ed34bf305363d9a7eef9c6bf6bc16ded0c76911fd72bada6d1cb7e',
 w1:'6e48d4d3dafaad6e58fc3a527124e1cc887292bcd4f3386fd1980e9d8ca608d7',
 aw2:'6a6ca94394b9918aad739ff8ae8b7e0ae3c41ec201fabb6145b5e9b8f939dcb9',
 m2:'ef945c4fb2ceaa75e5fd31bc7e3e50f82cba86ffe19970c3bfcb4e75d6f3c525',
 control:'90eafda94ec764ef5e4917b17320aa7ca23c6d741fc7921465242715c4987a15',
 o1:'5926637e239d6c09f11b1d9c13028f8354fd8cf3a4e0635fcfe29228fb590723',
 bo1:'e4f93b7ea25c7cb90d096a72897f078aa9de8ec933900d3436106587b01ef0d1',
};
const source=k=>k==='control'?resolve(control):resolve(guest,k+'.pptx');
const state={tree:lock,run,files:wanted,code:sha(readFileSync(new URL(import.meta.url))),observed:{},groups:{},reject:[],reads:0};
const tmp=mkdtempSync(join(area,'host-'));
const home=process.env.MOKREW_DEFAULT_WORKSPACE_DIR;
process.env.MOKREW_DEFAULT_WORKSPACE_DIR=join(tmp,'home');
const dir=join(tmp,'docs');
mkdirSync(dir);
const engine=new RunningTree(join(tmp,'state'));
try{
 const {id:workspace}=await engine.dispatch('workspace.add',{path:dir});
 const sessions={};
 const read=async input=>{
  let r=await engine.dispatch('tool.invoke',{workspace,name:'document_read',input});
  if(r.detailResource)r=JSON.parse(engine.resources.bytes(r.detailResource).toString());
  if(!r.ok)throw new Error(r.text);
  state.reads++;
  return JSON.parse(r.text);
 };
 const view=v=>({mode:v.mode,dirty:v.dirty,revision:v.revision,readSource:v.readSource});
 for(const [k,expected]of Object.entries(wanted)){
  const bytes=readFileSync(source(k)),path=join(dir,k+'.pptx');
  assert.equal(sha(bytes),expected);
  writeFileSync(path,bytes,{flag:'wx'});
  const {id}=await engine.dispatch('document.open',{workspace,path});
  const {document,content}=await read({id,pptx:{scope:'slides'}});
  assert.equal(document.revision,0);
  assert.equal(document.readSource,'live');
  assert.equal(content.pptx.slides.total,3);
  const snapshot=content.snapshot;
  sessions[k]={id,path,snapshot};
  const pages=[];
  for(const page of [1,2,3]){
   const now=await read({id,pptx:{scope:'slide',page,snapshot,limit:100}});
   assert.equal(now.content.snapshot,snapshot);
   const {slide,shapes}=now.content.pptx;
   assert.equal(slide.slideId,String(page+255));
   assert.equal(shapes.total,shapes.items.length);
   const items=[];
   for(const {shapeId,groupPath}of shapes.items){
    const shape=await read({id,pptx:{scope:'shape',slideId:slide.slideId,shapeId,groupPath,detail:true,snapshot}});
    assert.equal(shape.content.snapshot,snapshot);
    const s=shape.content.pptx.shape;
    items.push({id:shapeId,name:s.name,parent:s.groupPath,type:s.type,text:s.text,bounds:s.bounds,rotation:s.rotation,
     position:s.position,creation:s.drawingCreationId,preset:s.geometry?.preset});
   }
   pages.push({id:slide.slideId,items});
  }
  state.observed[k]={snapshot,original:view(document),pages};
 }
 const pairs=[['w2','w1'],['w2','aw2'],['w2','control'],['w2','m2'],['m2','w1'],['w1','aw2'],['w2','w2'],['o1','bo1']];
 for(const [base,current] of pairs){
  for(const [from,to] of base===current?[[base,current]]:[[base,current],[current,base]]){
   const key=from+'->'+to;
   const a=sessions[from],b=sessions[to];
   const out=state.groups[key]={from,to,views:{}};
   const compare=async opts=>{
    const req={scope:'comparison',against:{id:a.id},baselineSnapshot:a.snapshot,snapshot:b.snapshot,limit:100,...opts};
    const {document,baseline,content}=await read({id:b.id,pptx:req});
    assert.deepEqual(view(document),state.observed[to].original);
    assert.deepEqual(view(baseline),state.observed[from].original);
    assert.equal(content.pptx.current.snapshot,b.snapshot);
    assert.equal(content.pptx.baseline.snapshot,a.snapshot);
    assert.equal(content.pptx.scope,'comparison');
    return content.pptx;
   };
   const all=await compare({});
   out.all=all;
   console.log(key,all.differences.total,JSON.stringify(all.counts));
   const slices=[['slide1',{slideId:'256'}],['slide2',{slideId:'257'}],['slide3',{slideId:'258'}],
    ['rectangle',{slideId:'256',shapeId:'5'}],['rectangle6',{slideId:'256',shapeId:'6'}],['parent',{slideId:'258',shapeId:'8'}],
    ['child',{slideId:'258',shapeId:'5'}],['child6',{slideId:'258',shapeId:'6'}],['unstyled',{ignoreStyles:true}]];
   for(const [name,slice]of slices){
    out.views[name]=await compare(slice);
   }
   out.byPage=await compare({page:3});
   const rows=[],windows=[];
   let offset=0;
   do{
    const part=await compare({offset,limit:4});
    const d=part.differences;
    assert.deepEqual(part.counts,all.counts);
    assert.equal(d.offset,offset);
    assert.equal(d.total,all.differences.total);
    assert.equal(d.items.length,Math.min(4,d.total-offset));
    assert.equal(d.nextOffset,d.total>offset+d.items.length?offset+d.items.length:undefined);
    rows.push(...d.items);
    windows.push({offset,count:d.items.length,nextOffset:d.nextOffset,digest:sha(JSON.stringify(d.items))});
    offset=d.nextOffset;
   }while(offset!==undefined);
   assert.deepEqual(rows,all.differences.items);
   out.windows=windows;
   assert.equal(rows.length,all.differences.total);
   assert.equal(rows.length,Object.values(all.counts).reduce((x,y)=>x+y,0));
   assert(rows.every(it=>!it.restore));
  }
 }
 // Snapshot pins, saved/live selectors and out-of-range requests are
 // independent of whether the chosen run is expected to detect the fix.
 state.entrypoints={};
 for(const [from,to] of [['w2','w1'],['w1','w2'],['w2','control'],['control','w2'],['w2','m2'],['m2','w2']]){
  const ref=state.groups[from+'->'+to].all;
  const select=(key,route)=>({[route]:sessions[key][route]});
  const token=(key,route)=>route==='id'?sessions[key].snapshot:'source@'+wanted[key];
  for(const [left,right]of [['id','path'],['path','id'],['path','path']]){
   const snapshot=token(to,right),baselineSnapshot=token(from,left);
   const req={scope:'comparison',snapshot,baselineSnapshot,against:select(from,left),limit:100};
   const {document,baseline,content}=await read({...select(to,right),pptx:req});
   assert.equal(document.readSource,right==='id'?'live':'saved');
   assert.equal(baseline.readSource,left==='id'?'live':'saved');
   const r=content.pptx;
   assert.deepEqual(r.baseline,{snapshot:baselineSnapshot,origin:left});
   assert.deepEqual(r.current,{snapshot,origin:right});
   assert.deepEqual(r.counts,ref.counts);
   assert.deepEqual(r.differences,ref.differences);
   state.entrypoints[from+'-'+left+'->'+to+'-'+right]={document:view(document),baseline:view(baseline),
    current:r.current,against:r.baseline,counts:r.counts,digest:sha(JSON.stringify(r.differences))};
  }
 }
 const original=sessions.w2,current=sessions.w1;
 const pinned={scope:'comparison',against:{id:original.id},snapshot:current.snapshot,baselineSnapshot:original.snapshot,limit:4};
 for(const [label,options,re]of [
  ['no-current',{offset:4,snapshot:undefined},/快照/],
  ['no-baseline',{offset:4,baselineSnapshot:undefined},/快照/],
  ['wrong-current',{snapshot:original.snapshot},/快照/],
  ['wrong-baseline',{baselineSnapshot:current.snapshot},/快照/],
  ['negative-offset',{offset:-1},/分页|offset/],
  ['zero-limit',{limit:0},/分页|limit/],
  ['excess-limit',{limit:101},/分页|limit/],
  ['missing-document',{against:{id:'missing-p047-peer'}},/文档|未找到|不存在/],
 ]){
  let error;
  try{await read({id:current.id,pptx:{...pinned,...options}});}catch(e){error=String(e.message);}
  assert(error,label);
  assert.match(error,re,label);
  state.reject.push({label,error});
 }
 const total=state.groups['w2->w1'].all.differences.total;
 const end=(await read({id:current.id,pptx:{...pinned,offset:total}})).content.pptx;
 assert.equal(end.differences.total,total);
 assert.equal(end.differences.nextOffset,undefined);
 assert.deepEqual(end.differences.items,[]);
 state.end=end.differences;
 // Additional temporary copies only. Both live inputs in the first
 // control have identical empty rectangle boxes, while swapped objects
 // retain their own native identifiers and names in the second control.
 state.ambiguous={};
 const editDuplicate=async(k,label,swap=false,rename=false)=>{
  const path=join(dir,label+'.pptx');
  writeFileSync(path,readFileSync(source(k)),{flag:'wx'});
  const {id}=await engine.dispatch('document.open',{workspace,path});
  const shape=async shapeId=>(await read({id,pptx:{scope:'shape',slideId:'256',shapeId,detail:true}})).content.pptx.shape;
  const left=await shape('5'),right=await shape('6');
  assert.notDeepEqual(left.bounds,right.bounds);
  const set=(shapeId,bounds)=>({kind:'presentation.setShapeTransform',slideId:'256',shapeId,bounds});
  const first=set('5',right.bounds);
  const command=rename?{kind:'presentation.setShapeName',slideId:'256',shapeId:'5',name:'P047 independent lower rectangle'}:
   swap?{kind:'document.batch',commands:[first,set('6',left.bounds)]}:first;
  const edit=async dryRun=>{
   let r=await engine.dispatch('tool.invoke',{workspace,name:'document_edit',input:{id,revision:0,enterEdit:true,dryRun,command}});
   if(r.detailResource)r=JSON.parse(engine.resources.bytes(r.detailResource).toString());
   assert(r.ok,r.text);
   return JSON.parse(r.text);
  };
  const {preflight}=await edit(true);
  assert(preflight.valid&&preflight.wouldChange);
  const {receipt}=await edit(false);
  assert(receipt.changed&&receipt.revision===1);
  assert.deepEqual(preflight.changedNodeIds,receipt.changedNodeIds);
  const after5=await shape('5'),after6=await shape('6');
  assert.deepEqual(after5.bounds,rename?left.bounds:right.bounds);
  assert.deepEqual(after6.bounds,swap?left.bounds:right.bounds);
  assert.equal(after5.name,rename?command.name:left.name); assert.equal(after6.name,right.name);
  const {content,document}=await read({id,pptx:{scope:'slides'}});
  assert.equal(document.dirty,true);
  assert.equal(document.revision,1);
  return {k,id,path,snapshot:content.snapshot,check:{command,preflight,receipt,live:view(document),rectangles:[after5,after6]}};
 };
 const tied1=await editDuplicate('w2','overlap1');
 const tied2=await editDuplicate('m2','overlap2');
 const swapped=await editDuplicate('m2','exchanged',true);
 for(const [label,one,two]of [['coincident',tied1,tied2],['swapped',sessions.w2,swapped]]){
  const report=state.ambiguous[label]={one:one.check,two:two.check,sides:[]};
  for(const [a,b]of [[one,two],[two,one]]){
   const out=await read({id:b.id,pptx:{scope:'comparison',against:{id:a.id},snapshot:b.snapshot,baselineSnapshot:a.snapshot,slideId:'256',limit:100}});
   const result=out.content.pptx;
   assert.deepEqual(result.counts,{'shape-ambiguous':1});
   const [diff]=result.differences.items;
   assert.equal(diff.requiresConfirmation,true);
   assert.deepEqual(diff.before,['5','6']);
   assert.deepEqual(diff.after,['5','6']);
   assert(!diff.restore);
   report.sides.push(result);
  }
 }
 // Conversely, a name change alone does not make the two rectangles
 // indeterminate when both positions are still unique and unchanged.
 const renamed=await editDuplicate('m2','renamed',false,true);
 state.renamed={check:renamed.check,sides:[]};
 for(const [a,b]of [[sessions.w2,renamed],[renamed,sessions.w2]]){
  const out=await read({id:b.id,pptx:{scope:'comparison',against:{id:a.id},snapshot:b.snapshot,baselineSnapshot:a.snapshot,slideId:'256',limit:100}});
  state.renamed.sides.push(out.content.pptx);
 }
 for(const {k,id,path,check,snapshot}of [tied1,tied2,swapped,renamed]){
  const final=await read({id,pptx:{scope:'slides',snapshot}});
  assert.deepEqual(view(final.document),check.live);
  assert.equal(final.content.snapshot,snapshot);
  await engine.dispatch('document.discard',{id});
  assert.equal(sha(readFileSync(path)),wanted[k]);
 }
 for(const [k,{id,path,snapshot}]of Object.entries(sessions)){
  const {document,content}=await read({id,pptx:{scope:'slides',snapshot}});
  assert.equal(content.snapshot,snapshot);
  assert.deepEqual(view(document),state.observed[k].original);
  state.observed[k].final=view(document);
  await engine.dispatch('document.discard',{id});
  assert.equal(sha(readFileSync(path)),wanted[k]);
  assert.equal(sha(readFileSync(source(k))),wanted[k]);
  state.observed[k].unchanged=true;
 }
 validate(state);
 writeFileSync(join(area,'evidence.json'),JSON.stringify(state,null,2)+'\n',{flag:'wx'});
} catch(e){
 writeFileSync(join(area,'interrupted.json'),JSON.stringify({...state,error:e.message},null,2)+'\n',{flag:'wx'});
 throw e;
} finally{
 await engine.close();
 if(home===undefined)delete process.env.MOKREW_DEFAULT_WORKSPACE_DIR;
 else process.env.MOKREW_DEFAULT_WORKSPACE_DIR=home;
 rmSync(tmp,{recursive:true,force:true});
}

// Validate both the observed before-build defect profile and the intended
// result. The baseline profile is a reproduction, never a passing product.
function validate(log){
 const fixed=log.run==='strict';
 assert.deepEqual(Object.keys(log.groups).length,15);
 assert.equal(log.reject.length,8);
 assert.equal(Object.keys(log.entrypoints).length,18);
 const shape=(key,page,id)=>log.observed[key].pages[page-1].items.find(s=>s.id===id);
 for(const [k,doc]of Object.entries(log.observed)){
  assert.deepEqual(doc.original,{mode:'read',dirty:false,revision:0,readSource:'live'});
  assert.deepEqual(doc.final,doc.original);
  assert.equal(doc.unchanged,true);
  const rects=['5','6'].map(id=>shape(k,1,id));
  assert(rects.every(v=>v.preset==='rect'&&v.text===''));
  assert.notDeepEqual(rects[0].bounds,rects[1].bounds);
  for(const r of rects)assert.deepEqual(r.bounds,shape('w2',1,r.id).bounds);
 }
 for(const [i,r]of log.renamed.sides.entries()){
  const [change]=r.differences.items;
  assert.equal(r.differences.total,1);
  assert(!change.restore);
  if(fixed){
   assert.equal(change.kind,'object');
   assert.equal(change.field,'name');
   assert.equal(change.basis,'content-and-position');
   assert.equal(change.shapeId,'5');
   assert.equal(change.previousShapeId,'5');
   const names=[shape('w2',1,'5').name,log.renamed.check.command.name];
   assert.deepEqual([change.before,change.after],i?names.reverse():names);
  }else{
   assert.equal(change.kind,'shape-ambiguous');
   assert.equal(change.requiresConfirmation,true);
  }
 }
 const hasExternal=new Set(['w1','aw2','control','bo1']);
 const count=rows=>rows.reduce((s,r)=>{s[r.kind]=(s[r.kind]??0)+1;return s;},{});
 // Parent IDs are an explicit match hint when slideId is supplied. For a
 // child permutation this differs from an inferred slide matched by frame.
 const norm=({slideBasis,...fields})=>fields;
 // Subtracting the no-edit control must reproduce the authored part of
 // both External saves, including its direction, position and numeric units.
 for(const reverse of [false,true]){
  const differences=(l,r)=>log.groups[reverse?r+'->'+l:l+'->'+r].all.differences.items;
  const control=differences('w2','control');
  const authored=differences('w2','m2').filter(v=>v.kind==='transform');
  assert.deepEqual(differences('m2','w1'),control);
  for(const other of ['w1','aw2']){
   const observed=differences('w2',other);
   assert.deepEqual(observed.filter(v=>v.kind!=='transform'),control);
   assert.deepEqual(observed.filter(v=>v.kind==='transform'),authored);
  }
 }
 const reports={};
 const checkRange=(scope,rows,name)=>{
  assert.equal(scope.differences.total,rows.length,name);
  assert.deepEqual(scope.counts,count(rows),name);
  assert.deepEqual(scope.differences.items.map(norm),rows.map(norm),name);
  assert(!scope.differences.items.some(i=>i.restore),name);
 };
 for(const [label,{from,to,all,views,byPage}]of Object.entries(log.groups)){
  const rows=all.differences.items;
  const external=hasExternal.has(from)!==hasExternal.has(to);
  const flip=hasExternal.has(from);
  const externalValues=(a,b)=>flip?[b,a]:[a,b];
  const rotations=[from,to].map(k=>shape(k,3,'8').rotation);
  const switched=shape(from,3,'5').position!==shape(to,3,'5').position;
  const expected={};
  if(external)Object.assign(expected,{inheritance:3,extension:fixed?35:20,...(fixed?{presentation:2}:{})});
  if(rotations[0]!==rotations[1])expected.transform=1;
  if(switched)expected['shape-moved']=1;
  if(!fixed&&from!==to)expected['shape-ambiguous']=1;
  assert.deepEqual(all.counts,expected,label);
  assert(!rows.some(i=>i.restore),label);
  assert.deepEqual(all.counts,count(rows));
  for(const i of rows){
   if(i.kind==='shape-ambiguous'){
    assert.equal(i.slideId,'256');assert.equal(i.requiresConfirmation,true);
    assert.deepEqual(i.before,['5','6']);assert.deepEqual(i.after,['5','6']);
   }
   if(i.kind==='transform'){
    assert.equal(i.slideId,'258');assert.equal(i.shapeId,'8');
    assert.equal(i.previousShapeId,'8');
    assert.deepEqual(i.before.bounds,i.after.bounds);
    assert.deepEqual(i.before.bounds,shape(from,3,'8').bounds);
    assert.deepEqual([i.before.rotation,i.after.rotation],rotations);
    assert.deepEqual({...i.before,rotation:i.after.rotation},i.after);
   }
   if(i.kind==='shape-moved'){
    assert.equal(i.slideId,'258');
    assert.deepEqual(i.groupPath,['8']);
    assert.equal(i.shapeId,i.previousShapeId);
    assert.equal(i.before,shape(from,3,i.shapeId).position);
    assert.equal(i.after,shape(to,3,i.shapeId).position);
    const sequence=k=>log.observed[k].pages[2].items.filter(x=>x.parent[0]==='8').map(x=>x.id);
    const order=sequence(from);
    const [moved]=order.splice(i.before,1);
    assert.equal(moved,i.shapeId);
    order.splice(i.after,0,moved);
    assert.deepEqual(order,sequence(to));
   }
   if(i.kind==='inheritance'){
    assert.deepEqual([i.before.theme,i.after.theme],externalValues('ppt/slideMasters/theme/theme2.xml','ppt/theme/theme1.xml'));
    assert.equal(i.before.master,i.after.master);
    assert.equal(i.before.layout,i.after.layout);
   }
  }
  const extensions=rows.filter(i=>i.kind==='extension');
  if(external&&fixed){
   const fields=rows.filter(i=>i.kind==='presentation');
   assert.deepEqual(fields.map(f=>f.field).sort(),['chartTrackingRefBased','defaultImageDpi']);
   for(const i of fields){
    assert.equal(i.partPath,'ppt/presProps.xml');
    assert.equal(i.hostKind,'presentationProperties');
    assert.deepEqual([i.before,i.after],i.field==='chartTrackingRefBased'?externalValues(true,null):externalValues(32767,220));
   }
   const pieces=(host,name)=>extensions.filter(v=>v.hostKind===host&&v.name===name);
   const native=pieces('slide','a16:creationId'),master=pieces('layout','a16:creationId');
   const pages=pieces('slide','p14:creationId'),family=pieces('theme','thm15:themeFamily');
   assert.deepEqual([native.length,master.length,pages.length,family.length],[20,10,3,2]);
   assert.equal(extensions.filter(v=>typeof v.partPath==='string').length,35);
   assert.equal(new Set(native.map(x=>x.slideId+'/'+x.shapeId)).size,20);
   assert.equal(new Set(pages.map(x=>x.slideId)).size,3);
   for(const i of [...native,...pages]){
    assert(['256','257','258'].includes(i.slideId));
    assert.equal(i.partPath,'ppt/slides/slide'+(Number(i.slideId)-255)+'.xml');
   }
   for(const i of native)assert(shape(flip?to:from,Number(i.slideId)-255,i.shapeId).creation);
   for(const i of pages)assert.equal(i.field,'creationId');
   assert(master.every(i=>i.partPath.startsWith('ppt/slideLayouts/')&&!i.slideId&&i.hostShapeId&&!i.shapeId));
   assert.equal(new Set(master.map(i=>i.partPath+'/'+i.hostShapeId)).size,10);
   assert(family.every(i=>i.field==='family'&&!i.slideId&&!i.shapeId));
   assert.equal(new Set(family.map(i=>i.partPath)).size,2);
   for(const i of [...native,...master,...family]){
    const digest=(i.before??i.after);
    assert.match(digest,/^[a-f0-9]{64}$/u);
   }
   for(const i of [...native,...master,...pages]){
    assert.equal(flip?i.before:i.after,null);
    assert.notEqual(flip?i.after:i.before,null);
   }
   for(const i of family){
    assert.equal(flip?i.after:i.before,null);
    assert.notEqual(flip?i.before:i.after,null);
   }
   assert.equal([...fields,...extensions].filter(x=>(flip?x.before:x.after)===null).length,34);
  }
  for(const idx of [1,2,3]){
   const sid=String(idx+255);
   const items=rows.filter(r=>r.slideId===sid);
   checkRange(views['slide'+idx],items,label+' slide '+idx);
   if(idx===3)checkRange(byPage,items,label+' page');
  }
  for(const [name,sid,id]of [['rectangle','256','5'],['rectangle6','256','6'],['parent','258','8'],
     ['child','258','5'],['child6','258','6']]){
   const items=rows.filter(r=>r.slideId===sid&&r.shapeId===id);
   checkRange(views[name],items,label+' '+name);
  }
  checkRange(views.unstyled,rows.filter(r=>r.kind!=='inheritance'),label+' ignoreStyles');
  // Every non-order difference reverses its exact value and location.
  // Either child alone is a minimal witness for a reversed two-item list.
  const reverse=log.groups[to+'->'+from].all.differences.items;
  const sorted=items=>items.map(i=>JSON.stringify(i)).sort();
  assert.deepEqual(sorted(rows.filter(r=>r.kind!=='shape-moved').map(i=>({...i,before:i.after,after:i.before}))),
    sorted(reverse.filter(r=>r.kind!=='shape-moved')),label+' symmetric');
  reports[label]={total:rows.length,counts:all.counts,pages:[1,2,3].map(n=>views['slide'+n].differences.total),
    pageWindows:log.groups[label].windows.length,scoped5:views.child.counts,scoped6:views.child6.counts};
 }
 log.report={status:fixed?'verified':'reproduced-incomplete-comparison',directions:reports};
}

