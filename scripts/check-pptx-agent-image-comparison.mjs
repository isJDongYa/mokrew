// Read-only checks for P072 retained, replaced and lost image sources. Usage:
// MOKREW_DOCUMENT_TREE=<tree> node scripts/check-pptx-agent-image-comparison.mjs
//   <P072-original.pptx> <P072-no-edit.pptx> <new-output-dir> strict
import assert from 'node:assert/strict';
import {createHash} from 'node:crypto';
import {mkdirSync,mkdtempSync,readFileSync,writeFileSync,rmSync} from 'node:fs';
import {join,resolve} from 'node:path';
import {pathToFileURL} from 'node:url';
const [input,resaved,output,profile]=process.argv.slice(2);
assert(input&&resaved&&output&&['baseline','strict'].includes(profile));
const folder=resolve(output),tree=resolve(process.env.MOKREW_DOCUMENT_TREE);
mkdirSync(folder,{recursive:true});
const {RunningTree}=await import(pathToFileURL(join(tree,'node_modules/@mokrew/tree/dist/startup.js')));
const sha=value=>createHash('sha256').update(value).digest('hex');
const lock=readFileSync(join(tree,'tree-lock.sha256'),'utf8').trim();
const source={input,resaved};
const pins={
 input:'19ad0dab3fe06ffd20ff1f77c58da259774f36ee7339d3cc806dbcd337406c8a',
 resaved:'04f87078cd86b14c1fcd43bbf3211ee7d9d34d68c19c6b0fa1a95e73b5ec871b',
};
const log={profile,tree:lock,script:sha(readFileSync(new URL(import.meta.url))),pins,docs:{},directions:{},reads:0};
if(profile==='baseline')assert.equal(lock,'c18a372bbb5bddec46e4aa33aa320098643f06b25de927bd1d7189dbd4b2b094');
const home=process.env.MOKREW_DEFAULT_WORKSPACE_DIR;
const tmp=mkdtempSync(join(folder,'host-')),dir=join(tmp,'workspace');
mkdirSync(dir);
process.env.MOKREW_DEFAULT_WORKSPACE_DIR=join(tmp,'home');
const host=new RunningTree(join(tmp,'state'));
const state=d=>({mode:d.mode,dirty:d.dirty,revision:d.revision,readSource:d.readSource});
const readOnly={mode:'read',dirty:false,revision:0,readSource:'live'};
try{
 const {id:workspace}=await host.dispatch('workspace.add',{path:dir});
 const read=async input=>{
  let reply=await host.dispatch('tool.invoke',{workspace,name:'document_read',input});
  if(reply.detailResource)reply=JSON.parse(host.resources.bytes(reply.detailResource).toString());
  if(!reply.ok)throw new Error(reply.text);
  log.reads++;
  const r=JSON.parse(reply.text);
  // No raw link or query data may enter evidence or error output.
  // The normal picture link is a readable target. Record only a local digest
  // of those fields. Never transform the external SVG field before checking it.
  for(const item of r.content.pptx?.differences?.items??[]){
   if(item.kind!=='link')continue;
   for(const side of ['before','after']){
    const value=item[side];
    if(item.field==='pictureSources.vectorLink'){
     if(value!==null&&(Object.keys(value).join()!=='sha256'||!/^[a-f0-9]{64}$/u.test(value.sha256)))
       throw new Error('external vector comparison must return only a digest');
    }else{
     if(item.slideId!=='256'||!['8','11'].includes(item.shapeId)||!['externalSource','pictureSources.link'].includes(item.field)||typeof value!=='string')
       throw new Error('unexpected regular link projection');
     item[side]={redactedByVerifier:true,type:'string',length:value.length,sha256:sha(value)};
     log.ordinaryLinkFieldsProtected=(log.ordinaryLinkFieldsProtected??0)+1;
    }
   }
  }
  if(/(?:https?:|ftp:|mailto:|file:|[?&][^=" ]+=)/iu.test(JSON.stringify(r.content)))
    throw new Error('unexpected URI in recorded content');
  return r;
 };
 const docs={};
 for(const [key,file]of Object.entries(source)){
  const b=readFileSync(file),path=join(dir,key+'.pptx');
  assert.equal(sha(b),pins[key]);
  writeFileSync(path,b,{flag:'wx'});
  const {id}=await host.dispatch('document.open',{workspace,path});
  const {document,content}=await read({id,pptx:{scope:'slides',limit:100}});
  assert.deepEqual(state(document),readOnly);
  const {snapshot,pptx}=content;
  docs[key]={path,id,snapshot};
  const info=log.docs[key]={first:state(document),snapshot,pages:[]};
  const n=pptx.slides.total;
  assert.equal(n,2);
  for(let page=1;page<=n;page++){
   const r=await read({id,pptx:{scope:'slide',snapshot,page,limit:100}});
   assert.deepEqual(state(r.document),readOnly);
   assert.equal(r.content.snapshot,snapshot);
   const {shapes,slide}=r.content.pptx;
   assert.equal(shapes.items.length,shapes.total);
   info.pages.push({slideId:slide.slideId,page,shapes:shapes.items.map(s=>({id:s.shapeId,group:s.groupPath,type:s.type,name:s.name,bounds:s.bounds}))});
  }
 }
 for(const [from,to]of [['input','resaved'],['resaved','input']]){
  const a=docs[from],b=docs[to],key=from+'->'+to;
  const audit=log.directions[key]={pages:[],ids:[]};
  const query=async(opts={},top={})=>{
   const r=await read({id:b.id,...top,pptx:{scope:'comparison',against:{id:a.id},
    snapshot:b.snapshot,baselineSnapshot:a.snapshot,limit:100,...opts}});
   assert.deepEqual(state(r.document),readOnly);
   assert.deepEqual(state(r.baseline),readOnly);
   assert.equal(r.content.snapshot,b.snapshot);
   const t=r.content.pptx;
   assert.equal(t.current.snapshot,b.snapshot);
   assert.equal(t.baseline.snapshot,a.snapshot);
   assert(t.differences.items.every(x=>!x.restore));
   return t;
  };
  const all=audit.all=await query();
  audit.noStyle=await query({ignoreStyles:true});
  const collected=[];
  audit.windows=[];
  let position=0;
  do{
   const t=await query({limit:5,offset:position});
   assert.deepEqual(t.counts,all.counts);
   const {items,total,nextOffset,offset}=t.differences;
   assert.equal(offset,position);
   assert.equal(items.length,Math.min(5,total-offset));
   assert.equal(nextOffset,offset+items.length<total?offset+items.length:undefined);
   collected.push(...items);
   audit.windows.push({offset,count:items.length,nextOffset});
   position=nextOffset;
  }while(position!==undefined);
  assert.deepEqual(collected,all.differences.items);
  assert.equal(all.differences.items.length,all.differences.total);
  const objects=new Map();
  for(const doc of [log.docs[from],log.docs[to]])for(const {slideId,shapes}of doc.pages)for(const s of shapes){
   if(!objects.has(s.id))objects.set(s.id,new Set());
   objects.get(s.id).add(slideId);
  }
  for(const {page,slideId}of log.docs[to].pages){
   const selected=await query({page});
   const pageQuery=await query({}, {page});
   const idQuery=await query({slideId});
   const rows=[];
   const windows=[];
   let offset=0;
   do{
    const part=await query({page,offset,limit:3});
    assert.deepEqual(part.counts,selected.counts);
    const {items,total,nextOffset}=part.differences;
    assert.equal(part.differences.offset,offset);
    assert.equal(total,selected.differences.total);
    assert.equal(items.length,Math.min(3,total-offset));
    assert.equal(nextOffset,offset+items.length<total?offset+items.length:undefined);
    windows.push({offset,count:items.length,nextOffset,digest:sha(JSON.stringify(items))});
    rows.push(...items);
    offset=nextOffset;
   }while(offset!==undefined);
   assert.deepEqual(rows,selected.differences.items);
   audit.pages.push({page,slideId,selected,pageQuery,idQuery,windows});
  }
  for(const [shapeId,owners]of [...objects,['9999999',new Set()]]){
   const result={shapeId,owners:[...owners],explicit:[]};
   audit.ids.push(result);
   for(const slideId of owners){
    const page=log.docs[to].pages.find(p=>p.slideId===slideId)?.page;
    assert(page);
    result.explicit.push({slideId,page,byPage:await query({page,shapeId}),byId:await query({slideId,shapeId})});
   }
   try{result.bare=await query({shapeId});}
   catch(e){
    if(!/^(多个幻灯片使用同一对象 ID，请指定页码或幻灯片 ID。|两份演示文稿中都未找到此对象，请重新选择。)$/u.test(e.message))throw new Error('unexpected read failure');
    result.error=e.message;
   }
  }
  console.log(key,all.counts,audit.pages.map(p=>p.selected.differences.total),
   audit.ids.map(r=>[r.shapeId,r.owners.length,r.error?'rejected':r.bare.differences.total].join(':')).join(' '));
 }
 for(const [key,{id,path,snapshot}]of Object.entries(docs)){
  const {document,content}=await read({id,pptx:{scope:'slides',snapshot}});
  const info=log.docs[key];
  info.last=state(document);
  assert.deepEqual(info.first,info.last);
  assert.equal(content.snapshot,snapshot);
  await host.dispatch('document.discard',{id});
  assert.equal(sha(readFileSync(source[key])),pins[key]);
  assert.deepEqual(readFileSync(source[key]),readFileSync(path));
  info.noFileChange=true;
 }
 checkImages(log);
 writeFileSync(join(folder,'evidence.json'),JSON.stringify(log,null,2)+'\n',{flag:'wx'});
} catch(e){
 writeFileSync(join(folder,'interrupted.json'),JSON.stringify({...log,error:e.message},null,2)+'\n',{flag:'wx'});
 throw e;
} finally{
 await host.close();
 if(home===undefined)delete process.env.MOKREW_DEFAULT_WORKSPACE_DIR;
 else process.env.MOKREW_DEFAULT_WORKSPACE_DIR=home;
 rmSync(tmp,{recursive:true,force:true});
}

// Match the published sample against its known local resource hashes. Do not
// read relationships or bytes from either source in order to choose a command.
function checkImages(log){
 const fixed=log.profile==='strict';
 const object=(doc,page,id)=>log.docs[doc].pages[page-1].shapes.find(v=>v.id===id);
 const origins=['input','resaved'];
 const fallback='402a37bca4b267ad2e45e5bc9059e81bc7e23528276a61c91b0a30df65717256';
 const svg='6e6c796d8613dc23f317294e4ec76fd1bf020e42bbdd2319e155af307bc131f8';
 const png6='8d21281f3153e54adfea8d12844242d5cf0aa11af76137fd90adbc9f505dd029';
 const ext='9d0daae7dd7be79bae981eecdabe76b9136047ebf92e8a850aa9fedf51c712f9';
 for(const id of ['8','11']){
  const [a,b]=origins.map(key=>object(key,2,id));
  assert.equal(a.type,'image');
  assert.deepEqual(a,b);
 }
 assert.notDeepEqual(object('input',2,'8').bounds,object('input',2,'11').bounds);
 const file=(name,sha256)=>({resource:'ppt/media/'+name,sha256});
 const oldFallback=file('route-fallback.png',fallback);
 const oldVector=file('route-original.svg',svg),newVector=file('image2.svg',svg);
 const sourceChange=(name,path,digest)=>[file(name,digest),file(path,digest)];
 const report=log.checks={profile:fixed?'identified':'reproduced-missing-pictures',summary:{}};
 for(const [key,d]of Object.entries(log.directions)){
  const reverse=key==='resaved->input';
  const first=reverse?'resaved':'input';
  const pairs=(before,after)=>reverse?[after,before]:[before,after];
  const rows=d.all.differences.items;
  const expected=fixed?{'resource-path':5,'resource-content':3,link:5}:
   {'resource-path':4,'resource-content':1,link:4,'shape-ambiguous':2};
  assert.deepEqual(d.all.counts,{presentation:2,extension:39,inheritance:2,...expected});
  assert.deepEqual(d.noStyle.differences.items,rows.filter(x=>x.kind!=='inheritance'));
  // The edited second slide has a different structural fingerprint. A
  // deck-wide read infers it by frame, whereas a selected read explicitly
  // matches its stable ID. Check each provenance value, including direction.
  const explicit=r=>{
   if(r.slideId!=='257'||r.slideBasis===undefined)return r;
   assert.equal(r.slideBasis,'structure-and-position');
   return {...r,slideBasis:'selected-slide-id'};
  };
  for(const p of d.pages){
   assert.deepEqual(p.selected,p.pageQuery);
   assert.deepEqual(p.selected,p.idQuery);
   assert.deepEqual(p.selected.differences.items,rows.filter(x=>x.slideId===p.slideId).map(explicit));
  }
  for(const i of d.ids){
   for(const {slideId,byPage,byId}of i.explicit){
    assert.deepEqual(byPage,byId);
    const subset=byId.differences.items;
    assert(subset.every(r=>r.slideId===slideId&&r.shapeId===i.shapeId));
    const expected=rows.filter(r=>r.slideId===slideId&&r.shapeId===i.shapeId).map(explicit);
    assert.deepEqual(subset.filter(r=>r.kind!=='shape-ambiguous'),expected);
    if(!fixed&&slideId==='257'&&['8','11'].includes(i.shapeId)){
     assert.equal(byId.counts['shape-ambiguous'],2);
     for(const item of subset.filter(x=>x.kind==='shape-ambiguous')){
      assert.deepEqual([...item.before,...item.after],[i.shapeId]);
     }
    }else assert.deepEqual(subset,expected);
   }
   if(!i.owners.length)assert.match(i.error,/两份演示文稿中都未找到此对象/u);
   else if(i.owners.length>1)assert.match(i.error,/多个幻灯片使用同一对象 ID，请指定页码或幻灯片 ID/u);
   else assert.deepEqual(i.bare,i.explicit[0].byId);
  }
  const one=(page,id,field,kind)=>{
   const xs=rows.filter(x=>x.slideId===String(255+page)&&x.shapeId===id&&x.field===field);
   assert.equal(xs.length,1,field);
   const [r]=xs;
   assert.equal(r.kind,kind);
   assert.equal(r.previousShapeId,id);
   assert.deepEqual(r.groupPath,[]);
   if(fixed)assert.equal(r.basis,'named-picture-and-position');
   return r;
  };
  const resource=(page,id,field,kind,before,after,roles)=>{
   const r=one(page,id,field,kind);
   assert.deepEqual([r.before,r.after],pairs(before,after));
   if(roles&&fixed)assert.deepEqual([r.beforeIsFallback,r.afterIsFallback],pairs(...roles));
   else assert(!('beforeIsFallback'in r||'afterIsFallback'in r));
  };
  resource(1,'5','resourceId','resource-path',oldFallback,file('image1.png',fallback),[true,true]);
  resource(1,'5','vector','resource-path',oldVector,newVector);
  resource(1,'8','resourceId','resource-path',...sourceChange('supplier-preview.png','image3.png','1d900e42737cc4bba22f2a6911c1a5d8918e1a662832f54a104dbb9b21fe37eb'));
  resource(2,'5','resourceId','resource-path',...sourceChange('rendition.png','image4.png','15bb071fdf2827d8f248f97901430d7e85c1f526d655ad69eafe37cbeecf2320'));
  resource(2,'5','original','resource-content',file('photo-source.png','01f9217f9a45a44d74fb5712af0b5e73cf3bb1664b6dd484bf7e8bc6300c4a7f'),null);
  // Existing regular-link contracts are readable by the authorized caller.
  // These four fields were replaced with hashes in the verifier before any
  // recording. Only the external vector target must be hashed by the product.
  for(const id of ['8','11']){
   const direct=one(1,id,'externalSource','link');
   const ref=one(1,id,'pictureSources.link','link');
   for(const side of ['before','after']){
    assert.deepEqual(direct[side],ref[side]);
    assert.equal(direct[side].redactedByVerifier,true);
    assert.equal(direct[side].type,'string');
    assert.match(direct[side].sha256,/^[0-9a-f]{64}$/u);
   }
  }
  if(fixed){
   resource(2,'8','vector','resource-path',oldVector,newVector);
   resource(2,'8','resourceId','resource-content',oldFallback,file('image6.png',png6),[true,true]);
   resource(2,'11','resourceId','resource-content',oldFallback,null,[true,false]);
   const v=one(2,'11','pictureSources.vectorLink','link');
   assert.deepEqual([v.before,v.after],pairs({sha256:ext},null));
   assert.deepEqual(Object.keys(v.before??v.after),['sha256']);
   assert(!rows.some(x=>x.kind.endsWith('-ambiguous')));
  }else{
   const missing=rows.filter(v=>v.kind==='shape-ambiguous');
   assert.equal(missing.length,2);
   for(const r of missing){
    assert.equal(r.slideId,'257');
    assert.deepEqual([...r.before,...r.after],['8','11']);
    assert(r.requiresConfirmation);
   }
   assert(!rows.some(r=>r.field==='pictureSources.vectorLink'));
  }
  const summary=report.summary[key]={total:rows.length,pages:d.pages.map(p=>p.selected.differences.total),
   fullWindows:d.windows.length,byPageWindows:d.pages.map(p=>p.windows.length),from:first};
  assert.deepEqual(summary.pages,fixed?[22,20]:[22,18]);
 }
 const relevant=items=>items.filter(d=>d.kind==='link'||d.kind.startsWith('resource-'));
 const left=relevant(log.directions['input->resaved'].all.differences.items);
 const right=relevant(log.directions['resaved->input'].all.differences.items);
 for(const x of left){
  const next=right.find(y=>x.slideId===y.slideId&&x.shapeId===y.shapeId&&x.field===y.field);
  assert.equal(x.kind,next.kind);
  assert.deepEqual(x.before,next.after);
  assert.deepEqual(x.after,next.before);
 }
}

