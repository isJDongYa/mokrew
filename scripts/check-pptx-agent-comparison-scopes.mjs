// Read-only checks for cross-presentation page and object scopes. Usage:
// MOKREW_DOCUMENT_TREE=<tree> node scripts/check-pptx-agent-comparison-scopes.mjs
//   <guest-return-dir> <P089-original.pptx> <P089-no-edit.pptx> <new-output-dir> strict
import assert from 'node:assert/strict';
import {createHash} from 'node:crypto';
import {mkdirSync,mkdtempSync,readFileSync,writeFileSync,rmSync} from 'node:fs';
import {join,resolve} from 'node:path';
import {pathToFileURL} from 'node:url';
const [guest,p089,external089,output,profile]=process.argv.slice(2);
assert(guest&&p089&&external089&&output&&['baseline','strict'].includes(profile));
const folder=resolve(output),tree=resolve(process.env.MOKREW_DOCUMENT_TREE);
mkdirSync(folder,{recursive:true});
const {RunningTree}=await import(pathToFileURL(join(tree,'node_modules/@mokrew/tree/dist/startup.js')));
const sha=value=>createHash('sha256').update(value).digest('hex');
const lock=readFileSync(join(tree,'tree-lock.sha256'),'utf8').trim();
const source={w2:join(guest,'w2.pptx'),w1:join(guest,'w1.pptx'),p089, external089};
const pins={
 w2:'0c67e332f5ed34bf305363d9a7eef9c6bf6bc16ded0c76911fd72bada6d1cb7e',
 w1:'6e48d4d3dafaad6e58fc3a527124e1cc887292bcd4f3386fd1980e9d8ca608d7',
 p089:'9fb5230432a41ce7a2738e1f4efe067e64854b180f285afd32d17bc73317e286',
 external089:'4c74a94dd6533b1d4706bcc11eac93a2361448cb51022fffff436d39a52aacfe',
};
const log={profile,tree:lock,script:sha(readFileSync(new URL(import.meta.url))),pins,docs:{},directions:{},reads:0};
if(profile==='baseline')assert.equal(lock,'99be898d3f8e34055980d922178b554c0aa129d6340d6c34785ccd774a4e34c9');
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
  assert.equal(n,key.endsWith('089')?6:3);
  for(let page=1;page<=n;page++){
   const r=await read({id,pptx:{scope:'slide',snapshot,page,limit:100}});
   assert.deepEqual(state(r.document),readOnly);
   assert.equal(r.content.snapshot,snapshot);
   const {shapes,slide}=r.content.pptx;
   assert.equal(shapes.items.length,shapes.total);
   info.pages.push({slideId:slide.slideId,page,shapes:shapes.items.map(s=>({id:s.shapeId,group:s.groupPath,name:s.name}))});
  }
 }
 for(const [from,to]of [['w2','w1'],['w1','w2'],['p089','external089'],['external089','p089']]){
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
   catch(e){result.error=e.message;}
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
 check(log);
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

// Derive the set of owning slides from each document_read projection, never
// from a predicted match or from the comparison result being tested.
function check(log){
 const fixed=log.profile==='strict';
 const summary=log.checks={profile:fixed?'scoped':'reproduced-unscoped',pageRequests:0,windows:0,
  explicitQueries:0,bareUnique:0,repeated:0,missing:0,rejected:0};
 for(const [route,test]of Object.entries(log.directions)){
  const aux=route.includes('089');
  const reverse=route.startsWith('external089');
  assert.deepEqual(test.all.counts,aux
    ?{presentation:3,extension:20,slide:7,theme:1,timing:1,'theme-impact':1}
    :{presentation:2,extension:35,inheritance:3,transform:1});
  const full=test.all.differences.items;
  if(aux){
   const impact=full.find(x=>x.kind==='theme-impact').after;
   assert.equal(impact.count,3);
   assert.deepEqual(impact.samples.map(x=>[x.page,x.shapeId]),[[1,'3'],[3,'3'],[5,'3']]);
  }
  for(const entry of test.pages){
   const {page,slideId,selected:s}=entry;
   summary.pageRequests+=3;
   summary.windows+=entry.windows.length;
   assert.equal(s.slideId,slideId);
   assert.deepEqual(s,entry.pageQuery);
   assert.deepEqual(s,entry.idQuery);
   const rows=s.differences.items;
   if(fixed)assert(rows.every(x=>x.slideId===slideId));
   if(!aux){
    assert.deepEqual(rows,full.filter(x=>x.slideId===slideId));
    assert.equal(rows.length,[10,8,9][page-1]);
    continue;
   }
   const expected=[3,1,3,3,3,1][page-1];
   assert.equal(rows.length,expected+(fixed?0:2));
   const globals=rows.filter(x=>x.kind==='presentation');
   assert.deepEqual(globals.map(v=>v.field),fixed?[]:['slideSize','customShows']);
   assert(!rows.some(x=>x.kind==='extension'));
   const own=rows.filter(x=>x.kind==='timing'||x.kind==='slide');
   assert.deepEqual(own,full.filter(x=>x.slideId===slideId));
   assert.equal(own[0].field,'name');
   if(page===4)assert.deepEqual(own.map(x=>x.field??x.kind),['name','transition','timing']);
   if([1,3,5].includes(page)){
    const theme=rows.find(r=>r.kind==='theme'),impact=rows.find(r=>r.kind==='theme-impact');
    assert.equal(theme.field,'colorMap');
    assert.equal(theme.slideId,fixed?slideId:undefined);
    assert.equal(impact.slideId,fixed?slideId:undefined);
    assert.equal(impact.after.count,1);
    assert.equal(impact.after.truncated,false);
    assert.deepEqual(impact.after.samples.map(x=>[x.slideId,x.shapeId,x.field]),[[slideId,'3','fill']]);
   }
  }
  for(const entry of test.ids){
   const {owners,shapeId,bare,error,explicit}=entry;
   for(const {page,slideId,byPage,byId}of explicit){
    summary.explicitQueries+=2;
    assert.deepEqual(byPage,byId);
    assert.equal(byId.slideId,slideId);
    const rows=byId.differences.items;
    assert(rows.every(x=>x.slideId===slideId&&x.shapeId===shapeId));
    if(!aux){
     assert.deepEqual(rows,full.filter(x=>x.slideId===slideId&&x.shapeId===shapeId));
    }else if(shapeId==='3'&&[1,3,5].includes(page)){
     assert.equal(rows.length,1);
     const [v]=rows;
     assert.equal(v.kind,'appearance');
     assert.equal(v.field,'fill');
     assert.equal(v.inheritedFromTheme,'ppt/theme/theme1.xml');
     const expected=['#B23E35','#1A63A7'];
     assert.deepEqual([v.before.color,v.after.color],reverse?expected.reverse():expected);
     assert.equal(v.before.scheme,'accent1');
     assert.equal(v.after.scheme,'accent1');
    }else assert.equal(rows.length,0);
   }
   if(owners.length===1){
    summary.bareUnique++;
    assert.equal(shapeId,'9');
    assert.deepEqual(owners,['256']);
    assert(!error);
    assert.equal(bare.slideId,fixed?'256':undefined);
    if(fixed)assert.deepEqual(bare,explicit[0].byId);
    assert.deepEqual(bare.differences,explicit[0].byId.differences);
    assert.equal(bare.differences.items[0].name,'a16:creationId');
   }else{
    if(owners.length)summary.repeated++;else summary.missing++;
    if(fixed){
     assert.equal(bare,undefined);
     assert.match(error,owners.length?/多个幻灯片使用同一对象 ID.*指定页码或幻灯片 ID/u:/两份演示文稿中都未找到此对象/u);
     summary.rejected++;
    }else{
     assert(!error);
     assert.equal(bare.slideId,undefined);
     const expected=explicit.flatMap(x=>x.byId.differences.items);
     const sorted=items=>items.map(i=>JSON.stringify(i)).sort();
     assert.deepEqual(sorted(bare.differences.items),sorted(expected));
    }
   }
  }
 }
 assert.equal(summary.pageRequests,54);
 assert.equal(summary.explicitQueries,156);
 assert.deepEqual([summary.bareUnique,summary.repeated,summary.missing,summary.rejected],
  [2,20,4,fixed?24:0]);
}

