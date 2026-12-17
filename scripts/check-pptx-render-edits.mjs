// Paired edit, draw, undo, redo and file re-open for shared picture sources.
// Keep the baseline's unsupported SmartArt command out of timing comparisons.
import assert from 'node:assert/strict';
import {createHash} from 'node:crypto';
import {readFileSync,writeFileSync,readdirSync,mkdirSync} from 'node:fs';
import {resolve,join} from 'node:path';
import {fileURLToPath,pathToFileURL} from 'node:url';
import {spawnSync} from 'node:child_process';
const [old,next,fixtures,folder,rounds='4']=process.argv.slice(2);
mkdirSync(folder,{recursive:true});
const files=readdirSync(fixtures);
const sha=b=>createHash('sha256').update(b).digest('hex');
const fixture=id=>readFileSync(join(fixtures,files.find(n=>n.startsWith('pptx-'+id+'-')&&n.endsWith('.pptx'))));
const isolated=process.argv.includes('--isolated');
const single=process.env.MOKREW_RENDER_EDIT_WORKER;
const builds=await Promise.all([old,next].map(async(tree,i)=>{
  const runtime=resolve(tree,'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime/session.js');
  const version=i?'candidate':'baseline';
  const open=isolated||single&&single!==version?undefined:(await import(pathToFileURL(runtime))).createPptxDocumentSession;
  return {open,lock:readFileSync(join(tree,'tree-lock.sha256'),'utf8').trim(),version};
}));
assert.notEqual(builds[0].lock,builds[1].lock);
const rows=[];
for(let round=1;round<=Number(rounds);round++)for(const {open,lock,version} of round%2?builds:[...builds].reverse()){
 if(isolated){
   // Avoid retaining the other build's objects, JIT state and GC pressure.
   const path=join(folder,round+'-'+version);
   const child=spawnSync(process.execPath,[fileURLToPath(import.meta.url),old,next,fixtures,path,'1'],
     {env:{...process.env,MOKREW_RENDER_EDIT_WORKER:version},timeout:150000,encoding:'utf8'});
   if(child.status!==0||child.error||child.signal){
     rows.push({round,version,lock,ok:false,error:child.error?.message??child.stderr.slice(0,1000),signal:child.signal,status:child.status});
     process.exitCode=1;
   }else{
     const results=JSON.parse(readFileSync(join(path,'edits.json'),'utf8'));
     assert(results.length&&results.every(r=>r.version===version&&r.lock===lock&&r.round===1));
     rows.push(...results.map(row=>({...row,round,isolated:true})));
   }
   writeFileSync(join(folder,'edits.json'),JSON.stringify(rows,null,2)+'\n');
   continue;
 }
 if(single&&single!==version)continue;
 const donor=open('donor.pptx',fixture('23'));
 const image=Buffer.from(donor.readPreviewResource('ppt/media/image5.png').bytes);donor.close();
 for(const [name,key,id,sibling]of [['P070','23','5','6'],['P073','26','6','9'],['P082','35','4','5'],['P111','66','31']]){
  if(process.env.PPTX_RENDER_EDIT_CASES&&!process.env.PPTX_RENDER_EDIT_CASES.split(',').includes(name)) continue;
  const bytes=fixture(key);
  const row={version,lock,name,input:sha(bytes),round,image:sha(image),steps:[]};
  const start=performance.now();
  const timed=(action,fn)=>{
    const t=performance.now();
    try{return fn()}finally{row.steps.push({action,ms:performance.now()-t,rss:process.memoryUsage.rss()})}
  };
  let doc;
  try{
   doc=timed('open',()=>open(name+'.pptx',bytes));
   const object=(n=1,ref=id)=>doc.ast().presentation.slides[n-1].elements.find(s=>s.id===ref);
   const node=(n=1)=>object(n).diagram.nodes.find(t=>t.text==='Pressure log');
   const hashResource=path=>sha(doc.readPreviewResource(path).bytes);
   const draw=(n,label)=>{
     const {metadata:m,bytes:b}=timed(label,()=>doc.preview({view:'pptx-agent-page',selector:{page:n,width:960}}));
     assert(!m.incomplete);assert.equal(m.sha256,sha(b));
     Object.assign(row.steps.at(-1),{sha:m.sha256,layout:m.layoutHash,snapshot:doc.state().revision});
     return m.sha256;
   };
   if(!sibling){
     timed('duplicate',()=>doc.apply({kind:'presentation.duplicateSlide',slideId:'256',position:1,name:'Resource witness'}));
     const first=object().diagram.nodes.find(n=>n.text==='Compare sensors');
     timed('rename',()=>doc.apply({kind:'presentation.setDiagramNodeText',slideId:'256',shapeId:id,nodeId:first.id,text:'Revised meter'}));
     assert.equal(object().diagram.nodes.filter(n=>n.text==='Revised meter').length,1);
     assert.equal(object(2).diagram.nodes.filter(n=>n.text==='Compare sensors').length,1);
   }
   const original=sibling?object().resourceId:node()?.picture?.resourceId;
   const command=sibling?
     {kind:'presentation.setImageCrop',slideId:'256',shapeId:id,crop:{left:25,top:5,right:8,bottom:7}}:
     {kind:'presentation.replaceImage',slideId:'256',shapeId:id,nodeId:node().id,mimeType:'image/png',dataBase64:image.toString('base64')};
   const before=draw(1,'before');
   if(!sibling&&version==='baseline'&&!original){
    const snapshot=doc.ast();
    assert.throws(()=>timed('unsupported',()=>doc.apply(command)),error=>{
      row.refusal=error.message.slice(0,135);return /PPTX shape is not a still image: 31/.test(row.refusal);
    });
    assert.equal(doc.ast(),snapshot);assert.equal(draw(1,'unchanged'),before);
    row.unsupported=true;continue;
   }
   assert(original);
   const reference=sibling?structuredClone(object(1,sibling).crop):draw(2,'shared-before');
   const digest=hashResource(original);
   const previous=sibling?undefined:object().diagram;
   const changed=timed('edit',()=>doc.apply(command));
   assert(changed.changed);
   row.parts=changed.changedParts;
   if(!sibling){
    const next=object().diagram;
    row.rebuiltNodes=next.nodes.filter(n=>!previous.nodes.includes(n)).length;
    row.rebuiltDrawings=next.drawing.filter(n=>!previous.drawing.includes(n)).length;
    assert(next.drawing.filter(n=>n.fill?.resourceId===node().picture.resourceId).length===1);
    assert(!object().children);
   }
   const after=draw(1,'after');
   assert.notEqual(before,after);
   const verify=()=>{
     assert.equal(hashResource(original),digest);
     if(sibling){
       assert.equal(object().crop.left,25);assert.deepEqual(object(1,sibling).crop,reference);
       assert.equal(object().resourceId,original);assert.equal(object(1,sibling).resourceId,original);
     }else{
       assert.notEqual(node().picture.resourceId,original);
       assert.equal(hashResource(node().picture.resourceId),sha(image));
       assert.equal(node(2).picture.resourceId,original);
       assert.equal(object().diagram.drawing.filter(t=>t.fill?.resourceId===node().picture.resourceId).length,1);
       assert.equal(object().diagram.nodes.filter(n=>n.text==='Revised meter').length,1);
       assert.equal(draw(2,'shared-after'),reference);
     }
   };
   verify();assert(timed('undo',()=>doc.undo()));assert.equal(draw(1,'undo-draw'),before);
   assert(timed('redo',()=>doc.redo()));assert.equal(draw(1,'redo-draw'),after);verify();
   const output=timed('save',()=>doc.save());row.saved=sha(output);
   doc.close();
   const path=join(folder,name+'-'+version+'-'+round+'.pptx');writeFileSync(path,output);
   doc=timed('reopen',()=>open(name+'.pptx',readFileSync(path)));
   assert.equal(draw(1,'cold'),after);verify();
   row.ok=true;
  }catch(e){row.error=e.stack.split('\n').slice(0,4);console.error(name,version,row.error);process.exitCode=1}
  finally{
   doc?.close();row.ms=performance.now()-start;row.peak=process.resourceUsage().maxRSS*1024;
   assert.equal(sha(fixture(key)),row.input);
   rows.push(row);writeFileSync(join(folder,'edits.json'),JSON.stringify(rows,null,2)+'\n');
  }
 }
}
console.log({completed:rows.filter(r=>r.ok).length,unsupported:rows.filter(r=>r.unsupported).length,total:rows.length});
