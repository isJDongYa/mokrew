// Same-session comparisons and delivery issue caching. The uncached oracles
// call the unmodified full traversal on the same immutable session snapshots.
import assert from 'node:assert/strict';
import { readFileSync,writeFileSync } from 'node:fs';
import { createHash } from 'node:crypto';
import { resolve,join } from 'node:path';
import { pathToFileURL } from 'node:url';

const [build,inputs,out]=process.argv.slice(2);
const tree=resolve(build),runtime=join(tree,'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime');
const module=name=>import(pathToFileURL(join(runtime,name+'.js')));
const {createPptxDocumentSession:open}=await module('session');
const {compareVersions}=await module('ast/comparison');
const {parsePptxDocument}=await module('parser/document');
const sha=data=>createHash('sha256').update(data).digest('hex');
const result={lock:readFileSync(join(tree,'tree-lock.sha256'),'utf8').trim(),inputs:{},comparison:[],delivery:[]};
const read=name=>readFileSync(join(inputs,name+'.pptx'));
const files=['P115','P136','P092'];
for(const name of files)result.inputs[name]=sha(read(name));
const controller=new AbortController();
controller.abort();
function checkComparison(){
  const input=read('P115');
  const documents=[open('a.pptx',input),open('b.pptx',input)];
  const {entries}=parsePptxDocument(input);
  try {
    const [primary,other]=documents;
    const selector={scope:'comparison',against:{id:'peer'},limit:100};
    const initial=primary.ast();
    const check=(caseName,direction,query=selector)=>{
      const [left,right]=direction?documents.slice().reverse():documents;
      const {pptx}=left.compare(query,false,right);
      const version=(session,{snapshot,origin})=>({snapshot,origin,ast:session.ast(),entries});
      const oracle=compareVersions(version(left,pptx.current),version(right,pptx.baseline),query,true);
      for(const item of pptx.differences.items)if(item.restore){
        assert.equal(item.restore.validated,true);
        const {baseRevision,validated,changedNodeIds,...view}=item.restore;
        item.restore=view;
      }
      assert.deepEqual(pptx,oracle);
      result.comparison.push({caseName,direction,pages:left.ast().presentation.slides.length,
        originalSlides:left.ast().presentation.slides.filter(slide=>initial.presentation.slides.includes(slide)).length,
        counts:pptx.counts,total:pptx.differences.total});
      return pptx;
    };
    const original=check('original',false);
    assert.equal(original.differences.total,0);
    const first=initial.presentation.slides[0];
    primary.apply({kind:'presentation.setSlideHidden',slideId:first.id,hidden:!first.hidden});
    assert.equal(check('hide',false).counts.slide,1);
    check('hide',true);
    assert.throws(()=>primary.compare({...selector,snapshot:original.current.snapshot},false,other),/快照/);
    primary.apply({kind:'presentation.moveSection',sectionId:initial.presentation.sections[1].id,position:0});
    const moved=check('reorder',false);
    assert.equal(moved.counts['slide-moved'],2);
    assert.equal(moved.counts.slide,1);
    check('reorder',true);
    check('page',false,{...selector,slideId:first.id});
    check('page-of-deltas',false,{...selector,offset:1,limit:2,snapshot:moved.current.snapshot,baselineSnapshot:moved.baseline.snapshot});
    assert.throws(()=>primary.compare(selector,false,other,controller.signal),{name:'AbortError'});
    assert(primary.undo());
    check('undo',false);
    assert(primary.redo());
    check('redo',false);
  }finally{documents.forEach(d=>d.close())}
}
function checkDelivery(){
  const input=read('P136');
  const doc=open('live.pptx',input),uncached=open('oracle.pptx',input,{pageCacheBytes:0});
  const readPage=(d,q={},extra={})=>d.preview({view:'pptx-agent-ast',selector:{scope:'delivery',...q},...extra});
  const stats=()=>doc.pageCacheStats();
  const check=(caseName,q={})=>{
    const data=readPage(doc,q);
    assert.deepEqual(data.pptx,readPage(uncached,q).pptx);
    result.delivery.push({caseName,...stats(),totals:data.pptx.totals,errors:data.pptx.errors,
      measured:data.pptx.measured,total:data.pptx.issues.total,rev:data.revision});
    return data;
  };
  try{
    const before=check('missing');
    assert.equal(before.pptx.totals['unavailable-image'],1);
    assert.equal(stats().count,1);
    const missing=check('missing-repeat',{page:2,issueKind:'unavailable-image'});
    assert.equal(missing.pptx.issues.total,1);assert.equal(stats().deliveryHits,0);
    check('other-page',{page:1});
    assert.equal(stats().deliveryHits,1);
    const replacement={kind:'presentation.replaceImage',slideId:'257',shapeId:'5',mimeType:'image/png',
      dataBase64:Buffer.from(doc.readPreviewResource(doc.ast().presentation.slides[0].elements[0].resourceId).bytes).toString('base64')};
    for(const d of [doc,uncached])d.apply(replacement);
    assert.throws(()=>readPage(doc,{snapshot:before.snapshot}),/快照/);
    const after=check('repaired');
    assert.equal(after.pptx.totals['unavailable-image'],undefined);
    assert.equal(stats().deliveryHits,1);
    const hit=check('repaired-repeat',{page:2});
    assert.equal(stats().deliveryHits,2);
    assert.equal(hit.pptx.issues.items.length,0);
    check('filter',{issueKind:'unavailable-image'});
    const latest=stats();
    assert.throws(()=>readPage(doc,{issueKind:'unknown'}));
    assert.throws(()=>readPage(doc,{page:1},{signal:controller.signal}),{name:'AbortError'});
    assert.throws(()=>readPage(doc,{offset:1}));
    const different=readPage(doc,{page:2,compareSaved:true});
    assert(different.pptx.visualChanges.length);
    assert.deepEqual(stats(),latest);
    for(const d of [doc,uncached])assert(d.undo());
    check('undo');
    for(const d of [doc,uncached])assert(d.redo());
    check('redo');
    assert.equal(stats().deliveryHits,latest.deliveryHits);
    assert.equal(uncached.pageCacheStats().count,0);
    doc.clearPageCache({fonts:true});
    assert.equal(stats().bytes,0);
    check('refill');
  }finally{doc.close();uncached.close()}
  assert.equal(stats().count,0);
}
checkComparison();
checkDelivery();
const text=open('test.pptx',read('P092'));
try{
  const q=()=>text.preview({view:'pptx-agent-ast',selector:{scope:'delivery',page:1}}).pptx;
  const first=q();
  const reply=q();
  assert.deepEqual(first,reply);
  assert(reply.issues.items.length);
  reply.issues.items[0].code='mutated';
  assert.deepEqual(q(),first);
  assert.equal(text.pageCacheStats().deliveryHits,2);
  result.delivery.push({caseName:'mutation-isolated',...text.pageCacheStats(),totals:first.totals});
}finally{text.close()}
for(const name of files)assert.equal(result.inputs[name],sha(read(name)));
writeFileSync(out,JSON.stringify(result,null,2)+'\n');
console.log('comparison',result.comparison.length,'delivery',result.delivery.length);
