import assert from 'node:assert/strict';
import {readFileSync as read,writeFileSync as write} from 'node:fs';
import {createHash} from 'node:crypto';
import {join,resolve} from 'node:path';
import {createPptxDocumentSession as open} from '../dist/tree/node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime/session.js';
import {resolveDrawingShapeGeometry as resolveGeometry} from '../dist/tree/node_modules/@mokrew/document/dist/drawing/shape-geometry-core.js';
const fixtures=resolve(process.env.MOKREW_TEST1_DIR,'__echoink_document_fixtures__/pptx');
const root=resolve(process.argv[2]);
const sha=b=>createHash('sha256').update(b).digest('hex');
for(const tag of ['move','rotate','width','drag','composition']){
  const folder=join(root,tag==='composition'?'session417-composition':tag==='drag'?'dragRevision':'sceneRevisions-'+tag,'files');
  const {build,original,name,steps}=JSON.parse(read(join(folder,'session.json')));
  assert.equal(build,sha(read('dist/tree/tree-lock.json')));
  const source=read(join(fixtures,name)),disk=read(join(folder,name));
  assert.equal(original,sha(source));assert.equal(sha(disk),steps.at(-1).output);
  const targets=book=>book.ast().presentation.slides[0].elements;
  const initial=open(name,source),cold=open(name,disk);
  try{
    const before=targets(initial),after=targets(cold),info={build,name,original,output:sha(disk)};
    const marker=after.find(x=>x.id==='2');
    if(tag==='width'){
      info.guides=[before[0],after[0]].map(shape=>{
        const {geometry:g,bounds:b}=shape;
        const order=[...g.source.adjustments,...g.source.guides].map(it=>it.name);
        assert.deepEqual(order,['adj','tip','mid','inset','leftx']);
        // Expose guide coordinates through transient connection points on a
        // separate in-memory geometry. This never modifies the author tree.
        const connections=order.map(key=>({position:{x:key,y:'0'},angle:'0'}));
        const test=resolveGeometry({...g,source:{...g.source,connections}},b.width,b.height);
        assert.equal(test.paths[0].d,g.paths[0].d);
        const values=test.connections.map(p=>p.x);
        assert.deepEqual(values,[75000,b.width*0.75,b.height/2,b.width/4,b.width/4]);
        return {order,values,path:test.paths[0].d};
      });
    }else{
      assert.deepEqual(marker.bounds,before[0].bounds);
      assert.equal(marker.text,before[0].text+(tag==='composition'?'中文':''));
      if(tag==='drag')assert.equal(after.length,1);
    }
    const bounds={...marker.bounds,y:marker.bounds.y+12700};
    assert.ok(cold.apply({kind:'presentation.setShapeTransform',slideId:'256',shapeId:'2',bounds}).changed);
    assert.deepEqual(targets(cold).find(i=>i.id==='2').bounds,bounds);
    assert.ok(cold.undo());assert.deepEqual(targets(cold).find(i=>i.id==='2').bounds,marker.bounds);
    assert.ok(cold.redo());
    const next=cold.serialize();write(join(folder,'next.pptx'),next);
    const reopened=open(name,next);
    try{assert.deepEqual(targets(reopened).find(i=>i.id==='2').bounds,bounds)}
    finally{reopened.close()}
    write(join(folder,'cold.json'),JSON.stringify({...info,next:sha(next),bounds},null,2));
    console.log('verified',tag);
  }finally{initial.close();cold.close()}
}
