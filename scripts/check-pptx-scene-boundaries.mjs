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
import { installed, treeLock } from './document-check.mjs';
import assert from 'node:assert/strict';
import {createHash} from 'node:crypto';
import {mkdirSync,readFileSync,writeFileSync} from 'node:fs';
import {join,resolve} from 'node:path';
import {pathToFileURL} from 'node:url';
import {unzipSync} from 'fflate';
const { createPptxDocumentSession: open } = await installed('growth.document.pptx/dist/engine/pptxRuntime/session.js');
const { readPptxSelection } = await installed('growth.document.pptx/dist/engine/pptxRuntime/ast/agentView.js');
const { childDrawingFrame,shapeDrawingFrame,convertDrawingPoint,pageFrame } = await installed('pptx-shared/dist/drawing-frame.js');

export const files=['pptx-86-cross-group-connector-frames.pptx','pptx-mokrew-20261211-horizontal-native-line.pptx'];
export const sha=input=>createHash('sha256').update(input).digest('hex');
export const target={bounds:{x:1190000,y:2500000,width:4880000,height:3520000},rotation:19,flipHorizontal:true};
export const vertical={x:2400000,y:1750000,width:0,height:3900000};
export const changes=[
  {kind:'presentation.setShapeTransform',slideId:'258',shapeId:'79',...target},
  {kind:'presentation.ungroupShape',slideId:'258',shapeId:'79'},
  {kind:'presentation.ungroupShape',slideId:'258',shapeId:'78'},
  {kind:'presentation.deleteShape',slideId:'258',shapeId:'75'},
];
export const distance=(a,b)=>Math.hypot(a.x-b.x,a.y-b.y);

// Independently evaluate the child offset, child extents, centre flips,
// rotation and parent translation from the current drawing tree.
export function space(slide) {
  const nodes=new Map();
  function visit(drawings,parents) {
    for(const shape of drawings){
      assert.ok(!nodes.has(shape.id));
      nodes.set(shape.id,{shape,parents});
      if(shape.children)visit(shape.children,[shape,...parents]);
    }
  }
  visit(slide.elements,[]);
  const shape=id=>nodes.get(id)?.shape;
  const orient=(s,p)=>{
    const {width,height,x,y}=s.bounds;
    const u=(p.x-width/2)*(s.flipHorizontal?-1:1),v=(p.y-height/2)*(s.flipVertical?-1:1);
    const theta=(s.rotation||0)*Math.PI/180;
    return {x:x+width/2+u*Math.cos(theta)-v*Math.sin(theta),y:y+height/2+u*Math.sin(theta)+v*Math.cos(theta)};
  };
  function point(id,p) {
    let v=orient(shape(id),p);
    for(const g of nodes.get(id).parents){
      const b=g.bounds,c=g.childBounds;
      v=orient(g,{x:(v.x-c.x)*b.width/c.width,y:(v.y-c.y)*b.height/c.height});
    }
    return v;
  }
  function endpoints(id) {
    const s=shape(id),b=s.bounds;
    return [point(id,{x:0,y:0}),point(id,{x:b.width,y:b.height})];
  }
  function check(id,deleted=false) {
    const s=shape(id),positions=endpoints(id);
    const refs=[s.startConnection,s.endConnection];
    const expected=id==='77'?['72',deleted?undefined:'75']:['71','72'];
    const errors=refs.map((ref,i)=>{
      if(!expected[i]){assert.equal(ref,undefined);return null}
      assert.deepEqual(ref,{shapeId:expected[i],index:i===0?1:3});
      const station=point(ref.shapeId,shape(ref.shapeId).geometry.connections[ref.index]);
      const error=distance(station,positions[i]);
      assert.ok(error<3,JSON.stringify({id,ref,station,point:positions[i],error}));
      return error;
    });
    return {id,parents:nodes.get(id).parents.map(g=>g.id),refs,positions,errors};
  }
  return {shape,nodes,point,check};
}

function transformProof(slide) {
  const {nodes,point,shape}=space(slide);
  const probes=[];
  for(const id of ['71','72','73','77']){
    const s=shape(id);
    const parent=nodes.get(id).parents.slice().reverse().reduce((f,g)=>childDrawingFrame(f,g.id,g,g.childBounds),pageFrame);
    const frame=shapeDrawingFrame(parent,s);
    const [a,b,c,d]=frame.toPage;
    const axes=[Math.hypot(a,b),Math.hypot(c,d)];
    assert.ok(a*d-b*c<0 && Math.abs(axes[0]-axes[1])>.3);
    const {width,height}=s.bounds;
    const local=[{x:0,y:0},{x:width,y:0},{x:width,y:height},{x:0,y:height},{x:width/2,y:height/2},...s.geometry.connections];
    const samples=local.map(p=>{
      const q=point(id,p);
      const mapped=convertDrawingPoint(p,frame,pageFrame);
      const back=convertDrawingPoint(q,pageFrame,frame);
      const outward=distance(mapped,q),inward=distance(p,back);
      assert.ok(outward<1e-6&&inward<1e-6);
      return {local:p,page:q,outward,inward};
    });
    probes.push({id,toPage:frame.toPage,fromPage:frame.fromPage,axes,text:s.text,stroke:s.line?.width,samples});
  }
  return probes;
}

const selection=(doc,slide,shapes)=>readPptxSelection(doc.ast(),{format:'pptx',slideId:slide.id,shapes});
function publish(out,key,data){writeFileSync(join(out,key+'.json'),JSON.stringify(data,null,2)+'\n')}

async function run(){
  const fixture=resolve(process.env.MOKREW_TEST1_DIR,'__echoink_document_fixtures__/pptx');
  const out=resolve(process.argv[2]);
  mkdirSync(out,{recursive:true});
  const build=sha(readFileSync(treeLock));
  for(const [index,name] of files.entries()){
    const body=readFileSync(join(fixture,name)),original=sha(body),doc=open(name,body);
    const number=index===0?3:1;
    const slide=book=>book.ast().presentation.slides[number-1];
    const describe=(book,deleted=false)=>{
      const model=slide(book),view=space(model);
      if(index===0){
        assert.equal(view.shape('75')===undefined,deleted);
        const lines=['73','77'].map(id=>view.check(id,deleted&&id==='77'));
        return {lines,selection:selection(book,model,['72'])};
      }
      const item=view.shape('4');
      return {name:item.name,bounds:item.bounds,selection:selection(book,model,['4']),stroke:item.line.width};
    };
    const report={build,name,original,initial:describe(doc),steps:[]};
    const guard=(cmd,reason)=>{
      const state=doc.state(),ast=doc.ast(),raw=sha(doc.serialize());
      const messages=[];
      for(const invoke of [doc.preflight,doc.apply]){
        assert.throws(()=>invoke(cmd,{baseRevision:state.revision}),error=>{
          messages.push(error.message);return reason.test(error.message);
        });
        assert.equal(doc.ast(),ast);
        assert.deepEqual(doc.state(),state);
        assert.equal(sha(doc.serialize()),raw);
      }
      return {cmd,messages,revision:state.revision,unchanged:raw};
    };
    if(index){
      const bounds=report.initial.bounds;
      assert.equal(bounds.height,0);
      report.forbidden=[guard({kind:'presentation.setShapeTransform',slideId:slide(doc).id,shapeId:'4',
        bounds:{...bounds,width:0}},/line must/)];
    }else{
      report.forbidden=[guard({...changes[0],bounds:{...target.bounds,width:0}},/positive|size|extent/i)];
    }
    const sequence=index?[{kind:'presentation.setShapeTransform',slideId:slide(doc).id,shapeId:'4',bounds:vertical}]:changes;
    try{
      for(const [i,command] of sequence.entries()){
        const prior=doc.ast(),before=describe(doc),state=doc.state();
        const base={baseRevision:state.revision};
        const plan=doc.preflight(command,base);
        assert.equal(doc.ast(),prior);assert.deepEqual(doc.state(),state);assert.equal(plan.changed,true);
        const applied=doc.apply(command,base);assert.ok(applied.changed);
        assert.deepEqual(applied.changedParts,['ppt/slides/slide'+number+'.xml']);
        const deletion=command.kind==='presentation.deleteShape';
        const current=describe(doc,deletion);
        if(index){
          assert.deepEqual(current.bounds,vertical);
          report.forbidden.push(guard({...command,bounds:{...vertical,height:0}},/line must/));
          report.lostAxis=[];
          for(const box of [before.bounds,current.bounds]){
            const collapsed=childDrawingFrame(pageFrame,'flat',{bounds:box},{x:0,y:0,width:100,height:200});
            assert.equal(collapsed.fromPage,undefined);
            assert.equal(convertDrawingPoint({x:1,y:1},pageFrame,collapsed),undefined);
            report.lostAxis.push({bounds:box,invertible:false});
          }
        }else{
          if(i===0)report.probes=transformProof(slide(doc));
          if(i>0){
            for(const [j,p]of before.lines[1].positions.entries())assert.ok(distance(p,current.lines[1].positions[j])<3);
          }
          if(command.kind==='presentation.ungroupShape')assert.ok(!space(slide(doc)).nodes.has(command.shapeId));
          if(deletion)assert.throws(()=>selection(doc,slide(doc),['75']),/失效/);
        }
        assert.ok(doc.undo());assert.deepEqual(describe(doc),before);
        assert.ok(doc.redo());assert.deepEqual(describe(doc,deletion),current);
        const bytes=doc.serialize();
        const filename='scene-'+number+'-'+(i+1)+'.pptx';
        writeFileSync(join(out,filename),bytes);
        const actual=readFileSync(join(out,filename));
        const archive=unzipSync(actual);
        const xml=Buffer.from(archive['ppt/slides/slide'+number+'.xml']).toString();
        assert.doesNotMatch(xml,/(?:NaN|[+-]?Infinity)/);
        if(!index){
          const link=xml.match(/<p:cxnSp[^>]*>.*?<\/p:cxnSp>/gs).find(excerpt=>/<p:cNvPr[^>]*id="77"/.test(excerpt));
          assert.match(link,/<a:stCxn[^>]+id="72"[^>]+idx="1"/);
          assert.equal(/<a:endCxn[^>]+id="75"[^>]+idx="3"/.test(link),!deletion);
          if(deletion)assert.doesNotMatch(link,/<a:endCxn/);
        }else assert.match(xml,/<a:ext[^>]+cx="0"[^>]+cy="3900000"/);
        const cold=open(name,actual);
        try{
          const fresh=describe(cold,deletion);
          assert.deepEqual(fresh,current);
          const invalidParts=(await cold.validateSchema({})).invalidParts;
          assert.equal(invalidParts,0);
          report.steps.push({command,before,changes:applied.changedNodeIds,revision:applied.revision,undo:true,
            redo:true,filename,output:sha(actual),reopened:fresh,invalidParts});
        }finally{cold.close()}
      }
      if(index){
        const slideId=slide(doc).id;
        const move={kind:'presentation.setConnectorConnections',slideId,shapeId:'4',endConnection:null};
        const create={kind:'presentation.addConnector',slideId,shapeId:'5',preset:'straightConnector1'};
        const {x,y}=vertical;
        const box={x,y,width:820000,height:0};
        report.forbidden.push(guard({...move,endPoint:{x,y}},/line must/),
          guard({...create,bounds:{...box,width:0}},/line must/),
          guard({...create,preset:'bentConnector3',bounds:box},/positive/));
        const geometry=book=>slide(book).elements.map(({id,bounds,flipHorizontal,flipVertical})=>
          ({id,bounds,h:!!flipHorizontal,v:!!flipVertical}));
        report.axes=[];
        for(const [command,expected] of [
          [{...move,endPoint:{x,y:y-250000}},{id:'4',bounds:{x,y:y-250000,width:0,height:250000},h:false,v:true}],
          [{...move,endPoint:{x:x-820000,y}},{id:'4',bounds:{...box,x:x-820000},h:true,v:false}],
          [{...move,endPoint:{x:x+820000,y:y+1}},{id:'4',bounds:{...box,height:1},h:false,v:false}],
          [{...create,bounds:box},{id:'5',bounds:box,h:false,v:false}],
        ]){
          const before=geometry(doc),base={baseRevision:doc.state().revision};
          assert.ok(doc.preflight(command,base).changed);
          assert.deepEqual(geometry(doc),before);
          assert.ok(doc.apply(command,base).changed);
          const after=geometry(doc);
          assert.deepEqual(after.at(-1),expected);
          if(expected.id==='5')assert.deepEqual(after[0],before[0]);
          assert.ok(doc.undo());assert.deepEqual(geometry(doc),before);
          assert.ok(doc.redo());assert.deepEqual(geometry(doc),after);
          const bytes=doc.serialize(),cold=open(name,bytes);
          try{
            assert.deepEqual(geometry(cold),after);
            assert.equal((await cold.validateSchema({})).invalidParts,0);
            report.axes.push({command,after,digest:sha(bytes)});
          }finally{cold.close()}
        }
      }
    }finally{doc.close()}
    assert.equal(sha(readFileSync(join(fixture,name))),original);
    assert.equal(build,sha(readFileSync(treeLock)));
    publish(out,index?'flat':'groups',report);
    console.log(name,report.steps.length,'edits, undo/redo and validated cold opens');
  }
}
if(import.meta.url===pathToFileURL(process.argv[1]).href)await run();
