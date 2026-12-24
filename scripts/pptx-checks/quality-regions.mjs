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
import assert from 'node:assert/strict';
import { writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { sha256 as digest } from '../pptx-external-agent-roundtrip.mjs';
import { comparisonBuilds } from './support/comparison-builds.mjs';

const { baseline, candidate, builds, runtime:load, read:sample, output } = comparisonBuilds('quality-regions');
const sources = {
  P046:'pptx-01-operations-briefing.pptx',
  P064:'pptx-18-canvas-geometry-and-groups.pptx',
  P076:'pptx-29-native-table-selection-and-margins.pptx',
  P130:'pptx-85-nested-connected-drawing-groups.pptx',
  P131:'pptx-86-cross-group-connector-frames.pptx',
  P136:'pptx-render-missing-picture-69.pptx',
  P089:'pptx-42-notes-and-handout-masters.pptx',
};
const {createPptxDocumentSession:open}=await load(candidate,'session');
const [older,newer]=await Promise.all([baseline,candidate].map(async tree=>({
  ...(await load(tree,'ast/quality')),...(await load(tree,'ast/region')),...(await load(tree,'ast/frameGeometry')),...(await load(tree,'ast/agentView'))
})));
const report={builds,cases:[],clipping:0};
let seed=20261216;
const random=()=>{seed=(Math.imul(seed,1664525)+1013904223)>>>0;return seed/4294967296};
for(let i=0;i<2000;i++){
  const mask=older.corners({width:1e6,height:5e5});
  const x=random()*1e7-5e6,y=random()*5e6-2.5e6;
  const polygon=older.corners({width:i%7?random()*3e6:0,height:i%11?random()*3e6:0}).map(p=>({x:p.x+x,y:p.y+y}));
  if(i%2)polygon.reverse();
  assert.deepEqual(newer.clipToRectangle(polygon,mask),older.clip(polygon,mask));
  assert.deepEqual(newer.envelope(polygon),older.envelope(polygon));
  report.clipping++;
}
for(const file of ['P046','P064','P076','P130','P131','P136']){
  const input=sample(sources[file]),doc=open(file+'.pptx',input);
  const row={file,hash:digest(input),quality:0,regions:0,totalHits:0};
  const {presentation,resourcePaths}=doc.ast(),{slides,slideSize}=presentation;
  try{
    const quality=(page,offset,filter)=>{
      const read=api=>api.inspectPptxQuality(presentation,resourcePaths,page,offset,20,filter);
      assert.deepEqual(read(newer),read(older));row.quality++;
    };
    quality(undefined,0);
    for(const [i,slide]of slides.entries()){
      quality(i,0);quality(i,1,'overflow');quality(i,0,'missing-resource');
      const region=(bounds,offset)=>{
        const project=api=>api.inspectPptxRegion(slide,slideSize,bounds,offset,16);
        const actual=project(newer);
        assert.deepEqual(actual,project(older));
        assert.equal(actual.slideId,slide.id);
        const { items,total } = actual.hits;
        assert.equal(items.length,Math.min(16,Math.max(0,total-offset)));
        for(const [position,item] of items.entries()){
          assert.ok(item.framesAbove.every(upper=>upper.layer>item.layer));
          if(!position)continue;
          const previous=items[position-1];
          assert.ok(previous.layer>=item.layer);
          if(previous.layer===item.layer){
            assert.equal(previous.shapeId,item.shapeId);
            assert.notEqual(previous.cellId,item.cellId);
          }
        }
        row.regions++;row.totalHits+=actual.hits.total;
      };
      region({x:0,y:0,...slideSize},0);
      for(let j=0;j<40;j++)region({
        x:random()*slideSize.width,y:random()*slideSize.height,
        width:j%2?2:random()*slideSize.width,height:j%2?2:random()*slideSize.height
      },j%3);
    }
    report.cases.push(row);
  }finally{doc.close()}
}
// Check the exact coordinates, winding, overlap ratios and boundary
// classification on both sides of the integral rectangle shortcut.
const slideSize={width:1000000,height:620000};
report.frames=0;
const edges=[
  {x:0,y:0,width:1,height:1},{x:-0,y:1,width:1,height:2},{x:1,y:-0,width:1,height:1},
  {x:0,y:0,...slideSize},{x:-1,y:0,...slideSize},{x:0,y:1,...slideSize},
  {x:10,y:10,width:0,height:21},{x:0,y:0,width:1,height:0},
  {x:0.5,y:-0.25,width:3.1,height:11.5},{x:2**51-2,y:0,width:1,height:2},
  {x:2**51-1,y:0,width:1,height:2},{x:-(2**52),y:1,width:3,height:4},
  {x:1000000,y:0,width:0,height:17},{x:999999,y:619999,width:1,height:2},
];
for(let index=0;index<800;index++){
  const bounds=edges[index]??{
    x:Math.floor(random()*1600000)-300000,y:Math.floor(random()*900000)-160000,
    width:Math.floor(random()*900000),height:Math.floor(random()*550000),
  };
  const shape={id:'2',type:bounds.width&&bounds.height?'shape':'connector',text:'Visible',bounds};
  if(index>=edges.length){
    if(index%5===0)shape.rotation=index%3===0?180:random()*360;
    if(index%7===0)shape.flipHorizontal=true;
    if(index%11===0)shape.flipVertical=true;
  }
  const second={...shape,id:'3',bounds:{...bounds,x:bounds.x+17,y:bounds.y+1}};
  const elements=[shape,second,{id:'4',type:'shape',text:'Centre',bounds:{x:1,y:1,width:500000,height:320000}}];
  if(index%13===0)elements.push({id:'9',type:'group',bounds:{x:100,y:3,width:400000,height:230000},
    childBounds:{x:0,y:0,width:200000,height:120000},children:[{...shape,id:'5'}]});
  const read=api=>api.inspectPptxQuality({slides:[{id:'256',elements}],slideSize},[],0,0,100);
  assert.deepEqual(read(newer),read(older),'frame '+index);
  report.frames++;
}
// Move the same axis-aligned frame just inside, exactly on, and just
// outside each edge. Link/resource issues must stay in front of geometry
// issues and decorative text must not become a visible overlap.
report.containment=0;
for(const x of [-1,0,1,999989,999990,999991])for(const y of [-1,0,1,619989,619990,619991]){
  for(const [text,decorative]of [['',false],['  ',false],['Words',false],['Words',true]]){
    const frame={x,y,width:10,height:10};
    const elements=[
      {id:'2',type:'unknown',name:'Origin',text,decorative,bounds:frame,clickAction:{kind:'unresolved'},resourceId:'absent'},
      {id:'3',type:'shape',name:'Target',text:'Second',bounds:frame},
      {id:'4',type:'shape',text:'Third',bounds:{...frame,x:x+5}},
      {id:'5',type:'shape',text:'Fourth',bounds:{...frame,width:0}},
    ];
    const read=api=>api.inspectPptxQuality({slides:[{id:'256',elements}],slideSize},[],0,0,100);
    const result=read(newer);
    assert.deepEqual(result,read(older));
    const { items }=result.issues;
    const codes=items.filter(item=>item.shapeId==='2').map(item=>item.code);
    assert.deepEqual(codes.slice(0,3),['broken-link','missing-resource','unsupported']);
    assert.equal(codes.includes('overflow'),x<0||y<0||x+10>slideSize.width||y+10>slideSize.height);
    assert.equal(codes.includes('text-overlap'),!!text.trim()&&!decorative);
    assert.ok(items.some(item=>item.shapeId==='5'&&item.code==='invalid-frame'));
    report.containment++;
  }
}
const data=sample(sources.P089),doc=open('P089.pptx',data);
try{
  report.auxiliary={source:digest(data),matched:0,rejections:0};
  const snapshot=doc.ast(),deck=snapshot.presentation;
  const compare=(options,wantError=false,ast=snapshot)=>{
    const read=api=>{
      try{return api.readPptxAgentView(ast,{scope:'auxiliary-master',...options})}
      catch(error){return {error:error.message,type:error.name}}
    };
    const expected=read(older);assert.equal('error' in expected,wantError);
    assert.deepEqual(read(newer),expected);
    report.auxiliary[wantError?'rejections':'matched']++;
  };
  compare({});compare({shapeId:'2'},true);compare({masterPartPath:'missing'},true);
  for(const kind of ['notesMasters','handoutMasters']){
    const master=deck[kind][0],masterPartPath=master.partPath;
    compare({masterPartPath,limit:1,offset:0});compare({masterPartPath,limit:2,offset:1});
    for(const shape of master.elements)compare({masterPartPath,shapeId:shape.id});
    for(const shapeId of ['missing','',123])compare({masterPartPath,shapeId},true);
    const shape=master.elements[0];
    const group={id:'910',type:'group',children:[shape]};
    const local=elements=>({...snapshot,presentation:{...deck,[kind]:[{...master,elements}]}});
    compare({masterPartPath,shapeId:shape.id},false,local([group]));
    compare({masterPartPath,shapeId:shape.id},true,local([shape,group]));
  }
}finally{doc.close()}
writeFileSync(join(output,'report.json'),JSON.stringify(report,null,2)+'\n');
console.log('Matched',report.cases.length,'decks',report.clipping,'envelopes');
