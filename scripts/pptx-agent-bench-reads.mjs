import assert from 'node:assert/strict';

export const queries=[];
const first={slideId:'256',shapeId:'2'};
const handout='ppt/handoutMasters/handoutMaster1.xml';
const chart={slideId:'257',shapeId:'6'};
const cmd=(kind,args)=>({kind:'presentation.'+kind,...args});
const batch=(...commands)=>({kind:'document.batch',commands});
const paragraphs=text=>[{runs:[{text}]}];
const rename=(shapeId,slideId='256')=>cmd('setShapeName',{slideId,shapeId,name:'Revision probe'});
const hide=c=>cmd('setSlideHidden',{slideId:c.ast.slides[0].id,hidden:!c.ast.slides[0].hidden});
const query=(id,key,change,probe)=>{
  queries.push([id,key,async c=>{
    c.step='open';await c.open();
    const plan=typeof change==='function'?await change(c):change;
    async function sample(phase){
      c.step=phase;
      const modified=phase==='live'||phase==='reloaded';
      const once=async pass=>{
        if(c.turn)await c.turn(phase+'-'+pass);
        c.step=phase+'-'+pass;
        let serial;
        const snapshot=async()=>serial??=(await c.read({scope:'slide',page:1,limit:1},undefined,'get-snapshot')).snapshot;
        const read=async (scope,options={},label=scope)=>{
          const args={...options};
          if(['region','layout','plan'].includes(scope)||args.offset>0)args.snapshot=await snapshot();
          const data=await c.read({scope,...args},undefined,label);
          serial??=data.snapshot;assert.equal(serial,data.snapshot);
          return data.pptx;
        };
        const result=await probe(c,read,modified,snapshot);
        return result;
      };
      const a=await once('first'),b=await once('repeat');
      assert.deepEqual(a,b,'repeat projection mismatch');
      // Additional paired steady-state requests are kept separate from the
      // first two reads. Do not treat them as independent process samples.
      if(phase==='live'&&!Object.hasOwn(c.checks,'live'))for(let i=0;i<(c.warmReads??0);i++){
        assert.deepEqual(await once('warm-'+(i+1)),a,'steady-state projection mismatch');
      }
      c.checks[phase]=a;
      return a;
    }
    await sample('original');
    c.step='edit';await c.edit(plan);c.diskUnchanged();
    const changed=await sample('live');c.diskUnchanged();
    if(c.restore){
      c.step='restore';const started=c.now();await c.edit(c.restore);
      await sample('restored');c.record('restore-reviewed',started);await c.undo();
      assert.deepEqual(await sample('live'),changed);
    }
    c.step='save';const save=await c.save();
    assert(save.changed.length>0);
    c.step='reopen';await c.reopen();const reloaded=await sample('reloaded');
    assert.deepEqual(changed,reloaded,'projection after save/reopen');
  }]);
};

query('Q-01','P046',hide,async(c,r)=>{
  const overview=await r('overview',{limit:4});
  const noScope=(await c.read({limit:4})).pptx;
  assert.deepEqual(noScope,overview);
  const page=await r('slide',{page:1,limit:4});
  assert.deepEqual((await c.read({page:1,limit:4})).pptx,page);
  assert.deepEqual((await c.read({limit:4},1,'legacy-page')).pptx,page);
  assert.equal(page.slide.hidden,c.ast.slides[0].hidden);
  return [overview.slides.total,page.slide.slideId,page.slide.hidden,page.shapes.items.length];
});
query('Q-02','P089',cmd('setAuxiliaryMasterPlaceholder',{masterPartPath:handout,shapeId:'2',
  bounds:{x:1016000,y:250000,width:1920000,height:400000}}),async(c,r,changed)=>{
  const read=masterPartPath=>r('auxiliary-master',{masterPartPath,shapeId:'2'});
  const h=(await read(handout)).shape,n=(await read('ppt/notesMasters/notesMaster1.xml')).shape;
  assert.equal(h.bounds.x,changed?1016000:635000);assert.notEqual(h.nodeId,n.nodeId);
  assert.equal(n.text,'Inspection reference');
  return [h.nodeId,h.bounds.x,n.nodeId];
});
query('Q-03','P065',cmd('setShapeLocks',{slideId:'256',shapeId:'9',locks:{noSelect:true}}),async(c,r,changed)=>{
  const target={slideId:'256',shapeId:'9'};
  const ops=(await r('capabilities',target)).capabilities;
  const crop=cmd('setImageCrop',{...target,crop:{left:7,right:4,top:0,bottom:2}});
  const trial=()=>c.unchanged(()=>c.tool('document_edit',{revision:c.revision,dryRun:true,enterEdit:true,command:crop},'crop-trial'));
  if(changed){assert(ops.operations.every(o=>o.status==='blocked'));await assert.rejects(trial)}
  else {assert(ops.operations.some(o=>o.command===crop.kind&&o.status==='candidate'));await trial()}
  return [ops.operations.length,ops.reason];
});
export function changeSeries(c,target=chart){
  const original=c.ast.slides.find(slide=>slide.id===target.slideId).elements.find(shape=>shape.id===target.shapeId);
  const series=original.series.map(({index,values})=>({index,values:index?values:values.map((v,i)=>i===1?71:v)}));
  return cmd('setChartData',{...target,series});
}
query('Q-04','P078',changeSeries,async(c,r,changed)=>{
  const point=(await r('chart',{...chart,seriesIndex:0,pointIndex:1},'point')).chart;
  const all=(await r('chart',{...chart,seriesIndex:0},'series')).chart.series;
  const source=(await r('chart',{...chart,detail:true},'workbook')).chart.source;
  assert.equal(point.series.selectedPoint.value,changed?71:39);
  assert.deepEqual(all.points.items.map(p=>p.value),[42,changed?71:39,52]);
  assert.equal(point.pointSource.reference,'B3');assert.equal(point.pointSource.matchesCache,true);
  assert.equal(source.kind,'embedded');
  return [source.kind,point.pointSource.reference,...all.points.items.map(p=>p.value)];
});
const thread={slideId:'256',commentId:'{67D18DC0-BD0A-4EF5-9E89-41A2410AA182}'};
query('Q-05','P144',cmd('replyModernComment',{...thread,authorName:'Erin Lock',authorInitials:'EL',
  authorProviderId:'fictional-local',authorUserId:'erin-lock',createdAt:'2026-03-18T10:30:00.000Z',text:'Test reply'}),
async(c,r,changed)=>{
  const root=(await r('comments',{page:1,detail:true})).comments.items.find(x=>x.commentId===thread.commentId);
  const selected=await r('comments',{page:1,commentId:root.nodeId,detail:true},'thread');
  assert.equal(selected.replies.total,changed?1:0);
  const comments=[];
  for(let page=1;page<=c.ast.slides.length;page++)comments.push(...(await r('comments',{page,detail:true,limit:100},'all-pages')).comments.items);
  const authors=new Set(comments.map(x=>x.authorId));
  assert.equal(comments.length,6);assert.equal(authors.size,4);
  if(changed)assert.equal(selected.replies.items[0].authorName,'Erin Lock');
  return [root.replies.total,comments.length,authors.size];
});
for(const kind of ['one-page','section'])query('Q-06','P115',async c=>{
  c.checks.variant=kind;c.referenceId=await c.reference();
  return kind==='one-page'?hide(c):cmd('moveSection',{sectionId:c.ast.sections[1].id,position:0});
},async(c,r,changed)=>{
  const compare=against=>({scope:'comparison',against,limit:100});
  const result=await r('comparison',compare({id:c.referenceId}),'forward');
  const reverse=(await c.unchanged(()=>c.tool('document_read',{id:c.referenceId,pptx:compare({id:c.id})},'reverse'))).content.pptx;
  assert.equal(result.baseline.snapshot,reverse.current.snapshot);assert.equal(result.current.snapshot,reverse.baseline.snapshot);
  assert.equal(result.differences.total>0,changed);
  c.trace.steps.at(-1).comparison={forward:result.differences.items,reverse:reverse.differences.items};
  assert.equal(result.differences.total,reverse.differences.total);
  const items=result.differences.items;
  const ambiguous=items.filter(i=>i.kind==='slide-ambiguous');
  if(ambiguous.length){
    // P115 repeats page content. After a cold reopen, the file identity has
    // changed, so ambiguous matches must be presented for confirmation.
    assert.equal(ambiguous.length,5);assert(ambiguous.every(i=>i.requiresConfirmation));
    const duplicated=new Set(c.ast.slides.map(s=>s.id).filter(id=>id!=='415'));
    assert.deepEqual(new Set(ambiguous.flatMap(row=>row.before)),duplicated);
    assert.deepEqual(new Set(ambiguous.flatMap(row=>row.after)),duplicated);
  }
  if(changed&&kind==='section') {
    assert.equal(items.find(i=>i.field==='sections').after[0].name,'Calibration');
    assert.equal(items.filter(i=>i.kind==='slide-moved').length,ambiguous.length?0:2);
  }
  if(changed&&kind==='one-page'&&!ambiguous.length)assert.equal(items.find(i=>i.field==='hidden').after,true);
  const first=(await r('slide',{page:1})).slide;
  assert.equal(first.slideId,changed&&kind==='section'?'258':'256');
  assert.equal(first.hidden,changed&&kind==='one-page');
  return [first.slideId,first.hidden,c.ast.slides.length];
});
query('Q-07','P136',c=>cmd('replaceImage',{slideId:'257',shapeId:'5',mimeType:'image/png',
  dataBase64:Buffer.from(c.native.readPreviewResource(c.ast.slides[0].elements[0].resourceId).bytes).toString('base64')}),
async(c,r,changed)=>{
  const all=await r('delivery',{issueKind:'unavailable-image'});
  const page=await r('delivery',{page:2,issueKind:'unavailable-image'});
  assert.equal(all.issues.total,changed?0:1);assert.equal(all.issues.total,page.issues.total);
  c.trace.steps.at(-1).packageParts=c.native.ast().source.parts.length;
  return [all.status,all.issues.total,all.issues.items.map(i=>i.page)];
});
query('Q-08','P110',c=>cmd('changeDiagramNodeLevel',{slideId:'257',shapeId:'31',
  nodeId:c.ast.slides[1].elements[0].diagram.hierarchy.find(n=>n.title==='Gauge audit').id,direction:'promote'}),
async(c,r,changed)=>{
  const target={slideId:'257',shapeId:'31',detail:true};
  const nodeId=c.ast.slides[1].elements[0].diagram.hierarchy.find(n=>n.title==='Gauge audit').id;
  const one=(await r('diagram',{...target,nodeId},'one-node')).nodes.items[0];
  const all=await r('diagram',{...target,limit:100},'all-nodes');
  assert.equal(one.hierarchy.depth,changed?4:5);
  assert.deepEqual(one,all.nodes.items.find(n=>n.id===nodeId));
  return [one.hierarchy.depth,all.nodes.total,all.connections.total];
});
query('Q-09','P092',cmd('setTextBoxProperties',{slideId:'256',shapeId:'4',properties:{leftInset:48}}),async(c,r)=>{
  const detail=await r('layout',{page:1,shapeId:'4'});
  const all=await r('layout',{page:1,limit:100});
  assert(detail.boxes.total>0&&all.boxes.total>=detail.boxes.total);
  assert(detail.lineCount>0);
  return [detail.lineCount,detail.boxes.total,all.boxes.total,detail.layoutHash];
});
query('Q-10','P120',cmd('setSlideMasterPalette',{masterPartPath:'ppt/slideMasters/slideMaster1.xml',colors:{accent2:'#A24636'}}),
async(c,r,changed)=>{
  const material=(await r('slide',{page:1})).slide;
  const one=await r('master',{masterPartPath:material.master.partPath,detail:true});
  const all=await r('master',{limit:100});
  assert.equal(all.masters.total,3);assert.equal(one.master.partPath,material.master.partPath);
  assert.equal(one.master.theme.colors.accent2,changed?'#A24636':'#B23E35');
  assert.equal(one.referencedBy.total,4);
  for(const page of c.ast.slides)assert.equal(page.theme.colors.accent2,
    changed&&page.master.partPath===one.master.partPath?'#A24636':'#B23E35');
  return [all.masters.total,one.referencedBy.total,one.master.partPath];
});
const equation={slideId:'256',shapeId:'4',paragraph:0,equation:0},denom='0.0.1.0.2';
query('Q-11','P096',cmd('setMathSlot',{...equation,address:denom,expected:'4',text:'19'}),
async(c,r,changed)=>{
  const slot=await r('math',{...equation,address:denom},'slot');
  assert.equal(slot.node.expected,changed?'19':'4');
  const page=await r('slide',{page:1});
  const runs=[];
  for(const shape of page.shapes.items){
    const text=await r('text',{page:1,shapeId:shape.shapeId});
    runs.push(...text.paragraphs.items.flatMap(p=>p.runs.items.filter(run=>run.math)));
  }
  assert.equal(runs.length,1);
  let count=0;
  const offsets=[''],texts=[];
  while(offsets.length){
    const address=offsets.shift();
    const current=await r('math',{...equation,...(address?{address}:{})},'all-math');
    count++;if(current.node.text)texts.push(current.node.text);
    assert.equal(current.children.total,current.children.items.length);
    offsets.push(...current.children.items.map(n=>n.address));
  }
  assert(texts.includes(slot.node.expected));return [count,texts];
});
const consumeResource=async(c,resourceId,label)=>{
  const value=await c.unchanged(()=>c.measure('native-resource',()=>c.native.readPreviewResource(resourceId),{label}));
  assert(value.bytes.length);c.trace.steps.at(-1).assetBytes=value.bytes.length;
  return [value.bytes.length,c.hash(value.bytes)];
};
query('Q-12','P126',cmd('setImageCrop',{slideId:'256',shapeId:'87',crop:{left:6,right:5,top:2,bottom:1}}),
async(c,r,changed,snapshot)=>{
  const model=(await r('model3d',{page:1,shapeId:'87'})).models.items[0];
  assert.equal(model.fallback.crop.left,changed?6:0);
  const data=await consumeResource(c,model.resourceId,'model');
  // Every request in the optional repeated group uses the same authorized
  // descriptor and separately tests the revision refusal and byte digest.
  if(c.modelResource)for(let i=0;i<c.modelBurst;i++) {
    assert.deepEqual(await c.scopedResource(model.resourceId,'model/gltf-binary'),data);
  }
  const image=await c.render({resource:model.fallback.resourceId,snapshot:await snapshot()},'poster');
  assert.equal(image.digest,(await consumeResource(c,model.fallback.resourceId,'preview'))[1]);
  return [model.drawingId,model.fallback.crop.left,data,image.digest];
});
query('Q-13','P060',cmd('setNotesText',{slideId:'256',paragraphs:paragraphs('First note')}),async(c,r,changed)=>{
  const source=await r('slide',{page:1}),first=await r('notes',{page:1});
  const all=[];
  for(let page=1;page<=c.ast.slides.length;page++)all.push((await r('notes',{page},'all-notes')).notes.lines.items.map(i=>i.text));
  assert.equal(all.length,5);assert.equal(first.notes.lines.items[0].text,all[0][0]);
  assert.equal(all[0][0]==='First note',changed);
  c.body??=source.shapes;assert.deepEqual(source.shapes,c.body);
  return all;
});
for(const key of ['B30','B100','B300'])query('Q-14',key,hide,async(c,r)=>{
  const {slides}=await r('overview',{limit:4});
  assert.equal(slides.total,Number(c.key.slice(1)));assert.equal(slides.items.length,4);
  assert.equal(slides.items[0].hidden,c.ast.slides[0].hidden);
  return [slides.total,slides.items[0].hidden];
});
const transform=(slideId,shapeId,bounds)=>cmd('setShapeTransform',{slideId,shapeId,bounds});
const bounds=(c,page,id)=>c.ast.slides[page-1].elements.find(s=>s.id===id).bounds;
query('Q-15','P047',c=>transform('258','8',{...bounds(c,3,'8'),x:12700}),async(c,r,changed)=>{
  const target={slideId:'258',shapeId:'8'};
  const group=(await r('shape',target)).shape;
  assert.equal(group.bounds.x,changed?12700:0);
  const trial=shapeId=>c.unchanged(()=>c.tool('document_edit',{revision:c.revision,dryRun:true,enterEdit:true,
    command:transform('258',shapeId,{...group.bounds,x:group.bounds.x+12700})},shapeId==='8'?'legal':'invalid'));
  const {preflight}=await trial('8');
  assert(preflight.valid&&preflight.wouldChange);
  assert.equal(preflight.baseRevision,c.revision);
  assert.deepEqual(preflight.affectedSlideIds,['258']);
  assert.deepEqual(preflight.changedNodeIds,['pptx:shape:258:8']);
  assert.deepEqual(preflight.resourceChanges,{added:[],removed:[]});
  await assert.rejects(()=>trial('9999'));
  const plan=await r('plan',{action:'title-styles',style:{bold:true}});
  return [group.bounds.x,group.childCount,plan.wouldChange];
});
query('Q-16','P064',c=>{
  const original=bounds(c,1,'2');
  c.restore=transform('256','2',original);return transform('256','2',{...original,x:-12700});
},async(c,r,changed)=>{
  const page=await r('quality',{page:1,issueKind:'overflow'}),all=await r('quality',{issueKind:'overflow'});
  assert.equal(all.issues.total,changed?1:0);assert.deepEqual(all.issues.items,page.issues.items);
  if(changed)assert.equal(all.issues.items[0].excess.left,12700);
  return [all.issues.total,all.pages,all.drawings,all.testedPairs];
});
export function childCenter(c){
  const group=c.ast.slides[2].elements.find(e=>e.id==='79');
  const child=group.children.find(e=>e.id==='78'),leaf=child.children.find(e=>e.id==='71');
  const project=(point,parent)=>{
    const frame=parent.childBounds,b=parent.bounds;
    const x=((point.x-frame.x)/frame.width-.5)*b.width*(parent.flipHorizontal?-1:1);
    const y=((point.y-frame.y)/frame.height-.5)*b.height*(parent.flipVertical?-1:1);
    const rad=(parent.rotation??0)*Math.PI/180;
    return {x:b.x+b.width/2+x*Math.cos(rad)-y*Math.sin(rad),y:b.y+b.height/2+x*Math.sin(rad)+y*Math.cos(rad)};
  };
  const b=leaf.bounds;
  return project(project({x:b.x+b.width/2,y:b.y+b.height/2},child),group);
}
query('Q-17','P131',c=>transform('258','79',{...bounds(c,3,'79'),x:2100000}),async(c,r)=>{
  const center=await c.measure('project-center',()=>childCenter(c));
  const hit=async(region,label)=>(await r('region',{slideId:'258',region,limit:100},label)).hits;
  const small=await hit({x:center.x-1,y:center.y-1,width:2,height:2},'small');
  const all=await hit({x:0,y:0,...c.ast.slideSize},'full');
  const leaf=small.items.find(i=>i.shapeId==='71');
  assert.deepEqual(leaf.groupPath,['79','78']);assert.equal(leaf.intersection.length,4);
  assert(all.items.some(i=>i.groupPath.includes('92')));
  return [small.total,all.total,Math.round(center.x),Math.round(center.y)];
});
query('Q-18','P101',rename('90'),async(c,r,changed,snapshot)=>{
  const resources=(await r('resources',{limit:100})).resources;
  const ids=resources.items.map(e=>e.partPath);
  assert.equal(new Set(ids).size,resources.total);
  const media=[];
  for(const source of resources.items.filter(e=>/^audio|^video/u.test(e.mimeType))){
    const expected=await consumeResource(c,source.partPath,source.mimeType);
    const received=await c.scopedResource(source.partPath,source.mimeType);
    assert.deepEqual(received,expected);
    media.push(received);
    await assert.rejects(async()=>c.render({resource:source.partPath,snapshot:await snapshot()},'non-image'));
  }
  assert.equal(media.length,2);
  const title=(await r('shape',{page:1,shapeId:'90'})).shape.name;
  assert.equal(title==='Revision probe',changed);
  return [resources.total,media,title];
});
async function collect(read,scope,fields,key,limit,label=scope){
  const items=[];
  let offset=0,total;
  do{
    const row=await read(scope,{...fields,offset,limit},label+(offset?'-more':'-first'));
    const part=row[key];
    total??=part.total;
    assert.equal(part.total,total);assert.equal(part.offset,offset);
    items.push(...part.items);offset=part.nextOffset;
    if(offset!==undefined)assert.equal(offset,items.length);
  }while(offset!==undefined);
  assert.equal(items.length,total);return items;
}
query('Q-19','P058',rename('5','271'),async(c,r,changed)=>{
  const hits=await collect(r,'search',{query:'Calibration'},'matches',1);
  const grouped=(await r('search',{query:'Checkpoint: Calibration Ω-17'},'cross-run')).matches;
  const missing=(await r('search',{query:'Definitely absent ǝ'},'zero')).matches;
  assert.equal(grouped.total,1);assert.equal(grouped.items[0].name==='Revision probe',changed);
  assert.equal(missing.total,0);assert.deepEqual(hits.map(h=>h.slideId),['256','271','271','273']);
  assert.equal(hits[3].target,'cell');
  return hits.map(h=>[h.slideId,h.shape,h.name,h.offset]);
});
query('Q-20','P130',rename('71','258'),async(c,r,changed)=>{
  const path=[];
  for(const shapeId of ['79','78','71']){
    const shape=(await r('shape',{slideId:'258',shapeId},'depth-'+path.length)).shape;
    assert.deepEqual(shape.groupPath,path);path.push(shape.shapeId);
    assert.equal(shape.name==='Revision probe',changed&&shapeId==='71');
  }
  const {x,y}=await c.measure('project-center',()=>childCenter(c));
  const region=await r('region',{slideId:'258',region:{x:x-1,y:y-1,width:2,height:2}});
  assert(region.hits.items.some(i=>i.shapeId==='71'));
  return [path,Math.round(x),Math.round(y)];
});
query('Q-21','B300',c=>{
  c.order=c.ast.slides.map(s=>s.id);
  return cmd('moveSlide',{slideId:c.order[0],position:149});
},async(c,r,changed)=>{
  const order=[...c.order];if(changed)order.splice(149,0,order.shift());
  assert.equal(order.length,300);
  const data=[];
  for(const page of [1,150,300]){
    const byPage=await r('slide',{page},'page-'+page);
    const byId=await r('slide',{slideId:c.order[page-1]},'slideId-'+page);
    assert.equal(byPage.slide.slideId,order[page-1]);
    assert.equal(byId.slide.page,order.indexOf(c.order[page-1])+1);
    data.push([byPage.slide.slideId,byId.slide.page]);
  }
  return data;
});
query('Q-22','P115',hide,async(c,r,changed)=>{
  const order=c.ast.slides.map(s=>s.id);
  for(const limit of [4,24,100]){
    const pages=await collect(r,'slides',{},'slides',limit,'batch-'+limit);
    assert.deepEqual(pages.map(s=>s.slideId),order);assert.equal(pages[0].hidden,changed);
  }
  return [order.length,changed];
});
query('Q-23','P087',cmd('setSlideMasterPalette',{masterPartPath:'ppt/slideMasters/slideMaster1.xml',colors:{accent2:'#A24636'}}),
async(c,r,changed)=>{
  const styles=(await r('styles',{page:1})).runs;
  const color=id=>styles.items.find(i=>i.shapeId===id).effective.color;
  const master=(await r('master',{masterPartPath:'ppt/slideMasters/slideMaster1.xml',detail:true},'theme')).master;
  assert.equal(master.theme.colors.accent2,changed?'#A24636':'#B23E35');
  assert.equal(master.theme.colors.accent2,c.ast.slides[0].theme.colors.accent2);
  assert.equal(color('2'),'#15364E');assert.equal(color('4'),'#203C50');
  return [styles.total,color('2'),color('4'),master.theme.colors.accent2];
});
const table={slideId:'256',shapeId:'6'},cellId='6:cell:0:0';
query('Q-24','P076',cmd('setTableCellText',{...table,cellId,paragraphs:paragraphs('Route 121')}),async(c,r,changed)=>{
  const cell=(await r('table',{...table,cellId},'cell')).cell;
  const selected=(await r('table',{...table,offset:6,limit:6},'row')).cells;
  const all=(await r('table',{...table,limit:100},'table')).cells;
  assert.equal(cell.text,changed?'Route 121':'Route');
  assert.equal(all.total,30);assert.equal(selected.items.length,6);
  assert.deepEqual(selected.items,all.items.slice(6,12));
  assert(all.items.every(x=>x.row+x.rowSpan<=5&&x.column+x.columnSpan<=6));
  assert.equal(cell.text,all.items[0].text);
  return [cell.text,all.total,selected.items.map(x=>x.text)];
});
const layout='ppt/slideLayouts/slideLayout1.xml';
query('Q-25','P063',cmd('setSlideLayout',{slideId:'256',layoutPartPath:layout}),async(c,r,changed)=>{
  const current=await r('template',{page:1}),requested=await r('template',{page:1,layoutPartPath:layout},'layout');
  assert.equal(current.layoutPartPath===layout,changed);
  assert.equal(requested.layoutPartPath,layout);
  return [current.layoutPartPath,current.roles,current.slots.total,current.slots.items.map(s=>s.shapeId??null)];
});
const mixed={slideId:'256',shapeId:'4'};
query('Q-26','P068',cmd('setShapeTextCharacters',{...mixed,replacements:[
  {paragraphIndex:0,runIndex:2,expected:'FE',text:'ND'}]}),async(c,r,changed)=>{
  const whole=await r('text',mixed);
  const range=(start,end)=>r('text',{...mixed,range:{start,end}},'range-'+start);
  const split=await range(5,9),cjk=await range(18,23),astral=await range(24,26);
  assert.equal(whole.offsets.unit,'utf16');assert.equal(whole.offsets.length,26);
  assert.equal(split.text,changed?'SAND':'SAFE');assert.equal(split.runs.total,2);
  assert.equal(cjk.text,'交接 Ω号');assert.equal(astral.text,'𐐷');
  assert.equal(whole.paragraphs.items.map(row=>row.text).join('\n').slice(5,9),split.text);
  return [whole.paragraphs.total,split.text,cjk.text,astral.text];
});
query('Q-27','P095',cmd('updateAnimation',{slideId:'305',animationId:'17',delayMs:350,durationMs:800}),async(c,r,changed)=>{
  const target=await r('timing',{page:5,query:'spTgt',limit:100},'target');
  const whole=await collect(r,'timing',{page:5,detail:true},'nodes',100,'tree');
  const one=target.animations.items.find(a=>a.id==='17');
  assert.equal(one.targetShapeId,'2');assert.equal(one.durationMs,changed?800:400);
  const conditions=whole.filter(n=>n.name.localName==='cond');
  assert.equal(conditions.length,changed?7:6);
  if(changed){
    assert.equal(one.delayMs,350);
    assert(conditions.some(n=>n.effectiveAttributes.delay.value==='350'));
  }
  const targets=nodes=>nodes.filter(n=>n.name.localName==='spTgt').map(n=>n.path);
  assert.deepEqual(targets(target.nodes.items),targets(whole));
  return [one.durationMs,one.delayMs,target.nodes.total,target.animations.total,whole.length,conditions.length];
});
query('Q-28','P101',c=>transform('256','2',{...bounds(c,1,'2'),x:1524000}),async(c,r,changed,snapshot)=>{
  const pictures=[];
  for(const width of [960,240]){
    const page=await c.render({page:1,width,snapshot:await snapshot()},'page-'+width);
    assert.equal(page.meta.width,width);pictures.push([width,page.digest,page.length]);
  }
  if(changed)assert(pictures.every((p,i)=>p[1]!==c.checks.original[i][1]));
  return pictures;
});
query('Q-29','P070',c=>cmd('replaceImage',{slideId:'256',shapeId:'5',mimeType:'image/png',
  dataBase64:Buffer.from(c.native.readPreviewResource('ppt/media/image5.png').bytes).toString('base64')}),
async(c,r,changed,snapshot)=>{
  const resource=async shapeId=>(await r('shape',{page:1,shapeId})).shape.resourceId;
  const current=await resource('5'),shared=await resource('6');
  assert.equal(shared,await resource('8'));assert.equal(current!==shared,changed);
  const version=await snapshot();c.initialVersion??=version;
  const render=(resource,label)=>c.render({resource,snapshot:version},label);
  const a=await render(current,'current'),b=await render(shared,'shared');
  assert.equal(a.digest!==b.digest,changed);
  if(changed){
    assert.equal(b.digest,c.checks.original[0]);
    await assert.rejects(()=>c.render({resource:shared,snapshot:c.initialVersion},'old-snapshot'));
  }
  await assert.rejects(()=>render('ppt/media/missing.png','missing'));
  return [b.digest,a.digest];
});
