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
import {readFileSync,writeFileSync,copyFileSync} from 'node:fs';
import {join} from 'node:path';
import {pptxGuideDesktopDriver} from './check-pptx-slide-guides-desktop.mjs';
import {changes,files,space,sha,vertical,distance} from './check-pptx-scene-boundaries.mjs';

export const sceneBoundaryFixtures=files;
const paper=n=>'.document-body .slide-surface[data-document-page="'+n+'"]:not([hidden])';
const drawing=(n,id)=>paper(n)+' [data-slide-text-object="slide:'+id+'"]';
const shape=(n,id)=>paper(n)+' [data-slide-shape="'+id+'"]';
const button=label=>'button[aria-label="'+label+'"]:not(:disabled)';
export async function checkSceneBoundariesDesktop(ctx){
  const {host,evaluate,ui,hit,activeDocument,until,resize,saveDocument,reopenSavedOffice,shot,savedChecklistSamples:out,project}=ctx;
  const {deck,status,open,edit,nextFrame,tab,tool,history}=pptxGuideDesktopDriver(ctx);
  const build=sha(readFileSync(join(process.env.MOKREW_DOCUMENT_TREE??'dist/tree','tree-lock.json')));
  const report={build,original:files.map(name=>sha(readFileSync(join(project,name)))),lines:[],shapes:[],flat:[]};
  const record=()=>writeFileSync(join(out,'measurements.json'),JSON.stringify(report,null,2)+'\n');
  async function ready(n){
    const revision=(await status()).revision;
    await until(()=>evaluate(ui(paper(n))+'?.dataset.documentRevision==='+JSON.stringify(String(revision))),'paint revision '+revision);
    await nextFrame();
  }
  async function submit(n,command){
    const {revision}=await status();
    await host.runtime.dispatch('document.command',{id:await activeDocument(),revision,command});
    await until(async()=>(await status()).revision!==revision,'commit '+command.kind);await ready(n);
  }
  async function restore(n,caption){
    const {revision}=await status();
    await history(caption);
    await until(async()=>(await status()).revision!==revision,'native history '+caption);
    await ready(n);
  }
  async function selectByName(id,name){
    await tab('视图');await tool('选择窗格');
    const entry='.office-properties:not([hidden]) [data-slide-object="'+id+'"] '+button(name);
    await until(()=>evaluate('!!'+ui(entry)),'list the native drawing '+name);
    await hit('select object by its structural name',entry);
    await hit('close the pane','.office-properties:not([hidden]) '+button('关闭窗格'));
    await tab('开始');await nextFrame();
  }
  function reportPage(stage,group,model) {
    const line=group.check('77',stage.includes('deleted'));
    const screen=p=>({x:model.rect.x+p.x*model.sx,y:model.rect.y+p.y*model.sy});
    const errors=line.positions.map((v,i)=>distance(screen(v),model.ends[i]));
    assert.ok(errors.every(x=>x<1),JSON.stringify({stage,line,model,errors}));
    report.lines.push({stage,line,ends:model.ends,errors,stroke:model.stroke,expectedStroke:model.expectedStroke,pageStroke:model.pageStroke,scaleX:model.scaleX,internal:model.internal});
  }
  async function groupFrame(stage){
    const pres=await deck(),slide=pres.slides[2];
    const group=space(slide);
    const metrics=await evaluate(`(()=>{
      const page=${ui(paper(3))},path=${ui(drawing(3,'77')+' > svg > path[d]')};
      if(!page||!path) return;
      const r=page.getBoundingClientRect();
      function trace(p){
        const m=p.getScreenCTM(),len=p.getTotalLength(),a=p.getPointAtLength(0),b=p.getPointAtLength(len);
        const ends=[a,b].map(v=>v.matrixTransform(m)).map(v=>({x:v.x,y:v.y}));
        const effect=p.getAttribute("vector-effect"),raw=parseFloat(getComputedStyle(p).strokeWidth);
        const pixels=Math.hypot(ends[1].x-ends[0].x,ends[1].y-ends[0].y);
        const stroke=effect==='non-scaling-stroke'?raw:raw*Math.abs(m.a*m.d-m.b*m.c)*len/pixels;
        const hit=p.ownerSVGElement.querySelector('.office-slide-stroke-hit > path');
        return {ends,stroke,raw,effect,hit:hit?.getAttribute('vector-effect'),hitWidth:hit?.getAttribute('stroke-width')};
      }
      return {rect:r.toJSON(),...trace(path),internal:trace(${ui(drawing(3,'73')+' > svg > path[d]')})};
    })()`);
    assert.ok(metrics,'paint connector 77');
    metrics.sx=metrics.rect.width/pres.slideSize.width;metrics.sy=metrics.rect.height/pres.slideSize.height;
    function normal(id){
      const pos=(x,y)=>group.point(id,{x,y});
      const a=pos(0,0),b=pos(1000000,0),c=pos(0,1000000);
      const determinant=Math.abs((b.x-a.x)*(c.y-a.y)-(c.x-a.x)*(b.y-a.y))/1e12;
      const {bounds,line}=group.shape(id);
      const tangent=distance(a,pos(bounds.width,bounds.height))/Math.hypot(bounds.width,bounds.height);
      return line.width*12700*metrics.sx*determinant/tangent;
    }
    metrics.pageStroke=group.shape('77').line.width*12700*metrics.sx;
    metrics.scaleX=group.nodes.get('77').parents.reduce((k,g)=>k*g.bounds.width/g.childBounds.width,1);
    metrics.expectedStroke=normal('77');
    metrics.internal.expectedStroke=normal('73');
    reportPage(stage,group,metrics);record();
    console.log(stage,metrics.expectedStroke,metrics.stroke,metrics.internal.expectedStroke,metrics.internal.stroke);
    for(const t of [metrics,metrics.internal]){
      assert.ok(Math.abs(t.expectedStroke-t.stroke)<.25,stage+' expected width '+t.expectedStroke+' saw '+t.stroke);
      assert.equal(t.hit,'non-scaling-stroke');assert.equal(t.hitWidth,'8');
    }
    return {group,metrics};
  }
  async function outline(phase){
    const {group,metrics}=await groupFrame(phase);
    const box=group.shape('71').bounds;
    const expected=[[0,0],[1,0],[1,1],[0,1]].map(([x,y])=>{
      const v=group.point('71',{x:x*box.width,y:y*box.height});
      return {x:metrics.rect.x+v.x*metrics.sx,y:metrics.rect.y+v.y*metrics.sy};
    });
    const info=await evaluate(`(()=>{
      const node=${ui(drawing(3,'71'))};
      const svg=node.querySelector(':scope > svg');
      const path=svg.querySelector('path[d]'),m=path.getScreenCTM(),r=path.getBoundingClientRect();
      const txt=node.querySelector('.slide-text-box');
      const positions=[[0,0],[1,0],[1,1],[0,1]];
      const corners=positions.map(([x,y])=>{
        const p=new DOMPoint(x*${box.width},y*${box.height}).matrixTransform(m);return {x:p.x,y:p.y};
      });
      const textCorners=positions.map(([x,y])=>{
        const dot=document.createElement('span');
        dot.style.cssText='position:absolute;display:block;width:0;height:0;margin:0;padding:0;border:0;left:'+100*x+'%;top:'+100*y+'%';
        txt.append(dot);const rect=dot.getBoundingClientRect();dot.remove();return {x:rect.x,y:rect.y};
      });
      const checks=[];
      for(const a of [.04,.5,.96])for(const b of [.04,.5,.96]){
        const x=r.x+r.width*a,y=r.y+r.height*b,p=new DOMPoint(x,y).matrixTransform(m.inverse());
        const hit=document.elementsFromPoint(x,y).some(el=>el.closest('[data-slide-text-object]')===node);
        checks.push({x,y,inside:path.isPointInFill(p),hit});
      }
      return {corners,textCorners,checks,matrix:[m.a,m.b,m.c,m.d,m.e,m.f],title:txt.textContent,
        stroke:parseFloat(getComputedStyle(${ui(drawing(3,'73')+' > svg > path[d]')}).strokeWidth)};
    })()`);
    const controls=await evaluate(`(()=>{
      const node=${ui(shape(3,'79'))};
      return [...node.querySelectorAll(':scope > .office-slide-resize-handles [data-direction]')].map(h=>{
        const r=h.getBoundingClientRect();return {key:h.dataset.direction,x:r.x+r.width/2,y:r.y+r.height/2};
      });
    })()`);
    const positions={nw:[0,0],ne:[1,0],sw:[0,1],se:[1,1]};
    const controlErrors=controls.filter(c=>Object.hasOwn(positions,c.key)).map(c=>{
      const [x,y]=positions[c.key],size=group.shape('79').bounds;
      const p=group.point('79',{x:size.width*x,y:size.height*y});
      return distance(c,{x:metrics.rect.x+p.x*metrics.sx,y:metrics.rect.y+p.y*metrics.sy});
    });
    const errors=key=>expected.map((p,i)=>distance(p,info[key][i]));
    const result={phase,expected,info,controls,controlErrors,errors:errors('corners'),textErrors:errors('textCorners')};
    report.shapes.push(result);record();
    console.log('shape',phase,result.errors,result.controlErrors);
    assert.equal(info.title.trim(),'Blueprint intake');
    assert.ok(result.errors.every(x=>x<1)&&result.textErrors.every(x=>x<1));
    assert.ok(info.checks.some(c=>c.inside&&c.hit)&&info.checks.some(c=>!c.inside&&!c.hit));
    assert.ok(info.checks.every(c=>c.inside===c.hit));
    assert.equal(metrics.effect,'non-scaling-stroke');
    assert.equal(controlErrors.length,4);assert.ok(controlErrors.every(x=>x<1));
  }

  await resize(1660,1020);
  await open(files[0]);
  const showThird=async()=>{
    await hit('show connector groups','.office-nav [data-slide-number="3"]');await ready(3);
  };
  await showThird();
  await groupFrame('authored');
  const labels=['scaled','outer-released','inner-released','deleted'];
  for(const [i,command]of changes.entries()){
    await submit(3,command);
    await groupFrame(labels[i]);
    if(i===0){
      await selectByName('79','Checkpoint assembly');
      await outline('turned');await shot('scene-turned');
    }
    await restore(3,'撤销');await groupFrame('undo-'+i);
    await restore(3,'重做');await groupFrame('redo-'+labels[i]);
  }
  await shot('scene-removed');
  await saveDocument();
  const disk=join(project,files[0]);
  copyFileSync(disk,join(out,'detached.pptx'));
  report.detached=sha(readFileSync(disk));
  await reopenSavedOffice(files[0],paper(1));await edit();await showThird();
  await groupFrame('reopened-deleted');await shot('scene-cold');
  await ctx.toggleMax(false);
  await open(files[1]);
  async function verifyLine(label){
    const line=(await deck()).slides[0].elements.find(s=>s.id==='4');
    await selectByName('4',line.name);
    const current=await status();
    const geometry=await evaluate(`(()=>{
      const node=${ui(shape(1,'4'))},path=node.querySelector('svg > path[d]');
      const m=path.getScreenCTM(),ends=[0,path.getTotalLength()].map(n=>{
        const p=path.getPointAtLength(n).matrixTransform(m);return {x:p.x,y:p.y};
      });
      return {selected:node.classList.contains('office-active-object'),ends,
        handles:node.querySelectorAll('.office-slide-resize-handle,.office-slide-rotate-handle').length,
        controls:node.querySelectorAll('[data-connector-end]').length,
        invalid:/NaN|Infinity/.test(node.outerHTML)};
    })()`);
    report.flat.push({label,bounds:line.bounds,geometry,revision:current.revision});record();
    assert.ok(geometry.selected&&!geometry.invalid);
    assert.equal(geometry.handles,0);assert.equal(geometry.controls,2);
    const [a,b]=geometry.ends;
    assert.ok(Number.isFinite(distance(a,b))&&distance(a,b)>100);
    assert.ok(Math.abs(line.bounds.width===0?a.x-b.x:a.y-b.y)<.05);
    await shot('line-'+label);
  }
  await verifyLine('horizontal');
  const lineCmd={kind:'presentation.setShapeTransform',slideId:'256',shapeId:'4',bounds:vertical};
  await submit(1,lineCmd);await verifyLine('vertical');
  const prior=await status();
  await assert.rejects(host.runtime.dispatch('document.command',{id:await activeDocument(),revision:prior.revision,
    command:{...lineCmd,bounds:{...vertical,height:0}}}),/line must/);
  assert.equal((await status()).revision,prior.revision);
  await restore(1,'撤销');await verifyLine('horizontal-undo');
  await restore(1,'重做');await verifyLine('vertical-redo');
  await saveDocument();
  copyFileSync(join(project,files[1]),join(out,'vertical.pptx'));
  report.vertical=sha(readFileSync(join(out,'vertical.pptx')));
  await reopenSavedOffice(files[1],paper(1));await edit();await verifyLine('vertical-reopened');
  record();
}
