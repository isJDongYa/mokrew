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
import { installed } from './document-check.mjs';
import {designCases,prepareDesign,prepareDesignInput,runDesign} from './check-pptx-design-cases.mjs';
import assert from 'node:assert/strict';
import {createHash} from 'node:crypto';
import {copyFileSync,readFileSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {checkSessionDesktop} from './check-document-session-desktop.mjs';
import {typeInSlideShape} from './check-pptx-text-input.mjs';
const { createPptxDocumentSession: open } = await installed('growth.document.pptx/dist/engine/pptxRuntime/session.js');

const label=process.env.MOKREW_PPTX_REVIEW_CASE??'CM-04';
const samples={
  ...designCases,
  'CM-04':['pptx-05-hidden-slides-and-notes.pptx','Section A opening'],
  'CM-07':['pptx-60-smartart-process-and-hierarchy.pptx','Inspection title'],
  'PI-01':['arch07-pages-6bfcdeca99b1.pptx','ALPHA 417'],
  'PI-07':['pptx-05-hidden-slides-and-notes.pptx','Section A opening'],
};
const [file,initial]=samples[label];
const name=label+'-review.pptx';
export const reviewSamples=[file];
const digest=data=>createHash('sha256').update(data).digest('hex');
const targets=[['desktop-slides','12.1.29182'],['powerpoint','16.118.26121439']].map(([product,version])=>({
  product,version,platform:'macos',language:'zh-CN',fonts:'Courier New',purpose:'display',
}));
const createdAt='2026-12-18T08:00:00.000Z';
export function prepareReview(project){
  const bytes=readFileSync(join(project,file));
  const source=open(file,prepareDesignInput(label,bytes));
  try {
    prepareDesign(label,source);
    if(label==='CM-07'){
      // The corpus has separate diagram and equation samples. Add the
      // equation and a title through the same editor used for live changes.
      source.apply({kind:'presentation.insertMath',slideId:'256',text:'\\sqrt(y)/8'});
      source.apply({kind:'presentation.addTextShape',slideId:'256',text:initial,
        bounds:{x:500000,y:100000,width:7500000,height:800000}});
    }
    if(label==='PI-01'){
      for(const slideId of ['256','257']){
        source.apply({kind:'presentation.addAnimation',slideId,shapeId:'2',preset:slideId==='256'?'fly-in':'fade',trigger:'onClick'});
        source.apply({kind:'presentation.addComment',slideId,text:'Discussion '+slideId,authorName:'Reviewer',authorInitials:'RE',
          x:200,y:100,createdAt});
      }
    }
    writeFileSync(join(project,name),source.serialize());
  }finally{source.close()}
}

export async function checkReviewPresentation(ctx){
  const {host,call,until,ui,evaluate,savedChecklistSamples:out,activeDocument,project}=ctx;
  const base=readFileSync(join(project,name));
  const surface='.slide-surface[data-document-page="1"]:not([hidden])';
  const changed=initial+'2';
  const text=ui(surface);
  const show=value=>until(()=>evaluate('('+text+'?.textContent??"").includes('+JSON.stringify(value)+')'),'edited title '+value);
  const stages=[];
  const save=()=>writeFileSync(join(out,'review.json'),JSON.stringify({label,original:digest(base),source:digest(readFileSync(join(project,file))),stages},null,2)+'\n');
  const check=async(read,stage)=>{
    const page=(await read({pptx:{scope:'slide',slideId:'256'}})).content;
    const target=page.pptx.shapes.items.find(s=>s.text?.startsWith(initial));
    assert.ok(target);
    const shapeId=target.shapeId;
    const reply=await read({pptx:{scope:'shape',slideId:'256',shapeId,snapshot:page.snapshot,detail:true}});
    const value=reply.content.pptx.shape.text;
    const report=async object=>(await read({review:{stage:'save',targets,object}})).content;
    const title=await report(target.nodeId);
    const whole=await report('pptx:slide:256');
    for(const result of title.results){
      assert.deepEqual(result.checked,[target.nodeId]);
      assert.ok(!result.issues.some(i=>i.code.includes('-recipient-')));
    }
    for(const result of whole.results){
      assert.ok(result.checked.includes(target.nodeId));
      if(label==='CM-07'){
        for(const kind of ['math','diagram']){
          for(const phase of ['display','editing','roundtrip'])
            assert.ok(result.issues.some(i=>i.code===kind+'-recipient-'+phase && i.effect==='unknown'));
          assert.ok(result.issues.some(i=>i.code===kind+'-native-save' && i.effect==='preserve'));
        }
      }
    }
    if(stage) {stages.push({stage,value,title,whole});save()}
    return {value,reply,shapeId,slideId:'256',title,whole};
  };
  await checkSessionDesktop(ctx,{
    name,surface,initial,changed,show,query:read=>check(read),
    async manual({shapeId,value}){
      await typeInSlideShape(ctx,surface,shapeId,value.length,'2');
    },
    agent:()=>({kind:'presentation.replaceText',slideId:'256',search:initial,replacement:changed}),
  });
  let id=await activeDocument();
  const status=()=>host.runtime.dispatch('document.status',{id});
  const invoke=async(name,input)=>{
    let r=await host.runtime.dispatch('tool.invoke',{workspace:ctx.workspace.id,name,input:{...input,id}});
    if(r.detailResource)r=JSON.parse(host.runtime.resources.bytes(r.detailResource));
    assert.equal(r.ok,true,r.text);
    return r.value??JSON.parse(r.text);
  };
  const read=selector=>invoke('document_read',selector);
  let serial=0;
  const edit=async command=>{
    const before=await status();
    const receipt=await invoke('document_edit',{revision:before.revision,requestId:label+'-'+(++serial),command});
    assert.equal((await status()).cursor,before.cursor+1);
    stages.push({stage:'edit',command,receipt});
    save();
  };
  if((await status()).mode!=='edit')await ctx.hit('edit after reopen','button.document-mode[aria-label="编辑"]');
  await until(async()=>(await status()).mode==='edit','reopened edit mode');
  const cold=await check(read,'cold');
  assert.equal(cold.value,changed);
  async function identity(stage) {
    const request=(scope,slideId,flags={})=>read({pptx:{scope,slideId,detail:true,...flags}});
    const directory=(await read({pptx:{scope:'slides',detail:true}})).content;
    const pages=[];
    for(const slideId of ['256','257']){
      const shape=(await request('shape',slideId,{shapeId:'2'})).content.pptx.shape;
      assert.equal(shape.text,slideId==='256'?changed:'CONTROL 417');
      assert.equal(shape.nodeId,'pptx:shape:'+slideId+':2');
      const region={x:shape.bounds.x+5000,y:shape.bounds.y+5000,width:10000,height:10000};
      const hit=(await request('region',slideId,{region,snapshot:directory.snapshot})).content.pptx.hits.items;
      assert.ok(hit.some(h=>h.shapeId==='2'));
      const timing=(await request('timing',slideId)).content.pptx;
      assert.ok(timing.animations.items.some(a=>a.targetShapeId==='2' && a.preset===(slideId==='256'?'fly-in':'fade')));
      const comments=(await request('comments',slideId)).content.pptx;
      assert.ok(JSON.stringify(comments).includes('Discussion '+slideId));
      const thumbnail=(await host.runtime.dispatch('document.preview',{id,view:'pptx-agent-page',
        selector:{slideId,width:420,snapshot:directory.snapshot}})).content;
      writeFileSync(join(out,stage+'-'+slideId+'.png'),Buffer.from(thumbnail.bytes));
      pages.push({shape,hit,timing,comments,thumbnail:thumbnail.metadata.sha256});
    }
    stages.push({stage,directory,pages});save();
    return {pages,order:directory.pptx.slides.items.map(s=>s.slideId)};
  }
  let verifyRestored;
  if(designCases[label]){
    const record=(stage,data)=>{stages.push({stage,...data});save();console.log(stage)};
    verifyRestored=await runDesign({ctx,read,edit,status,targets,label,record,changed});
  }else if(label==='PI-01'){
    const start=await identity('before');
    const bounds={...start.pages[1].shape.bounds};
    bounds.x+=120000;
    await edit({kind:'presentation.setShapeTransform',slideId:'257',shapeId:'2',bounds});
    await edit({kind:'presentation.moveSlide',slideId:'257',position:0});
    const moved=await identity('after');
    assert.deepEqual(moved.order.slice(0,2),['257','256']);
    assert.deepEqual(moved.pages[1].shape.bounds,bounds);
    assert.deepEqual(moved.pages[0].shape.bounds,start.pages[0].shape.bounds);
  }else if(label==='PI-07'){
    const slides=(await read({pptx:{scope:'slides',detail:true}})).content.pptx.slides.items;
    const page=slides.find(s=>s.hidden);
    assert.ok(page);
    await edit({kind:'presentation.setSlideHidden',slideId:page.slideId,hidden:false});
    const paragraphs=[{runs:[{text:'Revision of notes only'}]}];
    await edit({kind:'presentation.setNotesText',slideId:page.slideId,paragraphs});
    const notes=await read({pptx:{scope:'notes',slideId:page.slideId}});
    assert.ok(JSON.stringify(notes.content.pptx).includes('Revision of notes only'));
    stages.push({stage:'notes',page,notes});save();
  }else{
    await edit({kind:'presentation.replaceText',slideId:'256',search:changed,replacement:changed+'3'});
    await show(changed+'3');
    assert.equal((await check(read,'continued')).value,changed+'3');
  }
  await ctx.shot('review-after-reopen');
  await ctx.saveDocument();
  await ctx.reopenSavedOffice(name,surface);
  id=await activeDocument();
  await check(read,'second-reopen');
  if(label==='PI-01')await identity('reopen');
  await verifyRestored?.();
  copyFileSync(join(project,name),join(out,'continued.pptx'));
  console.log('Review verified',label);
}
