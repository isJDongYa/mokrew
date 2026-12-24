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
import {readFileSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {pathToFileURL} from 'node:url';
import {createHash} from 'node:crypto';
import {strFromU8,unzipSync} from 'fflate';
import {pptxGuideDesktopDriver} from './check-pptx-slide-guides-desktop.mjs';

const file='pptx-49-native-office-math-and-subexpressions.pptx';
const sha=b=>createHash('sha256').update(b).digest('hex');
export const expressionFlowFixtures=[file];
const shapeId='2',slideId='257';
const set=(shapeId,address,expected,text)=>({kind:'presentation.setMathSlot',shapeId,slideId,paragraph:0,equation:0,address,expected,text});
const surface=n=>'.document-body .slide-surface[data-document-page="'+n+'"]:not([hidden])';

function measure(model) {
  const list=model.lines;
  assert.deepEqual(model.clippedRanges,[]);
  assert.deepEqual(model.limitations,[]);
  const line=list.find(l=>l.equations?.length);
  const eq=line.equations[0];
  assert.equal(eq.baseline[0].y,line.baseline[0].y);
  const ranges=list.map(({start,end,bounds,baseline})=>{
    const glyphs=model.characters.items.filter(c=>c.start>=start && c.end<=end);
    const ys=glyphs.flatMap(c=>c.polygon.map(p=>p.y));
    const top=Math.min(...ys),bottom=Math.max(...ys),y=baseline[0].y;
    assert.ok(top>=bounds.y-1&&bottom<=bounds.y+bounds.height+1);
    return {start,end,y,ascent:y-top,descent:bottom-y,top,bottom,bounds};
  });
  return {ranges,base:eq.baseline[0].y,glyphs:eq.glyphs.length,rules:eq.rules.map(r=>r.kind),line:list.indexOf(line),
    ink:model.characters.items.map(({start,end,polygon})=>({start,end,polygon}))};
}

export async function checkExpressionFlow(ctx){
  const {tree,host,workspace,activeDocument,until,ui,evaluate,openOffice,shot,saveDocument,reopenSavedOffice,project,savedChecklistSamples:out}=ctx;
  const {createPptxDocumentSession:open}=await import(pathToFileURL(join(tree,'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime/session.js')));
  const path=join(project,file),bytes=readFileSync(path);
  const report={file,source:sha(bytes),build:sha(readFileSync(join(tree,'tree-lock.json'))),stages:[]};
  const write=()=>writeFileSync(join(out,'expression.json'),JSON.stringify(report,null,2));
  const d=open(path,bytes);
  // Retain page 2's original radical and matrix. Add one constrained mixed
  // title on that page through the same AST editor used by the UI.
  try {
    const shape=d.ast().presentation.slides[1].elements.find(e=>e.id===shapeId);
    const runs=[{text:'Mass ',fontSize:29},{text:'2',fontSize:17,baseline:30},
      {text:'i ',fontSize:16,baseline:-20},{text:' check',fontSize:18}];
    const apply=(kind,value)=>d.apply({kind:'presentation.'+kind,slideId,shapeId,...value});
    apply('setShapeText',{paragraphs:[{runs}]});
    apply('insertMath',{range:{start:8,end:8},text:'x/8'});
    apply('setShapeTransform',{bounds:{...shape.bounds,width:1500000,height:3300000}});
    const prepared=d.serialize();
    writeFileSync(path,prepared);
    writeFileSync(join(out,'prepared.pptx'),prepared);
    report.prepared=sha(prepared);
  }finally{d.close()}
  const g=pptxGuideDesktopDriver(ctx);
  await ctx.resize(1700,1050);
  await openOffice(file,'.document-body .slide-surface:not([hidden])');
  const start=await activeDocument();
  await ctx.hit('edit expressions','.document-mode[aria-label="编辑"]');
  const select=async n=>{
    const rev=(await g.status()).revision;
    await until(()=>evaluate('!!'+ui('.document-body [data-document-revision="'+rev+'"]')),'new page revision');
    if(!await evaluate('!!'+ui(surface(n))))await ctx.hit('pick page '+n,'.office-nav [data-slide-number="'+n+'"]');
    await until(()=>evaluate('!!'+ui(surface(n)+' [data-slide-shape="2"] math')),'native math');
  };
  const inspect=async(tag,page=2)=>{
    const id=await activeDocument();
    const status=await g.status();
    const session=host.runtime.tree.startById('mokrew.document.pptx').get(id).native;
    const slide=session.ast().presentation.slides[page-1];
    const query=async shapeId=>{
      const selector={scope:'layout',page,shapeId,detail:true};
      let agent=await host.runtime.dispatch('tool.invoke',{workspace:workspace.id,name:'document_read',input:{id,pptx:selector}});
      if(agent.detailResource)agent=JSON.parse(host.runtime.resources.bytes(agent.detailResource));
      assert.ok(agent.ok,agent.text?.slice(0,130));
      const answer=agent.value??JSON.parse(agent.text);
      assert.equal(answer.document.revision,status.revision);
      const model=answer.content.pptx.boxes.items.find(e=>e.shapeId===shapeId);
      return measure(model);
    };
    const expression=await query('2'),radical=await query('4');
    const ranges=slide.elements.find(e=>e.id==='2').textBody.paragraphs[0].runs;
    assert.deepEqual(ranges.slice(0,3).map(v=>[v.text,v.fontSize,v.baseline??0]),[['Mass ',29,0],['2',17,30],['i ',16,-20]]);
    const row={tag,page,id,slide:slide.id,cursor:status.cursor,revision:status.revision,expression,radical};
    report.stages.push(row);write();
    console.log(tag,expression.line,expression.ranges.map(v=>v.end),radical.base);
    return row;
  };
  await select(2);
  const initial=await inspect('original');
  assert.equal(initial.expression.line,0);
  assert.equal(initial.expression.ranges[0].end,12);
  await shot('before');
  const mutation={kind:'document.batch',commands:[set('4','0.0.2','t','t^3'),set('2','0.1','8','123/456')]};
  const change=async(command,key)=>{
    const result=await host.runtime.dispatch('tool.invoke',{workspace:workspace.id,name:'document_edit',
      input:{id:start,requestId:key,revision:(await g.status()).revision,command}});
    assert.ok(result.ok,result.text?.slice(0,210));
  };
  await change(mutation,'raise');
  const edited=await inspect('edited');
  assert.equal(edited.expression.line,1);
  assert.equal(edited.expression.ranges[0].end,8);
  assert.ok(edited.radical.ranges[0].bounds.height>initial.radical.ranges[0].bounds.height);
  assert.notEqual(edited.radical.base,initial.radical.base);
  assert.equal(edited.cursor,initial.cursor+1);
  await select(2);
  await shot('raised');
  for(const [action,expected] of [['撤销',initial],['重做',edited]]){
    await g.history(action);
    await until(async()=>(await g.status()).cursor===expected.cursor,action);
    const now=await inspect(action);
    assert.deepEqual(now.expression,expected.expression);
    assert.deepEqual(now.radical,expected.radical);
  }
  await change({kind:'presentation.duplicateSlide',slideId,name:'Expression copy'},'duplicate');
  await select(3);
  const copy=await inspect('duplicate',3);
  assert.deepEqual(copy.expression,edited.expression);
  assert.deepEqual(copy.radical,edited.radical);
  await g.history('撤销');
  await until(async()=>(await g.deck()).slides.length===2,'undo page copy');
  await g.history('重做');
  await until(async()=>(await g.deck()).slides.length===3,'redo page copy');
  await saveDocument();
  const saved=readFileSync(path);
  report.saved=sha(saved);
  writeFileSync(join(out,'saved.pptx'),saved);
  const parts=unzipSync(saved);
  for(const n of [2,3]){
    const xml=strFromU8(parts['ppt/slides/slide'+n+'.xml']);
    assert.ok((xml.match(/<m:oMath[ >]/g)??[]).length>=3);
    assert.match(xml,/<m:rad[ >]/);
    assert.match(xml,/<m:sSup[ >]/);
    assert.match(xml,/<m:f[ >]/);
    assert.doesNotMatch(xml,/<p:pic[ >]/);
  }
  await reopenSavedOffice(file,surface(3));
  assert.notEqual(await activeDocument(),start);
  const cold=await inspect('cold',3);
  assert.deepEqual(cold.expression,edited.expression);
  assert.deepEqual(cold.radical,edited.radical);
  const reopened=host.runtime.tree.startById('mokrew.document.pptx').get(cold.id).native;
  const check=await reopened.validateSchema({});
  assert.equal(check.invalidParts,0);
  report.invalid=check.invalidParts;
  const slot=await host.runtime.dispatch('document.preview',{id:cold.id,view:'pptx-agent-ast',
    selector:{scope:'math',slideId:cold.slide,shapeId:'4',paragraph:0,equation:0,address:'0.0.2.0.1'}});
  assert.equal(slot.content.pptx.node.expected,'3');
  report.slot=slot.content.pptx.node.expected;
  write();await shot('cold-copy');
}
