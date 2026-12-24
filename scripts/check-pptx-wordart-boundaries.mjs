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
const { drawingTextWarpPaths } = await installed('document/dist/drawing/shape-geometry-core.js');

export const file='pptx-74-native-text-warp-and-wordart.pptx';
export const sha=bytes=>createHash('sha256').update(bytes).digest('hex');
export const commands=[
  {kind:'setShapeTransform',bounds:{x:1550000,y:1830000,width:6800000,height:3310000}},
  {kind:'setTextBoxProperties',properties:{textWarp:{preset:'textArchUp',adjustments:[{name:'adj',value:6300000}]}}},
  {kind:'setShapeStyle',fill:{color:'#E2F2FF'}},
  {kind:'setShapePreset',preset:'roundRect'},
  {kind:'setShapeAdjustment',handle:0,values:{adj:39000}},
  {kind:'formatTextRange',style:{fontFamily:'Times New Roman'}},
  {kind:'replaceText',search:'North Intake',replacement:'South Intake'},
].map(({kind,...patch})=>({kind:'presentation.'+kind,slideId:'256',shapeId:'741',...patch}));

// Two independent sets of DrawingML guides use the same name "adj" on this object.
export function describe(x,step){
  const {bounds:b,geometry:g,textBody}=x;
  const {runs}=textBody.paragraphs[0],r=runs[0],w=textBody.properties.textWarp;
  assert.equal(x.id,'741');
  assert.equal(x.text,step<7?'North Intake':'South Intake');
  assert.equal(runs.map(run=>run.text).join(''),x.text);
  for(const run of runs){
    assert.equal(run.fontFamily,step<6?'Arial':'Times New Roman');
    assert.equal(run.fontRoles.latin,run.fontFamily);
    assert.equal(run.fontSize,58);assert.equal(run.color,'#942770');
  }
  assert.equal(w.preset,'textArchUp');
  assert.deepEqual(w.adjustments,[{name:'adj',formula:step<2?'val 9300000':'val 6300000'}]);
  assert.deepEqual(b,step?commands[0].bounds:{x:1550000,y:1830000,width:8350000,height:2620000});
  assert.equal(g.preset,step<4?'rect':'roundRect');
  assert.deepEqual(g.adjustments,step<5?[]:[{name:'adj',formula:'val 39000'}]);
  if(step>=5)assert.equal(g.handles[0].x,b.height*.39);
  if(step>=3)assert.equal(x.fill.color,'#E2F2FF');
  const paths=drawingTextWarpPaths(w.preset,w.adjustments,b.width/12700,b.height/12700);
  assert.equal(paths.length,1);assert.match(paths[0],/^M [\d.]+ [\d.]+ A /);
  return {id:x.id,bounds:b,text:x.text,font:r.fontFamily,color:r.color,fill:x.fill.kind,warp:w,
    path:paths[0],shape:g.preset,outline:g.paths[0].d,adjust:g.adjustments,handles:g.handles};
}
function astView(doc,step) {
  const ast=doc.ast(),slide=ast.presentation.slides[0];
  const state=describe(slide.elements.find(x=>x.id==='741'),step);
  const text=readPptxSelection(ast,{format:'pptx',slideId:'256',shapes:['741']});
  assert.equal(text,state.text);
  return {...state,agent:text};
}
export async function reopen(bytes,step){
  const parts=unzipSync(bytes),xml=Buffer.from(parts['ppt/slides/slide1.xml']).toString();
  assert.match(xml,/<a:prstTxWarp prst="textArchUp"[^>]*>/);
  assert.match(xml,step<2?/fmla="val 9300000"/:/fmla="val 6300000"/);
  if(step>=4)assert.match(xml,/<a:prstGeom prst="roundRect"[^>]*>/);
  if(step>=5)assert.match(xml,/fmla="val 39000"/);
  if(step>=6)assert.match(xml,/<a:latin[^>]*typeface="Times New Roman"/);
  if(step>=7)assert.equal([...xml.matchAll(/<a:t\b[^>]*>([^<]*)<\/a:t>/g)].map(m=>m[1]).join(''),'South Intake');
  assert.doesNotMatch(xml,/<p:pic\b|NaN|Infinity/);
  const cold=open(file,bytes);
  try{
    const state=astView(cold,step),invalidParts=(await cold.validateSchema({})).invalidParts;
    assert.equal(invalidParts,0);
    return {state,invalidParts,parts:Object.fromEntries(Object.keys(parts).sort().map(key=>[key,sha(parts[key])]))};
  }finally{cold.close()}
}

async function run(){
  const src=resolve(process.env.MOKREW_TEST1_DIR,'__echoink_document_fixtures__/pptx',file);
  const out=resolve(process.argv[2]);
  mkdirSync(out,{recursive:true});
  const build=sha(readFileSync(treeLock));
  const input=readFileSync(src),original=sha(input),doc=open(file,input);
  const report={build,file,original,initial:astView(doc,0),steps:[]};
  try{
    for(const [i,command]of commands.entries()){
      const before=astView(doc,i),prior=doc.ast(),state=doc.state(),base={baseRevision:state.revision};
      assert.ok(doc.preflight(command,base).changed);
      assert.equal(doc.ast(),prior);
      assert.deepEqual(doc.state(),state);
      const result=doc.apply(command,base);
      assert.ok(result.changed);
      assert.deepEqual(result.changedParts,['ppt/slides/slide1.xml']);
      const now=astView(doc,i+1);
      assert.equal(before.path!==now.path,i<2);
      assert.equal(before.outline!==now.outline,[0,3,4].includes(i));
      assert.ok(doc.undo());assert.deepEqual(astView(doc,i),before);
      assert.ok(doc.redo());assert.deepEqual(astView(doc,i+1),now);
      const name='step-'+(i+1)+'.pptx';
      writeFileSync(join(out,name),doc.serialize());
      const bytes=readFileSync(join(out,name));
      const reopened=await reopen(bytes,i+1);
      assert.deepEqual(reopened.state,now);
      report.steps.push({command,revision:result.revision,undo:true,redo:true,name,output:sha(bytes),...reopened});
      console.log(command.kind,reopened.state.text,reopened.state.font,sha(now.path).slice(0,8),sha(now.outline).slice(0,8));
    }
  }finally{doc.close()}
  assert.equal(sha(readFileSync(src)),original);
  assert.equal(sha(readFileSync(treeLock)),build);
  writeFileSync(join(out,'word.json'),JSON.stringify(report,null,2)+'\n');
}
if(import.meta.url===pathToFileURL(process.argv[1]).href)await run();
