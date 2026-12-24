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
import { buildId, installed } from './document-check.mjs';
import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { readFileSync,writeFileSync,mkdirSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync,strFromU8 } from 'fflate';
const { createPptxDocumentSession: open } = await installed('growth.document.pptx/dist/engine/pptxRuntime/session.js');
const { effectivePptxRun } = await installed('growth.document.pptx/dist/engine/pptxRuntime/ast/textCascade.js');

export const masterPairFiles=['pptx-17-master-layout-design.pptx'];
const name=masterPairFiles[0];
const sha=x=>createHash('sha256').update(x).digest('hex');
const source=join(process.env.MOKREW_TEST1_DIR,'__echoink_document_fixtures__','pptx',name);
const title=(slideId,fontFamily)=>({kind:'presentation.setShapeText',slideId,shapeId:'2',
  paragraphs:[{runs:[{text:'Inherited heading',fontSize:34,bold:true,...(fontFamily?{fontFamily}:{})}]}]});
export const makePair=()=>{
  const s=open(name,readFileSync(source));
  try{
    const control=s.ast().presentation.layouts.find(l=>l.name==='Calibration worksheet');
    s.apply({kind:'presentation.setSlideLayout',slideId:'261',layoutPartPath:control.partPath});
    s.apply({kind:'presentation.duplicateSlide',slideId:'256',name:'Direct title'});
    const b=s.ast().presentation.slides.at(-1);
    for(const cmd of [title('256'),title(b.id,'Calibri')])s.apply(cmd);
    return s.serialize();
  }finally{s.close()}
};
export function masterAction(session,clear){
  const p=session.ast().presentation;
  if(clear)return title(p.slides.at(-1).id);
  const fonts={majorLatin:'Georgia',minorLatin:'Arial',majorEastAsian:'Songti SC',minorEastAsian:'PingFang SC',
    majorComplexScript:'Arial',minorComplexScript:'Tahoma'};
  return {kind:'presentation.setSlideMasterFonts',masterPartPath:p.slides[0].master.partPath,name:'Shift typography',fonts};
}
export function inspectPair(session,step){
  const p=session.ast().presentation;
  const slides=[p.slides[0],p.slides.at(-1)];
  const result=slides.map(slide=>{
    const t=slide.elements.find(e=>e.id==='2'),para=t.textBody.paragraphs[0];
    const run=para.runs[0];
    const {values,sources}=effectivePptxRun(para,run,slide.theme.fonts);
    assert.equal(run.text,'Inherited heading');
    return {page:slide.id,part:slide.partPath,master:slide.master.partPath,layout:slide.layout.partPath,
      direct:run.fontFamily??null,token:values.fontFamily,face:values.resolvedFontFamily??values.fontFamily,
      origin:sources.fontFamily,theme:sources.resolvedFontFamily??null};
  });
  const [a,b]=result;
  assert.equal(a.master,b.master);
  assert.equal(a.layout,b.layout);
  assert.deepEqual(result.map(r=>r.face),[['Calibri','Calibri'],['Georgia','Calibri'],['Georgia','Georgia']][step]);
  assert.equal(a.direct,null);
  assert.notEqual(a.origin,'run');
  assert.equal(a.theme,'theme.majorLatin');
  assert.equal(b.direct,step===2?null:'Calibri');
  assert.equal(b.origin,step===2?a.origin:'run');
  return result;
}

function checkParts(before,bytes,slides,step){
  const a=unzipSync(before),b=unzipSync(bytes);
  const diff=[...new Set([...Object.keys(a),...Object.keys(b)])].filter(k=>!a[k]||!b[k]||sha(a[k])!==sha(b[k]));
  const changedSlides=diff.filter(k=>/^ppt\/slides\/slide\d+\.xml$/u.test(k));
  assert.deepEqual(changedSlides,step===1?[]:[slides[1].part]);
  const runs=slides.map(({part})=>strFromU8(b[part]).match(/<a:r>[\s\S]*?Inherited heading<\/a:t><\/a:r>/u)[0]);
  assert.doesNotMatch(runs[0],/<a:latin/u);
  assert.equal(runs[1].includes('typeface="Calibri"'),step===1);
  return {diff,runs};
}

if(import.meta.main){
  const dir=process.argv[2];
  mkdirSync(dir,{recursive:true});
  const input=makePair();
  const root=join(dir,'pair.pptx');
  writeFileSync(root,input);
  const session=open(name,input);
  const trace={name,hash:sha(readFileSync(source)),initial:sha(input),
    build:buildId(),start:inspectPair(session,0),rounds:[]};
  let prior=input;
  try{
    for(const step of [1,2]){
      const before=session.ast(),cmd=masterAction(session,step===2);
      const edit=session.apply(cmd);
      assert.ok(edit.changed);
      const after=session.ast();
      const live=inspectPair(session,step);
      const other=before.presentation.slides.filter(s=>s.master?.partPath!==live[0].master);
      assert.deepEqual(other.map(item=>item.id),['261']);
      for(const page of other)assert.equal(page,after.presentation.slides.find(s=>s.id===page.id));
      assert.ok(session.undo());assert.equal(session.ast(),before);
      inspectPair(session,step-1);
      assert.ok(session.redo());assert.equal(session.ast(),after);
      const row={step,cmd,live,untouched:other.map(s=>s.id),targets:edit.changedNodeIds,writes:[]};
      for(const archiveMode of ['incremental','full']){
        const bytes=session.serialize({archiveMode}),file=step+'-'+archiveMode+'.pptx';
        writeFileSync(join(dir,file),bytes);
        const cold=open(name,readFileSync(join(dir,file)));
        try{
          assert.deepEqual(inspectPair(cold,step),live);
          assert.equal((await cold.validateSchema({})).invalidParts,0);
          row.writes.push({file,sha:sha(bytes),...checkParts(prior,bytes,live,step)});
        }finally{cold.close()}
      }
      prior=readFileSync(join(dir,row.writes[0].file));
      trace.rounds.push(row);
      console.log(step,live.map(s=>[s.origin,s.face]),row.untouched);
    }
    writeFileSync(join(dir,'pairs.json'),JSON.stringify(trace,null,2)+'\n');
  }finally{session.close()}
}
