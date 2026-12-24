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
import { readFileSync as read, writeFileSync as write } from 'node:fs';
import { join, resolve } from 'node:path';
import { buildId, documentSamples, installed } from './document-check.mjs';
import { sha256 as sha } from './pptx-external-agent-roundtrip.mjs';
import { session } from './pptx-checks/support/deck.mjs';
import { verifyParts } from './pptx-checks/support/verify-parts.mjs';

assert.ok(process.argv[2] && process.argv[3], 'Pass the session417 rebound and media desktop save directories');
const desktop = { rebound:resolve(process.argv[2]), media:resolve(process.argv[3]) };
const { fixtures, sample, output:out } = documentSamples('pptx','reference-revisions');
const build = buildId();
const { createPptxDocumentSession:open } = await session();
const { readPptxAgentView:query } = await installed('growth.document.pptx/dist/engine/pptxRuntime/ast/agentView.js');
const title='arch07-P417-8c10f25f.pptx',rebound='arch07-pages-6bfcdeca99b1.pptx';
const ambiguous='arch07-ambiguous-8b58813103a8.pptx';
const original='regressions/timing-deletion/e518-delete-target-and-keep-independent-cues.pptx';
const media='arch07-renumbered-36be5764d736.pptx';

function record(tag,details){write(join(out,tag+'.json'),JSON.stringify({build,...details},null,2));console.log('verified',tag)}
function inspect(s,caseName,changed){
  const root=s.ast();
  const pages=root.presentation.slides.map(({id,relationshipId,partPath,layout,notes,elements,animations})=>{
    const byId=shapeId=>query(root,{scope:'shape',slideId:id,shapeId,detail:true}).pptx.shape;
    const main=byId(caseName==='media'&&id==='256'?'8':'2');
    return {id,relationshipId,partPath,layout:layout.partPath,notes:notes.partPath??null,noteText:notes.text,
      text:main.text,items:elements.map(e=>[e.id,e.name,e.fill?.partPath,e.bounds]),
      effects:animations.map(effect=>[effect.id,effect.targetShapeId,effect.triggerShapeId])};
  });
  assert.deepEqual(pages.map(p=>p.id),['256','257']);
  assert.deepEqual(pages.map(p=>p.partPath),['ppt/slides/slide1.xml','ppt/slides/slide2.xml']);
  assert.equal(pages[0].text,(caseName==='media'?'Live dispatch cue board':'ALPHA 417')+(changed?'2':''));
  if(caseName==='media'){
    assert.ok(pages[0].effects.length>=3);
    const refs=pages[0].items.filter(row=>row[2]);
    assert.equal(refs.length,2);assert.equal(refs[0][2],refs[1][2]);
    assert.equal(pages[1].notes,'ppt/notesSlides/notesSlide2.xml');
  }else{
    assert.equal(pages[1].text,'CONTROL 417');assert.equal(pages[1].notes,null);
    assert.equal(pages[0].noteText,'NOTES 417');
    assert.ok(pages.every(p=>p.layout==='ppt/slideLayouts/slideLayout7.xml'));
  }
  assert.equal(pages[0].notes,'ppt/notesSlides/notesSlide1.xml');
  assert.equal(s.ast(),root);
  return pages;
}
for(const [caseName,base,remap] of [['rebound',title,rebound],['media',original,media]]){
  const progress=[];
  for(const [name,origin] of [[base,'source'],[remap,'source'],[remap,caseName]]){
    const edited=origin!=='source';
    const bytes=edited ? read(join(desktop[caseName],name)) : sample(name);
    const s=open(name,bytes);
    try{
      const pages=inspect(s,caseName,edited);
      assert.equal(sha(s.serialize()),sha(bytes));
      progress.push({name,origin,hash:sha(bytes),pages});
      if(!edited)continue;
      const id=caseName==='rebound'?'2':'8';
      const first=pages[0].items.find(item=>item[0]===id)[3];
      const cmd={kind:'presentation.setShapeTransform',slideId:'256',shapeId:id,bounds:{...first,x:first.x+25400}};
      const initial=s.ast();
      assert.ok(s.preflight(cmd).changed);
      assert.equal(s.ast(),initial);
      assert.ok(s.apply(cmd).changed);
      const moved=inspect(s,caseName,true);
      assert.deepEqual(moved[1],pages[1]);
      assert.equal(moved[0].items.find(item=>item[0]===id)[3].x,cmd.bounds.x);
      assert.ok(s.undo());assert.deepEqual(inspect(s,caseName,true),pages);
      assert.ok(s.redo());assert.deepEqual(inspect(s,caseName,true),moved);
      const copy=caseName+'-next.pptx',dest=join(out,copy);
      const saved=s.serialize();
      write(dest,saved);const second=open(name,read(dest));
      try{assert.deepEqual(inspect(second,caseName,true),moved)}
      finally{second.close()}
      progress.push({name:copy,origin:'output',hash:sha(saved),pages:moved});
    }finally{s.close()}
  }
  const [first,next,reopened]=progress.map(p=>p.pages);
  const stable=data=>data.map(({relationshipId,...rest})=>rest);
  assert.notDeepEqual(next.map(p=>p.relationshipId),first.map(p=>p.relationshipId));
  assert.deepEqual(stable(next),stable(first));
  assert.deepEqual({...reopened[0],text:next[0].text},next[0]);
  assert.deepEqual(reopened[1],next[1]);
  record(caseName,{progress});
}
const input=sample(ambiguous);
const s=open(ambiguous,input);
try{
  const before=s.state(),root=s.ast(),diagnostics=[];
  for(const command of [{kind:'presentation.setShapeTransform',slideId:'256',shapeId:'2',bounds:{x:12345,y:23456,width:222333,height:333444}},
    {kind:'presentation.deleteShape',slideId:'256',shapeId:'2'}]){
    assert.throws(()=>s.preflight(command),/重复对象 ID 2/u);
    assert.equal(s.ast(),root);assert.deepEqual(s.state(),before);
    assert.throws(()=>s.apply(command),e=>{
      assert.match(e.message,/重复对象 ID 2/u);diagnostics.push({command,reason:e.message});return true;
    });
    assert.equal(s.ast(),root);assert.deepEqual(s.state(),before);
  }
  assert.equal(sha(sample(ambiguous)),sha(input));
  assert.equal(sha(s.serialize()),sha(input));
  record('ambiguous',{name:ambiguous,hash:sha(input),before,after:s.state(),diagnostics});
}finally{s.close()}

verifyParts('reference-parts', [out,fixtures,desktop.rebound,desktop.media], { schemas:false });
