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
import { unzipSync, zipSync } from 'fflate';
import { changedParts, sha256 as sha } from '../pptx-external-agent-roundtrip.mjs';
import { decks, session as runtime } from './support/deck.mjs';
import { applyWithHistory, archiveModes, rejectEdit, validateParts, writeCopy } from './support/native-edits.mjs';

const { read: sample, output: out, build } = decks('animation-bounce');
const { createPptxDocumentSession: open } = await runtime();
const file='regressions/xsd-vendor-transitions/ms-pptx-media-animation-attributes.pptx';
const source=sample(file);
const slide='ppt/slides/slide1.xml',parts=unzipSync(source),raw=Buffer.from(parts[slide]).toString();

const select=d=>d.preview({view:'pptx-agent-ast',selector:{scope:'timing',detail:true,page:1}}).pptx.animations.items.find(e=>e.id==='4');
const command=values=>({kind:'presentation.updateAnimation',slideId:'256',animationId:'4',...values});
const summary=d=>{
  const {bounceEnd,presetBounceEnd,bounceEndInvalid,presetBounceEndInvalid,targetShapeId,durationMs,mediaBookmarkTrigger}=select(d);
  return {bounceEnd,presetBounceEnd,bounceEndInvalid,presetBounceEndInvalid,targetShapeId,durationMs,mediaBookmarkTrigger};
};

const inputs=[],outputs=[];
for(const [lexical,value] of [['0%',0],['100%',100],['100000',100],['30050',30.05],['101%'],['-1%'],['100001'],['15%oops'],[null]]){
  const text=raw.replace(/ p14:(?:presetBounceEnd|bounceEnd)="[^"]*"/gu,attribute=>
    lexical===null?'':attribute.replace(/"[^"]*"/u,'"'+lexical+'"'));
  const bytes=zipSync({...parts,[slide]:Buffer.from(text)}, {mtime:new Date(2001,0,1)});
  const doc=open(file,bytes);
  try{
    const record=summary(doc);
    for(const key of ['bounceEnd','presetBounceEnd']){
      assert.equal(record[key],value);
      assert.equal(record[key+'Invalid'],lexical!==null&&value===undefined?lexical:undefined);
    }
    assert.equal(sha(doc.serialize()),sha(bytes));
    inputs.push({lexical,input:sha(bytes),record});
  }finally{doc.close()}
}
const session=open(file,source);
try{
  const initial=summary(session);
  assert.equal(initial.bounceEnd,15);
  assert.equal(initial.presetBounceEnd,25);
  for(const key of ['bounceEnd','presetBounceEnd'])for(const value of [-1,100.01,true,Number.NaN]){
    rejectEdit(session, command({[key]:value}));
    assert.deepEqual(summary(session),initial);
  }
  for(const [actual,preset] of [[15,100],[0,100],[100,0],[null,null],[33.375,8.5]]){
    applyWithHistory(session,command({bounceEnd:actual,presetBounceEnd:preset}));
    const expected=summary(session);
    assert.equal(expected.bounceEnd,actual??undefined);
    assert.equal(expected.presetBounceEnd,preset??undefined);
    for(const archiveMode of archiveModes){
      const path=join(out,'P237-'+outputs.length+'.pptx');
      const saved=writeCopy(session,path,archiveMode,slide);
      assert.deepEqual(changedParts(source,saved),[slide]);
      const zip=unzipSync(saved);
      const xml=Buffer.from(zip[slide]).toString();
      assert.equal(xml.split('<mc:Fallback>')[1].split('</mc:Fallback>')[0],raw.split('<mc:Fallback>')[1].split('</mc:Fallback>')[0]);
      const cold=open(path,saved);
      try{
        assert.deepEqual(summary(cold),expected);
        const schema=await validateParts(cold,slide);
        outputs.push({archiveMode,sha256:sha(saved),expected,schema});
      }finally{cold.close()}
    }
  }
  writeFileSync(join(out,'bounce.json'),JSON.stringify({file,sha256:sha(source),
    build,inputs,initial,outputs},null,2)+'\n');
  console.log('PPTX 9 bounce inputs, 8 rejected commands, 10 written copies');
}finally{session.close()}
