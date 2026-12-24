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
import { readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { test } from 'node:test';
import { unzipSync } from 'fflate';
import { documentSamples } from '../document-check.mjs';
import { changedParts, sha256 as sha } from '../pptx-external-agent-roundtrip.mjs';
import { session } from './support/deck.mjs';
import { applyWithHistory, archiveModes, editions, writeCopy } from './support/native-edits.mjs';
import { verifyParts } from './support/verify-parts.mjs';

const { fixtures, sample, output: dir } = documentSamples('pptx','shared-scope');
const { createPptxDocumentSession: open } = await session();
const independent = phase => verifyParts('shared-scope-parts',[phase,fixtures,dir]);
independent('plan');
const read=name=>readFileSync(join(dir,name));
const plan=JSON.parse(read('scope.json'));
for (const {source, sourceHash} of plan.files) assert.equal(sha(sample(source)),sourceHash);
async function check(doc,record){
  const results=[];
  for(const [i,edition] of editions.entries()){
    const report=await doc.validateSchema({part:record.owner,edition,purpose:'source'});
    assert.equal(report.checkedParts,1);
    const issue=report.issues[0];
    assert.equal(report.invalidParts,record.valid[i]?0:1,record.name+edition+JSON.stringify(issue));
    if(!record.valid[i]){assert.equal(issue.part,record.owner);assert.ok(issue.xpath)}
    if(record.kind==='wgp'){
      const details=report.graphicData.samples.find(row=>row.name==='wgp');
      assert.equal(details.status,'payload-schema');
      if(issue)assert.ok(issue.xpath.includes('graphicData'));
    }
    results.push({edition,valid:record.valid[i],xpath:issue?.xpath,code:issue?.code});
  }
  return results;
}
for(const record of plan.files)test(record.name,async()=>{
  const {name,shape,owner,kind,payload}=record;
  const bytes=read(name+'.pptx');
  assert.equal(sha(bytes),record.sha256);
  const doc=open(join(dir,name+'.pptx'),bytes);
  const writes=[];
  try{
    const checks=await check(doc,record);
    // Misplaced or unknown fields remain diagnostics. For legal host
    // carriers, edit both the neighboring slide state and the shape.
    if(record.valid.includes(true)||payload){
      const page=doc.ast().presentation.slides[0];
      const commands=[{kind:'presentation.setSlideHidden',slideId:page.id,hidden:!page.hidden}];
      if(kind==='wgp'||kind==='bullet')commands.push({kind:'presentation.setShapeName',slideId:page.id,shapeId:shape,name});
      for(const command of commands){
        const before=doc.ast();
        applyWithHistory(doc,command);
        for(const archiveMode of archiveModes){
          const file=name+'-'+command.kind.split('.')[1]+'-'+archiveMode+'.pptx',path=join(dir,file);
          const data=writeCopy(doc,path,archiveMode,page.partPath);
          assert.deepEqual(changedParts(bytes,data),[page.partPath]);
          const cold=open(path,data);
          try{
            const current=cold.ast().presentation.slides[0];
            if(command.kind==='presentation.setShapeName')assert.equal(current.elements.find(row=>row.id===shape).name,name);
            else assert.equal(current.hidden,command.hidden);
            writes.push({file,command,sha256:sha(data),checks:await check(cold,record)});
          }finally{cold.close()}
        }
        assert.ok(doc.undo());
        assert.equal(doc.ast(),before);
      }
      if(kind==='wgp'){
        const anchor=name.slice(0,2)+(name.endsWith('-all')?'wp-empty':'wp-all')+'.pptx';
        const receiver=open(join(dir,anchor),read(anchor));
        try{
          const before=receiver.ast();
          const position=before.presentation.slides.length;
          const command={kind:'presentation.importSlides',position,theme:'source',slideNumbers:[1]};
          const action={...command,dataBase64:bytes.toString('base64')};
          applyWithHistory(receiver,action);
          for(const archiveMode of archiveModes){
            const file=name+'-import-'+archiveMode+'.pptx',path=join(dir,file);
            const data=writeCopy(receiver,path,archiveMode);
            assert.deepEqual(unzipSync(data)[owner],unzipSync(read(anchor))[owner]);
            const cold=open(path,data);
            try{
              const imported=cold.ast().presentation.slides[position].partPath;
              assert.notEqual(imported,owner);
              writes.push({file,command,sha256:sha(data),anchor,imported,checks:await check(cold,{...record,owner:imported})});
            }finally{cold.close()}
          }
        }finally{receiver.close()}
      }
    }
    writeFileSync(join(dir,name+'.json'),JSON.stringify({name,owner,checks,writes})+'\n');
  }finally{doc.close()}
});

test('independent foreign field ownership and imported package checks', () => independent('verify'));
