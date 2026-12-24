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
import { installed, treeLock } from '../document-check.mjs';
// Inspect a saved workbench copy and the original using separate, unmeasured DOCX sessions.
import assert from 'node:assert/strict';
import {join,resolve} from 'node:path';
import {readFileSync as read,writeFileSync as write} from 'node:fs';
import {createHash} from 'node:crypto';
import {unzipSync} from 'fflate';
const { create } = await installed('growth.document.docx/dist/format.js');
import {storyEdit} from '../docx-page-story-cases.mjs';

const dir=resolve(process.argv[2]),session=JSON.parse(read(join(dir,'session.json'))),{name}=session;
const hash=b=>createHash('sha256').update(b).digest('hex');
const source=join(process.env.MOKREW_TEST1_DIR,'__echoink_document_fixtures__','docx',name);
const initial=read(source),saved=read(join(dir,name));
assert.equal(hash(initial),session.original);
assert.equal(hash(saved),session.steps.at(-1).output);
assert.equal(session.build,hash(read(treeLock)));
const parts=b=>Object.fromEntries(Object.entries(unzipSync(b)).map(([k,v])=>[k,hash(v)]));
const orig=parts(initial),written=parts(saved);
assert.deepEqual(Object.keys(orig).sort(),Object.keys(written).sort());
assert.deepEqual(Object.keys(orig).filter(k=>orig[k]!==written[k]),['word/footer1.xml']);
for(const part of ['word/_rels/document.xml.rels','word/document.xml','word/media/marker.png','word/extra/review.dat'])
  assert.ok(orig[part]&&orig[part]===written[part]);
const result={name,build:session.build,orig,written,probes:[]};
for(const [phase,path] of [['file',source],['saved',join(dir,name)]]){
  const driver=create();
  const id='book',bytes=read(path);
  await driver.open({id,name,path,bytes,history:[],cursor:0,cleanCursor:0,isolatedRead:true});
  const s=driver.get(id).native,root=s.ast();
  const query=async selector=>(await driver.project(id,{view:'word-agent-ast',selector})).word;
  try{
    const hits=(await query({scope:'search',storyId:'*',query:'Channel 417'})).items;
    assert.equal(new Set(hits.map(h=>h.storyId)).size,3);
    assert.equal(new Set(hits.map(h=>h.paragraphId)).size,3);
    assert.deepEqual(hits.map(h=>h.partPath).sort(),['word/document.xml','word/footnotes.xml','word/header1.xml']);
    const paragraphs=[];
    for(const {storyId,paragraphId:id,startOffset,endOffset,offsetUnit} of hits){
      const p=await query({scope:'paragraph',storyId,id});
      assert.equal(p.text,'Channel 417');
      assert.deepEqual([startOffset,endOffset,offsetUnit],[0,11,'utf-16']);
      paragraphs.push(p);
    }
    const errors=[];
    for(const selector of [{scope:'page',page:1},{scope:'page',page:2}]){
      await assert.rejects(query(selector),error=>{
        errors.push({selector,code:error.code,retryable:error.retryable,message:error.message});
        return error.code==='docx-layout-unavailable'&&error.retryable===true;
      });
    }
    assert.equal((await query({scope:'paragraph',id:hits[0].paragraphId,storyId:hits[0].storyId})).text,'Channel 417');
    assert.equal(s.ast(),root);
    assert.equal(hash(s.serialize()),hash(bytes));
    const entry={phase,hits,paragraphs,errors,digest:hash(bytes)};
    result.probes.push(entry);
    if(phase==='saved'){
      const operation=storyEdit(root.word.sections[0].id,'setText',{story:'footer',type:'default',text:'Review 420',paragraph:0,slot:0});
      assert.equal(s.apply(operation).changed,true);
      const updated=hash(s.serialize());
      assert.notEqual(updated,entry.digest);
      assert.ok(s.undo());assert.equal(hash(s.serialize()),entry.digest);
      assert.ok(s.redo());assert.equal(hash(s.serialize()),updated);
      const story=(await query({scope:'stories'})).items.find(v=>v.kind==='footer');
      assert.equal((await query({scope:'stories',id:story.id})).items[0].preview,'Review 420');
      entry.next=updated;
    }
  }finally{driver.close(id)}
}
assert.equal(hash(read(source)),session.original);
write(join(dir,'cold-stories.json'),JSON.stringify(result,null,2)+'\n');
console.log('verified',result.probes.map(v=>v.hits.length),Object.keys(orig).length,'parts');
