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
import { numberedFormFixture } from '../pdf-form-text-fixture.mjs';
import { out, sha, save, setup, sample } from './support/runtime.mjs';

const target={product:'standard',version:'1',purpose:'display',platform:'macos',language:'zh-CN',fonts:'local'};
const records=[];
for(const nested of [false,true]){
  const {name,sha:original}=numberedFormFixture(nested);
  assert.equal(sha(sample(name)),original);
  const results=[];
  for(const route of ['adapter','intent']){
    await setup(async({open,query,send,runtime})=>{
      const {path,id}=await open(name);
      const format=runtime.tree.startById('mokrew.document.pdf');
      const status=()=>send('document.status',{id});
      const rows=key=>query(key,'text',{page:1,lastPage:2,glyphDetails:true});
      async function readSurface(key){
        const content=await rows(key);
        const calls=content.items.map(row=>{
          const link=row.editTarget?.formText;
          return {text:row.text,x:row.x,y:row.y,trace:link?.calls.map(c=>[c.streamObjectNumber,c.operatorIndex,c.formObjectNumber]),
            glyphs:row.glyphs.map(g=>[g.start,g.end,g.origin,g.emTop,g.widthEnd])};
        });
        const tiles=[];
        for(const page of [1,2])for(const scale of [1,2]){
          const tile={x:0,y:0,width:480*scale,height:300*scale};
          const result=await format.project(key,{view:'pdf-display-tile',target,page,scale,tile});
          assert.equal(result.revision,content.revision);
          tiles.push({page,scale,sha:sha(result.bytes),transforms:result.transforms});
        }
        return {calls,tiles};
      }
      const before=await readSurface(id);
      const selection=(await rows(id)).items[1].editTarget;
      const {revision}=await status();
      const args={id,revision,requestId:'replace-once'};
      const edit={pageNumber:1,target:selection,flow:'preserve-position',replacements:[{start:7,end:8,text:'8'}]};
      const submit=(channel=route,parameters=args,change=edit)=>channel==='adapter'
        ?send('document.command',{...parameters,command:{kind:'pdf.replaceText',...change}})
        :send('document.pdfEdit',{...parameters,edit:{operation:'replaceText',...change}});
      const alternate=route==='adapter'?'intent':'adapter';
      const oldState=await status();
      await assert.rejects(submit(alternate,{...args,requestId:'staged-only'},
        {...edit,replacements:[{start:7,end:99,text:'9'}]}));
      assert.deepEqual(await status(),oldState);
      assert.deepEqual(await readSurface(id),before);
      const reply=await submit();
      assert.equal((await submit()).duplicate,true);
      await assert.rejects(submit(alternate,{...args,requestId:'late-path'}),/版本|revision/u);
      assert.equal((await status()).revision,reply.revision);
      const changed=await readSurface(id);
      assert.equal(changed.calls[1].text,'CARD 418');
      assert.notDeepEqual(changed.tiles,before.tiles);
      await send('document.command',{id,direction:'undo'});
      assert.deepEqual(await readSurface(id),before);
      await send('document.command',{id,direction:'redo'});
      assert.deepEqual(await readSurface(id),changed);
      await send('document.save',{id});
      const bytes=readFileSync(path);
      writeFileSync(join(out,[route,nested?'nested':'single'].join('-')+'.pdf'),bytes,{flag:'wx'});
      await send('document.discard',{id});
      const {id:fresh}=await send('document.open',{path,editor:true});
      await send('document.mode',{id:fresh,edit:true});
      assert.notEqual(fresh,id);
      const reopened=await readSurface(fresh);
      assert.deepEqual(reopened,changed);
      results.push({before,changed,reopened,saved:sha(bytes),fallbackAfterRejection:true,lateSubmission:'rejected'});
    });
  }
  assert.deepEqual(results[0],results[1]);
  records.push({name,original,adapter:results[0],intent:results[1]});
}
save('agreement',{target,records});
