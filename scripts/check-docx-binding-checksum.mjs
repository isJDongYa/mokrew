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
import {channel} from 'node:diagnostics_channel';
import {test} from 'node:test';
import {readFileSync} from 'node:fs';
import {join} from 'node:path';
import {select,clean,open,source} from './docx-session-command.mjs';
import {fixture,readBinding,verifyArchive,main,store,file} from './docx-binding-checksum-fixture.mjs';
for(const [label,order,display,noncanonical,batch] of [
  ['little','le'],['big','be'],['stale','stale'],['display','le',true],['full','le',true,true],['batch','be',false,true,true]
]){
  select('checksum','D119',label,(s,w)=>{
    const {paragraphId,contentControlId}=w.contentControls[1];
    const update=value=>({kind:'word.updateContentControl',contentControlId,value});
    const command=batch?{kind:'document.batch',commands:[update('WG-705'),update('WG-707')]}:display?{kind:'word.setParagraphFormat',paragraphId,paragraphFormat:{alignment:'center'}}
      :update('WG-707');
    return {command,invalid:[batch?{kind:'document.batch',commands:[update('WG-705'),update(45)]}:update(45)],
      archive:true,parts:display?[main]:[main,store],
      async read({w,ui,query}){
        const r=readBinding(w);assert.deepEqual(readBinding(ui),r);
        for(const {contentControlId,dataBinding} of w.contentControls){
          const {control}=await query('controls',{id:contentControlId});
          for(const key of ['storeItemChecksum','checksumStatus','value'])assert.equal(control.binding[key],dataBinding[key]);
        }
        return clean(r);
      },
      verify(a,b){
        const old=a.value.state[1],next=b.value.state[1];
        assert.equal(old.checksumStatus,order==='stale'?'mismatch':'match');
        if (display){
          assert.equal(b.value.align,'center');assert.deepEqual(a.value.state,b.value.state);
        }else{
          assert.equal(next.text,'WG-707');
          assert.notEqual(old.storeItemChecksum,next.storeItemChecksum);
          assert.equal(next.checksumStatus,order==='stale'?undefined:'match');
        }
        return b.value;
      },
      full(ast,v){
        const out=readBinding(ast.word);
        assert.equal(out.state[1].checksumStatus,v.state[1].checksumStatus);
        assert.equal(out.state[1].text,v.state[1].text);
      },
      inspect:(bytes,original,mode)=>verifyArchive(bytes,original,order,display,mode==='full'),
    };
  },bytes=>fixture(bytes,order,noncanonical));
}

test('D119 only compiles the final bound store after the batch succeeds',()=>{
  const bytes=fixture(readFileSync(join(source,file)),'le',true);
  const session=open(file,bytes);
  const events=channel('mokrew.docx.engine'),stages=[];
  let cancellation;
  const observe=({stage,detail})=>{
    if(stage==='encode-xml' && detail!==store)return;
    if(['command-end','compile-binding','encode-xml','publish'].includes(stage))stages.push(stage);
    if(stage==='compile-binding')cancellation?.abort();
  };
  events.subscribe(observe);
  try{
    const initial=session.ast();
    const {contentControlId,paragraphId}=initial.word.contentControls[1];
    const update=value=>({kind:'word.updateContentControl',contentControlId,value});
    const batch=value=>({kind:'document.batch',commands:[update('WG-705'),update(value)]});
    assert.throws(()=>session.apply(batch(45)));
    assert.deepEqual(stages.splice(0),['command-end','command-end']);
    assert.equal(session.ast(),initial);
    cancellation=new AbortController();
    assert.throws(()=>session.apply(batch('WG-706'),{signal:cancellation.signal}));
    assert.equal(cancellation.signal.aborted,true);
    cancellation=undefined;
    assert.equal(session.ast(),initial);
    assert.equal(session.undo(),false);
    assert.ok(!stages.splice(0).includes('publish'));
    session.apply(batch('WG-707'));
    assert.deepEqual(stages.splice(0),['command-end','command-end','compile-binding','encode-xml','publish']);
    const edited=session.ast(),snapshot=readBinding(edited.word);
    assert.equal(snapshot.state[1].checksumStatus,'match');
    assert.equal(snapshot.state[1].text,'WG-707');
    session.apply({kind:'word.setParagraphFormat',paragraphId,paragraphFormat:{alignment:'center'}});
    assert.deepEqual(readBinding(session.ast().word).state,snapshot.state);
    assert.deepEqual(stages.splice(0),['command-end','publish']);
    session.apply(update('WG-708'));
    const latest=readBinding(session.ast().word).state[1];
    assert.equal(latest.text,'WG-708');
    assert.equal(latest.checksumStatus,'match');
    assert.notEqual(latest.storeItemChecksum,snapshot.state[1].storeItemChecksum);
    assert.equal(verifyArchive(session.serialize(),bytes,'le').hash,latest.storeItemChecksum);
    assert.ok(session.undo()&&session.undo());
    assert.equal(session.ast(),edited);
    assert.ok(session.undo());
    assert.equal(session.ast(),initial);
    assert.ok(session.redo());
    assert.equal(session.ast(),edited);
  }finally{
    events.unsubscribe(observe);
    session.close();
  }
});
