import assert from 'node:assert/strict';
import {select,clean} from './docx-session-command.mjs';
import {fixture,readBinding,verifyArchive,main,store} from './docx-binding-checksum-fixture.mjs';
for(const [label,order,display,noncanonical] of [
  ['little','le'],['big','be'],['stale','stale'],['display','le',true],['full','le',true,true]
]){
  select('checksum','D119',label,(s,w)=>{
    const {paragraphId,contentControlId}=w.contentControls[1];
    const command=display?{kind:'word.setParagraphFormat',paragraphId,paragraphFormat:{alignment:'center'}}
      :{kind:'word.updateContentControl',contentControlId,value:'WG-707'};
    return {command,invalid:[{kind:'word.updateContentControl',contentControlId,value:45}],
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
