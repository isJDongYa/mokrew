// Compare chart previews first, then exercise no-ops and restoring B3.
// No command or tool layer instrumentation in these measured pairs.
import assert from 'node:assert/strict';
import {readFileSync} from 'node:fs';
import {join,resolve} from 'node:path';
import {pathToFileURL} from 'node:url';
import {createHash} from 'node:crypto';
import {nativeStagePairs} from './pptx-native-stage-pairs.mjs';

const sha=data=>createHash('sha256').update(data).digest('hex');
const [mode,tree,inputs]=process.argv.slice(2);
if(mode==='--worker'){
  const {createPptxDocumentSession:open}=await import(pathToFileURL(resolve(tree,
    'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime/session.js')));
  const files={};
  // A separate run exercises propagation with shared owners on the first
  // chart edit. The ordinary run keeps the original selected-owner route.
  const sharedFirst=process.env.MOKREW_SHARED_CHART_FIRST==='1';
  for(const sample of sharedFirst?['P138','P078']:['P078','P138']){
    const name=sample+'.pptx',bytes=readFileSync(join(inputs,name));
    const result=files[sample]={input:sha(bytes),preflight:[],unchanged:[]};
    const session=open(name,bytes),receipts=[];
    const shared=sample==='P138',propagate=sharedFirst&&shared;
    result.mode=propagate?'shared':'selection';
    const target={shapeId:shared?'5':'6',slideId:'257'};
    const chart=(doc=session,page=1)=>doc.ast().presentation.slides[page].elements.find(s=>s.id===target.shapeId);
    const check=(doc,value)=>{
      const shape=chart(doc);
      assert.equal(shape.series[0].values[1],value);
      assert.equal(shape.workbookAst.sheets[0].cells.B3.value,value);
      if(shared){
        assert.equal(chart(doc,2).series[0].values[1],propagate?value:38);
        assert.equal(chart(doc,2).workbookAst.sheets[0].cells.B3.value,propagate?value:38);
      }
    };
    const original=shared?38:39;
    const command=value=>({kind:'presentation.setChartData',...target,
      ...(propagate?{dataScope:'shared'}:{}),series:chart().series.map(
      ({index,values})=>({index,values:index?values:values.map((v,i)=>i===1?value:v)}))});
    const noop=(value,doc=session)=>{
      const state=doc.state(),ast=doc.ast();
      const cmd=command(value);
      const result=doc.apply(cmd,{baseRevision:state.revision});
      assert(!result.changed);
      assert.deepEqual(doc.state(),state);assert.strictEqual(doc.ast(),ast);
      check(doc,value);
      receipts.push(result);
    };
    try{
      const ast=session.ast(),state=session.state();
      const run=(value,changed,calls)=>{
        const cmd=command(value);
        const start=performance.now();
        const result=session.preflight(cmd,{baseRevision:state.revision});
        calls.push(performance.now()-start);
        assert.equal(result.changed,changed);
        assert.deepEqual(session.state(),state);assert.strictEqual(session.ast(),ast);
        receipts.push(result);
      };
      for(let i=0;i<64;i++){
        run(71+i,true,result.preflight);
        run(original,false,result.unchanged);
      }
      result.firstPreflight=result.preflight.slice(0,1);
      result.morePreflights=result.preflight.slice(1);
      noop(original);
      let sessionPrefix;
      for(const value of [71,original]){
        const before=session.state().revision;
        const updated=session.apply(command(value),{baseRevision:before});
        assert(updated.changed);assert.equal(updated.revision,before+1);
        // Each session gets its own random prefix. Verify it is stable and
        // compare the operation sequence and every other receipt field.
        const [prefix,ordinal,...rest]=updated.transactionId.split('/');
        assert.match(prefix,/^pptx:[a-f0-9]{32}$/u);
        sessionPrefix??=prefix;
        assert.equal(prefix,sessionPrefix);assert.deepEqual(rest,[]);
        assert.equal(ordinal,String(updated.revision));
        receipts.push({...updated,transactionId:ordinal});
        check(session,value);noop(value);
      }
      assert(session.undo());check(session,71);assert(session.undo());check(session,original);
      assert(!session.undo());assert(session.redo());assert(session.redo());check(session,original);
      const reopened=open(name,session.save());
      try{check(reopened,original);noop(original,reopened)}finally{reopened.close()}
      result.receipts=sha(JSON.stringify(receipts));
    }finally{session.close()}
  }
  process.stdout.write(JSON.stringify(files));
}else nativeStagePairs(import.meta.url,['input','receipts']);
