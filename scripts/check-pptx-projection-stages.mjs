// Same small projections as Q-02 and Q-16, with native timing separated
// from the authorized tool invocation and host persistence.
import assert from 'node:assert/strict';
import {readFileSync} from 'node:fs';
import {join,resolve} from 'node:path';
import {pathToFileURL} from 'node:url';
import {createHash} from 'node:crypto';
import {nativeStagePairs} from './pptx-native-stage-pairs.mjs';

const sha=data=>createHash('sha256').update(data).digest('hex');
const [mode,tree,inputs]=process.argv.slice(2);
if(mode==='--worker'){
  const api=await import(pathToFileURL(resolve(tree,'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime/session.js')));
  const files={};
  for(const sample of ['P089','P064']){
    const bytes=readFileSync(join(inputs,sample+'.pptx'));
    const result=files[sample]={input:sha(bytes)};
    const session=api.createPptxDocumentSession(sample+'.pptx',bytes);
    try{
      const masterPartPath='ppt/handoutMasters/handoutMaster1.xml';
      const original=session.ast(),auxiliary=sample==='P089';
      const change=auxiliary
        ?{kind:'presentation.setAuxiliaryMasterPlaceholder',masterPartPath,shapeId:'2',
          bounds:{x:1016000,y:250000,width:1920000,height:400000}}
        :{kind:'presentation.setShapeTransform',slideId:'256',shapeId:'2',
          bounds:{...original.presentation.slides[0].elements.find(s=>s.id==='2').bounds,x:-12700}};
      const queries=auxiliary
        ?[masterPartPath,'ppt/notesMasters/notesMaster1.xml'].map(path=>({scope:'auxiliary-master',shapeId:'2',masterPartPath:path}))
        :[1,undefined].map(page=>({scope:'quality',issueKind:'overflow',page}));
      const records=[];
      for(const phase of ['source','live','restore']){
        if(phase==='live')assert(session.apply(change).changed);
        if(phase==='restore')assert(session.undo());
        const ast=session.ast(),state=session.state();
        const times=result[phase]=[];
        let first;
        for(let i=0;i<128;i++){
          const start=performance.now();
          const rows=queries.map(selector=>session.preview({view:'pptx-agent-ast',selector}).pptx);
          times.push(performance.now()-start);
          if(i===0)first=rows;
          else assert.deepEqual(rows,first);
        }
        if(auxiliary){
          assert.equal(first[0].shape.bounds.x,phase==='live'?1016000:635000);
          assert.equal(first[1].shape.text,'Inspection reference');
        }else{
          assert.equal(first[0].issues.total,phase==='live'?1:0);
          assert.deepEqual(first[0].issues.items,first[1].issues.items);
        }
        records.push(first);assert.strictEqual(ast,session.ast());assert.deepEqual(state,session.state());
      }
      assert.deepEqual(records[0],records[2]);result.projections=sha(JSON.stringify(records));
    }finally{session.close()}
  }
  process.stdout.write(JSON.stringify(files));
}else nativeStagePairs(import.meta.url,['input','projections']);
