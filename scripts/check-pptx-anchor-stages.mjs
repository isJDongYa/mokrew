// Compare the anchor decision on P047 (group), P130 (nested elements),
// P131 (cross-group endpoints) and an unattached nested control. Exercise
// the complete cold preflight on source ASTs, including lock checks.
import assert from 'node:assert/strict';
import {readFileSync} from 'node:fs';
import {join,resolve} from 'node:path';
import {pathToFileURL} from 'node:url';
import {createHash} from 'node:crypto';
import {nativeStagePairs} from './pptx-native-stage-pairs.mjs';

const sha=data=>createHash('sha256').update(data).digest('hex');
const [mode,tree,inputs]=process.argv.slice(2);
if(mode==='--worker'){
  const load=name=>import(pathToFileURL(resolve(tree,
    'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime/'+name+'.js')));
  const {createPptxDocumentSession}=await load('session');
  const {isPptxConnectorAnchorEdit:anchors}=await load('editor/connectorAnchors');
  const files={};
  const all=items=>items.flatMap(s=>[s,...(s.children?all(s.children):[])]);
  for(const sample of ['P047','P130','P131']){
    const bytes=readFileSync(join(inputs,sample+'.pptx'));
    const result=files[sample]={input:sha(bytes),dispatch:[],preflight:[],detached:[]};
    const session=createPptxDocumentSession(sample+'.pptx',bytes);
    try{
      const ast=session.ast(),page=ast.presentation.slides[2],state=session.state();
      const shapes=all(page.elements);
      const target=shapes.find(s=>sample==='P047'?s.id==='8':sample==='P130'?s.id==='71':s.name==='Dispatch station group');
      assert(target);
      const base={kind:'presentation.setShapeTransform',slideId:page.id,shapeId:target.id};
      const command=i=>({...base,bounds:{...target.bounds,x:target.bounds.x+(i+1)*12700}});
      const linked=shapes.filter(s=>s.type==='connector'&&(s.startConnection||s.endConnection));
      const clone=structuredClone(page.elements);
      const reset={presentation:{slides:[{...page,elements:clone}]}};
      const expected=anchors(ast,base);
      if(sample==='P131')assert(expected&&linked.length>0);
      const check=()=>shapes.map(({id})=>anchors(reset,{...base,shapeId:id}));
      const guards=[check()];
      for(const element of all(clone))if(element.type==='connector'){
        element.locks={noMove:true};guards.push(check());
        element.locks=undefined;element.endConnection=undefined;guards.push(check());
        element.startConnection=undefined;
      }
      assert(check().every(x=>!x));
      assert(anchors(reset,{...base,kind:'presentation.setConnectorConnections'}));
      assert(anchors(reset,{...base,kind:'presentation.setShapePreset'}));
      const receipts=[];
      for(let i=0;i<64;i++){
        const edit=command(i);
        for(const [name,tree,wanted]of [['dispatch',ast,expected],['detached',reset,false]]){
          let hits=0;
          const started=performance.now();
          for(let n=0;n<32;n++)if(anchors(tree,edit))hits++;
          result[name].push(performance.now()-started);
          assert.equal(hits,wanted?32:0);
        }
        const started=performance.now();
        const dry=session.preflight(edit,{baseRevision:state.revision});
        result.preflight.push(performance.now()-started);
        assert(dry.changed);assert.deepEqual(dry.affectedSlideIds,[page.id]);
        assert.strictEqual(session.ast(),ast);assert.deepEqual(session.state(),state);
        receipts.push(dry);
      }
      result.receipts=sha(JSON.stringify(receipts));
      result.branches=sha(JSON.stringify(guards));
      result.consulted=expected;result.linked=linked.length;
    }finally{session.close()}
  }
  process.stdout.write(JSON.stringify(files));
}else nativeStagePairs(import.meta.url,['input','receipts','branches','linked','consulted']);
