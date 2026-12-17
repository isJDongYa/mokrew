// Compare search and lookup projections across builds without modifying a live AST.
import assert from 'node:assert/strict';
import {readFileSync,writeFileSync} from 'node:fs';
import {createHash} from 'node:crypto';
import {resolve,join} from 'node:path';
import {pathToFileURL} from 'node:url';
const [baseline,candidate,inputs,out]=process.argv.slice(2);
const load=(tree,name)=>import(pathToFileURL(resolve(tree,'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime',name+'.js')));
const {createPptxDocumentSession:open}=await load(candidate,'session');
const [a,b]=await Promise.all([baseline,candidate].map(async tree=>({...await load(tree,'ast/search'),...await load(tree,'ast/agentView')})));
const report={builds:[baseline,candidate].map(t=>readFileSync(join(t,'tree-lock.sha256'),'utf8').trim()),search:0,lookup:0,invalid:[],inputs:{}};
function compareSearch(presentation,queries){
  for(const q of queries)for(const notes of [true,false])for(const page of [undefined,1,presentation.slides.length,0,999]){
    const find=api=>[...api.pptxSearchMatches(presentation,q,page,notes)];
    assert.deepEqual(find(b),find(a));report.search++;
  }
}
const simulated=Object.freeze({slides:[{id:'test',notes:{text:'Notes café\r\n𐐷'},elements:[
  {id:'1',name:'Unicode',text:'a\u0301 and a + A, 𐐷 ab ab ab 🎵 👨‍👩‍👧‍👦'},
  {id:'2',text:'hidden',hidden:true},
  {id:'3',name:'table',rows:[{cells:[{id:'s',text:'a café* [A] \\ .?'},{id:'t',text:'hidden',horizontalMerge:true}]}]}
]}]});
compareSearch(simulated,['','a','a\u0301','\u0301','𐐷','ab','🎵','👨','👨‍👩‍👧‍👦','Notes','hidden','café','*','[A]','\\','.?','\r','\r\n']);
for(const file of ['P058','P068','P130']){
  const input=readFileSync(join(inputs,file+'.pptx')),doc=open(file+'.pptx',input);
  try{
    report.inputs[file]=createHash('sha256').update(input).digest('hex');
    const ast=doc.ast(),presentation=ast.presentation;
    compareSearch(presentation,['Calibration','Checklist','𐐷','Ω','SAFE','Gate','[A]','?']);
    const reject=(reason,state,selector,pattern)=>{
      for(const api of [a,b])assert.throws(()=>api.readPptxAgentView(state,selector),pattern);
      report.invalid.push(file+'-'+reason);
    };
    for(const [page,slide]of presentation.slides.entries()){
      function walk(items,parents=[]){
        for(const shape of items){
          const selector={scope:'shape',slideId:slide.id,page:page+1,shapeId:shape.id,groupPath:parents};
          const read=api=>api.readPptxAgentView(ast,selector);
          assert.deepEqual(read(b),read(a));report.lookup++;
          if(shape.children)walk(shape.children,[...parents,shape.id]);
        }
      }
      walk(slide.elements);
    }
    const first=presentation.slides[0],roster=slides=>({...ast,presentation:{...presentation,slides}});
    reject('duplicate-page',roster([first,first]),{scope:'slide',slideId:first.id},/ID 重复/);
    reject('missing-page',ast,{scope:'slide',slideId:'9999999'},/不存在/);
    reject('position',ast,{scope:'slide',slideId:first.id,page:2},/不匹配/);
    if(file==='P130'){
      const slide=presentation.slides[2],selector={scope:'shape',slideId:slide.id,shapeId:'71'};
      const leaf=slide.elements.find(s=>s.id==='79').children.find(s=>s.id==='78').children.find(s=>s.id==='71');
      reject('duplicate-shape',roster([{...slide,elements:[leaf,...slide.elements]}]),selector,/ID 重复/);
      reject('wrong-owner',ast,{...selector,groupPath:['78']},/不匹配/);
      reject('missing-shape',ast,{...selector,shapeId:'9999999'},/不存在/);
    }
  }finally{doc.close()}
}
writeFileSync(out,JSON.stringify(report,null,2)+'\n');
console.log(report);
