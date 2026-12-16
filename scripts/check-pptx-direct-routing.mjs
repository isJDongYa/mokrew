// The short command route must retain locator checks, selection and parent
// locks, request isolation, batch rollback, and all original writer effects.
import assert from 'node:assert/strict';
import {readFileSync,writeFileSync} from 'node:fs';
import {join,resolve} from 'node:path';
import {pathToFileURL} from 'node:url';
import {createHash} from 'node:crypto';
import {unzipSync} from 'fflate';

const [before,after,inputs,out]=process.argv.slice(2);
const sha=b=>createHash('sha256').update(b).digest('hex');
const report={builds:[before,after].map(tree=>readFileSync(join(tree,'tree-lock.sha256'),'utf8').trim()),checks:[]};
const load=tree=>import(pathToFileURL(resolve(tree,
  'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime/session.js')));
const builds=await Promise.all([before,after].map(load));
function find(items,id){
  for(const item of items){
    if(item.id===id)return item;
    if(item.children){
      const child=find(item.children,id);
      if(child)return child;
    }
  }
}
for(const [key,page,id,path] of [['P047',2,'8',[]],['P130',2,'71',['79','78']],['P078',1,'6',[]],['P138',1,'5',[]]]){
  const name=key+'.pptx',input=readFileSync(join(inputs,name));
  const run=({createPptxDocumentSession:open})=>{
    const doc=open(name,input),result={key,input:sha(input),guards:{}};
    try{
      const shape=(d=doc)=>find(d.ast().presentation.slides[page].elements,id);
      const source=shape();
      const where={slideId:doc.ast().presentation.slides[page].id,shapeId:id};
      const expectedTarget={...where,groupPath:path,nodeId:source.meta.nodeId};
      const chart=source.type==='chart',x=source.bounds.x+12700;
      const edit=chart?{kind:'presentation.setChartData',...where,series:source.series.map(({index,values})=>
        ({index,values:values.map((v,i)=>!index&&i===1?71:v)}))}
        :{kind:'presentation.setShapeTransform',...where,bounds:{...source.bounds,x}};
      const command={...edit,expectedTarget};
      const reject=(label,cmd,re)=>{
        const original=doc.ast(),state=doc.state();
        const errors=[];
        for(const method of ['preflight','apply']){
          assert.throws(()=>doc[method](cmd),err=>{
            errors.push([err.name,err.message]);return !re||re.test(err.message);
          },label);
          assert.strictEqual(original,doc.ast());assert.deepEqual(state,doc.state());
        }
        assert.deepEqual(errors[0],errors[1]);result.guards[label]=errors[0];
      };
      reject('changed-parent',{...command,expectedTarget:{...expectedTarget,groupPath:[...path,'98765']}},/父组/u);
      reject('wrong-node',{...command,expectedTarget:{...expectedTarget,nodeId:'other'}},/定位/u);
      reject('missing',{...edit,shapeId:'98765'});
      const lock={kind:'presentation.setShapeLocks',...where,locks:{noSelect:true}};
      reject('lock-in-batch',{kind:'document.batch',commands:[lock,command]},/noSelect/u);
      const target={...lock,shapeId:path[0]??id};
      assert(doc.apply(target).changed);
      reject(path.length?'parent-lock':'direct-lock',command,/noSelect/u);
      assert(doc.undo());
      if(chart){
        reject('wrong-scope',{...command,dataScope:'other'},/scope/u);
        reject('missing-series',{...command,series:[]},/every existing series/u);
        const bad=structuredClone(command);bad.series[0].values[1]=Infinity;
        reject('non-finite',bad);
      }else{
        assert(doc.apply({...lock,locks:{noMove:true}}).changed);
        reject('move-lock',command,/noMove/u);assert(doc.undo());
        const bad=structuredClone(command);bad.bounds.x=NaN;
        reject('non-finite',bad);
      }
      const original=doc.ast(),state=doc.state();
      const trial=doc.preflight(command);
      assert.strictEqual(original,doc.ast());assert.deepEqual(state,doc.state());assert(trial.changed);
      const submitted=structuredClone(command);
      const accepted=doc.apply(submitted);
      assert(accepted.changed);assert.equal(accepted.revision,state.revision+1);
      assert.deepEqual(accepted.changedParts,trial.changedParts);
      submitted.expectedTarget.groupPath.push('other');
      if(chart)submitted.series[0].values[1]=-1;
      else submitted.bounds.x=-1;
      const check=d=>assert.equal(chart?shape(d).series[0].values[1]:shape(d).bounds.x,chart?71:x);
      check(doc);
      const current=doc.ast();
      assert(doc.undo());assert.strictEqual(doc.ast(),original);assert(doc.redo());assert.strictEqual(doc.ast(),current);
      const saved=doc.save(),reopened=open(name,saved);
      try{check(reopened)}finally{reopened.close()}
      result.preflight=sha(JSON.stringify(trial));
      result.edited=accepted.changedParts;
      result.parts=sha(JSON.stringify(Object.entries(unzipSync(saved)).map(([n,b])=>[n,sha(b)])));
      return result;
    }finally{doc.close()}
  };
  const [control,current]=builds.map(run);
  assert.deepEqual(current,control);assert.equal(sha(input),control.input);report.checks.push(current);
}
writeFileSync(out,JSON.stringify(report,null,2)+'\n');
console.log(report.checks.map(c=>[c.key,Object.keys(c.guards).length]));
