import {test} from 'node:test';
import assert from 'node:assert/strict';
import {paragraphPlacement,startDocxReflow,reflowKeys,exactLineExtent} from '../dist/tree/node_modules/@mokrew/document/dist/docx/reflow.js';

test('DOCX bands move a feasible keep chain before relaxing the rule on an empty page',()=>{
  const size={height:40,before:0,after:4};
  const band={capacity:50,fullHeight:100,offset:20,used:10,tallest:0,reserved:5,noteHeight:10,collapsed:0};
  const next=n=>n===1?{height:40,before:5,after:0}:undefined;
  const plan=paragraphPlacement(size,band,false,next);
  assert.equal(plan.chain,76);
  assert.equal(plan.keep,true);
  assert.equal(plan.whole,false);
  assert.equal(plan.fits(25,10),true);
  assert.equal(plan.fits(25,11),false);
  const over=paragraphPlacement({...size,height:120},{...band,capacity:100,offset:0,used:0,reserved:0},true,next);
  assert.equal(over.keep,false);
  assert.equal(over.canAdvance,false);
  assert.equal(over.relaxed,166);
});

test('DOCX sparse reflow, changed note state and late font completions cannot replace a newer pass',()=>{
  const cache={};
  function run(font,overrides={}) {
    const pass=startDocxReflow(cache,{blocks:[]},{font});
    for (let n=1;n<=212;n++) {
      const input=JSON.stringify([n,n%2,overrides[n]??'source']);
      if(!pass.lookup('p/'+n,input,n,false))
        pass.store('p/'+n,{input,advances:[],used:1,trailing:0});
    }
    return ()=>JSON.parse(pass.finish());
  }
  assert.equal(run('A')().planned,212);
  const later=run('A',{2:'edit',211:'edit2'})();
  assert.deepEqual(later.affected,[{first:2,last:2},{first:211,last:211}]);
  assert.ok(later.restoredPages.some(r=>r.first===3&&r.last===210));
  const notes=run('A',{2:'edit',211:'edit2',112:'footnote'})();
  assert.deepEqual(notes.affected,[{first:112,last:112}]);
  const late=run('A');
  assert.equal(run('B')().reason,'environment');
  assert.equal(late().published,false);
  assert.equal(run('B')().restored,212);
});

test('exact pitch survives device rounding while oversized boxes and duplicate anchors remain distinct',()=>{
  const pitch=20*4/3;
  assert.equal(exactLineExtent(26.671875,pitch,1/64),pitch);
  assert.equal(exactLineExtent(53.34375,pitch,1/64),2*pitch);
  assert.equal(exactLineExtent(29,pitch,1/64),29);
  assert.deepEqual(reflowKeys(['a','b','c','b',undefined]),['anchor/a','slot/1','anchor/c','slot/3','slot/4']);
  const cache={};
  const layout=(end,width)=>{
    const pass=startDocxReflow(cache,{sections:[{id:'s',startBlockIndex:0,endBlockIndex:end,width}]},{});
    pass.measure('anchor/c','same',()=>1);
    return JSON.parse(pass.finish());
  };
  assert.equal(layout(100,120).measured,1);
  assert.equal(layout(102,120).reused,1);
  assert.equal(layout(102,121).reused,0);
});
