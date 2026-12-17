// Compare transaction deltas and retired IDs against the original full
// reconciliation on identical native ASTs. No build files are changed.
import assert from 'node:assert/strict';
import {readFileSync,writeFileSync} from 'node:fs';
import {join,resolve} from 'node:path';
import {pathToFileURL} from 'node:url';
import {createHash} from 'node:crypto';
const [previous,next,inputs,output]=process.argv.slice(2);
const runtime=path=>'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime/'+path+'.js';
const load=(tree,file)=>import(pathToFileURL(resolve(tree,runtime(file))));
const [a,b]=await Promise.all([previous,next].map(async tree=>({
  ...await load(tree,'ast/nodeIdentity'),...await load(tree,'session'),
})));
const sha=bytes=>createHash('sha256').update(bytes).digest('hex');
const report={builds:[previous,next].map(tree=>readFileSync(join(tree,'tree-lock.sha256'),'utf8').trim()),guard:{},inputs:{},runs:[]};
const empty=Object.freeze({slides:Object.freeze([]),shapes:Object.freeze({})});
const retired={slides:['258'],shapes:{256:['7','9'],258:['6']}};
const group={id:'3',children:[{id:'4'},{id:'5'}]};
const ole={id:'6',embeddedObject:{fallback:{id:'8'}}};
const first={id:'256',elements:[{id:'2'},group,ole]};
const last={id:'257',elements:[{id:'7'}]};
const snapshot=(slides,retiredIdentities)=>({presentation:{slides},retiredIdentities});
const tests={
  unchanged:[first,last],style:[{...first,elements:structuredClone(first.elements)},last],
  reorder:[last,first],remove:[first],insert:[first,last,{...last,id:'258'}],
  duplicateSlide:[first,{...last,id:'256'}],duplicateChild:[{...first,elements:[{id:'4'},group,ole]},last],
  changedChild:[{...first,elements:[{id:'2'},{...group,children:[{id:'9'},{id:'5'}]},ole]},last],
  changedFallback:[{...first,elements:[{id:'2'},group,{id:'6',embeddedObject:{fallback:{id:'11'}}}]},last],
  crossLayer:[{...first,elements:[group.children[0],{id:'3',children:[{id:'2'},{id:'5'}]},ole]},last],
  crossPage:[{...first,elements:[group,ole]},{...last,elements:[{id:'2'},{id:'7'}]}],
};
for(const [name,slides]of Object.entries(tests)){
  for(const old of [empty,retired])for(const current of [empty,retired]){
    const left=snapshot([first,last],old),right=snapshot(slides,current);
    const before=JSON.stringify([left,right]);
    const expected=a.retainPptxNodeIdentities(left,right);
    const actual=b.retainPptxNodeIdentities(left,right);
    assert.deepEqual(actual,expected,name);
    assert.equal(actual===right,expected===right,name+' identity');
    assert.equal(JSON.stringify([left,right]),before);
    assert.equal(b.changedPptxPagesInPlace(left,right,true)!==undefined,['unchanged','style'].includes(name));
    report.guard[name]=(report.guard[name]??0)+1;
  }
}
const duplicate=snapshot([first,{id:'257',elements:[{id:'2'},{id:'2'}]}],empty);
assert.equal(b.changedPptxPagesInPlace(duplicate,structuredClone(duplicate),true),undefined);
const colliding=snapshot([first,first],empty);
assert.equal(b.changedPptxPagesInPlace(colliding,colliding),undefined);
report.guard.preexistingDuplicates=2;

const receipt=({changed,changedNodeIds,changedParts,affectedSlideIds,resourceChanges})=>({
  changed,changedNodeIds,changedParts,affectedSlideIds,resourceChanges,
});
function view(d){
  const walk=nodes=>nodes.map(x=>[x.id,x.type,x.bounds,x.resourceId,x.children&&walk(x.children)]);
  return d.ast().presentation.slides.map(s=>[s.id,s.hidden,walk(s.elements)]);
}
function scenario(api,key,bytes){
  const d=api.createPptxDocumentSession(key+'.pptx',bytes);
  const rows=[];
  const apply=command=>{
    const original=d.ast();
    const dry=receipt(d.preflight(command));
    assert.strictEqual(d.ast(),original);
    const live=receipt(d.apply(command));
    assert.deepEqual(live,dry);
    const applied=d.ast();
    assert.notStrictEqual(applied,original);
    assert(d.undo());assert.strictEqual(d.ast(),original);
    assert(d.redo());assert.strictEqual(d.ast(),applied);
    rows.push({command:command.kind,...live,retired:applied.retiredIdentities});
  };
  try{
    const slides=()=>d.ast().presentation.slides;
    const slideId=slides()[0].id;
    apply({kind:'presentation.setSlideHidden',slideId,hidden:!slides()[0].hidden});
    if(key==='P047'){
      const s=slides()[2];
      const bounds=s.elements.find(e=>e.id==='8').bounds;
      apply({kind:'presentation.setShapeTransform',slideId:s.id,shapeId:'8',bounds:{...bounds,x:12700}});
      apply({kind:'presentation.moveSlide',slideId,position:1});
    }
    if(key==='P046'){
      const duplicate={kind:'presentation.duplicateShape',slideId,shapeId:'2'};
      const sourceIds=()=>slides()[0].elements.map(e=>e.id);
      const ids=sourceIds();
      apply(duplicate);
      const firstNew=sourceIds().find(id=>!ids.includes(id));assert(firstNew);
      assert(d.undo());
      apply(duplicate);
      const secondNew=sourceIds().find(id=>!ids.includes(id));assert(secondNew);assert.notEqual(secondNew,firstNew);
      assert.throws(()=>d.preflight({kind:'presentation.deleteShape',slideId,shapeId:firstNew}));
      apply({kind:'presentation.deleteShape',slideId,shapeId:secondNew});
      assert.deepEqual(sourceIds(),ids);
      for(const id of [firstNew,secondNew])assert(d.ast().retiredIdentities.shapes[slideId].includes(id));
    }
    if(key==='P070'){
      const image=d.readPreviewResource('ppt/media/image5.png');
      apply({kind:'presentation.replaceImage',slideId,shapeId:'5',mimeType:'image/png',
        dataBase64:Buffer.from(image.bytes).toString('base64')});
      assert(rows.at(-1).resourceChanges.added.length);
    }
    const output=d.save(),fresh=api.createPptxDocumentSession(key+'.pptx',output);
    try{
      assert.deepEqual(view(fresh),view(d));
      return {key,rows,view:sha(JSON.stringify(view(fresh)))};
    }finally{fresh.close()}
  }finally{d.close()}
}
for(const key of ['P047','P046','P070']){
  const data=readFileSync(join(inputs,key+'.pptx'));report.inputs[key]=sha(data);
  const expected=scenario(a,key,data),actual=scenario(b,key,data);
  assert.deepEqual(actual,expected,key);report.runs.push(actual);
}
writeFileSync(output,JSON.stringify(report,null,2)+'\n');
console.log(report.guard,report.runs.map(r=>[r.key,r.rows.length]));
