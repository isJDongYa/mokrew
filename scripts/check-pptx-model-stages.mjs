// Q-12 projection without tool setup or persistence. Compare full returned
// metadata, including both sources and the selected image, across two trees.
import assert from 'node:assert/strict';
import {readFileSync} from 'node:fs';
import {join,resolve} from 'node:path';
import {pathToFileURL} from 'node:url';
import {createHash} from 'node:crypto';
import {nativeStagePairs} from './pptx-native-stage-pairs.mjs';

const sha=data=>createHash('sha256').update(data).digest('hex');
const [mode,tree,inputs]=process.argv.slice(2);
if(mode==='--worker'){
  const load=file=>import(pathToFileURL(resolve(tree,
    'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime',file+'.js')));
  const {createPptxDocumentSession:open}=await load('session');
  const {readPptxAgentView:project}=await load('ast/agentView');
  const name='P126.pptx',input=readFileSync(join(inputs,name));
  const doc=open(name,input),result={input:sha(input)},records=[];
  const request={scope:'model3d',page:1};
  try{
    const original=doc.ast(),page=original.presentation.slides[0],photos=page.elements;
    assert.deepEqual(photos.map(p=>p.id),['87','88']);
    for(const phase of ['original','edited','restored']){
      if(phase==='edited')assert(doc.apply({kind:'presentation.setImageCrop',slideId:page.id,shapeId:'87',
        crop:{left:6,right:5,top:2,bottom:1}}).changed);
      if(phase==='restored')assert(doc.undo());
      const ast=doc.ast(),state=doc.state(),times=result[phase]=[];
      const selector={...request,shapeId:'87'};
      let first;
      for(let i=0;i<256;i++){
        const start=performance.now();
        const value=doc.preview({view:'pptx-agent-ast',selector}).pptx;
        times.push(performance.now()-start);
        if(i)assert.deepEqual(value,first);else first=value;
      }
      assert.equal(first.models.items.length,1);
      assert.equal(first.models.items[0].fallback.crop.left,phase==='edited'?6:0);
      assert.strictEqual(doc.ast(),ast);assert.deepEqual(doc.state(),state);records.push(first);
    }
    // A malformed duplicate must retain the existing projection's precise
    // depth-first behavior. These inputs are read only, never compiled.
    const group=(id,children)=>({id,type:'group',children});
    const extra={...photos[0],resourceId:'later.png'};
    const nested=group('80',[group('81',[photos[0]]),photos[1]]);
    const many=Array.from({length:200},(_,index)=>group(String(index+500),[{id:String(index+900),type:'shape'}]));
    const synthetic=[
      [nested],[nested,extra],[extra,nested],[group('100',[nested,extra])],
      [photos[1]],[{...photos[0],type:'shape'}],[],[...many,nested],
    ];
    let compared=0;
    for(const [index,elements]of synthetic.entries()){
      const ast={...original,presentation:{...original.presentation,slides:[{...page,elements}]}};
      for(const selection of [{},{shapeId:'87'},{shapeId:'77'},{shapeId:'78'},
          {shapeId:'unknown'},{limit:1},{offset:1,limit:1},{offset:2,limit:1}]){
        const value=project(ast,{...request,...selection}).pptx;
        const items=value.models.items;
        if(selection.shapeId==='unknown'||selection.offset===2)assert.deepEqual(items,[]);
        else if(selection.shapeId==='87'||selection.shapeId==='77'){
          assert.equal(items.length,1);assert.equal(items[0].drawingId,'87');
          const fallback=items[0].fallback;
          if([4,5,6].includes(index))assert.equal(fallback,undefined);
          else assert.equal(fallback.resourceId,[1,3].includes(index)?'later.png':photos[0].resourceId);
        }else if(selection.shapeId==='78'||selection.offset===1){
          assert.equal(items.length,1);assert.equal(items[0].drawingId,'88');
        }else assert.deepEqual(items.map(item=>item.drawingId),selection.limit?['87']:['87','88']);
        records.push(value);compared++;
      }
    }
    result.extraCases=compared;
    result.projections=sha(JSON.stringify(records));assert.equal(sha(input),result.input);
  }finally{doc.close()}
  process.stdout.write(JSON.stringify({P126:result}));
}else nativeStagePairs(import.meta.url,['input','projections','extraCases']);
