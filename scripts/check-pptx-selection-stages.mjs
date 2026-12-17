// Measure the serialization branch alone, using real native selections.
// This omits tool dispatch, access checks and persistence. Authorization
// and actual writes are covered by check-pptx-detail-resources and the
// independent host run in check-pptx-agent-performance.
import assert from 'node:assert/strict';
import {readFileSync} from 'node:fs';
import {join,resolve} from 'node:path';
import {pathToFileURL} from 'node:url';
import {createHash} from 'node:crypto';
import {nativeStagePairs} from './pptx-native-stage-pairs.mjs';

const sha=data=>createHash('sha256').update(data).digest('hex');
const [mode,tree,inputs]=process.argv.slice(2);
if(mode==='--worker'){
  const load=file=>import(pathToFileURL(resolve(tree,'node_modules/@mokrew',file+'.js')));
  const {createPptxDocumentSession}=await load('growth.document.pptx/dist/engine/pptxRuntime/session');
  const {ToolKit}=await load('growth.tools/dist/toolkit');
  const {pptxSelectionReply}=await load('contracts/dist/tool');
  const {inlineToolResultBytes}=await load('contracts/dist/schema');
  let detail;
  const tools=new ToolKit({}, {}, {create(name,bytes){
    detail=bytes;return {id:'local-detail'};
  }}, {},()=>{throw Error('No tool dispatch permitted')});
  const context={session:{id:'test-session',workspaceId:'local'}};
  const files={};
  for(const [sample,queries]of [
    ['P064',[{scope:'quality',page:1,issueKind:'overflow'},{scope:'quality',issueKind:'overflow'}]],
    ['P089',['handout','notes'].map(kind=>({scope:'auxiliary-master',
      masterPartPath:'ppt/'+kind+'Masters/'+kind+'Master1.xml',shapeId:'2'}))],
    ['P126',[{scope:'model3d',page:1,shapeId:'87'}]],
    ['B300',[{scope:'slides',limit:4},{scope:'slides',limit:16}]],
  ]){
    const name=sample+'.pptx',bytes=readFileSync(join(inputs,name));
    const session=createPptxDocumentSession(name,bytes),result=files[sample]={input:sha(bytes)};
    const projections=[];
    try{
      const views=[{type:'document',resource:sample,name,path:'/test/'+name}];
      for(const [index,selector]of queries.entries()){
        const content=session.preview({view:'pptx-agent-ast',selector});
        const value={document:{format:'pptx',readSource:'live',id:sample,revision:0,astRevision:content.revision},content};
        const text=JSON.stringify(value);
        const expected=JSON.stringify({ok:true,text,value,views});
        const bound=39+9*text.length+3*JSON.stringify(views).length;
        const size=Buffer.byteLength(expected);
        assert(size<=bound);
        const metric='query'+(index+1),calls=result[metric]=[];
        result[metric+'Bytes']=size;
        result[metric+'Bound']=bound;
        projections.push(content.pptx);
        for(let i=0;i<128;i++){
          detail=undefined;
          const reply=pptxSelectionReply(value,views);
          const started=performance.now();
          const actual=tools.compactResult(reply,context,'document_read');
          calls.push(performance.now()-started);
          if(size<inlineToolResultBytes){
            assert(!detail);assert.equal(actual.text,text);assert.strictEqual(actual.value,value);
          }else{
            assert.equal(actual.detailResource,'local-detail');assert.equal(detail.toString(),expected);
          }
        }
      }
    }finally{session.close()}
    result.projections=sha(JSON.stringify(projections));
  }
  process.stdout.write(JSON.stringify(files));
}else nativeStagePairs(import.meta.url,['input','projections']);
