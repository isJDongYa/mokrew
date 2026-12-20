// Invoke editor and Agent on independent copies through the same built tree.
// A fixture extension can seed a private copy. Edits always use typed commands.
import assert from 'node:assert/strict';
import {test,before,after} from 'node:test';
import {createHash} from 'node:crypto';
import {readFileSync,writeFileSync,mkdtempSync,mkdirSync,rmSync,realpathSync} from 'node:fs';
import {tmpdir} from 'node:os';
import {join,resolve} from 'node:path';
import {unzipSync,strFromU8} from 'fflate';
import {compileDocxArchive} from '../dist/tree/node_modules/@mokrew/growth.document.docx/dist/engine/docxRuntime/compiler/package.js';
import {readOoxmlArchive} from '../dist/tree/node_modules/@mokrew/document/dist/opc/opc/package.js';
import {RunningTree} from '../dist/tree/node_modules/@mokrew/tree/dist/startup.js';
import {createDocxDocumentSession as open} from '../dist/tree/node_modules/@mokrew/growth.document.docx/dist/engine/docxRuntime/session.js';

const fixtures={
  "D008": [
    "docx-01-operations-handbook.docx",
    "07aca519153f"
  ],
  "D009": ["docx-02-mixed-sections.docx","65aa9f687c30"],
  "D010": [
    "docx-03-repeated-table-headers.docx",
    "61b42412d548"
  ],
  "D011": [
    "docx-04-multilingual-formatting.docx",
    "629a721c6698"
  ],
  "D012": ["docx-05-tracked-changes-comments.docx","fd9122f61300"],
  "D013": ["docx-06-content-controls.docx","11de8aee09a6"],
  "D023": [
    "docx-12-footnotes-across-pages.docx",
    "9d52ea333e1d"
  ],
  "D032": [
    "docx-21-valve-handover-table-layout.docx",
    "fc35d3f94c47"
  ],
  "D033": [
    "docx-22-relay-cabinet-stories.docx",
    "a87c042b7a22"
  ],
  "D035": ["docx-24-gantry-clearance-anchors.docx", "bd0262fa9ac9"],
  "D051": ["docx-38-intake-typography-log.docx", "57e35981316d"],
  "D052": [
    "docx-39-west-reach-calibration-release.docx",
    "1bc40bcbcb26"
  ],
  "D067": [
    "docx-43-east-canal-shift-register.docx",
    "9d0919499897"
  ],
  "D069": ["docx-45-pressure-trends-during-drawdown.docx","7979e6e6903c"],
  "D072": ["docx-47-bibliography-register.docx", "9a3a82329f85"],
  "D073": ["docx-48-attachment-register.docx", "552e77b3db3b"],
  "D076": ["docx-48-master-register.docx", "d35f1ef6580a"],
  "D082": ["docx-51-heading-contents.docx", "2eef563838e1"],
  "D083": [
    "docx-52-caption-note-register.docx",
    "c755eb38cba6"
  ],
  "D085": [
    "docx-54-editable-ranges.docx",
    "4a0ee85e4089"
  ],
  "D092": [
    "docx-59-interactive-field-register.docx",
    "d72aa2e4470e"
  ],
  "D108": [
    "docx-69-tidal-intake-headers.docx",
    "94443539c57e"
  ],
  "D109": ["docx-70-archived-gate-markings.docx","20d6721f2d34"],
  "D110": [
    "docx-71-spillway-textbox-dispatch.docx",
    "bbe7a7fff9b3"
  ],
  "D114": ["docx-73-south-reach-theme-schemes.docx", "3f61bde2b971"],
  "D119": ["docx-76-xml-control-mapping.docx","518e41906a90"],
  "D116": ["docx-75-gantry-word-group.docx", "8bfec9c385fb"],
  "D088": ["docx-55-canal-operation-smartart.docx", "47e00f93372f"],
  "D086": ["docx-54-inspection-register.docx", "d0e7a34e23b6"],
  "D128": ["docx-83-native-cover-gallery.docx","493b109eebf1"],
  "D126": ["docx-82-vml-anchor-survey.docx", "db76e0e6e9f1"],
  "D139": ["docx-93-survey-presentation-and-ink.docx", "d614d845c8e0"],
  "D140": ["docx-94-canal-shift-smartart-hierarchy.docx", "a49c12be6ebe"],
  "D145": ["docx-97-basin-native-groups.docx", "670e30226c96"],
  "D146": ["docx-98-pumping-station-wordart.docx", "7c5f4966f4b8"],
  "D136": [
    "docx-90-spillway-separate-stories.docx",
    "fe5ea3fba69c"
  ]
};
const build=()=>readFileSync('dist/tree/tree-lock.sha256','utf8').trim();
const source=join(resolve(process.argv[2]??process.env.MOKREW_TEST1_DIR??'../../test_echo_code/test1'),'__echoink_document_fixtures__','docx');
const out=resolve(process.argv[3]??'tmp/docx-commands');
const sha=data=>createHash('sha256').update(data).digest('hex');
const digest=x=>sha(canonical(x));
const clean=x=>JSON.parse(JSON.stringify(x));
const canonical=x=>JSON.stringify(x,(_,v)=>v&&typeof v==='object'&&!Array.isArray(v)
  ?Object.fromEntries(Object.keys(v).sort().map(k=>[k,v[k]])):v);
const report={build:build(),sources:{},edits:[],refused:[]};
const home=process.env.MOKREW_DEFAULT_WORKSPACE_DIR;
const dir=realpathSync(mkdtempSync(join(tmpdir(),'docx-commands-'))),project=join(dir,'project');
const file=id=>join(source,fixtures[id][0]);
const selected=new Set((process.env.WORD_CASES??'').split(',').filter(Boolean));
let runtime,workspace;
before(async()=>{
  mkdirSync(out,{recursive:true});mkdirSync(project);
  process.env.MOKREW_DEFAULT_WORKSPACE_DIR=join(dir,'workspace');
  for(const [id,[name,prefix]] of Object.entries(fixtures)){
    const hash=sha(readFileSync(file(id)));assert.ok(hash.startsWith(prefix),name);
    report.sources[id]={name,hash};
  }
  runtime=new RunningTree(join(dir,'runtime'));
  workspace=(await runtime.dispatch('workspace.add',{path:project,name:'DOCX writing'})).id;
});
after(async()=>{
  try{
    report.end=build();assert.equal(report.end,report.build);
    for(const [id,{hash}] of Object.entries(report.sources))assert.equal(sha(readFileSync(file(id))),hash);
    writeFileSync(join(out,'commands.json'),JSON.stringify(report,null,2)+'\n');
  }finally{
    await runtime?.close();rmSync(dir,{recursive:true,force:true});
    if(home===undefined)delete process.env.MOKREW_DEFAULT_WORKSPACE_DIR;else process.env.MOKREW_DEFAULT_WORKSPACE_DIR=home;
  }
});
function changes(a,b){
  const left=unzipSync(a),right=unzipSync(b);
  return [...new Set([...Object.keys(left),...Object.keys(right)])]
    .filter(k=>!left[k]||!right[k]||sha(left[k])!==sha(right[k])).sort();
}
const section=(w,n=0)=>w.sections[n].pageLayout;
const body=w=>w.blocks.map(b=>[b.type,b.id,b.text,b.styleId,b.numberingId,b.numberingLevel,b.listMarker?.text]);
const get=(w,pid)=>w.blocks.find(b=>b.id===pid);
const setup=(s,command)=>{assert.ok(s.apply(command).changed)};
const set=(p,text)=>({kind:'word.setParagraph',paragraphId:p.id,runs:[{text}]});
const xmlPart=(bytes,part)=>strFromU8(unzipSync(bytes)[part]);
const stale=/版本|revision|过期/iu;


const omitRefs=x=>JSON.parse(JSON.stringify(x,(k,v)=>k==='nodeRef'||k==='nextCursor'?undefined:v));
const kind=(k,args)=>({kind:'word.'+k,...args});
const select=(key,doc,label,prepare,fixture=bytes=>bytes)=>{
  if(selected.size&&!selected.has(key))return;
  test([key,doc,label].join(' '),async()=>{
    const source=report.sources[doc],seed=open(source.name,fixture(readFileSync(file(doc))));
    let plan,bytes;
    try{
      plan=prepare(seed,seed.ast().word);bytes=Buffer.from(seed.serialize());
    }finally{seed.close()}
    const {command,invalid,read,verify}=plan;
    const actors=[];
    for(const actor of ['editor','agent']){
      const path=join(project,[key,label,actor].join('-')+'.docx');
      writeFileSync(path,bytes);
      let id;
      const call=(method,args)=>runtime.dispatch('document.'+method,{workspace,id,...args});
      const service=()=>runtime.tree.startById('mokrew.document.docx').get(id).native;
      const attach=async()=>{
        ({id}=await call('open',{path,editor:true}));await call('mode',{edit:true});
      };
      const agent=async(name,input)=>{
        let res=await runtime.dispatch('tool.invoke',{workspace,name,input:{id,...input}});
        if(res.detailResource)res=JSON.parse(runtime.resources.bytes(res.detailResource).toString());
        if(!res.ok)throw new Error(res.text);
        return JSON.parse(res.text);
      };
      const run=(command,revision)=>actor==='editor'?call('command',{command,revision}):agent('document_edit',{command,revision});
      const hash=()=>sha(readFileSync(path));
      const states=[],slip={key,doc,label,actor};
      const inspect=async step=>{
        const ast=service().ast(),w=ast.word,state=await call('status');
        const response=await call('preview'),ui=response.content.word;
        assert.equal(response.document.revision,state.revision);assert.deepEqual(body(ui),body(w));
        let count=0,maxBytes=0;
        const query=async(scope,params={})=>{
          const data=await agent('document_read',{word:{scope,...params}});
          assert.deepEqual(data.source,{kind:'session',id,revision:state.revision});
          const view=omitRefs(data.content.word);count++;maxBytes=Math.max(maxBytes,Buffer.byteLength(JSON.stringify(data.content.word)));
          return view;
        };
        const overview=await query('overview');assert.equal(overview.blockCount,w.blocks.length);
        const value=await read({w,ui,query,overview});
        const projection=digest(value);
        states.push({step,revision:state.revision,cursor:state.cursor,dirty:state.dirty,projection,count,maxBytes});
        assert.equal(service().ast(),ast);return {ast,w,ui,state,value,projection};
      };
      const reject=async(op,old)=>{
        const state=await call('status'),ast=service().ast(),disk=hash();
        let message;
        await assert.rejects(run(op,old??state.revision),e=>{
          message=e.message;assert.ok(message);
          if(old!==undefined)assert.match(message,stale);
          return true;
        });
        assert.equal(service().ast(),ast);assert.deepEqual(await call('status'),state);assert.equal(hash(),disk);
        report.refused.push({...slip,command:op,revision:state.revision,stale:old!==undefined,message,unchanged:disk});
      };
      await attach();
      try{
        const a=await inspect('initial');
        for(const op of invalid)await reject(op);
        const receipt=await run(command,a.state.revision);
        assert.equal(receipt.change.origin,actor);assert.equal(receipt.change.baseRevision,a.state.revision);
        const b=await inspect('edited');
        assert.equal(b.state.revision,a.state.revision+1);assert.equal(b.state.cursor,a.state.cursor+1);assert.ok(b.state.dirty);
        assert.notEqual(a.ast,b.ast);assert.notEqual(a.projection,b.projection);
        const detail=clean(await verify(a,b));
        assert.equal(hash(),sha(bytes));assert.equal(sha(readFileSync(file(doc))),source.hash);
        await reject(command,a.state.revision);
        const undo=await call('command',{direction:'undo',revision:b.state.revision});
        const reverted=await inspect('undo');
        assert.equal(reverted.ast,a.ast);assert.equal(reverted.projection,a.projection);assert.equal(sha(service().serialize()),sha(bytes));
        const redo=await call('command',{direction:'redo',revision:undo.revision});
        const again=await inspect('redo');assert.equal(again.ast,b.ast);assert.equal(again.projection,b.projection);
        const saved=await call('save',{revision:redo.revision});
        assert.equal(saved.version,hash());assert.equal(saved.dirty,false);
        const disk=readFileSync(path),parts=changes(bytes,disk);
        assert.deepEqual(parts,[...receipt.change.changedParts].sort());
        if(plan.parts!==false)assert.deepEqual(parts,[...(plan.parts??[a.w.documentPart])].sort());
        const proof=await plan.inspect?.(disk,bytes);
        let full;
        if(plan.full){
          const result=compileDocxArchive(b.ast,readOoxmlArchive(bytes),'full');
          const target=join(out,[key,label,actor,'full'].join('-')+'.docx');
          writeFileSync(target,result);
          const snapshot=readFileSync(target),cold=open(target,snapshot);
          try{
            await plan.full(cold.ast(),b.value);await plan.inspect?.(snapshot,bytes,'full');
            full=sha(snapshot);
          }finally{cold.close()}
        }
        await call('discard');id=undefined;await attach();
        const fresh=await inspect('cold');
        assert.notEqual(fresh.ast,b.ast);assert.equal(fresh.state.dirty,false);assert.equal(sha(service().serialize()),hash());
        assert.deepEqual(clean(await verify(a,fresh)),detail);
        if(fresh.projection!==b.projection)assert.deepEqual(fresh.value,b.value);
        if (plan.archive) {
          const stem=[key,label,actor].join('-');
          writeFileSync(join(out,stem+'-input.docx'),bytes);
          writeFileSync(join(out,stem+'-saved.docx'),disk);
        }
        report.edits.push({...slip,command,initial:sha(bytes),saved:hash(),parts,states,detail,proof,full});
        actors.push(detail);
      }finally{if(id)await call('discard')}
    }
    assert.deepEqual(actors[0],actors[1]);
  });
};
const missing='word:para:EEEEEEEA';
export { source, sha, digest, clean, canonical, changes, section, body, get, setup, set, xmlPart, kind, select, missing, open };
