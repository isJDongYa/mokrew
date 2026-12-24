/*!
 * Mokrew
 * Copyright (c) 2026 Chen Jiandong
 * SPDX-License-Identifier: LicenseRef-Mokrew-1.0
 *
 * Licensed under the Mokrew License 1.0.
 * Free for personal, non-commercial use. Commercial use requires prior authorization.
 * Third-party materials retain their own terms.
 * https://github.com/isJDongYa/mokrew/blob/main/LICENSE
 */
import { buildId, installed } from './document-check.mjs';
import assert from 'node:assert/strict';
import {createHash} from 'node:crypto';
import {mkdirSync,readFileSync,writeFileSync} from 'node:fs';
import {join,resolve} from 'node:path';
import {strFromU8,unzipSync} from 'fflate';
const {compatibilityProtocol}=await installed('contracts/dist/document-engine.js');
const { create } = await installed('growth.document.pptx/dist/format.js');
const { createPptxDocumentSession: createSession } = await installed('growth.document.pptx/dist/engine/pptxRuntime/session.js');

const dir=resolve(process.argv[2]),source=resolve(process.argv[3]);
const folder=join(process.env.MOKREW_TEST1_DIR,'__echoink_document_fixtures__','pptx');
const hash=data=>createHash('sha256').update(data).digest('hex');
const digits=n=>'1234567890'.repeat(Math.ceil(n/10)).slice(0,n);
const record=(name,data)=>writeFileSync(join(dir,name+'.json'),JSON.stringify(data,null,2)+'\n');
const write=(name,data)=>{writeFileSync(join(dir,name),data);return hash(data)};
const build=buildId();
const input='arch07-input-b0d15b5a6861.pptx',matrix='R3-T.pptx';
const office={product:'powerpoint',version:'16.118.26121439',language:'zh-CN',platform:'macos',fonts:'Courier New',purpose:'display'};
const stepped={...office,product:'desktop-slides',version:'12.1.29182'};
const unknown={...office,version:'unmeasured'};
const object='pptx:shape:256:3';
const address={slideId:'256',shapeId:'3'};
const text=(n,fontFamily='Courier New',where=address)=>({kind:'presentation.setShapeText',...where,
  paragraphs:[{runs:[{text:digits(n),fontSize:24,fontFamily}]}]});
mkdirSync(dir,{recursive:true});
async function open(label,file,rules) {
  const bytes=readFileSync(join(file===matrix?source:folder,file));
  const name=label+'.pptx';
  const digest=write(name,bytes);
  const engine=create(undefined,undefined,undefined,rules);
  await engine.open({id:label,name,path:join(dir,name),bytes,cursor:0,cleanCursor:0,history:[]});
  const native=engine.get(label).native;
  const project=request=>engine.project(label,request);
  const edit=command=>engine.apply(label,command);
  const compile=()=>engine.serialize(label,false);
  const layout=async(target,where=address)=>{
    const response=await project({view:'pptx-agent-ast',target,selector:{scope:'layout',detail:true,...where,characterLimit:64}});
    return {snapshot:response.snapshot,box:response.pptx.boxes.items[0]};
  };
  const review=(stage,targets,owner=object)=>project({view:'document-compatibility',protocol:compatibilityProtocol,
    origin:{source:'active',binding:label,revision:native.state().revision,version:digest},review:{stage,targets,object:owner}});
  const close=()=>{engine.close(label);assert.equal(hash(readFileSync(join(dir,name))),digest)};
  return {digest,native,project,edit,layout,review,compile,close};
}
function slideXml(bytes) {return strFromU8(unzipSync(bytes)['ppt/slides/slide1.xml'])}
function shapeXml(bytes,name){return slideXml(bytes).split('name="'+name+'"')[1].split('</p:sp>')[0]}

async function outputProfiles(){
  const {digest,native,project,edit,layout,review,compile,close}=await open('CM-02',matrix);
  const report={build,digest,outputs:[]};
  try{
    edit(text(18));
    const root=native.ast(),before=await compile(),state=native.state();
    const ordinary=await layout();
    assert.equal(ordinary.box.fitMethod,'measure-and-reflow');
    for(const fitProfile of ['joint-reflow','measured-steps','local-steps']) {
      await assert.rejects(project({view:'pptx-agent-ast',selector:{scope:'layout',...address,fitProfile}}),/排版参数/);
    }
    for(const target of [office,stepped]){
      const trial=await project({view:'presentation-text-fit',target,command:text(17)});
      assert.equal(trial.proposed.scale,target===office ? .925 : .9);
      assert.equal(trial.proposed.lineCount,1);
      assert.equal(trial.proposed.resize,undefined);
      assert.equal(trial.proposed.adjust,undefined);
      assert.equal(trial.combined,undefined);
      assert.equal(trial.targets,undefined);
      const {box,snapshot}=await layout(target);
      const frame=(await project({view:'workbench',target})).presentation.slides[0].textFrames['3'];
      assert.deepEqual(frame.lines.map(l=>l.end),box.lines.map(l=>l.end));
      assert.equal(frame.scale,box.scale);
      assert.equal(frame.lineSpaceReduction,box.lineSpaceReduction);
      const print={...target,purpose:'print'};
      const printResult=await project({view:'presentation-print-page',slideId:'256',target:print,snapshot});
      const png=await project({view:'pptx-agent-page',target,selector:{page:1,width:1920,snapshot}});
      const printed=write(target.product+'-print.png',Buffer.from(printResult.base64,'base64'));
      const exported=write(target.product+'-static.png',png.bytes);
      assert.equal(printResult.sha256,printed);
      assert.equal(png.metadata.sha256,exported);
      const content=await review('display',[target]);
      const paper=await review('print',[print]);
      const resolved=content.results[0].decisions.find(d=>d.rule==='normal-autofit');
      assert.equal(resolved.basis,'observed');
      assert.equal(resolved.behavior,box.fitMethod);
      assert.notEqual(paper.results[0].key,content.results[0].key);
      assert.deepEqual(box.authoredFit.fontScale,undefined);
      assert.deepEqual(box.authoredFit.lineSpaceReduction,undefined);
      assert.deepEqual(await layout(),ordinary);
      assert.equal(native.ast(),root);
      assert.deepEqual(native.state(),state);
      assert.equal(hash(await compile()),hash(before));
      report.outputs.push({target,trial,box,frame,content,paper,printed,exported});
    }
    for(const difference of [{version:'unmeasured'},{language:'en-US'},{platform:'windows'},{fonts:'Arial'}]){
      const alternate=await layout({...office,...difference});
      assert.equal(alternate.box.fitMethod,'measure-and-reflow');
      assert.deepEqual(alternate.box.lines,ordinary.box.lines);
    }
    assert.notEqual(report.outputs[0].exported,report.outputs[1].exported);
    assert.notEqual(report.outputs[0].printed,report.outputs[1].printed);
    report.mismatch=await review('display',[{...office,fonts:'Arial'}]);
    assert.ok(report.mismatch.results[0].issues.some(i=>i.code==='target-font-mismatch'));
    await assert.rejects(review('print',[office]),/用途/);
    assert.match(shapeXml(before,'T0'),/<a:normAutofit\s*\/>/u);
    report.output=write('CM-02-result.pptx',before);
    record('CM-02',report);
  }finally{close()}
}
async function boundaries(){
  for(const [label,file,target,rules] of [['Shrink',input,stepped],['T0',matrix,office],['conflict',matrix,office,{target:office,fit:'measured-steps'}]]){
    const {digest,edit,layout,review,compile,close}=await open('CM-03-'+label,file,rules);
    try{
      edit(text(17));
      const live=await layout(target),base=await layout(unknown);
      const report=await review('save',[target,unknown]);
      const rule=r=>r.decisions.find(d=>d.rule==='normal-autofit');
      assert.equal(rule(report.results[1]).basis,'standard');
      if(rules) {
        assert.deepEqual(live,base);
        assert.ok(report.results[0].issues.some(i=>i.code==='rule-conflict'));
        assert.equal(rule(report.results[0]).basis,'standard');
      }else{
        assert.equal(live.box.scale,target===stepped?.9:.925);
        assert.equal(rule(report.results[0]).basis,'observed');
      }
      edit(text(17,'Arial'));
      const mismatch=await review('save',[target]);
      assert.ok(mismatch.results[0].issues.some(i=>i.code==='target-font-mismatch'));
      assert.equal(rule(mismatch.results[0]).basis,'standard');
      edit({kind:'presentation.setTextBoxProperties',...address,properties:{overflow:'none'}});
      const fixed=await review('save',[target]);
      assert.equal(rule(fixed.results[0]).basis,'document');
      assert.equal((await layout(target)).box.fit,'none');
      assert.match(slideXml(await compile()),/<a:noAutofit/u);
      record('CM-03-'+label,{build,digest,live,base,report,mismatch,fixed});
    }finally{close()}
  }
}
async function ordinarySave(){
  const {digest,edit,review,compile,native,close}=await open('CM-08',matrix);
  const where={slideId:'256',shapeId:'5'},owner='pptx:shape:256:5';
  const name='CM-08.pptx',path=join(dir,name);
  let saved, report;
  try{
    const initial=await compile();
    assert.equal(hash(initial),digest);
    edit(text(17,'Courier New',where));
    const root=native.ast(),state=native.state(),before=await compile();
    report=await review('save',undefined,owner);
    assert.deepEqual(report.results.map(row=>row.target),[stepped,office]);
    const explicit=await review('save',[office,stepped],owner);
    assert.deepEqual(explicit.results,report.results.toReversed());
    assert.equal(report.origin.revision,state.revision);
    assert.equal(report.results.length,2);
    assert.ok(!('copy' in report));
    for(const row of report.results){
      assert.deepEqual(row.checked,[owner]);
      assert.equal(row.local,'allowed');
      assert.ok(row.decisions.some(d=>d.rule==='measured-fit'));
    }
    native.clearPageCache({fonts:true});
    saved=await compile();
    assert.equal(native.ast(),root);
    assert.deepEqual(native.state(),state);
    assert.deepEqual(saved,before);
    for(const label of ['T0','T2','T3','T4'])assert.equal(shapeXml(saved,label),shapeXml(initial,label));
    assert.match(shapeXml(saved,'T1'),/<a:normAutofit/u);
  }finally{close()}
  const first=write(name,saved);
  const cold=createSession(name,readFileSync(path));
  const frame=doc=>doc.ast().presentation.slides[0].elements.find(s=>s.id===where.shapeId);
  let second;
  try{
    assert.equal(frame(cold).text,digits(17));
    assert.equal(frame(cold).textBody.properties.overflow,'text-autofit');
    const original=cold.ast();
    assert.ok(cold.apply(text(20,'Courier New',where)).changed);
    assert.ok(cold.undo());
    assert.equal(cold.ast(),original);
    assert.ok(cold.redo());
    const bytes=cold.serialize();
    assert.match(shapeXml(bytes,'T1'),/<a:normAutofit/u);
    for(const label of ['T0','T2','T3','T4'])assert.equal(shapeXml(bytes,label),shapeXml(saved,label));
    second=write(name,bytes);
  }finally{cold.close()}
  const reopened=createSession(name,readFileSync(path));
  try{
    assert.equal(frame(reopened).text,digits(20));
    assert.equal(frame(reopened).textBody.properties.overflow,'text-autofit');
    assert.equal(hash(reopened.serialize()),second);
  }finally{reopened.close()}
  record('CM-08',{build,digest,report,first,second});
}
async function permissionScope(){
  const name='pptx-05-hidden-slides-and-notes.pptx',bytes=readFileSync(join(folder,name));
  const digest=write('CM-04.pptx',bytes);
  const limited=createSession(name,bytes,{agentAccess:{hiddenSlides:false,notes:false}});
  const control=createSession(name,bytes);
  const pages=control.ast().presentation.slides,hidden=pages.find(s=>s.hidden),visible=pages.find(s=>!s.hidden);
  const selector=(scope,s=visible,extra={})=>({scope,slideId:s.id,...extra});
  const read=(session,options)=>session.preview({view:'pptx-agent-ast',selector:options});
  const audit={build,digest,rejected:[],hidden:hidden.id,visible:visible.id};
  try{
    const current=read(limited,selector('slide'));
    const {snapshot}=current;
    const original=limited.ast(),state=limited.state();
    const reject=(step,callback)=>assert.throws(callback,error=>{
      audit.rejected.push({step,message:error.message});
      return /授权/.test(error.message);
    });
    for(const scope of ['slide','text','layout','playback','comments','notes'])reject(scope,()=>read(limited,selector(scope,hidden,{snapshot})));
    reject('notes on visible',()=>read(limited,selector('notes')));
    reject('asset',()=>limited.preview({view:'pptx-agent-resource',resource:'not-an-asset'}));
    reject('thumbnail',()=>limited.preview({view:'pptx-agent-page',selector:selector('page',hidden,{width:320})}));
    reject('saved diff',()=>read(limited,selector('layout',visible,{snapshot,compareSaved:true})));
    reject('playback resources',()=>limited.preview({view:'presentation-playback',action:'start',snapshot}));
    reject('full deck',()=>limited.preview({view:'workbench'}));
    reject('comparison',()=>limited.compare({against:{id:'other'}},false,control));
    reject('print',()=>limited.preview({view:'presentation-print-page',snapshot,slideId:hidden.id}));
    await assert.rejects(limited.exportPages({snapshot,slideIds:[hidden.id],width:640},()=>assert.fail()),/授权/);
    const ctx={stage:'save',decisions:[],origin:{binding:'limited',version:digest,source:'active',revision:0}};
    assert.throws(()=>limited.compatibility({...ctx,object:'pptx:slide:'+hidden.id},true),/授权/);
    const report=limited.compatibility(ctx,true);
    assert.ok(!report.checked.includes('pptx:slide:'+hidden.id));
    assert.ok(report.checked.includes('pptx:slide:'+visible.id));
    assert.ok(report.unchecked.includes('restricted-pages'));
    const thumbnail=limited.preview({view:'pptx-agent-page',selector:selector('page',visible,{width:320})});
    audit.image=write('CM-04-visible.png',thumbnail.bytes);
    audit.playback=read(limited,selector('playback',visible,{snapshot,timeMs:0,history:[]})).pptx.basis;
    audit.allowed=read(control,selector('notes',hidden)).pptx.notes.lines.items.length;
    assert.equal(limited.ast(),original);
    assert.deepEqual(limited.state(),state);
    assert.equal(hash(limited.serialize()),digest);
    record('CM-04',{...audit,report});
  }finally{limited.close();control.close()}
}
function authoredFit(){
  // Simulate a producer splitting a run at a language boundary while
  // retaining the original size and writing its normal AutoFit pair.
  const path=join(source,matrix);
  const start=createSession(path,readFileSync(path));
  const run={fontFamily:'Courier New',fontSize:24};
  const original=[{...run,text:digits(16)},{...run,text:'78',language:'en-US'}];
  const setRuns=runs=>({kind:'presentation.setShapeText',...address,paragraphs:[{runs}]});
  const setFit=properties=>({kind:'presentation.setTextBoxProperties',...address,properties});
  let bytes;
  try {
    start.apply(setRuns(original));
    start.apply(setFit({overflow:'text-autofit',fontScale:92.5,lineSpaceReduction:20}));
    bytes=start.serialize();
  } finally { start.close() }
  const cold=join(dir,'saved-fit.pptx');
  writeFileSync(cold,bytes);
  const session=createSession(cold,readFileSync(cold));
  try {
    const shape=()=>session.ast().presentation.slides[0].elements.find(s=>s.id===address.shapeId);
    const frame=()=>session.preview({view:'workbench',authorFrames:true}).presentation.slides[0].textFrames?.[address.shapeId];
    const layout=target=>session.preview({view:'pptx-agent-ast',target,selector:{scope:'layout',...address,detail:true}}).pptx.boxes.items[0];
    const runs=shape().textBody.paragraphs[0].runs;
    assert.deepEqual(runs.map(r=>[r.text,r.fontSize,r.language]),[[digits(16),24,undefined],['78',24,'en-US']]);
    const box=layout(),projected=frame();
    assert.equal(box.scale,.925);
    assert.equal(box.lineSpaceReduction,20);
    assert.equal(projected.displayScale,22/24);
    assert.deepEqual(box.lines.map(l=>l.end),[17,18]);
    assert.deepEqual(projected.lines.map(l=>l.end),[17,18]);
    assert.equal(layout(unknown).fitMethod,'measure-and-reflow');
    assert.equal(layout(stepped).fitMethod,'measured-steps');
    assert.equal(hash(session.serialize()),hash(bytes));
    const resize=bounds=>({kind:'presentation.setShapeTransform',...address,bounds:{...shape().bounds,...bounds}});
    function revise(command,verify){
      session.apply(command);
      const revised=layout();
      assert.equal(revised.fitMethod,'measure-and-reflow');
      verify(revised);
      assert.ok(session.undo());
      assert.deepEqual(frame(),projected);
    }
    revise(resize({width:500*12700}),b=>assert.equal(b.scale,1));
    revise(resize({width:90*12700}),b=>assert.ok(b.scale<.925));
    revise(text(8),b=>assert.equal(b.scale,1));
    revise(text(18,'Pptx Missing Face'),b=>{
      assert.ok(b.fonts.some(f=>f.fallback));
      assert.equal(frame(),undefined);
    });
    revise(setFit({lineSpaceReduction:10}),b=>assert.notEqual(b.scale,.925));
    for(const difference of [{bold:true},{fontSize:20},{color:'#cc2233'}]){
      session.apply(setRuns([original[0],{...original[1],...difference}]));
      assert.equal(frame(),undefined);
      assert.ok(session.undo());
    }
    session.apply(setRuns([{...original[0],text:'A '},{...original[1],text:' B'}]));
    assert.equal(shape().text,'A  B');
    assert.equal(frame().lines.at(-1).end,4);
    assert.ok(session.undo());
    session.apply(text(41));
    session.apply(resize({height:79*12700}));
    session.apply(setFit({fontScale:null,lineSpaceReduction:10}));
    const leading=layout();
    assert.equal(leading.scale,1);
    assert.equal(leading.lineSpaceReduction,10);
    assert.deepEqual(leading.lines.map(l=>l.end),[16,32,41]);
    assert.equal(leading.authoredFit.fontScale,undefined);
    session.apply(setFit({fontScale:null,lineSpaceReduction:null,wrap:'none',horizontalOverflow:'overflow'}));
    assert.equal(layout().scale,1);
    assert.ok(layout().overflow.x>0);
    session.apply(setFit({horizontalOverflow:'clip'}));
    assert.ok(layout().scale<1);
    record('authored-fit',{build,source:hash(bytes),box,projected});
  } finally { session.close() }
}

const tasks={authoredFit,outputProfiles,boundaries,ordinarySave,permissionScope};
for(const [name,fn] of Object.entries(tasks)){
  if(process.argv[4] && !process.argv.slice(4).includes(name))continue;
  try{await fn();console.log('PASS',name)}
  catch(error){console.error('FAIL',name,error);process.exitCode=1}
}
