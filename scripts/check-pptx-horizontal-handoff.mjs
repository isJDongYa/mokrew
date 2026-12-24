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
// P135. Both local routes open isolated copies. External edits are made through its own UI.
import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { copyFileSync,existsSync,mkdirSync,mkdtempSync,readFileSync,rmSync,writeFileSync } from 'node:fs';
import { basename,dirname,join,resolve } from 'node:path';
import { pathToFileURL } from 'node:url';
import { unzipSync } from 'fflate';

const file='pptx-mokrew-20261211-horizontal-native-line.pptx';
export const horizontalHandoff=[file];
const hash=bytes=>createHash('sha256').update(bytes).digest('hex');
const target={page:1,shapeId:'4',scope:'shape',detail:true};
const step=process.env.MOKREW_PPTX_LINE_STEP??'A';
const saveAs=process.env.MOKREW_PPTX_EXTERNAL_SAVE_AS==='1';
const edited=Object.hasOwn({A:1,B:1,C:1},step);
function model(shape) {
  const {bounds,flipVertical,flipHorizontal,rotation,line}=shape;
  return {bounds,lineWidth:line.width,color:line.color,flipVertical,flipHorizontal,rotation};
}
function check(entry) {
  assert.equal(entry.bounds.y,3130000);
  assert.equal(entry.bounds.height,0);
  assert.equal(entry.color,'#203864');
  assert.equal(entry.flipVertical,false);
  assert.equal(entry.flipHorizontal,false);
  assert.equal(entry.rotation,0);
}
function next(entry) {
  check(entry);
  const {x,width}=entry.bounds;
  if(['A','S0'].includes(step))assert.deepEqual([x,width,entry.lineWidth],[2400000,4900000,1.5]);
  else if(step==='B')assert.deepEqual([x,width,entry.lineWidth],[2471755,4900000,1.5]);
  else if(step==='C')assert.deepEqual([x,width,entry.lineWidth],[2540000,4900000,3]);
  else if(step==='WM')assert.deepEqual([x,width,entry.lineWidth],[2471755,5400000,3]);
  else throw new Error('Unknown P135 stage '+step);
  return {...entry,bounds:{...entry.bounds,...(step==='A'?{x:2540000}:step==='C'?{width:5334000}:{})},
    lineWidth:step==='B'?3:entry.lineWidth};
}
function packageCheck(original,saved,expected) {
  const prior=unzipSync(original),parts=unzipSync(saved),changed=[...new Set([...Object.keys(prior),...Object.keys(parts)])]
    .filter(p=>!p.endsWith('/')&&(!prior[p]||!parts[p]||hash(prior[p])!==hash(parts[p])));
  assert.deepEqual(changed,edited?['ppt/slides/slide1.xml']:[]);
  const xml=Buffer.from(parts['ppt/slides/slide1.xml']).toString();
  assert.match(xml,/prst="straightConnector1"/u);
  for(const [field,value] of Object.entries({x:expected.bounds.x,y:3130000,cx:expected.bounds.width,cy:0,w:expected.lineWidth*12700})) {
    assert.ok(xml.includes(' '+field+'="'+value+'"'),field+'='+value);
  }
  return {step,saveAs,input:hash(original),output:hash(saved),changed};
}

export async function checkHorizontalHandoff(ctx) {
  const {activeDocument,openOffice,host,resize,hit,until,mouseClick,evaluate,ui,call,valueOf,shot,
    saveDocument,reopenSavedOffice,project,savedChecklistSamples}=ctx;
  const page='.document-body .slide-surface[data-document-page="1"]:not([hidden])';
  const ribbon='.document-ribbon:not([hidden]) ';
  const line=page+' [data-slide-shape="4"] > .office-slide-geometry > path';
  const read=async()=> {
    const id=await activeDocument();
    const snap=(await host.runtime.dispatch('document.preview',{id,view:'pptx-agent-ast',selector:target})).content;
    return {...model(snap.pptx.shape),revision:snap.revision};
  };
  const states=[];
  const wait=async(label,expected)=>{
    const item=await until(async()=>{
      const {revision,...current}=await read();
      if(JSON.stringify(current)!==JSON.stringify(expected))return;
      return {label,revision,...current};
    },'verify horizontal line '+label);
    states.push(item);
  };
  const pixels=async selector=>until(()=>evaluate(`(()=>{
    const path=${ui(selector)};
    if(!path)return;
    const at=f=>{const p=path.getPointAtLength(path.getTotalLength()*f).matrixTransform(path.getScreenCTM());return {x:p.x,y:p.y}};
    return [at(0),at(.5),at(1)];
  })()`),'horizontal endpoints');
  const checkPaint=points=>{
    assert.ok(points[0].x<points[1].x&&points[1].x<points[2].x);
    assert.ok(Math.abs(points[0].y-points[2].y)<.01);
  };
  let path=join(project,file);
  const source=process.env.MOKREW_PPTX_EXTERNAL_SOURCE;
  if(source)copyFileSync(source,path);
  const original=readFileSync(path);
  await resize(1685,1049);
  await openOffice(file,page);
  await hit('edit line','.document-mode[aria-label="编辑"]');
  const {revision,...before}=await read();
  const after=next(before);
  states.push({label:'before',revision,...before});
  const initial=await pixels(line);
  checkPaint(initial);
  await shot('line-before-'+step);
  if(edited) {
    const [,middle]=initial;
    const point=await evaluate(`(()=>{
      for(const dy of [0,.5,-.5,1,-1,1.5,-1.5,2,-2]) {
        const x=${middle.x},y=${middle.y}+dy;
        if(document.elementFromPoint(x,y)?.closest('[data-slide-shape]')?.dataset.slideShape==='4')return {x,y};
      }
    })()`);
    assert.ok(point,JSON.stringify(initial));
    for(const type of ['mousePressed','mouseReleased'])await call('Input.dispatchMouseEvent',
      {type,...point,button:'left',buttons:type==='mousePressed'?1:0,clickCount:1});
    await until(()=>evaluate('Boolean('+ui(page+' .office-active-object[data-slide-shape="4"]')+')'),'select horizontal line');
    if(step==='B') {
      await hit('drawing tools',ribbon+'[role=tab][data-office-tab="shape"]');
      await hit('outline',ribbon+'button[aria-label="轮廓样式"]');
      for(const label of ['粗细','3 磅'])await hit(label,'[role=menuitem][aria-label="'+label+'"]');
    } else {
      await hit('show view controls',ribbon+'[role=tab][data-office-tab="view"]');
      await hit('open properties pane',ribbon+'button[aria-label="属性窗格"]');
      const input='.document-pane input[aria-label="'+(step==='A'?'左':'宽')+'（pt）"]:not(:disabled)';
      await until(()=>evaluate('Boolean('+ui(input)+')'),'edit exact position or width');
      await valueOf(input,step==='A'?'200':'420');
    }
    await wait('live',after);
    for(const [label,state] of [['撤销',before],['重做',after]]) {
      await hit(label,'.office-quick-actions button[aria-label="'+label+'"]:not(:disabled)');
      await wait(label,state);
    }
    assert.deepEqual(readFileSync(path),original);
  }
  if(saveAs) {
    const copy='P135 local copy.pptx';
    const output=join(project,copy);
    assert.equal(existsSync(output),false);
    await hit('file menu',ribbon+'.office-file-menu');
    await hit('save copy','[role=menuitem][aria-label="另存为"]');
    const input='.path-picker[open] .path-picker-details input';
    await until(()=>evaluate('Boolean('+ui(input)+')'),'pick local path');
    await valueOf(input,copy);
    await hit('write copy','.path-picker[open] .path-picker-accept:not(:disabled)');
    await until(()=>existsSync(output),'save native copy');
    await until(()=>evaluate('Boolean('+ui('.tab[data-active=true] button[aria-label="'+copy+'"]')+')'),'open native copy');
    assert.deepEqual(readFileSync(path),original);
    path=output;
  } else if(edited)await saveDocument();
  await reopenSavedOffice(basename(path),page);
  await wait('reopen',after);
  const restored=await pixels(page+' [data-slide-text-object="slide:4"] > .office-slide-geometry > path');
  checkPaint(restored);
  await shot('line-reopened-'+step);
  await mouseClick('.document-reading-controls:not([hidden]) button[aria-label="从当前页放映"]');
  const active='.office-slideshow[open]';
  const show=await pixels(active+' .office-slideshow-stage [data-presentation-shape="4"] > .office-slide-geometry > path');
  checkPaint(show);
  await shot('line-show-'+step);
  await hit('exit playback',active+' button[aria-label="关闭"]');
  const saved=readFileSync(path);
  const result={...packageCheck(original,saved,after),states,initial,restored,show};
  if(savedChecklistSamples) {
    mkdirSync(savedChecklistSamples,{recursive:true});
    writeFileSync(join(savedChecklistSamples,'line.json'),JSON.stringify(result,null,2)+'\n');
    copyFileSync(path,join(savedChecklistSamples,'line.pptx'));
  }
  console.log('P135 Mokrew desktop',step,saveAs,result.output);
}

// Keep the unmodified P135 source and both handoffs independent from this
// extra regression for locked horizontal and vertical connectors.
async function checkLockedLines(tree,bytes) {
  const {createPptxDocumentSession:open}=await import(pathToFileURL(join(tree,
    'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime/session.js')));
  for(const horizontal of [true,false]) {
    const d=open(file,bytes);
    const shape=doc=>doc.ast().presentation.slides[0].elements[0];
    const address={slideId:d.ast().presentation.slides[0].id,shapeId:'4'};
    const transform={...address,kind:'presentation.setShapeTransform'};
    const long=horizontal?'width':'height',short=horizontal?'height':'width';
    try {
      if(!horizontal)d.apply({...transform,bounds:{...shape(d).bounds,width:0,height:2100000}});
      d.apply({...address,kind:'presentation.setShapeLocks',locks:{noChangeAspect:true}});
      assert.throws(()=>d.apply({...transform,transformProperty:short,value:1}),/noChangeAspect/u);
      assert.throws(()=>d.apply({...transform,bounds:{...shape(d).bounds,[short]:1}}),/noChangeAspect/u);
      const original=shape(d).bounds;
      d.apply({...transform,transformProperty:long,value:2717000});
      const expected={...original,[long]:2717000};
      assert.deepEqual(shape(d).bounds,expected);
      d.undo();assert.deepEqual(shape(d).bounds,original);
      d.redo();assert.deepEqual(shape(d).bounds,expected);
      const cold=open(file,d.serialize());
      try {
        assert.deepEqual(shape(cold).bounds,expected);
        assert.equal(shape(cold).locks.noChangeAspect,true);
      } finally { cold.close() }
    } finally { d.close() }
  }
}

async function runLineTool(input,output) {
  const tree=resolve(process.env.MOKREW_DOCUMENT_TREE??'dist/tree');
  const {RunningTree}=await import(pathToFileURL(join(tree,'node_modules/@mokrew/tree/dist/startup.js')));
  const original=readFileSync(input);
  if(step==='A')await checkLockedLines(tree,original);
  const area=mkdtempSync(join(dirname(output),'p135-tool-'));
  let path=join(area,'work.pptx');
  writeFileSync(path,original);
  const home=process.env.MOKREW_DEFAULT_WORKSPACE_DIR;
  process.env.MOKREW_DEFAULT_WORKSPACE_DIR=join(area,'home');
  const engine=new RunningTree(join(area,'state'));
  const states=[];
  try {
    const {id:workspace}=await engine.dispatch('workspace.add',{path:area});
    const open=async()=>(await engine.dispatch('document.open',{workspace,path})).id;
    let id=await open();
    const tool=async(name,args)=>{
      let reply=await engine.dispatch('tool.invoke',{workspace,name,input:{id,...args}});
      if(reply.detailResource)reply=JSON.parse(engine.resources.bytes(reply.detailResource).toString());
      assert.equal(reply.ok,true,reply.text);
      return JSON.parse(reply.text);
    };
    const read=async(label,expected)=>{
      const slide=await tool('document_read',{pptx:{scope:'slide',page:1}});
      assert.deepEqual(slide.content.pptx.shapes.items.map(s=>s.shapeId),['4']);
      const {snapshot}=slide.content;
      const item=await tool('document_read',{pptx:{...target,snapshot}});
      assert.equal(item.content.snapshot,snapshot);
      assert.equal(item.document.revision,slide.document.revision);
      const projection=model(item.content.pptx.shape);
      check(projection);
      if(expected)assert.deepEqual(projection,expected);
      const revision=item.document.revision;
      states.push({label,revision,...projection});
      return {snapshot,revision,slideId:slide.content.pptx.slide.slideId,projection};
    };
    const before=await read('before');
    const expected=next(before.projection);
    let revision=before.revision;
    if(edited) {
      const address={slideId:before.slideId,shapeId:'4'};
      const command=step==='B'?{...address,kind:'presentation.setShapeStyle',line:{width:3}}
        :{...address,kind:'presentation.setShapeTransform',bounds:expected.bounds};
      await tool('document_edit',{enterEdit:true,revision,command});
      const live=await read('live',expected);
      assert.notEqual(live.snapshot,before.snapshot);
      await engine.dispatch('document.command',{id,direction:'undo',revision:live.revision});
      const undo=await read('undo',before.projection);
      await engine.dispatch('document.command',{id,direction:'redo',revision:undo.revision});
      revision=(await read('redo',expected)).revision;
      assert.deepEqual(readFileSync(path),original);
    }
    if(edited||saveAs) {
      const copy=join(area,'saved.pptx');
      await tool('document_save',{revision,...(saveAs?{path:copy}:{})});
      if(saveAs){assert.deepEqual(readFileSync(path),original);path=copy}
    }
    await engine.dispatch('document.discard',{id});
    id=await open();
    await read('reopen',expected);
    const saved=readFileSync(path);
    const result={...packageCheck(original,saved,expected),states,tree:readFileSync(join(tree,'tree-lock.sha256'),'utf8').trim()};
    assert.deepEqual(readFileSync(input),original);
    writeFileSync(output,saved,{flag:'wx'});
    writeFileSync(output+'.json',JSON.stringify(result,null,2)+'\n',{flag:'wx'});
    console.log('P135 tool',step,saveAs,result.output);
  } finally {
    await engine.close();
    if(home===undefined)delete process.env.MOKREW_DEFAULT_WORKSPACE_DIR;
    else process.env.MOKREW_DEFAULT_WORKSPACE_DIR=home;
    rmSync(area,{recursive:true,force:true});
  }
}
if(process.argv[1]&&pathToFileURL(resolve(process.argv[1])).href===import.meta.url)
  await runLineTool(...process.argv.slice(2).map(p=>resolve(p)));
