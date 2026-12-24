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
// Each route writes and reopens its own physical copy. Timing is opt-in and excludes verification.
import assert from 'node:assert/strict';
import {createHash} from 'node:crypto';
import {copyFileSync as copy,readFileSync as read,writeFileSync as write} from 'node:fs';
import {createRequire} from 'node:module';
import {arch,cpus,platform,release,totalmem} from 'node:os';
import {join} from 'node:path';
import {pathToFileURL} from 'node:url';
import {commitSlideText,selectSlideText} from './check-pptx-text-input.mjs';

const name='arch07-pages-6bfcdeca99b1.pptx';
export const routeFixtures=[name];
const surface='.slide-surface[data-document-page="1"]:not([hidden])';
const shapeId='2',slideId='256',initial='ALPHA 417',changed=initial+'2',control='CONTROL 417';
const selector={scope:'shape',slideId,shapeId,detail:true};
const command=(expected,text)=>({kind:'presentation.setShapeTextCharacters',slideId,shapeId,
  replacements:[{paragraphIndex:0,runIndex:1,expected,text}]});
const edit=command('417','4172');
const sha=bytes=>createHash('sha256').update(bytes).digest('hex');
const readShape=session=>session.preview({view:'pptx-agent-ast',selector}).pptx.shape;

function slideState(session,title) {
  const {slides}=session.ast().presentation;
  assert.deepEqual(slides.map(s=>s.id),['256','257']);
  const [marker,angle]=slides[0].elements;
  assert.equal(marker.id,shapeId);
  assert.equal(marker.name,'Native marker');
  assert.equal(marker.text,title);
  assert.equal(angle.name,'Angle control');
  assert.equal(slides[1].elements[0].id,shapeId);
  assert.equal(slides[1].elements[0].text,control);
  const runs=marker.textBody.paragraphs[0].runs;
  assert.deepEqual(runs.map(r=>[r.text,r.color,r.fontSize,r.bold,r.fontFamily]),[
    ['ALPHA ','#192B3A',46,true,'Arial'],[title.slice(6),'#006A7C',46,true,'Arial'],
  ]);
  return slides.map(s=>({id:s.id,objects:s.elements.map(e=>({
    id:e.id,type:e.type,name:e.name,bounds:e.bounds,rotation:e.rotation,fill:e.fill,
    line:e.line,text:e.text,textBody:e.textBody,geometry:e.geometry,
  }))}));
}

function render(session,output,prefix) {
  return [1,2].map(page=>{
    const {metadata,bytes}=session.preview({view:'pptx-agent-page',selector:{page,width:960}});
    assert.equal(metadata.incomplete,false);
    const hash=sha(bytes);
    assert.equal(hash,metadata.sha256);
    write(join(output,prefix+'-'+page+'.png'),bytes);
    return hash;
  });
}

function packageParts(session) {
  return Object.fromEntries([...session.entries()].map(([path,bytes])=>[path,sha(bytes)]));
}

export async function checkRouteBaseline(ctx) {
  const {tree,project,workspace,host,openOffice,activeDocument,reopenSavedOffice,saveDocument,resize,shot,
    call,evaluate,ui,hit,until,valueOf,savedChecklistSamples:output}=ctx;
  assert.ok(output,'route comparison requires an isolated output folder');
  const {createPptxDocumentSession:open}=await import(pathToFileURL(join(tree,
    'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime/session.js')));
  const measured=process.env.MOKREW_PPTX_MEASURE_ROUTES==='1';
  const file=join(project,name),source=read(file),original=sha(source),build=read(join(tree,'tree-lock.sha256'),'utf8').trim();
  assert.equal(sha(read(join(tree,'tree-lock.json'))),build);
  const engineFile=join(project,'route-engine.pptx'),agentFile=join(project,'route-agent.pptx');
  copy(file,engineFile);copy(file,agentFile);
  const cpu=cpus(),lanes=[];
  const report={name,original,build,measured,edit,lanes,environment:{platform:platform(),release:release(),arch:arch(),
    cpu:cpu[0]?.model,cores:cpu.length,memory:totalmem(),node:process.version,
    electron:createRequire(import.meta.url)('electron/package.json').version},
    timing:{samples:measured?1:0,unit:'ms',clock:'performance.now',order:['open','read','edit','save'],
      excluded:'UI mode selection and focus, session undo and redo, verification and reopening',
      target:'slide 256, shape 2, title, second run',control:'slide 257, shape 2',
      engine:'filesystem and native session, AST query, AST edit, compile and flush',
      ui:'file tree to mounted surface, visible title, inline text entry to published edit, save to clean tab',
      agent:'document_open, document_read, document_edit with enterEdit, document_save'}};
  const measure=lane=>{
    const ms={};lanes.push({lane,ms});
    return async(key,fn)=>{
      if(!measured)return fn();
      const start=performance.now(),result=await fn();
      ms[key]=performance.now()-start;
      return result;
    };
  };
  let expected,originalParts,referenceParts;
  function verify(path) {
    const lane=lanes.at(-1),bytes=read(path);
    const s=open(name,bytes);
    try {
      lane.digest=sha(bytes);
      assert.notEqual(lane.digest,original);
      const actual=slideState(s,changed);
      assert.deepEqual(actual,expected);
      lane.semantic=sha(JSON.stringify(actual));
      lane.pages=render(s,output,lane.lane);
      assert.deepEqual(lane.pages,report.after);
      const parts=packageParts(s);
      referenceParts??=parts;
      assert.deepEqual(parts,referenceParts);
      lane.parts=sha(JSON.stringify(Object.entries(parts).sort(([a],[b])=>a.localeCompare(b,'en'))));
      lane.partCount=Object.keys(parts).length;
      assert.deepEqual(Object.keys(parts).sort(),Object.keys(originalParts).sort());
      lane.changes=Object.keys(parts).filter(key=>parts[key]!==originalParts[key]);
      assert.deepEqual(lane.changes,['ppt/slides/slide1.xml']);
      assert.ok(s.apply(command('4172','41723')).changed);
      assert.equal(readShape(s).text,changed+'3');
      assert.ok(s.undo());assert.equal(readShape(s).text,changed);
      if(measured) {
        assert.deepEqual(Object.keys(lane.ms),report.timing.order);
        assert.ok(Object.values(lane.ms).every(t=>Number.isFinite(t)&&t>0));
      }
      lane.file='saved-'+lane.lane+'.pptx';
      write(join(output,lane.file),bytes);
      write(join(output,'routes.json'),JSON.stringify(report,null,2));
      console.log(JSON.stringify(lane));
    } finally { s.close(); }
  }
  const engine=measure('engine');
  const s=await engine('open',()=>open(name,read(engineFile)));
  try {
    assert.equal((await engine('read',()=>readShape(s))).text,initial);
    const root=s.ast(),before=slideState(s,initial);
    originalParts=packageParts(s);
    const receipt=await engine('edit',()=>s.apply(edit));
    assert.equal(receipt.changed,true);assert.notEqual(s.ast(),root);
    assert.deepEqual(receipt.changedParts,['ppt/slides/slide1.xml']);
    assert.deepEqual(receipt.affectedSlideIds,[slideId]);
    expected=slideState(s,changed);
    assert.deepEqual(before[1],expected[1]);
    assert.deepEqual(before[0].objects[1],expected[0].objects[1]);
    assert.ok(s.undo());assert.deepEqual(slideState(s,initial),before);
    assert.ok(s.redo());assert.deepEqual(slideState(s,changed),expected);
    assert.equal(sha(read(engineFile)),original);
    await engine('save',()=>write(engineFile,s.serialize(),{flush:true}));
    report.after=render(s,output,'live');
    const originalSession=open(name,source);
    try { report.before=render(originalSession,output,'original'); } finally { originalSession.close(); }
    assert.notEqual(report.before[0],report.after[0]);assert.equal(report.before[1],report.after[1]);
  } finally { s.close(); }
  verify(engineFile);

  await resize(1620,970);
  const manual=measure('ui');
  await manual('open',()=>openOffice(name,surface));
  const id=await activeDocument(),status=()=>host.runtime.dispatch('document.status',{id});
  const show=(text,page=1)=>until(()=>evaluate(`(()=>{
    const target=${ui('.slide-surface[data-document-page="'+page+'"]:not([hidden]) [data-slide-text-object="slide:2"]')};
    if(!target||target.textContent.trim()!==${JSON.stringify(text)})return false;
    const box=target.getBoundingClientRect();
    return target.checkVisibility({checkOpacity:true,checkVisibilityCSS:true})&&box.width>0&&box.height>0&&
      box.top>=0&&box.bottom<=innerHeight&&box.left>=0&&box.right<=innerWidth;
  })()`),'render the complete inline title '+text);
  await manual('read',()=>show(initial));
  await shot('route-original');
  await hit('edit the active presentation','button.document-mode[aria-label="编辑"]');
  await until(async()=>(await status()).mode==='edit','enable slide editing');
  const start=await status();
  const owner=surface+' [data-slide-shape="2"]',editor=ui(owner+' [data-slide-inline-editor]');
  await until(()=>evaluate('Boolean('+ui(owner)+')'),'mount the title object');
  await evaluate(ui(owner)+'.focus({preventScroll:true})');
  for(const type of ['keyDown','keyUp'])await call('Input.dispatchKeyEvent',{type,key:'F2',code:'F2',windowsVirtualKeyCode:113});
  await until(()=>evaluate('document.activeElement==='+editor),'select the inline title');
  await evaluate(selectSlideText(editor,initial.length));
  await manual('edit',async()=>{
    await call('Input.insertText',{text:'2'});
    await commitSlideText(ctx);
    await until(async()=>(await status()).dirty,'publish the inline change');
    await show(changed);
  });
  assert.equal((await status()).revision,start.revision+1);
  for(const [label,text] of [['撤销',initial],['重做',changed]]) {
    await hit(label,'.office-quick-actions button[aria-label="'+label+'"]:not(:disabled)');
    await show(text);
  }
  assert.equal(sha(read(file)),original);
  await manual('save',()=>saveDocument());
  assert.equal((await status()).dirty,false);
  await reopenSavedOffice(name,surface);
  verify(file);
  // The continuous reader restores its scroll anchor. Navigate explicitly to both page titles.
  const number='.document-reading-controls:not([hidden]) input[aria-label="页码"]';
  await valueOf(number,'2');
  await show(control,2);
  await shot('route-control');
  await valueOf(number,'1');
  await show(changed);await shot('route-reopened');

  const invoke=async(name,input)=>{
    let reply=await host.runtime.dispatch('tool.invoke',{workspace:workspace.id,name,input});
    if(reply.detailResource)reply=JSON.parse(host.runtime.resources.bytes(reply.detailResource).toString('utf8'));
    assert.equal(reply.ok,true,reply.text);
    return reply.value??JSON.parse(reply.text);
  };
  const agent=measure('agent');
  assert.equal(sha(read(agentFile)),original);
  const {id:agentId}=await agent('open',()=>invoke('document_open',{path:agentFile}));
  assert.ok(agentId&&agentId!==id);
  const query=()=>invoke('document_read',{id:agentId,pptx:selector});
  let current=await agent('read',query);
  assert.equal(current.document.readSource,'live');
  assert.equal(current.content.pptx.shape.text,initial);
  const revision=current.document.revision;
  const receipt=await agent('edit',()=>invoke('document_edit',{id:agentId,revision,enterEdit:true,command:edit}));
  assert.equal(receipt.revision,revision+1);
  current=await query();
  assert.equal(current.content.pptx.shape.text,changed);
  for(const [direction,text] of [['undo',initial],['redo',changed]]) {
    // Presentation history belongs to the document session. Read the resulting revision with the agent tool.
    await host.runtime.dispatch('document.command',{id:agentId,revision:current.document.revision,direction});
    current=await query();
    assert.equal(current.content.pptx.shape.text,text);
  }
  const other=await invoke('document_read',{id:agentId,pptx:{...selector,slideId:'257',snapshot:current.content.snapshot}});
  assert.equal(other.content.pptx.shape.text,control);
  assert.equal(sha(read(agentFile)),original);
  await agent('save',()=>invoke('document_save',{id:agentId,revision:current.document.revision}));
  await host.runtime.dispatch('document.discard',{id:agentId});
  const cold=await invoke('document_read',{path:agentFile,pptx:selector});
  assert.equal(cold.document.readSource,'saved');
  assert.equal(cold.content.pptx.shape.text,changed);
  verify(agentFile);
}
