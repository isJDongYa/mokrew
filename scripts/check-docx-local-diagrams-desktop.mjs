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
import { installed } from './document-check.mjs';
import assert from 'node:assert/strict';
import {copyFileSync,readFileSync} from 'node:fs';
import {join} from 'node:path';
import {strFromU8,unzipSync} from 'fflate';
const { parseOoxmlXml,findOoxmlElements } = await installed('document/dist/opc/ooxml/xmlAst.js');
const { createDocxDocumentSession: session } = await installed('growth.document.docx/dist/engine/docxRuntime/session.js');
import {probe} from './check-docx-page-geometry-desktop.mjs';
import {pictures} from './check-docx-picture-alignment-desktop.mjs';
import {checkDiagramTree} from './docx-diagram-proof.mjs';

export const blank=['docx-86-empty-paper.docx'];
const paper='.document-body .office-page';
const diagram=paper+' .word-diagram[role=img]';
const cache='http://schemas.microsoft.com/office/drawing/2008/diagram';
const read=async t=>Promise.all((await t.read({scope:'drawings'})).items.map(async({id})=>(await t.read({scope:'drawings',id})).item));

async function verifyPacket(c,t,name,model,tag,previous){
  const {parts}=model;
  const file=join(c.project,name);
  const bytes=readFileSync(file),files=unzipSync(bytes);
  const cold=session(name,bytes);
  try{
    const {missingTargets,relationshipSets}=cold.ast().container;
    assert.deepEqual(missingTargets,[]);
    const links=relationshipSets.find(group=>group.sourcePart==='word/document.xml').relationships;
    for(const [type,path] of Object.entries(parts)){
      const matches=links.filter(r=>r.resolvedTarget===path&&r.targetMode==='Internal');
      assert.equal(matches.length,1);
      assert.equal(matches[0].type.split('/').at(-1),'diagram'+type[0].toUpperCase()+type.slice(1));
    }
    const body=parseOoxmlXml(strFromU8(files[parts.drawing]),parts.drawing);
    const [tree]=findOoxmlElements(body,cache,'spTree');
    const shapeProof=checkDiagramTree(tree,model);
    const result=await cold.validateSchema();
    assert.deepEqual(result.issues,[]);
    const changed=Object.keys(files).filter(k=>!previous[k]||!Buffer.from(files[k]).equals(previous[k])).sort();
    assert.deepEqual(changed,tag==='insert'?['[Content_Types].xml','word/document.xml','word/_rels/document.xml.rels',...Object.values(parts)].sort()
      :[parts.data,parts.drawing].sort());
    for(const path of Object.keys(previous))assert.ok(files[path]);
    t.report(tag,{changed,shapeProof,checkedParts:result.checkedParts,issues:result.issues,missingTargets,model});
    copyFileSync(file,join(c.savedChecklistSamples,tag+'-'+name));
  }finally{cold.close()}
  return files;
}

async function local(c,layout,count){
  const [name]=blank,t=probe(c,name),file=join(c.project,name);
  const d=pictures({...c,evaluate:expr=>c.evaluate(expr==='new Promise(r=>requestAnimationFrame(()=>requestAnimationFrame(r)))'
    ?'Promise.race(['+expr+',new Promise(r=>setTimeout(r,180))])':expr)});
  copyFileSync(file,join(c.savedChecklistSamples,'input-'+name));
  let old=unzipSync(readFileSync(file));
  await t.open();
  const [{id:afterParagraphId}]=(await t.read({scope:'body',limit:5})).items;
  const items=Array.from({length:count},(_,i)=>({text:'节点'+i,shape:i%2?'diamond':'roundRect',depth:layout==='mind'&&i?1:0}));
  async function check(tag,command) {
    const before=await read(t),cursor=(await d.status()).cursor;
    await t.edit(command);
    const after=await read(t);
    assert.notDeepEqual(after,before);
    assert.equal(after.length,1);
    const one=after[0],model=one.diagram;
    assert.deepEqual(model.nodes.filter(n=>n.type==='node').map(n=>n.text),items.map(i=>i.text));
    const verify=async phase=>{
      await d.observe(diagram);await d.idle();
      const text=await d.node(diagram,'Array.from(n.querySelectorAll(".word-diagram-label"),item=>item.textContent)');
      assert.deepEqual(text,items.map(item=>item.text));
      await c.shot(layout+'-'+count+'-'+tag+'-'+phase);
    };
    await verify('active');
    for(const [label,depth,expected] of [['撤销',cursor,before],['重做',cursor+1,after]]){
      await d.history(label);
      await c.until(async()=>(await d.status()).cursor===depth,label+' local diagram');await d.idle();
      assert.deepEqual(await read(t),expected);
    }
    await t.reopen();assert.deepEqual(await read(t),after);
    await verify('cold');
    old=await verifyPacket(c,t,name,model,tag,old);
    return one;
  }
  const inserted=await check('insert',{kind:'word.insertDiagram',afterParagraphId,layout,items});
  const mode='button.document-mode[aria-label="编辑"]';
  if(await d.node(mode,'!!n'))await d.click(mode);
  await d.observe(diagram+'[data-word-diagram]');
  items[1].text='第二节点已改';
  const edited=await check('edit',{kind:'word.editLocalDiagram',drawingId:inserted.id,layout,items});
  assert.equal(edited.id,inserted.id);
  c.passed('LD-02 '+layout+' '+count);
}

export const processPair=c=>local(c,'process',2);
export const processFull=c=>local(c,'process',18);
export const flowPair=c=>local(c,'flow',2);
export const flowFull=c=>local(c,'flow',18);
export const mindPair=c=>local(c,'mind',2);
export const mindFull=c=>local(c,'mind',18);

export const processInputs=['docx-55-canal-operation-smartart.docx'];
export const flowInputs=['docx-92-basin-shape-guides.docx'];
export const mindInputs=['docx-94-canal-shift-smartart-hierarchy.docx'];
const editor='.word-diagram-editor[open]';
const field=index=>editor+' input[aria-label="节点文字 '+index+'"]';
const button=label=>'button[aria-label="'+label+'"]';
const row=(index,label)=>editor+' .word-diagram-inputs>div:nth-child('+index+') '+button(label);
const labels=m=>m.nodes.filter(n=>n.type==='node').map(n=>n.text);
const content=items=>items.map(item=>({id:item.id,geometryDetail:item.geometryDetail,diagram:item.diagram,
  width:item.width,height:item.height,anchor:item.anchor}));

async function interactive(c,name,title){
  const d=pictures({...c,evaluate:expr=>c.evaluate(expr==='new Promise(r=>requestAnimationFrame(()=>requestAnimationFrame(r)))'
    ?'Promise.race(['+expr+',new Promise(r=>setTimeout(r,180))])':expr)});
  const t=probe(c,name),file=join(c.project,name),mind=title!=='流程图';
  const original=unzipSync(readFileSync(file));
  copyFileSync(file,join(c.savedChecklistSamples,'input-'+name));await t.open();
  const before=await read(t),prior=content(before);
  const fresh=items=>items.find(item=>!before.some(source=>source.id===item.id));
  const target=(await t.pages('source'))[0].items.find(p=>p.text.trim().length>4);
  await d.clickGlyph(paper+' p[data-paragraph="'+target.paragraphId+'"]',1);await d.idle();
  const open=async()=>{
    const tab='.document-ribbon:not([hidden]) [data-office-tab=insert]';
    if(!await d.node(tab,'n.ariaSelected==="true"'))await d.click(tab);
    await d.tool(title);await d.observe(field(1));
    if(title==='SmartArt'){
      const choice=editor+' select[aria-label="图示布局"]';
      assert.deepEqual(await d.node(choice,'Array.from(n.options,o=>o.value)'),['process','flow','mind']);
      await c.shot('layout-picker');await d.change(choice,'mind');
    }
  };
  const rows=()=>d.node(editor,'Array.from(n.querySelectorAll(".word-diagram-inputs input"),i=>i.value)');
  const submit=async(tag,expected)=>{
    const old=await read(t),depth=(await d.status()).cursor;
    await c.shot(tag+'-preview');
    assert.deepEqual(await rows(),expected);
    await d.click(editor+' button[type=submit]');
    await c.until(()=>d.node(editor,'!n'),'dialog submitted');
    await c.until(async()=>(await d.status()).cursor===depth+1,tag+' revision');
    const next=await read(t),item=fresh(next);
    assert.deepEqual(labels(item.diagram),expected);
    assert.deepEqual(content(next.filter(n=>n.id!==item.id)),prior);
    t.report(tag,{old,next});
    await c.shot(tag+'-paper');
    for(const [label,goal,projection] of [['撤销',depth,old],['重做',depth+1,next]]){
      await d.history(label);
      await c.until(async()=>(await d.status()).cursor===goal,label+' '+tag);await d.idle();
      assert.deepEqual(await read(t),projection);
    }
    return item;
  };
  const pane=async id=>{
    const selector=paper+' [data-word-diagram="'+id+'"]';
    await d.observe(selector);await d.node(selector,'n.scrollIntoView({behavior:"instant",block:"center"})');await d.idle();
    await d.click(selector);
    const tab='.document-ribbon:not([hidden]) [data-office-tab="word-diagram"]';
    await d.observe(tab);if(!await d.node(tab,'n.ariaSelected==="true"'))await d.click(tab);
    await d.tool('文本窗格');await d.observe(field(1));
  };
  if(!mind){
    await open();await c.shot('flow-cancel');await d.press('Escape','Escape',27);
    await c.until(()=>d.node(editor,'!n'),'escape without a diagram');assert.deepEqual(await read(t),before);
  }
  await open();
  const first=['引水','检查','归档'];
  for(const [index,value] of first.entries())await c.valueOf(field(index+1),value);
  if(mind){
    await d.click(editor+' '+button('添加节点'));await c.valueOf(field(4),'水位');
    await d.click(row(4,'降低'));
    first.push('水位');
  }else{
    const shape=editor+' select[aria-label="形状 2"]';
    assert.deepEqual(await d.node(shape,'Array.from(n.options,o=>o.value)'),['rect','diamond','ellipse','roundRect']);
    await d.change(shape,'rect');
  }
  const inserted=await submit('inserted',first);
  await pane(inserted.id);assert.deepEqual(await rows(),first);
  let expected;
  if(mind){
    await d.click(row(4,'提升'));
    await d.click(row(4,'↑'));await d.click(row(3,'降低'));await d.click(row(4,'删除'));
    expected=['引水','检查','水位'];
  }else{
    const source=editor+' [data-diagram-index="1"]',target=editor+' [data-diagram-index="2"]';
    const from=await c.mousePoint(source),to=await c.mousePoint(target);
    await d.drag(source,to.x-from.x,to.y-from.y);
    expected=['引水','归档','检查'];
  }
  const edited=await submit('updated',expected);assert.equal(edited.id,inserted.id);
  const m=edited.diagram;
  if(mind){
    const nodes=m.nodes.filter(n=>n.type==='node');
    const link=m.connections.find(n=>n.type==='parent-of'&&n.destinationId===nodes[2].id);
    assert.equal(link.sourceId,nodes[1].id);
  }else{
    const cards=m.cachedDrawing.filter(n=>n.label).sort((l,r)=>l.x-r.x);
    assert.deepEqual(cards.map(n=>n.label.text),expected);
    assert.equal(cards[2].geometry,'rect');
    const arrows=m.cachedDrawing.filter(n=>n.geometry==='rightArrow');
    assert.equal(arrows.length,2);
    for(const [i,line] of arrows.entries()){
      assert.ok(Math.abs(cards[i].x+cards[i].width-line.x)<=1);
      assert.ok(Math.abs(line.x+line.width-cards[i+1].x)<=1);
    }
  }
  const beforeSave=await read(t);
  await t.reopen();
  const after=await read(t);
  assert.deepEqual(after,beforeSave);
  const data=unzipSync(readFileSync(file));
  for(const path of Object.keys(original).filter(path=>path.startsWith('word/diagrams/')))
    assert.deepEqual(data[path],original[path]);
  const tree=findOoxmlElements(parseOoxmlXml(strFromU8(data[m.parts.drawing]),m.parts.drawing),cache,'spTree')[0];
  const proof=checkDiagramTree(tree,m);
  const view=await d.node(paper,'Array.from(document.querySelectorAll(".document-body .word-diagram[role=img]"),n=>'+
    'Array.from(n.querySelectorAll(".word-diagram-label"),t=>t.textContent))');
  assert.ok(view.some(names=>names.join()===expected.join()));
  t.report('reopened',{proof,view,after});
  await c.shot('cache-read-only');
  const mode='button.document-mode[aria-label="编辑"]';
  if(await d.node(mode,'!!n'))await d.click(mode);
  await pane(edited.id);assert.deepEqual(await rows(),expected);
  await c.shot('local-pane-after-reopen');await d.click(editor+' '+button('取消'));
  c.passed('native '+title+' editor');
}
export const localSmart=c=>interactive(c,processInputs[0],'SmartArt');
export const localFlow=c=>interactive(c,flowInputs[0],'流程图');
export const localMind=c=>interactive(c,mindInputs[0],'思维导图');

export async function retainedDiagram(c){
  const name=mindInputs[0],file=join(c.project,name),t=probe(c,name);
  const d=pictures({...c,evaluate:expr=>c.evaluate(expr==='new Promise(r=>requestAnimationFrame(()=>requestAnimationFrame(r)))'
    ?'Promise.race(['+expr+',new Promise(r=>setTimeout(r,180))])':expr)});
  t.prepare((xml,files)=>{
    const path='word/diagrams/data1.xml',source=strFromU8(files[path]);
    const changed=source.replace('2005/8/layout/hierarchy1','2005/8/layout/unknownV3');
    assert.notEqual(changed,source);files[path]=new TextEncoder().encode(changed);return xml;
  });
  const input=unzipSync(readFileSync(file));
  await t.open();
  const [existing]=await read(t);
  assert.ok(!existing.diagram.hierarchy);
  for(const name of ['word.insertDiagramNode','word.deleteDiagramNode','word.changeDiagramLevel'])
    assert.ok(!existing.operations.includes(name));
  await d.click(diagram+'[data-word-diagram]');
  const tab='.document-ribbon:not([hidden]) [data-office-tab="word-diagram"]';
  await d.observe(tab);if(!await d.node(tab,'n.ariaSelected==="true"'))await d.click(tab);
  const status='.document-ribbon:not([hidden]) .word-diagram-notice[role=status]';
  await d.observe(status);
  const notice=await d.node(status,'n.innerText');
  assert.match(notice,/无法调整结构/u);
  await d.observe('.document-ribbon:not([hidden]) '+button('添加节点')+':disabled');
  await c.shot('unsupported-structure');
  const label=await d.node(diagram,'Array.from(n.querySelectorAll(".word-diagram-label"),x=>x.textContent)');
  assert.equal(label.length,7);
  const p=(await t.pages('initial'))[0].items.find(n=>n.text.includes('Canal Shift'));
  await d.clickGlyph(paper+' p[data-paragraph="'+p.paragraphId+'"]',1);
  const depth=(await d.status()).cursor;
  await t.edit({kind:'word.editTextSelection',paragraphId:p.paragraphId,startOffset:0,endOffset:5,text:'East Canal'});
  const written=await t.read({scope:'body',limit:12});
  assert.ok(written.items.some(n=>n.preview?.includes('East Canal Shift')));
  for(const [label,n] of [['撤销',depth],['重做',depth+1]]){
    await d.history(label);
    await c.until(async()=>(await d.status()).cursor===n,label+' body');
    assert.deepEqual((await read(t))[0].diagram,existing.diagram);
  }
  await t.reopen();assert.deepEqual((await read(t))[0].diagram,existing.diagram);
  assert.ok((await t.read({scope:'body',limit:12})).items.some(n=>n.preview?.includes('East Canal Shift')));
  const result=unzipSync(readFileSync(file));
  const parts=Object.values(existing.diagram.parts);
  for(const key of parts)assert.deepEqual(result[key],input[key]);
  t.report('retained',{notice,existing,parts,label});
  await c.shot('retained-tree');c.passed('Unsupported diagram structure retained');
}
