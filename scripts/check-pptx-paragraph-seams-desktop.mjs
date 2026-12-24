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
import assert from 'node:assert/strict';
import {join} from 'node:path';
import {readFileSync,writeFileSync} from 'node:fs';
import {pathToFileURL} from 'node:url';
import {unzipSync} from 'fflate';
import {commitSlideText,selectSlideText,slideTextEditor} from './check-pptx-text-input.mjs';

const file='pptx-17-master-layout-design.pptx';
export const pptxParagraphSeamFixtures=[file];

export async function checkPptxParagraphEnds(context){
  const {openOffice,reopenSavedOffice,saveDocument,evaluate,until,passed,hit,resize,project,savedChecklistSamples,
    ui,call,activeDocument,host,tree}=context;
  const {createPptxDocumentSession:open}=await import(pathToFileURL(join(tree,
    'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime/session.js')));
  const path=join(project,file),source=open(path,readFileSync(path));
  const slideId='256',shapeId='4';
  const command={kind:'presentation.setShapeText',slideId,shapeId};
  const parts=[{runs:[],endParagraphRunProperties:{bold:true,color:'#A33955',fontSize:25}},
    {runs:[{text:'Start',color:'#115566',fontSize:17}],endParagraphRunProperties:{italic:true,color:'#153AA0',fontSize:20}}];
  try{
    assert.throws(()=>source.apply({...command,paragraphs:[{runs:[{text:'no',break:true}]}]}),/soft break/u);
    source.apply({...command,paragraphs:parts});
    writeFileSync(path,source.serialize());
  }finally{source.close()}
  const surface='.document-body .slide-surface[data-document-page="1"]:not([hidden])';
  const shape=surface+' [data-slide-shape="4"]';
  const owner=shape+' > .slide-text-box'+slideTextEditor;
  const read=async()=>(await host.runtime.dispatch('document.preview',{id:await activeDocument(),
    view:'pptx-agent-ast',selector:{scope:'text',detail:true,slideId,shapeId}})).content.pptx.paragraphs.items;
  const key=async(key,windowsVirtualKeyCode,modifiers=0)=>{
    for(const type of ['keyDown','keyUp'])await call('Input.dispatchKeyEvent',{type,key,code:key,windowsVirtualKeyCode,modifiers});
  };
  const enter=text=>call('Input.insertText',{text});
  const position=offset=>evaluate(selectSlideText(ui(owner),offset));
  const quick=label=>hit(label,'.office-quick-actions button[aria-label="'+label+'"]:not(:disabled)');
  const begin=async()=>{
    await until(()=>evaluate('Boolean('+ui(shape)+')'),'load text shape');
    await evaluate(ui(shape)+'.focus()');
    await key('F2',113);
    await until(()=>evaluate('document.activeElement==='+ui(owner)),'enter native text');
  };
  const state=()=>evaluate(`[...${ui(owner)}.querySelectorAll('[data-slide-text-offset]')].map(span=>{
    const style=getComputedStyle(span);
    return [span.textContent,style.fontWeight,style.fontStyle,style.color,span.dataset.slideTextOffset];
  })`);
  const wait=value=>until(async()=>(await read()).map(p=>p.text).join('|')===value,'read '+JSON.stringify(value));
  await resize(1600,950);
  await openOffice(file,surface);
  await hit('edit','.document-mode[aria-label="编辑"]');
  const before=await read();
  assert.deepEqual(before.map(p=>p.text),['','Start']);
  await begin();
  await position(0);
  await enter('甲');await enter('乙');
  await key('Enter',13,8);
  await enter('丙');await enter('丁');
  await key('Backspace',8);await enter('戊');
  await position(11);
  await enter('A');await enter('B');await key('Backspace',8);await enter('C');
  const live=await state();
  const text=live.map(run=>run[0]).join('');
  assert.ok(text.includes('甲乙\n丙戊')&&text.includes('StartAC'),JSON.stringify(live));
  assert.ok(live.filter(r=>/[甲乙丙戊]/u.test(r[0])).every(r=>r[1]==='700'&&r[3]==='rgb(163, 57, 85)'),JSON.stringify(live));
  assert.ok(live.filter(r=>/[AC]/u.test(r[0])).every(r=>r[2]==='italic'&&r[3]==='rgb(21, 58, 160)'),JSON.stringify(live));
  await commitSlideText(context);
  await wait('甲乙\n丙戊|StartAC');
  const after=await read();
  assert.equal(after.length,2);
  for(const i of [0,1])assert.deepEqual(after[i].endParagraphRunProperties,before[i].endParagraphRunProperties);
  await quick('撤销');await wait('|Start');
  await quick('重做');await wait('甲乙\n丙戊|StartAC');
  await saveDocument();
  await reopenSavedOffice(file,surface);
  assert.deepEqual(await read(),after);
  const bytes=readFileSync(path),cold=open(path,bytes);
  try{
    const xml=Buffer.from(unzipSync(bytes)['ppt/slides/slide1.xml']).toString();
    assert.match(xml,/<a:br><a:rPr [^>]*sz="2500"[^>]*>.*?A33955.*?<\/a:br>/u);
    assert.match(xml,/<a:endParaRPr [^>]*sz="2000"[^>]*>.*?153AA0.*?<\/a:endParaRPr>/u);
    const box=cold.ast().presentation.slides[0].elements.find(shape=>shape.id==='4');
    const runs=box.textBody.paragraphs.flatMap(p=>p.runs);
    assert.equal(runs.filter(run=>run.break).length,1);
    assert.equal(runs.find(run=>run.break).fontSize,25);
    assert.equal((await cold.validateSchema({part:'ppt/slides/slide1.xml'})).issueCount,0);
  }finally{cold.close()}
  if(savedChecklistSamples){
    writeFileSync(join(savedChecklistSamples,'paragraph-ends.json'),JSON.stringify({file,before,live,after},null,2)+'\n');
    writeFileSync(join(savedChecklistSamples,'paragraph-ends.pptx'),bytes);
  }
  passed('PL-09');
}

export const pptxBidiFixture=['pptx-45-native-text-flow-and-fit.pptx'];
export async function checkPptxBidi(context){
  const {openOffice,reopenSavedOffice,saveDocument,evaluate,until,passed,hit,resize,project,savedChecklistSamples,
    ui,call,activeDocument,host,tree}=context;
  const {createPptxDocumentSession:open}=await import(pathToFileURL(join(tree,
    'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime/session.js')));
  const name=pptxBidiFixture[0],path=join(project,name),source=open(path,readFileSync(path));
  const slideId='256',shapeId='5',text='中文 باب 123 检';
  try{
    source.apply({kind:'presentation.setShapeText',slideId,shapeId,paragraphs:[{runs:[{text}]}]});
    source.apply({kind:'presentation.setShapeTransform',slideId,shapeId,transformProperty:'rotation',value:29});
    writeFileSync(path,source.serialize());
  }finally{source.close()}
  const surface='.document-body .slide-surface[data-document-page="1"]:not([hidden])';
  const shape=surface+' [data-slide-shape="5"]';
  const owner=shape+' > .slide-text-box'+slideTextEditor;
  await resize(1660,1020);
  await openOffice(name,surface);
  await hit('edit','.document-mode[aria-label="编辑"]');
  await evaluate('document.fonts.ready.then(()=>true)');
  const geometry=await until(()=>evaluate(`(()=>{
    const root=${ui(shape)};
    const run=[...root.querySelectorAll('[data-slide-text-offset]')].find(el=>el.textContent===${JSON.stringify(text)});
    const node=run?.firstChild;
    if(!node)return;
    return [0,1,3,4,5,7,8,9,11].map(index=>{
      const glyph=document.createRange();glyph.setStart(node,index);glyph.setEnd(node,index+1);
      const box=glyph.getBoundingClientRect();
      const x=box.x+box.width/2,y=box.y+box.height/2,caret=document.caretPositionFromPoint(x,y);
      return {index,x,y,caret:caret?.offsetNode===node?caret.offset:-1};
    });
  })()`),'measure the rotated mixed line');
  const selected=geometry.find(g=>g.index===8);
  const order=[0,1,7,8,9,5,4,3,11];
  const coordinate=i=>geometry.find(g=>g.index===i);
  for(let j=1;j<order.length;j++)assert.ok(coordinate(order[j-1]).x<coordinate(order[j]).x,JSON.stringify(geometry));
  for(const g of geometry)assert.ok([g.index,g.index+1].includes(g.caret),JSON.stringify(g));
  for(const type of ['mousePressed','mouseReleased'])await call('Input.dispatchMouseEvent',{
    x:selected.x,y:selected.y,type,button:'left',buttons:type==='mousePressed'?1:0,clickCount:1,
  });
  await until(()=>evaluate('document.activeElement==='+ui(owner)),'click through the rotated text');
  const caret=await evaluate('window.getSelection().anchorOffset');
  assert.ok([8,9].includes(caret),String(caret));
  await evaluate(selectSlideText(ui(owner),1,10));
  const copied=await evaluate(`(()=>{
    const data=new DataTransfer();
    ${ui(owner)}.dispatchEvent(new ClipboardEvent('copy',{bubbles:true,cancelable:true,clipboardData:data}));
    return data.getData('text/plain');
  })()`);
  assert.equal(copied,'文 باب 123');
  await evaluate(selectSlideText(ui(owner),8));
  await call('Input.insertText',{text:'0'});
  await commitSlideText(context);
  const read=async()=>(await host.runtime.dispatch('document.preview',{id:await activeDocument(),
    view:'pptx-agent-ast',selector:{scope:'text',detail:true,slideId,shapeId}})).content.pptx.paragraphs.items[0].text;
  const revised='中文 باب 1023 检';
  await until(async()=>await read()===revised,'update the number inside the selected line');
  const quick=label=>hit(label,'.office-quick-actions button[aria-label="'+label+'"]:not(:disabled)');
  await quick('撤销');await until(async()=>await read()===text,'undo number edit');
  await quick('重做');await until(async()=>await read()===revised,'redo number edit');
  await saveDocument();
  await reopenSavedOffice(name,surface);
  assert.equal(await read(),revised);
  if(savedChecklistSamples){
    writeFileSync(join(savedChecklistSamples,'bidi-edit.json'),JSON.stringify({name,geometry,caret,copied,revised},null,2)+'\n');
    writeFileSync(join(savedChecklistSamples,'bidi-edit.pptx'),readFileSync(path));
  }
  passed('PL-11');
}
