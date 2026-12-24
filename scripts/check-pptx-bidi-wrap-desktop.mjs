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
import {selectSlideText,commitSlideText} from './check-pptx-text-input.mjs';

const name='pptx-45-native-text-flow-and-fit.pptx';
export const bidiWrapFixtures=[name];

export async function checkBidiWrap(ctx) {
  const {openOffice,saveDocument,reopenSavedOffice,hit,until,call,ui,evaluate,shot,project,tree,
    host,workspace,resize,activeDocument,savedChecklistSamples}=ctx;
  const {createPptxDocumentSession:open}=await import(pathToFileURL(join(tree,
    'node_modules/@mokrew/growth.document.pptx/dist/engine/pptxRuntime/session.js')));
  const path=join(project,name);
  const id={slideId:'256',shapeId:'5'};
  const text='中文 باب 123 检查 456 שער West 82 读取';
  const source=open(path,readFileSync(path));
  try{
    source.apply({kind:'presentation.setShapeText',...id,paragraphs:[{
      rightToLeft:false,runs:[{text,fontSize:23}]}]});
    writeFileSync(path,source.serialize());
  }finally{source.close()}
  const page='.document-body .slide-surface[data-document-page="1"]:not([hidden])';
  const shape=page+' [data-slide-shape="5"]';
  const editor=ui(shape+' [data-slide-inline-editor]');
  const papers=[];
  const status=async()=>host.runtime.dispatch('document.status',{id:await activeDocument()});
  const read=async()=>(await host.runtime.dispatch('document.preview',{id:await activeDocument(),
    view:'pptx-agent-ast',selector:{scope:'text',detail:true,...id}})).content.pptx.paragraphs.items[0].text;
  const key=async(key,code,modifiers=0)=>{
    for(const type of ['keyDown','keyUp'])await call('Input.dispatchKeyEvent',{type,key,code:key,windowsVirtualKeyCode:code,modifiers});
  };
  async function check(angle){
    const before=await status();
    await until(()=>evaluate(ui(page)+'?.dataset.documentRevision==='+JSON.stringify(String(before.revision))+
      ' && Boolean('+ui(shape)+'?.offsetWidth)'),'current slide revision');
    await evaluate('document.fonts.ready.then(()=>true)');
    const glyphs=await evaluate(`(()=>{
      const run=[...${ui(shape)}.querySelectorAll('[data-slide-text-offset]')].find(el=>el.textContent===${JSON.stringify(text)});
      const node=run.firstChild, angle=${angle}*Math.PI/180;
      return Array.from(node.data,(letter,i)=>{
        const range=document.createRange();
        range.setStart(node,i);range.setEnd(node,i+1);
        const b=range.getBoundingClientRect(),x=b.x+b.width/2,y=b.y+b.height/2;
        const pos=document.caretPositionFromPoint(x,y);
        return {i,letter,x,y,across:x*Math.cos(angle)+y*Math.sin(angle),
          down:y*Math.cos(angle)-x*Math.sin(angle),offset:pos?.offsetNode===node?pos.offset:-1};
      });
    })()`);
    const lines=[];
    for(const g of glyphs.filter(g=>g.letter.trim())){
      if(!lines.some(line=>Math.abs(g.down-line)<6))lines.push(g.down);
    }
    console.log('lines',angle,lines);
    assert.ok(lines.length>=2 && lines.length<=4);
    assert.ok(glyphs[3].across>glyphs[5].across && glyphs[7].across<glyphs[9].across);
    const target=glyphs[8];
    assert.ok([8,9].includes(target.offset));
    for(const type of ['mousePressed','mouseReleased'])await call('Input.dispatchMouseEvent',{
      type,x:target.x,y:target.y,button:'left',buttons:type==='mousePressed'?1:0,clickCount:1});
    await until(()=>evaluate('document.activeElement==='+editor),'click same digit inside a wrapped line');
    const caret=await evaluate('window.getSelection().anchorOffset');
    assert.ok([8,9].includes(caret));
    await evaluate(selectSlideText(editor,text.length));
    const trail=[];
    for(let n=0;n<text.length+10;n++){
      const pos=await evaluate(`(()=>{const s=window.getSelection();return [s.anchorOffset,s.focusOffset,s.focusNode?.textContent];})()`);
      assert.equal(pos[0],text.length);
      assert.equal(pos[2],text);
      trail.push(pos[1]);
      if(pos[1]===0)break;
      await key('ArrowLeft',37,8);
    }
    console.log('shift left',trail);
    assert.equal(trail.at(-1),0);
    const copied=await evaluate(`(()=>{
      const data=new DataTransfer();
      ${editor}.dispatchEvent(new ClipboardEvent('copy',{bubbles:true,cancelable:true,clipboardData:data}));
      return data.getData('text/plain');
    })()`);
    assert.equal(copied,text);
    await shot('wrapped-bidi-'+angle);
    await commitSlideText(ctx);
    await until(()=>evaluate('!'+editor),'dismiss selection');
    assert.equal((await status()).cursor,before.cursor);
    assert.equal(await read(),text);
    papers.push({angle,lines,glyphs,caret,trail,copied});
  }
  await resize(1640,1010);
  await openOffice(name,page);
  const edit=()=>hit('enable editable slide','.document-mode[aria-label="编辑"]');
  await edit();
  await until(async()=>(await status()).mode==='edit','switch to editing');
  await check(0);
  const prior=await status();
  const reply=await host.runtime.dispatch('tool.invoke',{workspace:workspace.id,name:'document_edit',input:{
    id:await activeDocument(),revision:prior.revision,requestId:'rotate-mixed-line',
    command:{kind:'presentation.setShapeTransform',...id,transformProperty:'rotation',value:29}}});
  assert.equal(reply.ok,true,reply.text);
  await until(async()=>(await status()).cursor===prior.cursor+1,'one rotation transaction');
  await check(29);
  for(const [label,cursor] of [['撤销',prior.cursor],['重做',prior.cursor+1]]){
    await hit(label,'.office-quick-actions button[aria-label="'+label+'"]:enabled');
    await until(async()=>(await status()).cursor===cursor,label);
    assert.equal(await read(),text);
  }
  await saveDocument();
  writeFileSync(join(savedChecklistSamples,'wrapped.pptx'),readFileSync(path));
  await reopenSavedOffice(name,page);
  await edit();
  await until(async()=>(await status()).mode==='edit','switch to reopened editing');
  await check(29);
  writeFileSync(join(savedChecklistSamples,'wrapped.json'),JSON.stringify({name,text,papers},null,2));
}
