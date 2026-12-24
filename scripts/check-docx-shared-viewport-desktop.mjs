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
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { strFromU8, unzipSync } from 'fflate';
import {sample} from './check-docx-paragraph-geometry-desktop.mjs';
import {clickWordRibbon} from './docx-ribbon-controls.mjs';

export const dualFiles=['docx-04-multilingual-formatting.docx'];
const labels=['Main focus 417','Second focus 912','Shared status draft'];
const amended='Shared status confirmed';
const targets=['A6290401','A6290402','A6290403'].map(k=>'word:para:'+k);
const line=id=>'p[data-paragraph="'+id+'"]';

async function openChild(ctx){
  const {evaluate,call,mouseClick,until}=ctx;
  const peerWindows=async()=>(await call('Target.getTargets')).targetInfos.filter(t=>t.type==='page'&&t.url==='about:blank');
  const existing=new Set((await peerWindows()).map(t=>t.targetId));
  await evaluate(`(()=>{
    const open=window.open;
    window.open=function(...args){
      const child=open.call(window,...args);
      if(args[1]?.startsWith('mokrew-word-')){
        window.secondaryProbe=child;
        window.open=open;
      }
      return child;
    };
  })()`);
  await mouseClick('.document-ribbon:not([hidden]) [data-office-tab="view"]');
  await clickWordRibbon(ctx,'button[aria-label="新建窗口"]:enabled');
  const child=await until(async()=>(await peerWindows()).find(t=>!existing.has(t.targetId)),'a new native child window');
  const childDocument='window.secondaryProbe.document';
  const press=label=>evaluate(childDocument+'.querySelector('+JSON.stringify('button[aria-label="'+label+'"]')+').click()');
  return {child,childDocument,press,peerWindows};
}

export async function checkSharedViewport(ctx){
  const {evaluate,until,shot,passed,ui}=ctx;
  const {test,d,start,capture}=sample(ctx,dualFiles[0],'dual-viewport');
  const prefix=labels.map((text,i)=>'<w:p w14:paraId="'+targets[i].slice(-8)+'"><w:r><w:t>'+text+'</w:t></w:r></w:p>').join('');
  test.prepare(xml=>xml.replace('<w:body>','<w:body>'+prefix));
  await start();
  const initial=await d.status();
  const {child,childDocument,press,peerWindows}=await openChild(ctx);
  const select=(document,index,start,end)=>evaluate(`(()=>{
    const doc=${document},p=doc.querySelector(${JSON.stringify('.document-body '+line(targets[index]))});
    const text=doc.createTreeWalker(p,NodeFilter.SHOW_TEXT).nextNode();
    doc.getSelection().setBaseAndExtent(text,${start},text,${end});
    return doc.getSelection().toString();
  })()`);
  const observe=()=>evaluate(`(()=>{
    const sample=doc=>{
      const selection=doc.getSelection();
      const paragraph=selection.anchorNode?.parentElement?.closest('[data-paragraph]')?.dataset.paragraph;
      const page=doc.querySelector('.document-body .office-page');
      const text=doc.querySelector(${JSON.stringify('.document-body '+line(targets[2]))})?.textContent;
      const zoom=doc.querySelector('.word-zoom-controls input[data-zoom]')?.value||
        [...doc.querySelectorAll('.panel-toolbar button')].find(button=>button.textContent.includes('%'))?.textContent;
      return {selection:selection.toString(),paragraph,zoom,scale:page?.getBoundingClientRect().width,text};
    };
    return {primary:sample(document),secondary:sample(${childDocument})};
  })()`);
  const state=async(label,text)=>{
    const view=await until(async()=>{
      const both=await observe();
      return both.primary.text===text&&both.secondary.text===text&&both;
    },'both views show the committed paragraph '+label);
    const agent=await test.read({scope:'paragraph',id:targets[2]});
    assert.equal(agent.text,text);
    console.log(label,JSON.stringify(view));
    await capture(label,{...view,agent:agent.text,child:child.targetId,primaryId:initial.id});
    return view;
  };
  await until(()=>evaluate('Boolean('+childDocument+'.querySelector('+JSON.stringify(line(targets[1])+'[data-word-child-editor]')+'))'),'mount the independent child text editor');
  assert.equal(await select('document',0,0,4),'Main');
  assert.equal(await select(childDocument,1,0,6),'Second');
  const base=await state('initial',labels[2]);
  assert.equal(base.primary.selection,'Main');assert.equal(base.primary.paragraph,targets[0]);
  assert.equal(base.secondary.selection,'Second');assert.equal(base.secondary.paragraph,targets[1]);
  assert.equal(await select(childDocument,1,13,16),'912');
  await press('放大');
  await until(async()=>(await observe()).secondary.scale>base.secondary.scale,'only the child zooms in');
  const zoomed=await state('zoom',labels[2]);
  assert.deepEqual(zoomed.primary,base.primary);
  assert.equal(zoomed.secondary.selection,'912');
  assert.equal(zoomed.secondary.zoom,'110%');
  assert.notEqual(zoomed.secondary.scale,zoomed.primary.scale);
  const unchanged=await d.status();
  for(const key of ['id','revision','cursor','dirty','historyNode'])assert.equal(unchanged[key],initial[key]);
  await shot('dual-view-zoom');
  await test.edit({kind:'word.editTextSelection',paragraphId:targets[2],startOffset:14,endOffset:19,text:'confirmed'});
  const edit=await state('edit',amended);
  assert.equal(edit.secondary.zoom,zoomed.secondary.zoom);
  assert.equal((await d.status()).revision,initial.revision+1);
  await press('撤销');await state('undo',labels[2]);
  await press('重做');await state('redo',amended);
  const rapid = amended + ' 123';
  // Do not yield to the first command before the last input and Save have been sent.
  const issued = await evaluate(`(() => {
    const doc = ${childDocument}, p = doc.querySelector(${JSON.stringify(line(targets[2])+'[data-word-child-editor]')});
    if (!p) return false;
    p.focus();
    const selection = doc.getSelection();
    selection.selectAllChildren(p);
    selection.collapseToEnd();
    for (const value of [' 1', '2', '3']) if (!doc.execCommand('insertText', false, value)) return false;
    document.querySelector('.office-quick-actions button[aria-label="保存"]').click();
    return p.textContent;
  })()`);
  assert.equal(issued, rapid);
  try {
    await state('child input before save', rapid);
  } catch (error) {
    const raw = strFromU8(unzipSync(readFileSync(join(ctx.project,dualFiles[0])))['word/document.xml']);
    const pos = raw.indexOf(targets[2].slice(-8));
    const agent = await test.read({scope:'paragraph',id:targets[2]});
    const details = { ...await observe(), text: agent.text, issued, archived: raw.slice(pos, pos + 240),
      notice: await evaluate('document.querySelector("#notice")?.innerText') };
    await capture('inconsistent child write', details);
    console.error(JSON.stringify(details));
    throw error;
  }
  await until(async () => !(await d.status()).dirty, 'a single save drains all child edits');
  const onDisk = strFromU8(unzipSync(readFileSync(join(ctx.project,dualFiles[0])))['word/document.xml']);
  const written = onDisk.split('w14:paraId="' + targets[2].slice(-8) + '"')[1]?.split('</w:p>')[0];
  assert.equal([...(written ?? '').matchAll(/<w:t(?: [^>]*)?>([^<]+)<\/w:t>/gu)].map(m => m[1]).join(''), rapid);
  await capture('all child edits persisted', { text: rapid });
  await press('关闭窗口');
  await until(async()=>!(await peerWindows()).some(p=>p.targetId===child.targetId),'close only the child');
  await ctx.reopenSavedOffice(dualFiles[0], '.document-body .office-page');
  const xml = strFromU8(unzipSync(readFileSync(join(ctx.project,dualFiles[0])))['word/document.xml']);
  assert.ok(xml.includes('confirmed'));
  const cold=await test.read({scope:'paragraph',id:targets[2]});
  assert.equal(cold.text,rapid);
  await until(()=>evaluate(ui('.document-body '+line(targets[2]))+'?.textContent==='+JSON.stringify(rapid)),'reopen the shared edit');
  await capture('cold',{agent:cold.text,closed:true});
  await shot('dual-view-reopened');
  passed('DOCX-07-BD-11');
}

export async function checkChildRunSelection(ctx){
  const {call,evaluate,until,shot}=ctx;
  const {test,d,start,capture}=sample(ctx,dualFiles[0],'dual-view-runs');
  const ids=['66260401','66260402','66260403'].map(hex=>'word:para:'+hex);
  const pair='<w:r><w:rPr><w:b/><w:color w:val="AA0000"/></w:rPr><w:t>甲</w:t></w:r>'+
    '<w:r><w:rPr><w:i/><w:color w:val="0000AA"/></w:rPr><w:t>甲</w:t></w:r>';
  const prefix=ids.map((id,i)=>'<w:p w14:paraId="'+id.slice(-8)+'">'+
    (i===2?'<w:r><w:t>Log</w:t></w:r>':pair)+'</w:p>').join('');
  test.prepare(xml=>xml.replace('<w:body>','<w:body>'+prefix));
  await start();
  const initial=await d.status();
  const {child,childDocument,press,peerWindows}=await openChild(ctx);
  const editor=i=>line(ids[i])+'[data-word-child-editor]';
  await until(()=>evaluate('!!'+childDocument+'.querySelector('+JSON.stringify(editor(2))+')'),'editable runs in child');
  const red=['甲','#AA0000',true,false],blue=['甲','#0000AA',false,true];
  // Compare after both cases and the cold read, so even a bad first deletion
  // leaves an independent record of the other choice and the saved result.
  const seen=[],expected=[];
  const check=async(label,counts,tail='Log',cold=false)=>{
    const texts=[...counts.map(k=>'甲'.repeat(k.length)),tail];
    const views=await until(async()=>{
      const paper=await evaluate(`(() => {
        const ids=${JSON.stringify(ids)};
        return [document${cold?'':','+childDocument}].map(doc=>ids.map(id=>
          doc.querySelector('.document-body p[data-paragraph="'+id+'"]')?.textContent));
      })()`);
      return paper.every(row=>row.every((text,i)=>text===texts[i]))&&paper;
    },label+' on paper');
    const paragraphs=[];
    for(const id of ids)paragraphs.push(await test.read({scope:'paragraph',id}));
    const runs=paragraphs.slice(0,2).map(p=>p.runs.map(r=>[r.text,r.color,!!r.bold,!!r.italic]));
    await capture(label,{views,runs,expected:counts});
    assert.deepEqual(paragraphs.map(p=>p.text),texts);
    seen.push([label,runs]);expected.push([label,counts]);
  };
  const source=[[red,blue],[red,blue]],first=[[blue],[red,blue]],both=[[blue],[red]];
  await check('initial',source);
  const {sessionId}=await call('Target.attachToTarget',{targetId:child.targetId,flatten:true});
  try{
    for(const index of [0,1]){
      // The two choices produce identical plain text but opposite surviving styles.
      const selection=await evaluate(`(() => {
        const doc=${childDocument}, p=doc.querySelector(${JSON.stringify(editor(index))});
        p.focus();
        const nodes=doc.createTreeWalker(p,NodeFilter.SHOW_TEXT);
        const chars=[];
        while(nodes.nextNode())if(nodes.currentNode.length)chars.push(nodes.currentNode);
        const text=chars[${index}],sel=doc.getSelection();
        sel.setBaseAndExtent(text,0,text,1);
        window.childDeletion=undefined;
        p.addEventListener('beforeinput',event=>{
          const offsets=range=>{
            const prefix=doc.createRange();prefix.selectNodeContents(p);
            prefix.setEnd(range.startContainer,range.startOffset);
            const start=prefix.toString().length;
            prefix.setEnd(range.endContainer,range.endOffset);
            return [start,prefix.toString().length];
          };
          window.childDeletion={selected:offsets(sel.getRangeAt(0)),ranges:event.getTargetRanges().map(offsets),
            type:event.inputType,trusted:event.isTrusted};
        },{capture:true,once:true});
        return {text:sel.toString(),color:doc.defaultView.getComputedStyle(text.parentElement).color};
      })()`);
      assert.deepEqual(selection,{text:'甲',color:index?'rgb(0, 0, 170)':'rgb(170, 0, 0)'});
      const key={key:'Backspace',code:'Backspace',windowsVirtualKeyCode:8};
      try{await call('Input.dispatchKeyEvent',{...key,type:'rawKeyDown'},sessionId)}
      finally{await call('Input.dispatchKeyEvent',{...key,type:'keyUp'},sessionId)}
      const deletion=await evaluate('window.childDeletion');
      await capture('selected '+index,{selection,deletion});
      assert.equal(deletion.trusted,true);
      assert.equal(deletion.type,'deleteContentBackward');
      assert.deepEqual(deletion.selected,[index,index+1]);
      if(deletion.ranges.length)assert.deepEqual(deletion.ranges,[deletion.selected]);
      const after=index?both:first;
      await check('delete '+index,after);
      await press('撤销');await check('undo '+index,index?first:source);
      await press('重做');await check('redo '+index,after);
    }
  }finally{await call('Target.detachFromTarget',{sessionId})}
  const typed=await evaluate(`(() => {
    const doc=${childDocument}, p=doc.querySelector(${JSON.stringify(editor(2))});
    p.focus();
    const sel=doc.getSelection();
    sel.selectAllChildren(p);sel.collapseToEnd();
    for(const value of [' 1','2','3'])if(!doc.execCommand('insertText',false,value))return false;
    document.querySelector('.office-quick-actions button[aria-label="保存"]').click();
    return p.textContent;
  })()`);
  assert.equal(typed,'Log 123');
  await check('rapid input',both,typed);
  await until(async()=>!(await d.status()).dirty,'drain child edits on one save');
  assert.equal((await d.status()).id,initial.id);
  await shot('child-run-choices');
  await press('关闭窗口');
  await until(async()=>!(await peerWindows()).some(p=>p.targetId===child.targetId),'close the secondary window');
  await ctx.reopenSavedOffice(dualFiles[0],'.document-body .office-page');
  await check('cold',both,typed,true);
  await shot('child-run-reopen');
  assert.deepEqual(seen,expected);
  ctx.passed('DOCX-07-BD-11-run-selection');
}
