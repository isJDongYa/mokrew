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
import { join } from 'node:path';
import { createHash } from 'node:crypto';
import { readFileSync, writeFileSync } from 'node:fs';
import { unzipSync, strFromU8 } from 'fflate';
import { localDocxDriver } from './check-docx-visual-desktop.mjs';

export const boundaryFiles=['arch07-round2-4276a040387b.docx'];
const hash=data=>createHash('sha256').update(data).digest('hex');
const editor='.document-body[data-word-paper-editor]';
const surface='.document-body .office-page[data-document-page="1"]';
const target=surface+' p[data-paragraph]';
const stops=str=>[...new Intl.Segmenter('und',{granularity:'grapheme'}).segment(str)].map(t=>t.index).concat(str.length);

// Measure the real paper fragments at legal UTF-16 stops, including clusters
// spanning adjacent runs. Empty and collapsed space boxes do not start lines.
function measure(selector,edges){
  const p=document.querySelector(selector);
  p.scrollIntoView({block:'center'});
  const walker=document.createTreeWalker(p,NodeFilter.SHOW_TEXT);
  const nodes=[];
  while(walker.nextNode())nodes.push(walker.currentNode);
  function endpoint(offset,end=false){
    for(const n of nodes){
      if(offset<n.length || end && offset===n.length)return [n,offset];
      offset-=n.length;
    }
    throw new Error('Caret falls beyond the paragraph');
  }
  const lines=[],clusters=[];
  for(let i=1;i<edges.length;i++){
    const start=edges[i-1],end=edges[i],range=new Range();
    range.setStart(...endpoint(start));
    range.setEnd(...endpoint(end,true));
    const r=range.getBoundingClientRect(),y=(r.top+r.bottom)/2;
    let line=lines.at(-1);
    if(!line||r.height>0&&Math.abs(line.y-y)>.55*r.height){
      line={start,end,y,left:r.left,right:r.right};
      lines.push(line);
    }
    line.end=end;line.right=Math.max(line.right,r.right);
    clusters.push({start,end,text:range.toString(),x:r.x,y,width:r.width,height:r.height});
  }
  const style=getComputedStyle(p),first=getComputedStyle(nodes[0].parentElement);
  return {width:p.getBoundingClientRect().width,css:style.width,font:first.font,lines,clusters,
    inline:p.querySelectorAll('.document-inline-input').length,breaks:p.querySelectorAll('br').length};
}

async function exercise(ctx,kind){
  const {resize,openOffice,activeDocument,project,savedChecklistSamples,tree,host,evaluate,ui,shot,until,hit,
    workspace,saveDocument,reopenSavedOffice}=ctx;
  const d=localDocxDriver(ctx),name=boundaryFiles[0],path=join(project,name);
  const report={name,build:hash(readFileSync(join(tree,'tree-lock.json'))),original:hash(readFileSync(path)),events:[]};
  const log=(step,values)=>{
    report.events.push({step,...values});
    writeFileSync(join(savedChecklistSamples,kind+'.json'),JSON.stringify(report,null,2)+'\n');
    console.log(kind,step,values.cursor,values.text,values.layout?.lines.map(t=>[t.start,t.end]));
  };
  const editMode=async()=>{
    if((await d.status()).mode!=='edit')await hit('edit the paper','button.document-mode[aria-label="编辑"]');
    await until(()=>evaluate('Boolean('+ui(editor)+'&&'+ui(target)+')'),'first editable paragraph');
  };
  await resize(1660,1000);
  await openOffice(name,surface);
  await editMode();
  const id=()=>evaluate(ui(target)+'.dataset.paragraph');
  async function invoke(name,input){
    let r=await host.runtime.dispatch('tool.invoke',{name,workspace:workspace.id,input:{...input,id:await activeDocument()}});
    if(r.detailResource)r=JSON.parse(host.runtime.resources.bytes(r.detailResource).toString('utf8'));
    assert.ok(r.ok,r.text.slice(0,220));
    return r.value??JSON.parse(r.text);
  }
  const state=async(step,text)=>{
    await until(async()=>await evaluate(ui(target)+'?.textContent')===text,'show '+step);
    const pid=await id();
    const reply=await invoke('document_read',{word:{scope:'paragraph',id:pid,limit:180}});
    const ast=reply.content.word;
    assert.equal(ast.text,text);
    assert.equal(ast.offsetUnit,'utf-16');
    const legal=stops(text),layout=await evaluate('('+measure.toString()+')('+JSON.stringify(target)+','+JSON.stringify(legal)+')');
    assert.equal(layout.inline,0);
    assert.equal(layout.clusters.map(x=>x.text).join(''),text);
    const {revision,cursor,dirty,historyNode}=await d.status();
    assert.equal(reply.document.revision,revision);
    const out={text,pid,nodeRef:ast.nodeRef,revision,cursor,dirty,historyNode,legal,layout,caret:await d.cursor()};
    log(step,out);
    return out;
  };
  const focus=async offset=>{
    await d.clickGlyph(target,offset);
    await until(async()=>{const c=await d.cursor();return c?.id===await id()&&c?.offset===offset},'select '+offset);
  };
  const edit=async(before,startOffset,endOffset,text)=>{
    await invoke('document_edit',{revision:before.revision,requestId:kind+'-'+before.revision,
      command:{kind:'word.editTextSelection',paragraphId:before.pid,nodeRef:before.nodeRef,startOffset,endOffset,text}});
  };
  const checkHistory=async(label,action,text,delta)=>{
    const previous=await d.status();
    await d.history(action);
    await until(async()=>(await d.status()).cursor===previous.cursor+delta,'history after '+label);
    return state(label,text);
  };
  const save=async expected=>{
    const previous=await activeDocument();
    assert.equal(report.original,hash(readFileSync(path)));
    await saveDocument();
    const bytes=readFileSync(path),xml=strFromU8(unzipSync(bytes)['word/document.xml']);
    const para=xml.match(/<w:p(?:\s[^>]*)?>[\s\S]*?<\/w:p>/u)[0];
    assert.doesNotMatch(para,/<w:(?:br|cr)[\s/>]/u);
    assert.equal([...para.matchAll(/<w:t(?:\s[^>]*)?>([^<]*)<\/w:t>/gu)].map(v=>v[1]).join(''),expected);
    writeFileSync(join(savedChecklistSamples,kind+'.docx'),bytes);
    log('saved',{sha:hash(bytes),para});
    await reopenSavedOffice(name,surface);
    assert.notEqual(previous,await activeDocument());
    await editMode();
    const cold=await state('reopened',expected);
    assert.ok(!cold.dirty);
    await shot(kind+'-reopened');
    return cold;
  };
  return {d,log,edit,state,focus,save,shot,checkHistory};
}

export async function checkWordBoundary(ctx){
  const {d,edit,state,focus,save,shot,checkHistory}=await exercise(ctx,'digits');
  const start='ALPHA 417',a=start+'2'.repeat(22),b=a+'2',c=b+'3',end=c+'4';
  await state('original',start);
  await focus(0);
  await d.press('ArrowRight','ArrowRight',39,process.platform==='darwin'?1:2);
  const moved=await d.cursor();
  assert.ok([5,6].includes(moved.offset),JSON.stringify(moved));
  await state('word-right',start);
  await focus(start.length);
  await d.typing('2'.repeat(22));
  const short=await state('digits-25',a);
  await shot('digits-25');
  // Establish a new user action at the insertion point before crossing the boundary.
  await focus(a.length);
  await d.typing('2');
  const long=await state('digits-26',b);
  await shot('digits-26');
  assert.equal(long.cursor,short.cursor+1);
  const back=await checkHistory('undo-26','撤销',a,-1);
  const again=await checkHistory('redo-26','重做',b,1);
  assert.deepEqual(back.layout.lines,short.layout.lines);
  assert.deepEqual(again.layout.lines,long.layout.lines);
  await edit(again,b.length,b.length,'3');
  const agent=await state('agent-27',c);
  await focus(c.length);
  await d.typing('4');
  const last=await state('digits-28',end);
  assert.equal(agent.cursor,again.cursor+1);
  assert.equal(last.cursor,agent.cursor+1);
  await checkHistory('undo-28','撤销',c,-1);
  await checkHistory('undo-agent','撤销',b,-1);
  await checkHistory('redo-agent','重做',c,1);
  await checkHistory('redo-28','重做',end,1);
  await save(end);
  assert.deepEqual(short.layout.lines.map(t=>t.end),[31]);
  assert.deepEqual(long.layout.lines.map(t=>t.end),[6,32]);
}

export async function checkClusterBoundary(ctx){
  const {d,log,edit,state,focus,save,shot,checkHistory}=await exercise(ctx,'clusters');
  const original=await state('original','ALPHA 417');
  const unit='中👩‍💻e\u0301文';
  const line=unit.repeat(9);
  await edit(original,0,original.text.length,line);
  const mixed=await state('mixed',line);
  assert.ok(mixed.layout.lines.length>=2);
  const boundary=mixed.layout.lines[1].start;
  const k=mixed.legal.indexOf(boundary);
  assert.ok(k>=2);
  await shot('cluster-before');
  const right=mixed.legal[k+2];
  await focus(right);
  let current=line;
  const samples=[];
  for(let index=k+1;index>=k-2;index--){
    const start=mixed.legal[index],removed=current.slice(start,mixed.legal[index+1]);
    const before=await d.status();
    await d.press('Backspace','Backspace',8);
    current=current.slice(0,start)+current.slice(mixed.legal[index+1]);
    const updated=await state('backspace-'+index,current);
    assert.equal(updated.caret.offset,start);
    assert.ok(updated.legal.includes(start));
    assert.ok(current.isWellFormed());
    const group=updated.cursor-before.cursor;
    assert.ok(group===1 || group===0);
    samples.push({start,removed,group,cursor:updated.cursor,after:current});
  }
  assert.deepEqual(samples.map(s=>s.removed).sort(),['中','👩‍💻','e\u0301','文'].sort());
  log('removed',{samples,boundary});
  const checkpoints=new Map([[mixed.cursor,line],...samples.map(v=>[v.cursor,v.after])]);
  assert.equal(checkpoints.get(mixed.cursor),line);
  const items=[...checkpoints.values()];
  for(let i=items.length-2;i>=0;i--)await checkHistory('undo-'+i,'撤销',items[i],-1);
  for(let i=1;i<items.length;i++)await checkHistory('redo-'+i,'重做',items[i],1);
  await save(current);
}

export async function checkWordLayoutProfile(ctx){
  const {d,log,edit,state,focus,save,checkHistory}=await exercise(ctx,'profile');
  const {evaluate,hit,ui,until,shot,host,activeDocument}=ctx;
  const readPaper=async()=> (await host.runtime.dispatch('document.preview',{id:await activeDocument(),
    view:'word-agent-ast',selector:{scope:'page',page:1,limit:80}})).content.word;
  const start='ALPHA 417',short=start+'2'.repeat(22),long=short+'2'.repeat(11);
  await state('start',start);
  await focus(start.length);
  await d.typing('2'.repeat(22));
  const first=await state('short',short);
  await edit(first,short.length,short.length,'2'.repeat(11));
  const baseline=await state('wide',long);
  assert.equal(baseline.layout.breaks,0);
  const version=await d.status();
  const root=host.runtime.tree.startById('mokrew.document.docx').get(await activeDocument()).native;
  const ast=root.ast();
  const bytes=hash(root.serialize());
  const inspect=async(expected,source)=>{
    const first=await until(async()=>{
      const page=await readPaper().catch(()=>undefined);
      if(page?.environment.includes('/'+expected+'/') && page.items[0]?.text===long)return page;
    },'published profile '+expected);
    const paper=await evaluate(`(()=>{
      const p=${ui(target)},s=getComputedStyle(p);
      return {wordBreak:s.wordBreak,overflowWrap:s.overflowWrap,source:p.dataset.wordBreakProfile,
        report:JSON.parse(${ui(surface)}.dataset.wordReflow??'null')};
    })()`);
    const step=await state('profile-'+expected,long);
    assert.equal(paper.source,source);
    assert.equal(root.ast(),ast);
    assert.equal(hash(root.serialize()),bytes);
    const {cursor,revision}=await d.status();
    assert.equal(cursor,version.cursor);assert.equal(revision,version.revision);
    log('published-'+expected,{paper,first,cursor,revision,bytes});
    return {first,paper,step};
  };
  const before=await inspect('standard');
  const toggle=async()=>{
    await hit('view tools','.document-ribbon [role=tab][aria-label="视图"]');
    await hit('toggle line profile','.document-ribbon button[aria-label="兼容断行"]:enabled');
  };
  await toggle();
  const targetMode=await inspect('desktop','consecutive-digits');
  assert.ok(targetMode.paper.report.invalidatedBy.includes('layoutProfile'));
  assert.notEqual(before.first.layoutId,targetMode.first.layoutId);
  assert.equal(targetMode.paper.wordBreak,'normal');
  assert.equal(targetMode.paper.overflowWrap,'anywhere');
  assert.equal(targetMode.step.layout.lines.at(-1).end,long.length);
  await shot('word-profile');
  const old=before.first;
  // A real delayed page and selection for the previous measurement environment.
  await host.runtime.dispatch('document.preview',{id:await activeDocument(),view:'word-paper-positions',
    revision:version.revision,serial:old.layoutSerial,environment:old.environment,
    pages:[{label:old.label,spans:old.items.map(t=>({paragraphId:t.paragraphId,start:t.startOffset,end:t.endOffset}))}],
    selection:{start:{paragraphId:old.items[0].paragraphId,offset:0},end:{paragraphId:old.items[0].paragraphId,offset:2}}});
  const guarded=await readPaper();
  assert.equal(guarded.layoutId,targetMode.first.layoutId);
  log('late',{old:old.layoutSerial,live:guarded.layoutSerial,layoutId:guarded.layoutId});
  await toggle();
  const again=await inspect('standard');
  assert.equal(again.first.layoutId,before.first.layoutId);
  assert.deepEqual(again.step.layout.lines,baseline.layout.lines);
  const drop=await checkHistory('undo','撤销',short,-1);
  assert.equal(drop.layout.lines.length,1);
  const restored=await checkHistory('redo','重做',long,1);
  assert.deepEqual(restored.layout.lines,baseline.layout.lines);
  await edit(restored,short.length,long.length,'');
  const deleted=await state('delete-tail',short);
  assert.equal(deleted.layout.lines.length,1);
  assert.deepEqual(deleted.layout.lines,first.layout.lines);
  await shot('rejoined-after-tail-delete');
  await checkHistory('undo-tail','撤销',long,-1);
  const redone=await checkHistory('redo-tail','重做',short,1);
  await edit(redone,short.length,short.length,long.slice(short.length));
  const expanded=await state('extend-again',long);
  assert.deepEqual(expanded.layout.lines,baseline.layout.lines);
  await checkHistory('undo-extend','撤销',short,-1);
  await checkHistory('redo-extend','重做',long,1);
  await save(long);
}
