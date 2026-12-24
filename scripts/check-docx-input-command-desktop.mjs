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
// Pending formatting is view state until text is entered. A manual line
// break becomes a text selection command, while Enter creates a paragraph.
import assert from 'node:assert/strict';
import {layoutRibbonScenario} from './check-docx-ribbon-breaks-desktop.mjs';
export const fixtures=['docx-04-multilingual-formatting.docx'];
const shape=w=>JSON.parse(JSON.stringify({blocks:w.blocks.map(p=>[p.type,p.text,p.styleId,p.runs?.flatMap(r=>Array.from(r.text,c=>[c,!!r.bold,!!r.italic]))])}));
const command=async(c,d,p,key)=>{
  const id=await c.activeDocument(),state=await d.status();
  const documents=c.host.runtime.tree.startById('mokrew.documents');
  const row=documents.store.read().documents.find(e=>e.id===id);
  const step=row.history[row.cursor-1];
  let reply=await c.host.runtime.dispatch('tool.invoke',{workspace:c.workspace.id,name:'document_read',input:{id,word:{scope:'paragraph',id:p.id}}});
  if(reply.detailResource)reply=JSON.parse(c.host.runtime.resources.bytes(reply.detailResource).toString());
  assert.ok(reply.ok);
  const info=JSON.parse(reply.text);
  assert.equal(info.source.revision,state.revision);
  assert.equal(info.content.word.text,p.text);assert.equal(state.cursor,row.cursor);
  d.note(key,{revision:state.revision,dirty:state.dirty,cursor:state.cursor,command:step??null,agent:{text:info.content.word.text,runs:info.content.word.runs.map(r=>[r.text,!!r.bold])}});
  return {step,view:info.content.word};
};
const start=(c,k)=>layoutRibbonScenario({...c,passed:(...ids)=>c.passed(...ids.map(id=>id.replace(/^UI-/,'')))},k,fixtures[0],shape);
export async function qrFormatCaret(c){
  const d=await start(c,'qr-type-format');
  const p=await d.choose(1,2),q=d.original.blocks[3],before=await d.status();
  const original=await command(c,d,p,'start');assert.equal(original.step,undefined);
  await d.tab('home');await d.button('加粗');
  const test=async key=>{
    const after=await d.status();
    for(const attr of ['revision','cursor','dirty'])assert.equal(after[attr],before[attr]);
    assert.equal((await command(c,d,p,key)).step,undefined);
    assert.deepEqual(shape(await d.word()),shape(d.original));
  };
  await test('pending');await c.shot('qr-type-pending');
  await d.button('加粗');await test('cancelled');
  const plain=await d.edit('plain',()=>d.typing('素'));
  assert.ok(plain.after.blocks[1].runs.some(r=>r.text.includes('素')&&!r.bold));
  await d.choose(1,2);await d.button('加粗');
  const n=await d.status();
  assert.equal(n.cursor,plain.depth+1);
  const formatted=await d.edit('bold',()=>d.typing('粗'));
  const target=formatted.after.blocks[1];
  assert.equal(target.text,p.text.slice(0,2)+'粗素'+p.text.slice(2));
  const saved=await command(c,d,target,'committed');
  assert.equal(saved.step.kind,'word.editTextSelection');
  assert.ok(saved.view.runs.some(r=>r.text==='粗'&&r.bold));
  assert.equal(formatted.after.blocks[3].text,q.text);
  const {w}=await d.cold('bold');
  assert.deepEqual(shape(w),shape(formatted.after));
  d.finish('WC-175');
}
export async function qrInputBreak(c){
  const d=await start(c,'qr-input-break');
  const p=await d.choose(1,2);
  const change=async(tag,operation,i,at)=>{
    const {before,after,focus}=await d.edit(tag,async()=>{
      await operation();await d.idle();
      const target=await c.evaluate('({node:document.activeElement?.nodeName,role:document.activeElement?.getAttribute("role"),editable:document.activeElement?.isContentEditable})');
      d.note(tag+'-surface',{target,focus:await d.focused()});
    });
    const expected=before.blocks[i],t=after.blocks[i],s=await command(c,d,t,tag+'-readback');
    assert.deepEqual([focus.point.id,focus.point.offset,focus.point.visible],[t.id,at+1,true]);
    assert.equal(after.blocks.length,before.blocks.length);
    assert.equal(t.text,expected.text.slice(0,at)+'\n'+expected.text.slice(at));
    assert.equal(s.step.kind,'word.editTextSelection');assert.equal(s.step.text,'\n');
    assert.deepEqual([s.step.paragraphId,s.step.startOffset,s.step.endOffset],[expected.id,at,at]);
  };
  // Type without a click or a history traversal between the menu and the next
  // character. Undo/redo otherwise hides a caret stranded before the break.
  const base=await d.status();
  await d.action('insert','分页选项','换行符','menu');
  await c.until(async()=>(await d.status()).cursor===base.cursor+1,'line in history');
  await d.idle();
  const withLine=await d.word(),t=withLine.blocks[1];
  assert.equal(withLine.blocks.length,d.original.blocks.length);
  assert.equal(t.text,p.text.slice(0,2)+'\n'+p.text.slice(2));
  const menu=await command(c,d,t,'menu-readback');
  assert.deepEqual([menu.step.kind,menu.step.paragraphId,menu.step.startOffset,menu.step.endOffset,menu.step.text],
    ['word.editTextSelection',p.id,2,2,'\n']);
  const marker=await d.focused();d.note('menu-focus',marker);await c.shot('qr-input-break-menu-caret');
  const next=await d.edit('next-character',()=>d.typing('验'));
  const typed=next.after.blocks[1];
  await command(c,d,typed,'typed-readback');
  assert.equal(typed.text,p.text.slice(0,2)+'\n验'+p.text.slice(2));
  assert.deepEqual([marker.point.id,marker.point.offset,marker.point.visible],[p.id,3,true]);
  await d.travel('撤销',base.cursor+1,withLine);await d.travel('撤销',base.cursor,d.original);
  await d.travel('重做',base.cursor+1,withLine);await d.travel('重做',base.cursor+2,next.after);
  d.note('menu-history',{undo:true,redo:true,focus:await d.focused()});
  await d.choose(3,3);
  await change('shift-enter',()=>d.press('Enter','Enter',13,8),3,3);
  const paragraph=await d.choose(4,4);
  const {after,focus}=await d.edit('enter',()=>d.press('Enter','Enter',13));
  assert.deepEqual([focus.point.id,focus.point.offset,focus.point.visible],[after.blocks[5].id,0,true]);
  assert.equal(after.blocks.length,d.original.blocks.length+1);
  assert.equal(after.blocks[4].text,paragraph.text.slice(0,4));
  assert.equal(after.blocks[5].text,paragraph.text.slice(4));
  const s=await command(c,d,after.blocks[4],'paragraph');
  assert.equal(s.step.kind,'word.splitAtSelection');
  assert.equal(s.step.newParagraphId,after.blocks[5].id);
  assert.equal(after.blocks[1].id,p.id);
  const {xml,w}=await d.cold('coexist');
  assert.ok((xml.match(/<w:br\b/gu)??[]).length>=2);
  assert.deepEqual(shape(w),shape(after));d.finish('WC-176');
}
