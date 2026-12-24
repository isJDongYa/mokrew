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
import { buildId } from './document-check.mjs';
import assert from 'node:assert/strict';
import {readFileSync} from 'node:fs';
import {join} from 'node:path';
import {createHash} from 'node:crypto';
import {unzipSync,strFromU8} from 'fflate';
import {assertTestCopy} from './check-docx-t021-desktop.mjs';
import {localDocxDriver} from './check-docx-visual-desktop.mjs';
import {clickWordRibbon} from './docx-ribbon-controls.mjs';
import {coverTitle,replacementTitle,bodyTitle} from './docx-cover-page-cases.mjs';

export const fixtures=['docx-01-operations-handbook.docx','docx-02-mixed-sections.docx',
  'docx-10-section-columns-and-breaks.docx','docx-83-native-cover-gallery.docx'];
const [book,mixed,native,cover]=fixtures;
const build=buildId;
const digest=o=>createHash('sha256').update(JSON.stringify(o)).digest('hex');
const q=s=>'document.querySelector('+JSON.stringify(s)+')';
const ribbon='.document-ribbon:not([hidden]) ';
const label=t=>'button[aria-label='+JSON.stringify(t)+']';
const item=t=>'.menu[role=menu] '+label(t);
const pages='.document-body .office-page[data-document-page]';
const para=p=>pages+' p[data-paragraph='+JSON.stringify(p.id)+']';
const clean=o=>JSON.parse(JSON.stringify(o));
const styles=p=>p.runs.filter(r=>!r.break).flatMap(r=>[...r.text].map(c=>[c,r.bold,r.italic,r.color,r.fontSize,r.eastAsiaFont,r.asciiFont]));
const fingerprint=w=>clean({
  blocks:w.blocks.map(p=>p.type==='paragraph'?[p.text,p.styleId,p.runs.filter(r=>r.break).map(r=>r.break.kind),digest(styles(p)),p.numberingId]:p.type),
  sections:w.sections.map(s=>[s.startBlockIndex,s.endBlockIndex,s.pageLayout,...(s.differentFirstPage?[true]:[])])});
const starts={nextPage:'下一页',continuous:'连续',oddPage:'奇数页',evenPage:'偶数页'};
const section=k=>'分节符（'+starts[k]+'）';
const split='分页选项',blank='空白页选项';
const direction=(s)=>s.pageLayout.orientation??(s.pageLayout.width>s.pageLayout.height?'landscape':'portrait');

export {scenario as layoutRibbonScenario, marks as enableBreakMarks, preview as previewSections, sectionAt as addSection};
async function scenario(context,key,name,projection=fingerprint,prepare){
  const fingerprint=projection;
  const source=assertTestCopy(context.project,name);
  if(prepare)await prepare(join(context.project,name));
  const d=localDocxDriver(context);
  const {evaluate,until,mouseClick,shot,saveDocument,reopenSavedOffice,activeDocument,passed}=context;
  const {word,status,history,observe}=d;
  const info={name,source:source.hash,build:build(),steps:[]};
  const note=(step,fields={})=>{console.log(step,JSON.stringify(fields).slice(0,205));info.steps.push({step,...fields});d.record(key,null,info)};
  // A hidden Electron window can be throttled to one animation frame per second.
  // Keep action assertions and force layout on either animation frames or the hidden test fallback.
  const idle=async()=>{await evaluate(`document.fonts.ready.then(()=>new Promise(resolve=>{
    let timer,frame;
    const done=()=>{clearTimeout(timer);cancelAnimationFrame(frame);document.body.getBoundingClientRect();resolve(true)};
    frame=requestAnimationFrame(()=>{frame=requestAnimationFrame(done)});
    if(document.hidden||${process.env.MOKREW_TEST_DESKTOP_VISIBLE==='0'})timer=setTimeout(done,220);
  }))`);await new Promise(ok=>setTimeout(ok,36))};
  const click=async selector=>{await observe(selector);await idle();await mouseClick(selector);await idle()};
  const tab=async t=>click(ribbon+'[data-office-tab="'+t+'"]');
  const button=async t=>{await clickWordRibbon(context,label(t)+'.office-action:enabled');await idle()};
  const pageState=()=>evaluate('('+function(s){
    return [...document.querySelectorAll(s)].map(node=>({
      n:Number(node.dataset.documentPage),label:node.dataset.pageLabel,section:node.dataset.wordSection,width:node.offsetWidth,height:node.offsetHeight,
      blank:node.hasAttribute('data-blank-section-page'),header:node.querySelector('header')?.innerText,footer:node.querySelector('footer')?.innerText,
      sample:[...node.querySelectorAll('p[data-paragraph]')].filter(t=>!t.closest('header,footer')).slice(0,3).map(p=>p.textContent.slice(0,32)),
    }));
  }+')('+JSON.stringify(pages)+')');
  const pieces=p=>evaluate('('+function(s){
    return [...document.querySelectorAll(s)].map(node=>{
      const page=node.closest('[data-document-page]'),p=page.getBoundingClientRect(),r=node.getBoundingClientRect();
      const column=node.closest('.word-column');
      return {n:Number(page.dataset.documentPage),x:r.x-p.x,y:r.y-p.y,width:r.width,height:r.height,text:node.textContent,
        atColumnStart:column?.querySelector('p[data-paragraph]')===node,columnTop:column?.getBoundingClientRect().top-p.top,
        hard:node.dataset.wordHardBreakBefore,index:node.dataset.wordHardBreakOrdinal,section:node.dataset.wordSectionBreakBefore};
    });
  }+')('+JSON.stringify(para(p))+')');
  const focused=async()=>({point:await d.cursor(),paper:await evaluate('('+function(){
    const head=getSelection()?.focusNode,p=(head instanceof Element?head:head?.parentElement)?.closest('p[data-paragraph]');
    return p&&{id:p.dataset.paragraph,page:Number(p.closest('[data-document-page]')?.dataset.documentPage),text:p.textContent};
  }+')()')});
  const choose=async(index,point)=>{
    const p=(await word()).blocks[index],selector=para(p),at=point??p.text.length;
    assert.ok(p?.text&&at<=p.text.length);
    await d.clickGlyph(selector,at);await d.select(selector,selector,at,at);await idle();
    const state=await focused();note('select',{index,at,state});
    assert.equal(state.point.id,p.id);assert.equal(state.point.offset,at);
    return p;
  };
  const open=async(t,caption,step)=>{
    await tab(t);await button(caption);
    const menu=await evaluate('Array.from(document.querySelectorAll(".menu[role=menu] button"),b=>[b.ariaLabel,b.disabled,b.querySelector("kbd")?.textContent])');
    note(step+'-menu',{caption,menu});await shot(key+'-'+step+'-menu');
    return menu;
  };
  const action=async(t,caption,name,step)=>{
    await open(t,caption,step);await click(item(name)+':enabled');
  };
  const travel=async(title,depth,w)=>{
    await history(title);await until(async()=>(await status()).cursor===depth,title+' '+depth);await idle();
    assert.deepEqual(fingerprint(await word()),fingerprint(w));
  };
  const edit=async(step,run)=>{
    const before=await word(),depth=(await status()).cursor;
    await run();await until(async()=>(await status()).cursor===depth+1,'one transaction '+step);await idle();
    const after=await word(),focus=await focused(),paper=await pageState();
    const a=fingerprint(before),b=fingerprint(after);assert.notDeepEqual(a,b);
    note(step+'-edit',{focus,paper,sections:b.sections});await shot(key+'-'+step);
    await travel('撤销',depth,before);await travel('重做',depth+1,after);
    note(step+'-history',{depth,before:digest(a),after:digest(b),undo:true,redo:true,redoFocus:await focused()});
    return {before,after,focus,paper,depth};
  };
  const cold=async(step,more=false)=>{
    const prior=await activeDocument(),expected=fingerprint(await word()),pagesBefore=await pageState();
    await saveDocument();await reopenSavedOffice(name,'.document-body .office-page');await idle();
    const w=await word();assert.notEqual(await activeDocument(),prior);
    assert.deepEqual(fingerprint(w),expected);const paper=await pageState();
    assert.deepEqual(paper.map(p=>[p.n,p.width,p.blank]),pagesBefore.map(p=>[p.n,p.width,p.blank]));
    const saved=source.check(),xml=strFromU8(unzipSync(readFileSync(join(context.project,name)))['word/document.xml']);
    note(step+'-cold',{saved,sourceIntact:true,expected,paper});
    await shot(key+'-'+step+'-cold');
    if(more){await click('button.document-mode[aria-label="编辑"]');await idle()}
    return {w,xml,paper};
  };
  const finish=(...ids)=>{info.finishBuild=build();d.record(key,name,info);passed(...ids.map(id=>id.includes('-')?id:'UI-'+id))};
  await context.resize(1820,985);await d.scenario(name);await idle();
  const original=await word(),initial=await pageState();
  note('initial',{initial,sections:fingerprint(original).sections,blocks:original.blocks.map(p=>[p.type,p.text?.slice(0,27)])});
  return {...d,initial,original,click,tab,button,choose,action,focused,pageState,pieces,note,cold,edit,travel,finish,open,idle};
}
async function oriented(context,key,name,index,offset,orientation,id){
  const d=await scenario(context,key,name);
  if(id==='T119'){
    const last=d.original.blocks.length-1;
    for(const [tag,at,offset] of [['start',0,0],['end',last,d.original.blocks[last].text.length]]){
      await d.choose(at,offset);
      const result=await d.edit(tag,()=>d.action('insert',blank,'横向空白页',tag));
      const target=tag==='start'?0:result.after.blocks.length-1;
      const rendered=tag==='start'?result.paper[0]:result.paper.at(-1);
      const source=tag==='start'?d.initial[0]:d.initial.at(-1);
      d.note(tag+'-edge',{target,rendered,source,focus:result.focus});
      assert.equal(result.after.blocks[target].text,'');
      assert.equal(result.focus.paper?.id,result.after.blocks[target].id);
      assert.equal(result.focus.paper?.page,rendered.n);assert.ok(rendered.width>rendered.height);
      assert.equal(rendered.footer,'Echo Ink QA  ·  '+rendered.n);assert.equal(rendered.header,source.header);
      assert.deepEqual(result.after.blocks.filter((_,i)=>i!==target).map(p=>p.text),d.original.blocks.map(p=>p.text));
      assert.equal(result.after.sections.length,d.original.sections.length+1);
      await d.travel('撤销',result.depth,d.original);
    }
  }
  const p=await d.choose(index,offset),old=(await d.pieces(p))[0],oldSec=d.original.sections.findIndex(s=>index>=s.startBlockIndex&&index<s.endBlockIndex);
  const o=orientation==='landscape'?'横向空白页':'纵向空白页';
  const result=await d.edit('add',()=>d.action('insert',blank,o,'add'));
  const {before,after,focus,paper}=result,sequence=after.sections.slice(oldSec,oldSec+3);
  const [left,middle,right]=after.blocks.slice(index,index+3);
  const frames=await Promise.all([left,middle,right].map(d.pieces));d.note('new-page',{old,frames,sequence:sequence.map(direction)});
  assert.equal(after.sections.length,before.sections.length+2);assert.equal(middle.text,'');assert.equal(left.text+right.text,p.text);
  assert.deepEqual([...styles(left),...styles(right)],styles(p));
  const prior=direction(before.sections[oldSec]);assert.deepEqual(sequence.map(direction),[prior,orientation,prior]);
  assert.deepEqual(frames.map(g=>g[0].n),[old.n,old.n+1,old.n+2]);assert.equal(focus.paper?.id,middle.id);assert.equal(focus.paper?.page,old.n+1);
  assert.equal(paper[old.n].width>paper[old.n].height,orientation==='landscape');
  for(const s of [sequence[0],sequence[2]])for(const k of ['width','height','margin','margins'])
    assert.deepEqual(s.pageLayout[k],before.sections[oldSec].pageLayout[k]);
  if(id==='T119'){
    assert.deepEqual(paper.slice(0,3).map(p=>p.header),Array(3).fill(d.initial[0].header));
    assert.deepEqual(paper.slice(0,3).map(p=>p.footer),[1,2,3].map(n=>'Echo Ink QA  ·  '+n));
  }
  if(id==='T120')assert.equal(prior,'landscape');
  if(id==='I001'){
    assert.match(paper[1].footer,/2$/);
    const add=await d.edit('typing',()=>d.typing('竖页'));
    assert.equal(add.after.blocks[index+1].text,'竖页');assert.equal(add.focus.paper?.page,old.n+1);assert.equal(add.focus.point.offset,2);
  }
  const {xml,w}=await d.cold('new');
  const refs=[...xml.matchAll(/<w:sectPr(?: [^>]*)?>([\s\S]*?)<\/w:sectPr>/gu)]
    .map(m=>m[1].match(/<w:(?:header|footer)Reference\b[^>]*>/gu)||[]);
  const linked=w.sections.slice(oldSec,oldSec+3).map(section=>Object.fromEntries(['headers','footers'].map(side=>
    [side,(section[side]??[]).map(story=>[story.type,story.partPath,!!story.inherited])])));
  d.note('binding',{refs,linked});
  assert.equal(refs.length,after.sections.length);
  assert.deepEqual(refs.slice(oldSec+1,oldSec+3),[[],[]]);
  for(const side of ['headers','footers']){
    for(const member of linked[0][side]){
      assert.ok(linked[1][side].some(([kind,path,inherited])=>kind===member[0]&&path===member[1]&&inherited));
      assert.ok(linked[2][side].some(([kind,path,inherited])=>kind===member[0]&&path===member[1]&&inherited));
    }
  }
  if(id==='T119')assert.equal(refs[0].length,2);
  d.finish(id);
}
export const rbBlankPortrait=c=>oriented(c,'rb-blank-portrait',book,1,6,'portrait','I001');
export const rbBlankLandscape=c=>oriented(c,'rb-blank-landscape',book,1,6,'landscape','I002');
export const rbMixedWide=c=>oriented(c,'rb-mixed-wide',mixed,3,9,'landscape','T119');
export const rbMixedTall=c=>oriented(c,'rb-mixed-tall',mixed,12,3,'portrait','T120');


async function marks(context,d){
  await d.tab('view');
  const control=ribbon+label('显示格式标记');
  if(!await context.evaluate(q(control)+'.getAttribute("aria-pressed")==="true"'))await d.button('显示格式标记');
  await d.observe('.word-format-marks');await d.idle();
}
async function remove(context,d,p,kind,step){
  await marks(context,d);
  const inline='[data-word-hard-break-paragraph="'+p.id+'"][data-word-hard-break-before="'+kind+'"]';
  const marker='button[data-word-format-mark='+kind+'][data-word-format-break="'+p.id+':0"]';
  await d.observe(inline);
  await context.evaluate(q(inline)+'.scrollIntoView({block:"center",behavior:"instant"})');await d.idle();
  await d.click(marker);await d.observe(marker+'[aria-pressed=true]');
  d.note(step+'-mark',{title:await context.evaluate(q(marker)+'.textContent'),id:p.id,kind});
  await context.shot('rb-'+step+'-mark');
  const erased=await d.edit(step+'-remove',()=>d.press('Backspace','Backspace',8));
  assert.ok(!await context.evaluate('!!'+q(inline)));return erased;
}
async function hard(context,key,kind,id){
  const d=await scenario(context,key,book);
  const index=kind==='column'?4:1,offset=10;
  const p=await d.choose(index,offset);
  if(kind==='column'){
    const setup=await d.edit('columns',()=>d.action('layout','分栏','两栏','columns'));
    assert.equal(setup.after.sections[0].pageLayout.columns.count,2);await d.choose(index,offset);
  }
  const changed=await d.edit(kind,()=>d.action('insert',split,kind==='page'?'分页符':'分栏符',kind));
  const current=changed.after.blocks[index],parts=await d.pieces(current);
  d.note('position',{parts,runs:current.runs.map(r=>[r.text,r.break?.kind])});
  assert.equal(changed.after.sections.length,1);assert.equal(parts.length,2);assert.equal(parts[0].text+parts[1].text,p.text);
  assert.equal(parts[0].text,p.text.slice(0,offset));assert.equal(parts[1].hard,kind);
  assert.equal(parts[1].n,parts[0].n+Number(kind==='page'));assert.deepEqual(styles(current),styles(p));
  if(kind==='column'){
    assert.ok(parts[1].x>parts[0].x+parts[0].width-2);
    assert.equal(parts[1].atColumnStart,true);assert.ok(parts[1].y<parts[0].y);
    assert.equal(direction(changed.after.sections[0]),direction(d.original.sections[0]));
  }
  const {w}=await d.cold('break',true);
  const removed=await remove(context,d,w.blocks[index],kind,id);
  assert.deepEqual(fingerprint(removed.after),fingerprint(changed.before));await d.cold('joined');d.finish(id);
}
export const rbPage=c=>hard(c,'rb-page','page','I024');
export const rbColumn=c=>hard(c,'rb-column','column','I025');
export async function rbLine(context){
  const d=await scenario(context,'rb-line',book);
  const p=await d.choose(8,4);
  assert.equal(p.styleId,'ListBullet');
  const line=await d.edit('line',()=>d.action('insert',split,'换行符','line'));
  const t=line.after.blocks[8];d.note('list',{text:t.text,runs:t.runs,focus:line.focus});
  assert.equal(t.text,p.text.slice(0,4)+'\n'+p.text.slice(4));assert.equal(t.styleId,p.styleId);
  assert.equal(line.after.blocks.length,d.original.blocks.length);
  const erase=await d.edit('backspace',()=>d.press('Backspace','Backspace',8));assert.deepEqual(fingerprint(erase.after),fingerprint(d.original));
  await d.travel('撤销',erase.depth,erase.before);await d.cold('line');d.finish('I026');
}


const pageNode=selector=>'[data-document-page="'+selector+'"]';
async function preview(context,d,key,where){
  const printed='dialog.word-print-preview[open] .word-print-sheets .word-print-paper[data-word-print-page]';
  await d.tab('view');await d.click(ribbon+'.office-quick-actions [data-word-quick=preview]');await d.observe(printed);
  await context.evaluate(q(printed+'[data-word-print-page="'+where+'"]')+'.scrollIntoView({block:"center",behavior:"instant"})');
  await d.idle();
  const state=await context.evaluate('('+function(q){
    return [...document.querySelectorAll(q)].map(page=>({n:Number(page.dataset.wordPrintPage),label:page.dataset.wordPrintLabel,
      header:page.querySelector('header')?.textContent,footer:page.querySelector('footer')?.textContent,
      empty:!page.querySelector('p[data-paragraph]'),mark:!!page.querySelector('[data-word-format-mark]')}));
  }+')('+JSON.stringify(printed)+')');
  d.note(key+'-print',{state});await context.shot('rb-'+key+'-print');
  await d.click('.word-print-preview[open] '+label('关闭'));await d.idle();return state;
}
async function sectionAt(context,d,mode,index,point,step,t='insert'){
  const p=await d.choose(index,point),old=(await d.pieces(p))[0];
  const result=await d.edit(step,()=>d.action(t,t==='insert'?split:'分隔符',section(mode),step));
  const {before,after,paper,focus}=result,prior=before.sections.findIndex(s=>index>=s.startBlockIndex&&index<s.endBlockIndex);
  const first=after.sections[prior],second=after.sections[prior+1];
  const left=after.blocks[index],right=after.blocks[index+1],frame=(await d.pieces(right))[0];
  d.note(step+'-boundary',{frame,old,prior,focus,first:first.pageLayout,second:second.pageLayout,
    sides:[left.text,right.text],at:index});
  assert.equal(after.sections.length,before.sections.length+1);
  assert.equal(first.endBlockIndex,index+1);assert.equal(second.startBlockIndex,index+1);
  assert.equal(first.pageLayout.sectionStart,before.sections[prior].pageLayout.sectionStart);
  assert.equal(second.pageLayout.sectionStart,mode);
  if(point!=null){
    assert.equal(left.text+right.text,p.text);assert.deepEqual([...styles(left),...styles(right)],styles(p));
  }else assert.equal(right.text,before.blocks[index+1].text);
  const parity=mode==='evenPage'?0:mode==='oddPage'?1:null;
  const expected=mode==='continuous'?old.n:old.n+1+Number(parity!=null&&old.n%2===parity);
  assert.equal(frame.n,expected);
  assert.equal(focus.point?.id,right.id);assert.equal(focus.point.offset,0);
  assert.deepEqual(paper.map(p=>p.label),paper.map(p=>String(p.n)));
  if(parity!=null&&old.n%2===parity)assert.ok(paper[old.n].blank);
  if(parity!=null&&old.n%2!==parity)assert.equal(paper[old.n].blank,false);
  return {...result,old,frame,left,right};
}
export async function rbNext(context){
  const d=await scenario(context,'rb-next',book);
  const added=await sectionAt(context,d,'nextPage',4,10,'next');
  await d.choose(5,3);
  const side=await d.edit('rotate',async()=>{await d.tab('layout');await d.button('横向纸张')});
  assert.deepEqual(side.after.sections.map(direction),['portrait','landscape']);
  assert.equal(side.paper[0].width,d.initial[0].width);assert.equal(side.paper[1].height,d.initial[1].height);
  assert.ok(side.paper[added.frame.n-1].width>side.paper[added.frame.n-1].height);
  await d.cold('rotate');d.finish('I027');
}
export async function rbContinuous(context){
  const d=await scenario(context,'rb-continuous',book);
  const result=await sectionAt(context,d,'continuous',4,undefined,'same');
  assert.equal(result.paper.length,d.initial.length);
  await marks(context,d);
  const s='[data-word-section-break-before="'+result.after.sections[0].id+'"]';
  await context.evaluate(q(s)+'.scrollIntoView({block:"center",behavior:"instant"})');await d.idle();
  const marker='button[data-word-format-mark=section]';
  await d.observe(marker);
  const name=await context.evaluate(q(marker)+'.textContent');
  d.note('I028-mark',{name,previous:result.after.sections[0].id,next:result.after.sections[1].id});
  assert.match(name,/连续/);await context.shot('rb-continuous-marker');
  await d.cold('same');d.finish('I028');
}
export async function rbEven(context){
  const d=await scenario(context,'rb-even',book);
  const added=await sectionAt(context,d,'evenPage',4,10,'even');
  assert.equal(added.frame.n,4);
  const output=await preview(context,d,'even',3);
  assert.equal(output[2].empty,true);assert.deepEqual(output.map(p=>p.n),added.paper.map(p=>p.n));
  assert.ok(output.every(p=>!p.mark));await d.cold('even');d.finish('I029');
}
export async function rbOdd(context){
  const d=await scenario(context,'rb-odd',book);
  const a=await sectionAt(context,d,'oddPage',4,10,'first');
  assert.equal(a.frame.n,3);await d.travel('撤销',a.depth,a.before);
  const b=await sectionAt(context,d,'oddPage',13,10,'second');
  assert.equal(b.frame.n,5);
  const output=await preview(context,d,'odd',4);assert.equal(output[3].empty,true);
  await d.cold('second');d.finish('I030');
}
export async function rbParity(context){
  const d=await scenario(context,'rb-parity',mixed);
  for(const mode of ['continuous','nextPage','oddPage','evenPage']){
    const result=await sectionAt(context,d,mode,3,9,mode,'layout');
    assert.deepEqual(result.after.sections.slice(2).map(s=>s.pageLayout),d.original.sections.slice(1).map(s=>s.pageLayout));
    if(mode!=='evenPage')await d.travel('撤销',result.depth,result.before);
  }
  await d.cold('parity');d.finish('T186');
}


export async function rbNative(context){
  const d=await scenario(context,'rb-native',native);
  const pos=7,index=5;
  const p=await d.choose(index,pos);
  const inspect=async result=>{
    const parts=await d.pieces(result.after.blocks[index]);
    d.note('native-split',{parts,original:styles(p),actual:styles(result.after.blocks[index])});
    assert.deepEqual(fingerprint(result.after).sections,fingerprint(d.original).sections);
    assert.deepEqual(parts.map(r=>r.text),[p.text.slice(0,pos),p.text.slice(pos)]);
    assert.equal(parts[1].n,parts[0].n+1);assert.equal(parts[1].hard,'page');
    assert.deepEqual(styles(result.after.blocks[index]),styles(p));assert.equal(result.focus.paper?.page,parts[1].n);
  };
  const menu=await d.open('insert',split,'index');
  assert.deepEqual(menu.map(a=>a[0]),['分页符','分栏符','换行符',...['nextPage','continuous','evenPage','oddPage'].map(section)]);
  assert.ok(menu.every(a=>!a[1]));assert.ok(menu[0][2]&&menu[2][2]);
  const samples=await context.evaluate('Array.from(document.querySelectorAll(".menu[role=menu] .word-section-sample"),e=>[...e.children].map(n=>n.textContent))');
  assert.deepEqual(samples,[['1','2'],['¶','¶'],['2','4'],['1','3']]);
  d.note('native-icons',{samples});
  const viaMenu=await d.edit('menu',()=>d.click(item('分页符')));
  await inspect(viaMenu);await d.travel('撤销',viaMenu.depth,d.original);
  await d.choose(index,pos);
  const viaButton=await d.edit('main',async()=>{await d.tab('insert');await d.button('分页符')});
  await inspect(viaButton);assert.deepEqual(fingerprint(viaButton.after),fingerprint(viaMenu.after));
  await d.travel('撤销',viaButton.depth,d.original);
  await d.choose(index,pos);
  const viaEnter=await d.edit('enter',()=>d.press('Enter','Enter',13,process.platform==='darwin'?4:2));
  await inspect(viaEnter);assert.deepEqual(fingerprint(viaEnter.after),fingerprint(viaMenu.after));
  await d.cold('native');d.finish('T122');
}
export async function rbNormal(context){
  const d=await scenario(context,'rb-normal',native);
  for(const [step,index,point,count] of [['mid',1,6,2],['end',21,undefined,1]]){
    const p=await d.choose(index,point),offset=point??p.text.length;
    const original=(await d.pieces(p))[0];
    const result=await d.edit(step,()=>d.action('insert',blank,'普通空白页',step));
    const cur=result.after.blocks[index],parts=await d.pieces(cur);
    d.note(step+'-location',{original,offset,parts,breaks:cur.runs.filter(r=>r.break).map(r=>r.break.kind),
      pagesBefore:d.initial.length,pagesAfter:result.paper.length,focus:result.focus});
    assert.equal(cur.text,p.text.slice(0,offset)+'\n'.repeat(count)+p.text.slice(offset));
    assert.equal(result.after.blocks.length,d.original.blocks.length);
    assert.deepEqual(fingerprint(result.after).sections,fingerprint(d.original).sections);
    assert.deepEqual(styles(cur),styles(p));assert.equal(parts.length,count+1);
    assert.equal(parts[1].n,original.n+1);assert.equal(parts[1].text,'');
    assert.equal(result.focus.paper?.page,parts[1].n);assert.equal(result.focus.point?.offset,offset+1);
    assert.equal(result.paper.length,d.initial.length+count);
    if(count===2){
      assert.equal(parts[2].n,original.n+2);
      await d.travel('撤销',result.depth,d.original);
    }
  }
  await d.cold('ordinary');d.finish('T118');
}
export async function rbNormalEnd(context){
  const d=await scenario(context,'rb-normal-end',native);
  let layout;
  for(const t of ['insert','layout']){
    const p=await d.choose(1,6);
    const result=await d.edit(t,()=>d.action(t,blank,'横向空白页',t));
    const [a,b,c]=result.after.blocks.slice(1,4);
    assert.equal(a.text+c.text,p.text);assert.equal(b.text,'');
    const state={focus:[result.focus.point?.offset,result.focus.paper?.page],paper:result.paper.map(x=>[x.width,x.height,x.label,x.blank]),
      word:fingerprint(result.after)};
    d.note(t+'-check',state);
    assert.equal(result.focus.paper?.id,b.id);assert.deepEqual(state.focus,[0,2]);assert.ok(result.paper[1].width>result.paper[1].height);
    if(t==='layout')assert.deepEqual(state,layout);
    else{layout=state;await d.travel('撤销',result.depth,d.original)}
  }
  await d.cold('both');d.finish('T183');
}


export async function rbLayoutSplit(context){
  const d=await scenario(context,'rb-layout-split',native);
  for(const [kind,name] of [['column','从新栏开始'],['page','分页符']]){
    const p=await d.choose(5,7);
    const change=await d.edit(kind,async()=>{
      const menu=await d.open('layout','分隔符',kind);
      assert.deepEqual(menu.map(a=>a[0]),['分页符','从新栏开始','换行符',...['nextPage','continuous','evenPage','oddPage'].map(section)]);
      assert.ok(menu.every(a=>!a[1]));
      await d.click(item(name)+':enabled');
    });
    const current=change.after.blocks[5],parts=await d.pieces(current);
    d.note(kind+'-position',{parts,runs:current.runs.map(r=>[r.text,r.break?.kind])});
    assert.deepEqual(fingerprint(change.after).sections,fingerprint(d.original).sections);
    assert.deepEqual(parts.map(a=>a.text),[p.text.slice(0,7),p.text.slice(7)]);
    assert.equal(parts[1].hard,kind);assert.deepEqual(styles(current),styles(p));
    assert.equal(parts[1].n,parts[0].n+Number(kind==='page'));
    if(kind==='column'){
      assert.ok(parts[1].x>parts[0].x+parts[0].width-2);
      assert.equal(parts[1].atColumnStart,true);
    }
    const {w}=await d.cold(kind,true);
    const removed=await remove(context,d,w.blocks[5],kind,'T185-'+kind);
    assert.deepEqual(fingerprint(removed.after),fingerprint(d.original));
    await d.cold(kind+'-joined',kind==='column');
  }
  d.finish('T185');
}


async function coverAvailability(context,d,t){
  await d.tab(t);
  return context.evaluate('('+function(s){
    const node=document.querySelector(s);
    return ['封面','封面选项'].map(name=>{
      const button=node.querySelector('button[aria-label="'+name+'"]');
      return {name,disabled:button?.disabled,description:button?.getAttribute('aria-description')};
    });
  }+')('+JSON.stringify(ribbon)+')');
}
export async function rbCover(context){
  const d=await scenario(context,'rb-cover',cover);
  const body=d.original.blocks.map(p=>p.text),before=unzipSync(readFileSync(join(context.project,cover)));
  const files=['word/glossary/document.xml','word/glossary/media/cover-mark.png'];
  const gallery='.word-cover-gallery[role=dialog] ',local='封面选项';
  const action=async(t,name,step,replacing)=>{
    const available=await coverAvailability(context,d,t);
    assert.ok(available.every(a=>a.disabled===false));await d.button(local);
    await d.observe(gallery+'button[data-word-cover]');
    const covers=await context.evaluate('('+function(q){
      return [...document.querySelectorAll(q)].map(n=>[n.ariaLabel,n.innerText,n.disabled]);
    }+')('+JSON.stringify(gallery+'button')+')');
    d.note(step+'-library',{available,covers});
    assert.deepEqual(covers.map(e=>e[0]),['Dock intake cover','Follow-up cover',
      '晶格型','格纹型','自然型','色块型','标准型','简约型','黑白型','设计型','删除封面页']);
    assert.deepEqual(covers.map(e=>e[2]),[...Array(10).fill(false),!replacing]);
    assert.ok(covers[0][1].includes(coverTitle));assert.ok(covers[1][1].includes(replacementTitle));
    await context.shot('rb-cover-'+step+'-library');await d.click(gallery+label(name)+':enabled');
  };
  const check=async(stage,title,picture,more=true)=>{
    const {w,xml,paper}=await d.cold(stage,more);
    const zip=unzipSync(readFileSync(join(context.project,cover)));
    const docRel=strFromU8(zip['word/_rels/document.xml.rels']);
    const labels=paper.map(p=>p.label),texts=w.blocks.map(p=>p.text);
    assert.deepEqual(texts.slice(-body.length),body);
    assert.deepEqual(labels,title?['1','2']:['1']);assert.equal(w.sections.length,1);
    assert.ok(w.sections[0].differentFirstPage);assert.match(xml,/<w:titlePg\b/u);
    if(title){
      assert.ok(texts.includes(title));assert.match(xml,/<w:docPartGallery w:val="Cover Pages"/u);
      assert.equal((xml.match(/<w:docPartGallery /gu)||[]).length,1);
    }else assert.deepEqual(texts,body);
    assert.equal(texts.at(-body.length),bodyTitle);
    for(const f of files)assert.deepEqual(zip[f],before[f]);
    assert.equal(docRel.includes('glossary/media/cover-mark.png'),picture);
    const actual=await context.evaluate('('+function(q){
      return [...document.querySelectorAll(q)].map(page=>({text:page.innerText,images:[...page.querySelectorAll('img')].map(i=>i.naturalWidth)}));
    }+')('+JSON.stringify(pages)+')');
    d.note(stage+'-content',{title,picture,labels,texts,content:actual,coverParts:files.map(f=>[f,digest(zip[f])]),
      first:w.sections[0].differentFirstPage,relationship:picture});
    assert.ok(actual.at(-1).text.includes(bodyTitle));
    if(title)assert.ok(actual[0].text.includes(title));
    assert.equal(actual[0].images.includes(360),picture);
    return w;
  };
  await d.choose(0,3);await d.tab('layout');
  const settings='dialog.word-settings[open][aria-label="页面设置"] ';
  const setup=await d.edit('first',async()=>{
    await d.click(ribbon+'.word-settings-launcher[aria-label="页面设置"]:enabled');
    await d.click(settings+label('版式'));await d.click(settings+'input[aria-label="首页不同"]');
    await d.click(settings+'button[type=submit]');
  });
  assert.equal(setup.after.sections[0].differentFirstPage,true);
  await d.edit('insert',()=>action('insert','Dock intake cover','insert',false));
  const first=await check('insert',coverTitle,true);
  const i=first.blocks.findIndex(p=>p.text===coverTitle);
  const p=await d.choose(i,1);await d.select(para(p),para(p),0,p.text.length);await d.idle();
  const typed=await d.edit('title',()=>d.typing('核验记录'));
  assert.equal(typed.after.blocks[i].text,'核验记录');assert.equal(typed.focus.paper?.page,1);
  await check('title','核验记录',true);
  const compare=async(step,command)=>{
    const viaInsert=await d.edit(step+'-insert',()=>action('insert',command,step+'-insert',true));
    await d.travel('撤销',viaInsert.depth,viaInsert.before);
    const viaLayout=await d.edit(step,()=>action('layout',command,step,true));
    assert.deepEqual(fingerprint(viaInsert.after),fingerprint(viaLayout.after));
    assert.deepEqual(viaInsert.paper,viaLayout.paper);
    d.note(step+'-equivalence',{insert:digest(fingerprint(viaInsert.after)),layout:digest(fingerprint(viaLayout.after))});
  };
  await compare('replace','Follow-up cover');
  await check('replace',replacementTitle,false);
  await compare('remove','删除封面页');
  await check('remove',null,false,false);
  const sample=assertTestCopy(context.project,book);
  await context.toggleMax(false);await d.scenario(book);await d.idle();
  for(const t of ['insert','layout']){
    const state=await coverAvailability(context,d,t);
    d.note(t+'-builtin',{source:sample.hash,name:book,state});
    assert.ok(state.every(item=>!item.disabled));
    await d.button(local);await d.observe(gallery+'button[data-word-cover-template]');
    await d.observe(gallery+label('删除封面页')+':disabled');
    await context.shot('rb-cover-'+t+'-builtin');
    await d.press('Escape','Escape',27);
  }
  assert.equal(sample.check(),sample.hash);
  d.finish('T121','T182');
}


export async function rbColumnEdges(context){
  const d=await scenario(context,'rb-column-edges',native);
  const labels=['段前分栏','段后分栏'];
  const state=()=>context.evaluate('('+function(s,a){
    return a.map(t=>{
      const b=document.querySelector(s+'button[aria-label="'+t+'"]');
      return [t,b?.disabled,b?.getAttribute('aria-pressed')];
    });
  }+')('+JSON.stringify(ribbon)+','+JSON.stringify(labels)+')');
  await d.choose(1,6);await d.tab('layout');
  const unavailable=await state();d.note('single-column',{unavailable});
  assert.ok(unavailable.every(t=>t[1]));await context.shot('rb-column-edges-single');
  for(const [key,index,name] of [['before',5,labels[0]],['after',4,labels[1]]]){
    const p=await d.choose(index,4);await d.tab('layout');
    const enabled=await state();d.note(key+'-choice',{enabled});assert.ok(enabled.every(t=>t[1]===false));
    const changed=await d.edit(key,()=>d.button(name));
    const current=changed.after.blocks[index],frames=await Promise.all([4,5].map(i=>d.pieces(changed.after.blocks[i])));
    const text=key==='before'?'\n'+p.text:p.text+'\n';
    d.note(key+'-rendered',{text:current.text,runs:current.runs.map(r=>[r.text,r.break?.kind]),frames});
    assert.equal(current.text,text);assert.deepEqual(styles(current),styles(p));
    assert.equal(current.runs.filter(r=>r.break?.kind==='column').length,1);
    const title=frames[0].find(f=>f.text.includes('Column A')),following=frames[1].find(f=>f.text.includes('Inspect'));
    assert.equal(title.n,following.n);assert.ok(following.x>title.x+title.width-2);
    const {w}=await d.cold(key,true);
    const removed=await remove(context,d,w.blocks[index],'column','T187-'+key);
    assert.deepEqual(fingerprint(removed.after),fingerprint(d.original));
    await d.cold(key+'-joined',key==='before');
  }
  d.finish('T187');
}

// Exercise the layout tab independently of the insert-tab variants above.
export const layoutBook=[book];
export async function qrLayoutPage(c){
  const d=await scenario(c,'layout-page',book),p=await d.choose(4,10),old=await d.pieces(p);
  const split=await d.edit('page',()=>d.action('layout','分隔符','分页符','page'));
  const current=split.after.blocks[4],parts=await d.pieces(current);
  assert.deepEqual(parts.map(x=>x.text),[p.text.slice(0,10),p.text.slice(10)]);
  assert.equal(parts[1].n,parts[0].n+1);assert.equal(parts[1].hard,'page');assert.deepEqual(styles(current),styles(p));
  await marks(c,d);
  const source='[data-word-hard-break-paragraph="'+p.id+'"][data-word-hard-break-before="page"]';
  await c.evaluate(q(source)+'.scrollIntoView({block:"center",behavior:"instant"})');await d.idle();
  const marker='button[data-word-format-mark=page][data-word-format-break="'+p.id+':0"]';
  await d.observe(marker);const name=await c.evaluate(q(marker)+'.textContent');assert.match(name,/分页/u);
  await c.shot('layout-page-marker');
  await d.travel('撤销',split.depth,split.before);
  const undo=await d.focused();assert.equal(undo.point?.id,p.id);assert.equal(undo.point.offset,10);
  assert.equal((await d.pieces(p))[0].n,old[0].n);assert.ok(!await c.evaluate('!!'+q(marker)));
  d.note('positions',{parts,name,undo,old});
  await d.travel('重做',split.depth+1,split.after);await d.cold('L062');d.finish('L062');
}
export async function qrLayoutColumn(c){
  const d=await scenario(c,'layout-column',book);
  await d.choose(4,10);
  const {after}=await d.edit('columns',()=>d.action('layout','分栏','两栏','two'));
  const p=await d.choose(4,10);
  const result=await d.edit('break',()=>d.action('layout','分隔符','从新栏开始','column'));
  const current=result.after.blocks[4],parts=await d.pieces(current);
  assert.equal(after.sections[0].pageLayout.columns.count,2);
  assert.deepEqual(fingerprint(result.after).sections,fingerprint(after).sections);
  assert.deepEqual(parts.map(x=>x.text),[p.text.slice(0,10),p.text.slice(10)]);
  assert.equal(parts[0].n,parts[1].n);assert.equal(parts[1].hard,'column');
  assert.equal(parts[1].atColumnStart,true);assert.ok(parts[1].x>parts[0].x+parts[0].width-2);
  d.note('positions',{parts,layout:after.sections[0].pageLayout});
  const cold=await d.cold('L063');assert.equal((await d.pieces(cold.w.blocks[4]))[1].hard,'column');d.finish('L063');
}
export async function qrLayoutLine(c){
  const d=await scenario(c,'layout-line',book),p=await d.choose(8,4);assert.ok(p.numberingId);
  const list=o=>[o.styleId,o.numberingId,o.paragraphFormat?.spaceBefore??0,o.paragraphFormat?.spaceAfter??0];
  const enter=await d.edit('enter',()=>d.press('Enter','Enter',13)),created=enter.after.blocks.slice(8,10);
  assert.equal(enter.after.blocks.length,d.original.blocks.length+1);
  assert.deepEqual(created.map(list),[list(p),list(p)]);assert.notEqual(created[1].id,p.id);
  await d.travel('撤销',enter.depth,d.original);await d.choose(8,4);
  const split=await d.edit('line',()=>d.action('layout','分隔符','换行符','line'));
  const current=split.after.blocks[8];assert.equal(split.after.blocks.length,d.original.blocks.length);
  assert.equal(current.id,p.id);assert.deepEqual(list(current),list(p));
  assert.equal(current.text,p.text.slice(0,4)+'\n'+p.text.slice(4));
  assert.ok(current.runs.some(r=>r.break));assert.ok(list(current)[3]>0);
  d.note('numbering',{before:list(p),after:list(current),enter:created.map(list),runs:current.runs.map(r=>[r.text,r.break?.kind])});
  const cold=await d.cold('L064');assert.deepEqual(list(cold.w.blocks[8]),list(p));d.finish('L064');
}
export async function qrLayoutNext(c){
  const d=await scenario(c,'layout-next',book),old=d.original.sections[0];
  const result=await sectionAt(c,d,'nextPage',4,undefined,'next','layout');
  const [first,second]=result.after.sections;
  assert.equal(result.old.n,2);assert.equal(result.frame.n,3);
  assert.deepEqual(first.pageLayout.margins,old.pageLayout.margins);
  const parts=s=>s.headers.map(x=>[x.type,x.partPath,x.inherited===true]);
  assert.deepEqual(parts(first),parts(old));
  const foot=s=>s.footers.map(x=>[x.type,x.partPath]);
  assert.ok(foot(old).length);assert.deepEqual(foot(first),foot(old));assert.deepEqual(foot(second),foot(old));
  d.note('origins',{before:[parts(old),foot(old)],current:[parts(first),foot(first)],after:[parts(second),foot(second)]});
  await d.cold('L065');d.finish('L065');
}
export async function qrLayoutContinuous(c){
  const d=await scenario(c,'layout-continuous',book),result=await sectionAt(c,d,'continuous',4,undefined,'same','layout');
  const p=result.left,prior=await d.pieces(p);
  assert.equal(result.frame.n,result.old.n);await d.choose(5,3);
  const current=await d.edit('columns',()=>d.action('layout','分栏','两栏','two'));
  assert.equal(current.after.sections[1].pageLayout.columns.count,2);
  assert.deepEqual(current.after.sections[0].pageLayout,result.after.sections[0].pageLayout);
  const now=await d.pieces(current.after.blocks[4]);assert.deepEqual(now,prior);
  d.note('front',{prior,now,columns:current.after.sections.map(s=>s.pageLayout.columns)});
  await d.cold('L066');d.finish('L066');
}
async function printParity(c,even){
  const id=even?'L067':'L068',d=await scenario(c,'layout-'+id,book);
  const insert=async(index,tag)=>{
    const result=await sectionAt(c,d,even?'evenPage':'oddPage',index,10,tag,'layout');
    const shouldPad=(result.old.n%2===0)===even,first=result.frame.n;
    const printed=await preview(c,d,id+'-'+tag,shouldPad?first-1:first);
    assert.equal(printed[first-1].n,first);assert.equal(printed[first-1].empty,false);
    assert.deepEqual(printed.map(p=>p.n),result.paper.map(p=>p.n));
    if(shouldPad){assert.equal(printed[first-2].empty,true);assert.ok(result.paper[first-2].blank)}
    else assert.equal(first,result.old.n+1);
    assert.ok(printed.every(p=>!p.mark));
    const visible=printed.filter(p=>!p.empty);
    assert.ok(visible.every(p=>p.label===String(p.n)));
    assert.ok(visible.some(p=>p.footer));
    assert.equal(printed[first-1].footer,result.paper[first-1].footer);
    return result;
  };
  const first=await insert(even?13:4,'natural');
  await d.travel('撤销',first.depth,d.original);
  const restored=await d.pageState();assert.deepEqual(restored,d.initial);d.note('undo-pages',{restored});
  const second=await insert(even?4:13,'padded');
  assert.notEqual(first.old.n,second.old.n);
  await d.cold(id);d.finish(id);
}
export const qrLayoutEven=c=>printParity(c,true);
export const qrLayoutOdd=c=>printParity(c,false);

export const layoutHeaders=['docx-69-tidal-intake-headers.docx'];
export async function qrLayoutOrigins(c){
  const d=await scenario(c,'layout-headers',layoutHeaders[0]),old=d.original.sections[0];
  const result=await sectionAt(c,d,'nextPage',1,undefined,'linked','layout');
  const [first,second]=result.after.sections;
  assert.equal(result.old.n,2);assert.equal(result.frame.n,3);
  const parts=s=>s.headers.map(x=>[x.type,x.partPath]).sort();
  assert.equal(parts(old).length,3);
  assert.deepEqual(first.pageLayout.margins,old.pageLayout.margins);
  assert.deepEqual(parts(first),parts(old));assert.deepEqual(parts(second),parts(old));
  d.note('origins',{before:parts(old),current:parts(first),after:parts(second)});
  const cold=await d.cold('L065');assert.deepEqual(parts(cold.w.sections[0]),parts(old));
  d.finish('L065');
}
