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
import {createHash} from 'node:crypto';
import {readFileSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {strFromU8,strToU8,unzipSync,zipSync} from 'fflate';
import {layoutRibbonScenario} from './check-docx-ribbon-breaks-desktop.mjs';

export const book=['docx-01-operations-handbook.docx'];
const clean=o=>JSON.parse(JSON.stringify(o)),main='word/document.xml';
const read=(c,fn,...args)=>c.evaluate('('+fn+')('+args.map(a=>JSON.stringify(a)).join(',')+')');
const sha=v=>createHash('sha256').update(v).digest('hex');
const title=p=>p.text.replace(/\s+/gu,' ').trim();
const para=p=>'.document-body .office-page p[data-paragraph="'+p.id+'"]';
const rows=(w,t)=>t.paragraphIds.map(id=>w.blocks.find(p=>p.id===id)).filter(p=>p.text?.trim());
const project=w=>clean({
  sections:w.sections.map(s=>s.pageLayout),
  blocks:w.blocks.map(p=>[p.type,p.text,p.styleId,p.outlineLevel,p.paragraphFormat?.pageBreakBefore,p.paragraphFormat?.tabStops]),
  tables:[...(w.contentsTables??[]),...(w.manualContents??[])].map(t=>[t.manual,t.page,t.instruction,t.leader,t.alignRight,t.paragraphIds.length]),
});
function prepare(bytes){
  const parts=unzipSync(bytes);
  const levels=new Map([[5,[2,'第二级观测记录']],[6,[3,'第三级潮汐表']],[8,[0,'同名测点']],[9,[0,'同名测点']]]);
  let i=-1;
  parts[main]=strToU8(strFromU8(parts[main]).replace(/<w:p(?: |>).*?<\/w:p>/gu,original=>{
    const next=levels.get(++i);if(!next)return original;
    const [level,text]=next;
    return '<w:p>'+(level?'<w:pPr><w:outlineLvl w:val="'+(level-1)+'"/></w:pPr>':'')+'<w:r><w:t>'+text+'</w:t></w:r></w:p>';
  }));
  return Buffer.from(zipSync(parts,{level:2,mtime:new Date(2026,0,1)}));
}
async function scene(c,key){
  let input;
  const d=await layoutRibbonScenario(c,key,book[0],project,path=>{
    input=prepare(readFileSync(path));writeFileSync(path,input);
    writeFileSync(join(c.savedChecklistSamples,key+'-input.docx'),input);
  });
  const save=async(tag,more=false)=>{
    const cold=await d.cold(tag,more),bytes=readFileSync(join(c.project,book[0])),file=key+'-'+tag+'.docx';
    writeFileSync(join(c.savedChecklistSamples,file),bytes);
    d.note(tag+'-file',{file,input:sha(input),hash:sha(bytes)});
    return cold.w;
  };
  const gallery=(page,title,tag)=>d.action(page?'layout':'reference',page?'目录页':'目录',title,tag);
  const insert=(page,depth,tag)=>d.edit(tag,()=>gallery(page,depth+' 级目录',tag));
  const select=async(p,at=1)=>{
    await d.select(para(p),para(p),at,at);await d.idle();
    assert.equal((await d.focused()).point.id,p.id);
  };
  const inspect=async(tag,w,t,depth,{pages=true,leader='dot'}={})=>{
    const all=rows(w,t),headings=w.blocks.filter(p=>p.type==='paragraph'&&p.outlineLevel<depth&&p.text?.trim());
    const geometry=await read(c,ids=>ids.map(id=>{
      const el=document.querySelector('.document-body .office-page p[data-paragraph="'+id+'"]');
      const item=el.querySelector('[data-word-bookmark-ref]'),box=el.closest('.office-page').getBoundingClientRect(),b=(item??el).getBoundingClientRect();
      const last=el.querySelectorAll('.word-run:not(:empty)');
      const number=last[last.length-1]?.getBoundingClientRect();
      return {id,pad:number&&el.getBoundingClientRect().right-number.right,page:Number(el.closest('.office-page').dataset.documentPage),anchor:item?.dataset.wordBookmarkRef,left:b.left-box.left,right:b.right-box.left};
    }),all.map(p=>p.id));
    d.note(tag+'-rows',{table:t,geometry,rows:all.map(b=>({text:b.text,style:b.styleId,tabs:b.paragraphFormat.tabStops})),
      headings:headings.map(h=>[h.id,h.text,h.outlineLevel])});
    assert.equal(all.length,headings.length);assert.ok(all.length);
    for(const [i,row] of all.entries()){
      const target=headings[i],mark=w.bookmarks.find(b=>b.name===geometry[i].anchor);
      const page=String((await d.pieces(target))[0].n);
      assert.equal(mark?.startParagraphId,target.id);
      assert.equal(row.styleId,'TOC'+(target.outlineLevel+1));
      assert.equal(row.text,title(target)+(pages?'\t'+page:''));
      if(pages){
        assert.ok(Math.abs(geometry[i].pad)<=2,JSON.stringify(geometry[i]));const tab=row.paragraphFormat.tabStops.at(-1);
        assert.equal(tab.alignment,'right');assert.equal(tab.leader,leader);
      }
      const parent=headings.findIndex(h=>h.outlineLevel===target.outlineLevel-1);
      if(parent>=0)assert.ok(geometry[i].left>geometry[parent].left);
    }
    return geometry;
  };
  return {...d,save,gallery,insert,selectRow:select,inspect};
}
async function manual(c,page){
  const id=page?'L072':'L078',d=await scene(c,'contents-'+id);
  await d.choose(4,3);
  const {after}=await d.edit('insert',()=>d.gallery(page,'手动目录','manual'));
  const t=after.manualContents[0],entries=rows(after,t);
  assert.equal(t.page,page);assert.equal(t.locked,false);
  assert.deepEqual(entries.map(p=>p.text),['标题 1\t1','标题 2\t2','标题 3\t3']);
  const remove=w=>w.blocks.filter(p=>!t.ownerParagraphIds.includes(p.id)).map(p=>[p.text,p.styleId]);
  assert.deepEqual(remove(after),remove(d.original));
  for(const rank of page?[1,2,3]:[2]){
    const p=entries[rank-1],tag='line-'+rank,replace='自填目录第'+rank+'行';
    await d.clickGlyph(para(p),2);await d.idle();
    const selected=await c.evaluate('getSelection().toString()');
    d.note(tag+'-selection',{selected,point:await d.focused()});
    assert.equal(selected,'标题 '+rank);
    await c.shot(id+'-'+tag+'-selected');
    const {after:w}=await d.edit(tag,()=>d.typing(replace));
    const item=rows(w,w.manualContents[0])[rank-1];
    assert.equal(item.text,replace+'\t'+rank);
    assert.equal(item.paragraphFormat.tabStops[0].alignment,'right');
    if(page){
      const index=item.text.length-1;
      await d.select(para(item),para(item),index,index+1);await d.idle();
      const {after:f}=await d.edit(tag+'-page',()=>d.typing(String(rank+10)));
      assert.equal(rows(f,f.manualContents[0])[rank-1].text,replace+'\t'+(rank+10));
    }
  }
  await d.choose(4,2);const cold=await d.save(id);
  assert.deepEqual(remove(cold),remove(d.original));assert.equal(cold.manualContents[0].page,page);
  d.finish(id);
}
export const manualPage=c=>manual(c,true);
export const manualInline=c=>manual(c,false);

async function pagePreset(c,depth){
  const id='L0'+(68+depth),d=await scene(c,'contents-'+id);
  const anchor=await d.choose(4,5);assert.equal((await d.pieces(anchor))[0].n,2);
  const {after,paper}=await d.insert(true,depth,'insert');
  const t=after.contentsTables[0];assert.equal(t.page,true);
  const geom=await d.inspect(id,after,t,depth);
  const title=after.blocks[5],tail=after.blocks.find(p=>p.id===t.ownerParagraphIds.at(-1));
  assert.equal(title.text,'目录');assert.ok(title.paragraphFormat.pageBreakBefore);assert.ok(tail.paragraphFormat.pageBreakBefore);
  assert.equal((await d.pieces(title))[0].n,3);assert.ok(geom.every(g=>g.page===3));
  const next=after.blocks.find(p=>p.id===d.original.blocks[5].id);
  const later=(await d.pieces(next))[0];assert.equal(later.n,4);
  assert.ok(paper.length>d.initial.length);
  assert.deepEqual(after.blocks.filter(p=>!t.ownerParagraphIds.includes(p.id)).map(p=>p.text),d.original.blocks.map(p=>p.text));
  const cold=await d.save(id),table=cold.contentsTables[0];
  await d.inspect('cold',cold,table,depth);
  if(depth===3){
    const source=rows(cold,table).find(p=>p.styleId==='TOC3');
    const expected=cold.blocks.find(p=>p.outlineLevel===2);
    const point=()=>read(c,s=>{
      const p=document.querySelector(s),rect=p.getBoundingClientRect();
      return {top:rect.top,page:+p.closest('.office-page').dataset.documentPage,inView:rect.top>=0&&rect.bottom<innerHeight/2};
    },para(expected));
    await read(c,s=>document.querySelector(s).scrollIntoView({behavior:'instant',block:'center'}),para(source));
    await d.idle();
    assert.equal((await point()).inView,false);
    await d.click(para(source)+' a[data-word-bookmark-ref]');
    await c.until(async()=>(await point()).inView,'selected contents link navigates to heading');
    const target=await point();
    assert.equal(target.page,4);d.note('linked-heading',{target,heading:expected.text,id:expected.id});
    await c.shot(id+'-link');
  }
  d.finish(id);
}
export const onePage=c=>pagePreset(c,1);
export const twoPage=c=>pagePreset(c,2);
export const threePage=c=>pagePreset(c,3);

async function refresh(c,d,table,tag){
  await d.tab('reference');await d.button('更新目录');
  const pop='.form-popover ';
  await d.observe(pop+'[aria-label="更新范围"]');
  await c.valueOf(pop+'[aria-label="目录"]',table.id);await c.valueOf(pop+'[aria-label="更新范围"]','all');
  await c.shot(tag+'-update');
  return d.edit(tag,()=>d.click(pop+'button[type=submit]'));
}
async function inlinePreset(c,depth){
  const id='L0'+(74+depth),d=await scene(c,'contents-'+id),p=await d.choose(4,0);
  const {after}=await d.insert(false,depth,'insert'),t=after.contentsTables[0],items=rows(after,t);
  assert.equal(t.page,false);assert.equal(after.blocks[4].id,items[0].id);
  assert.equal(after.blocks[4+t.paragraphIds.length].id,p.id);
  const first=await d.inspect(id,after,t,depth);
  assert.equal(first[0].page,2);assert.ok(!after.blocks.some(p=>p.text==='目录'));
  const raw=await read(c,ids=>ids.map(id=>{
    const p=document.querySelector('.document-body .office-page p[data-paragraph="'+id+'"]');
    const box=p.closest('.office-page').getBoundingClientRect();
    const ranges=[...p.querySelectorAll('.word-run')].map(e=>[e.textContent,e.getBoundingClientRect().right-box.left,e.className]);
    return [ranges,p.getBoundingClientRect().right-box.left];
  }),items.map(p=>p.id));
  d.note('page-positions',{raw});
  for(const level of depth===2?[1,2]:[depth]){
    const before=await d.word(),index=before.blocks.findIndex(b=>b.outlineLevel===level-1);
    const head=await d.choose(index,1);await d.edit('rename-'+level,()=>d.typing('变更'));
    assert.notEqual((await d.word()).blocks[index].text,head.text);
  }
  const result=await refresh(c,d,t,'all'),final=result.after,updated=final.contentsTables[0];
  assert.equal(updated.id,t.id);
  assert.equal(rows(final,updated).filter(p=>p.text.includes('变更')).length,depth===2?2:1);
  await d.inspect('after-update',final,updated,depth);
  const cold=await d.save(id);await d.inspect('cold',cold,cold.contentsTables[0],depth);d.finish(id);
}
export const oneInline=c=>inlinePreset(c,1);
export const twoInline=c=>inlinePreset(c,2);
export const threeInline=c=>inlinePreset(c,3);

async function remove(c,page){
  const id=page?'L074':'L080',d=await scene(c,'contents-'+id);
  if(!page){
    await d.choose(4,0);await d.insert(false,1,'initial');
  }
  const prior=await d.pageState(),w=await d.word(),anchor=w.blocks.findIndex(p=>p.id===d.original.blocks[page?4:13].id);
  await d.choose(anchor,2);
  const {after,paper}=await d.insert(page,3,'add');
  const t=after.contentsTables.at(-1),first=rows(after,t)[0];
  assert.equal(after.contentsTables.length,page?1:2);
  await d.selectRow(first);
  const removed=await d.edit('delete',()=>d.gallery(page,'删除目录','remove'));
  const original=project(w);
  assert.deepEqual(project(removed.after),original);
  assert.deepEqual(removed.paper,prior);
  await d.travel('撤销',removed.depth,removed.before);
  assert.deepEqual(await d.pageState(),paper);
  const restored=await d.word();assert.equal(restored.contentsTables.at(-1).id,t.id);
  await d.selectRow(rows(restored,t)[0]);await d.tab('reference');await d.button('更新目录');
  await d.observe('.form-popover [aria-label="目录"]');
  const selected=await c.evaluate('document.querySelector(\'.form-popover [aria-label="目录"]\').value');
  assert.equal(selected,t.id);d.note('restored-updater',{selected});
  await c.shot(id+'-restored');await d.press('Escape','Escape',27);await d.idle();
  await d.travel('重做',removed.depth+1,removed.after);
  const cold=await d.save(id);assert.deepEqual(project(cold),original);
  d.finish(id);
}
export const removePage=c=>remove(c,true);
export const removeInline=c=>remove(c,false);

const form='dialog.word-settings[open]';
async function custom(c,d,tag,page,depth,{leader='dot',pages=true,cancel=false,restore=false}={}){
  const old=await d.word(),state=await d.status();
  await d.gallery(page,'自定义目录',tag);await d.observe(form+' [name=depth]');
  const inspect=()=>read(c,s=>{
    const f=document.querySelector(s);
    const control=k=>f.querySelector('[name="'+k+'"]');
    const entries=[...f.querySelectorAll('.word-contents-preview > div')].map(row=>[row.firstElementChild.textContent,row.style.paddingInlineStart,
      row.querySelector('i')?.style.borderBottomStyle??'',row.lastElementChild===row.firstElementChild?'':row.lastElementChild.textContent]);
    return {depth:+control('depth').value,leader:control('leader').value,pages:control('pages').checked,entries};
  },form);
  const prior=await inspect();
  if(restore){assert.equal(prior.depth,depth);assert.equal(prior.pages,pages)}
  else {
    await d.fill('depth',String(depth));
    if(pages)await d.fill('leader',leader);
    if(prior.pages!==pages)await d.fill('pages',pages);
  }
  await d.idle();const preview=await inspect();
  d.note(tag+'-preview',{prior,preview});await c.shot(tag+'-preview');
  assert.equal(preview.depth,depth);assert.equal(preview.pages,pages);
  const titles=old.blocks.filter(p=>p.type==='paragraph'&&p.outlineLevel<depth&&p.text?.trim()).map(title);
  assert.deepEqual(preview.entries.map(e=>e[0]),titles);
  for(const row of preview.entries) {
    if(pages&&leader==='hyphen')assert.equal(row[2],'dashed');
    if(!pages)assert.deepEqual(row.slice(2),['','']);
  }
  if(cancel){
    await d.click(form+' button[aria-label="取消"]');await d.idle();
    assert.equal((await d.status()).revision,state.revision);assert.deepEqual(project(await d.word()),project(old));return;
  }
  return d.edit(tag,d.submit);
}
export async function customPage(c){
  const d=await scene(c,'contents-L073');
  await d.choose(4,2);
  await custom(c,d,'cancel',true,2,{leader:'hyphen',cancel:true});
  await d.choose(4,2);
  const inline=await custom(c,d,'reference',false,2,{leader:'hyphen'}),it=inline.after.contentsTables[0];
  const normal=await d.inspect('reference',inline.after,it,2,{leader:'hyphen'});
  assert.equal(normal[0].page,2);assert.equal(it.page,false);
  await d.travel('撤销',inline.depth,inline.before);await d.choose(4,2);
  const result=await custom(c,d,'independent',true,2,{leader:'hyphen'}),table=result.after.contentsTables[0];
  const outside=await d.inspect('separate',result.after,table,2,{leader:'hyphen'});
  assert.equal(outside[0].page,3);assert.equal(table.page,true);
  const cold=await d.save('L073');await d.inspect('cold',cold,cold.contentsTables[0],2,{leader:'hyphen'});d.finish('L073');
}
export async function customInline(c){
  const d=await scene(c,'contents-L079');await d.choose(4,0);
  const initial=await custom(c,d,'two',false,2,{pages:false});
  const table=initial.after.contentsTables[0];await d.inspect('two',initial.after,table,2,{pages:false});
  const old=initial.after.blocks.filter(b=>!table.ownerParagraphIds.includes(b.id)).map(b=>[b.text,b.styleId]);
  const w=await d.save('L079-two',true);
  await d.selectRow(rows(w,w.contentsTables[0])[0]);
  await custom(c,d,'opened',false,2,{pages:false,cancel:true,restore:true});
  await d.selectRow(rows(w,w.contentsTables[0])[0]);
  const change=await custom(c,d,'three',false,3,{pages:false}),current=change.after.contentsTables[0];
  assert.equal(change.after.contentsTables.length,1);assert.equal(current.id,table.id);
  assert.deepEqual(change.after.blocks.filter(b=>!current.ownerParagraphIds.includes(b.id)).map(b=>[b.text,b.styleId]),old);
  await d.inspect('three',change.after,current,3,{pages:false});
  const cold=await d.save('L079-three',true);
  await d.selectRow(rows(cold,cold.contentsTables[0])[0]);
  await custom(c,d,'final',false,3,{pages:false,cancel:true,restore:true});d.finish('L079');
}

async function level(c,d,index,n,tag,expect,to){
  const before=await d.word(),current=before.blocks[index];
  if(to===undefined)await d.choose(index,1);
  else {
    await d.choose(index,1);
    await d.select(para(current),para(before.blocks[to]),1,2);await d.idle();
  }
  const caption=k=>k?'第 '+k+' 级':'不收录';
  await d.open('reference','目录级别',tag);
  const selected=await c.evaluate('Array.from(document.querySelectorAll(".menu[role=menu] [aria-checked=true]"),n=>n.ariaLabel)');
  assert.deepEqual(selected,[caption(expect)]);d.note(tag+'-checked',{selected});
  if(n===null){await d.press('Escape','Escape',27);await d.idle();return}
  const {after}=await d.edit(tag,()=>d.click('.menu[role=menu] button[aria-label="'+caption(n)+'"]'));
  const from=index,last=to??index;
  assert.deepEqual(after.blocks.map(p=>p.text),before.blocks.map(p=>p.text));
  const levels=w=>w.blocks.map(p=>p.outlineLevel??9);
  assert.deepEqual(levels(after),levels(before).map((v,i)=>i>=from&&i<=last?(n?n-1:9):v));
  return after;
}
async function high(c,n){
  const tag='L0'+(80+n),d=await scene(c,'contents-'+tag);
  const index=n===6?9:7,heading=d.original.blocks[index];
  const marked=await level(c,d,index,n,'mark',0,n===5?8:undefined);
  if(n===4||n===9){
    await d.choose(4,2);
    const low=await custom(c,d,'lower',false,n-1),table=low.after.contentsTables[0];
    await d.inspect('lower',low.after,table,n-1);
    assert.ok(!rows(low.after,table).some(p=>p.text.startsWith(title(heading)+'\t')));
    await d.travel('撤销',low.depth,low.before);
  }
  await d.choose(4,2);
  const full=await custom(c,d,'full',false,n),t=full.after.contentsTables[0];
  const result=await d.inspect('full',full.after,t,n);
  const hits=rows(full.after,t).filter(p=>p.styleId==='TOC'+n);
  assert.equal(hits.length,n===5?2:1);assert.ok(hits[0].text.startsWith(title(heading)+'\t'));
  if(n===6){
    assert.equal(marked.blocks[8].text,marked.blocks[9].text);
    assert.equal(rows(full.after,t).filter(p=>p.text.startsWith('同名测点\t')).length,1);
  }
  if(n===7){
    const destination=d.original.blocks[13];
    await d.choose(full.after.blocks.findIndex(p=>p.id===heading.id),1);
    await d.tab('reference');await d.button('移动引用源');await d.observe(form+' [name=destination]');
    await d.fill('operation','after');await d.fill('destination',destination.id);
    const {after:changed}=await d.edit('move',d.submit);
    assert.equal(changed.blocks[changed.blocks.findIndex(p=>p.id===destination.id)+1].id,heading.id);
    const {after:updated}=await refresh(c,d,t,'moved');
    await d.inspect('moved',updated,updated.contentsTables[0],n);
    assert.notEqual(rows(updated,updated.contentsTables[0]).find(p=>p.styleId==='TOC7').text,hits[0].text);
  }
  if(n===8){
    const i=full.after.blocks.findIndex(p=>p.id===heading.id);
    await level(c,d,i,7,'promote',8);const {after:updated}=await refresh(c,d,t,'promoted'),current=updated.contentsTables[0];
    const geometry=await d.inspect('promoted',updated,current,n);
    const pos=rows(full.after,t).findIndex(p=>p.styleId==='TOC8');
    assert.equal(geometry.length,result.length);assert.ok(geometry[pos].left<result[pos].left);
    assert.equal(rows(updated,current).filter(p=>p.text.startsWith(title(heading)+'\t')).length,1);
  }
  const cold=await d.save(tag,true),current=cold.contentsTables[0];
  await d.inspect('cold',cold,current,n);
  await level(c,d,cold.blocks.findIndex(p=>p.id===heading.id),null,'reopen',n===8?7:n);d.finish(tag);
}
export const fourth=c=>high(c,4);
export const fifth=c=>high(c,5);
export const sixth=c=>high(c,6);
export const seventh=c=>high(c,7);
export const eighth=c=>high(c,8);
export const ninth=c=>high(c,9);

async function shallow(c,n){
  const tag=n?'L0'+(80+n):'L090',d=await scene(c,'contents-'+tag);
  const depths=n>=2?[n-1,n]:[1];
  const heading=d.original.blocks[n===3?5:n===2?4:7];
  const find=w=>w.blocks.findIndex(p=>p.id===heading.id);
  const matches=(w,t)=>rows(w,t).filter(p=>p.text.startsWith(title(heading)+'\t'));
  const get=(w,t)=>w.contentsTables.find(a=>a.id===t.id);
  const tables=[];
  for(const depth of depths){
    const w=await d.word(),i=w.blocks.findIndex(b=>b.id===d.original.blocks[depth===n?13:10].id);
    await d.choose(i,1);const {after}=await d.insert(false,depth,'before-'+depth);
    const table=after.contentsTables.find(a=>!tables.some(t=>a.id===t.id));
    tables.push(table);await d.inspect('before-'+depth,after,table,depth);
    assert.equal(matches(after,table).length,n===3?1:0);
  }
  const latest=await d.word();
  if(n===2){
    const i=find(latest)-1;assert.equal(latest.blocks[i].outlineLevel,0);
    await d.choose(i,1);await d.edit('retitle',()=>d.typing('修订'));
  }
  if(n===0)await level(c,d,find(latest),null,'default',0);
  const first=await level(c,d,find(latest),n||1,'mark',n===3?2:0);
  assert.equal(find(first),find(latest));
  for(const [i,depth] of depths.entries()){
    const {after:w}=await refresh(c,d,tables[i],'refresh-'+depth),table=get(w,tables[i]);
    await d.inspect('refresh-'+depth,w,table,depth);
    assert.equal(matches(w,table).length,depth<(n||1)?0:1);
    if(n===2&&depth===2)assert.equal(rows(w,table)[1].text,matches(w,table)[0].text);
  }
  if(n===0){
    const w=await d.word(),body=await level(c,d,find(w),0,'unmark',1);
    assert.equal(body.blocks[find(w)].text,heading.text);
    const {after}=await refresh(c,d,tables[0],'removed');
    await d.inspect('removed',after,get(after,tables[0]),1);
    assert.equal(matches(after,get(after,tables[0])).length,0);
  }
  const cold=await d.save(tag,true);
  for(const [i,depth] of depths.entries()){
    const table=get(cold,tables[i]);await d.inspect('cold-'+depth,cold,table,depth);
    assert.equal(matches(cold,table).length,n&&depth===n?1:0);
  }
  assert.equal(cold.blocks[find(cold)].text,heading.text);
  await level(c,d,find(cold),null,'reopen',n);d.finish(tag);
}
export const levelOne=c=>shallow(c,1);
export const levelTwo=c=>shallow(c,2);
export const levelThree=c=>shallow(c,3);
export const levelBody=c=>shallow(c,0);
