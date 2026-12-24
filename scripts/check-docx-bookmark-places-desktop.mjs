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
import {book,session} from './check-docx-shape-drawing-desktop.mjs';

export {book};
export const reference=['docx-49-reference-handbook.docx'];
const popup='.form-popover form ',list=popup+'select.word-bookmark-list';
const field=popup+'input[aria-label="书签名"]',ok=popup+'button[type=submit]';
const dialog='dialog.word-link-dialog[open] ',choices=dialog+'select';
const paper=id=>'.document-body .office-page p[data-paragraph="'+id+'"]';
const active='.document-ribbon:not([hidden]) ';
const action=(root,label)=>root+'button[aria-label="'+label+'"]';

export async function checkBookmarkPlaces(c){
  const key=process.env.MOKREW_DOCX_SCENARIO,links=key==='referencePlaces';
  const {t,d,note,history,wait}=await session(c,key,links?reference[0]:book[0]);
  await c.resize(1770,990);
  const ps=(await t.read({scope:'body',limit:15})).items;
  const readP=id=>t.read({scope:'paragraph',id});
  const state=async()=>{
    const bookmarks=(await t.read({scope:'bookmarks',limit:90})).items;
    const fields=(await t.read({scope:'fields',limit:90})).items.map(f=>[f.id,f.instruction,f.result]);
    const paragraphs=[];
    for(const n of [0,1,3,4,5,7]){
      const {text,runs}=await readP(ps[n].id);
      paragraphs.push({n,text,links:runs.filter(r=>r.href).map(r=>[r.text,r.href])});
    }
    return {bookmarks,fields,paragraphs};
  };
  let current=await state(),depth=(await d.status()).cursor;
  const initial=current;note('initial',current);
  const edit=async(label,run)=>{
    await run();await wait(depth+1);await d.idle();
    const next=await state();note(label,next);assert.notDeepEqual(current,next);
    assert.deepEqual(next.paragraphs.map(p=>p.text),initial.paragraphs.map(p=>p.text));
    await c.shot(label);await history('撤销',depth);assert.deepEqual(await state(),current);
    await history('重做',++depth);assert.deepEqual(await state(),next);current=next;
  };
  const show=async(n,from=1,to=from,caption='书签')=>{
    const p=paper(ps[n].id);await d.observe(p);
    await d.node(p,'n.scrollIntoView({block:"center",behavior:"instant"})');await d.idle();
    await d.clickGlyph(p,1);await d.select(p,p,from,to,true);await d.idle();
    const tab=active+'[data-office-tab=insert]';
    if(!await d.node(tab,'n.ariaSelected==="true"'))await d.click(tab);
    await d.idle();
    note('selection',{n,from,to,caption,selection:await c.evaluate('getSelection().toString()')});
    await d.tool(caption);
    await d.observe(caption==='书签'?field:dialog.trim());
  };
  const choose=async name=>{await d.observe(list);await c.valueOf(list,name);await d.idle();assert.equal(await d.node(list,'n.value'),name)};
  const locate=async(mark,label)=>{
    const {startParagraphId:id,startOffset:a,endOffset:b,endParagraphId:end}=mark;
    const expected=id===end?(await readP(id)).text.slice(a,b):undefined;
    const selected=()=>c.evaluate(`(()=>{
      const s=getSelection(),at=(node,off)=>{
        const root=node?.parentElement.closest('[data-paragraph]');
        if(!root)return;
        const r=document.createRange();r.selectNodeContents(root);r.setEnd(node,off);
        return [root.dataset.paragraph,r.toString().length];
      };
      return {text:s.toString(),from:at(s.anchorNode,s.anchorOffset),to:at(s.focusNode,s.focusOffset)};
    })()`);
    await d.idle();note(label+'-selection',{mark,current:await selected()});
    const observed=await c.until(async()=>{
      const target=await selected();
      return target.from?.[0]===id&&target.to?.[0]===end&&target;
    },label+' '+id);
    assert.deepEqual(observed.from,[id,a]);assert.deepEqual(observed.to,[end,b]);
    if(expected)assert.equal(observed.text,expected);
    note(label,observed);await c.shot(label);
  };
  const route=async(label,mark,editing)=>{
    const selector='a[data-word-bookmark-ref="'+mark.name+'"]';await d.observe(selector);
    await d.node(selector,'n.scrollIntoView({block:"center",behavior:"instant"})');await d.idle();
    const point=await c.mousePoint(selector);
    for(const type of ['mousePressed','mouseReleased'])await c.call('Input.dispatchMouseEvent',
      {type,...point,button:'left',buttons:type==='mousePressed'?1:0,clickCount:1,modifiers:editing?(process.platform==='darwin'?4:2):0});
    await locate(mark,label);
  };
  const found=name=>current.bookmarks.find(mark=>mark.name===name);
  const add=async(n,a,b,name)=>{
    await show(n,a,b);await c.valueOf(field,name);await d.observe(ok+':enabled');await c.shot('new-'+name);
    await edit('added-'+name,()=>d.click(ok));
    const mark=found(name);
    assert.deepEqual([mark.startParagraphId,mark.endParagraphId,mark.startOffset,mark.endOffset],[ps[n].id,ps[n].id,a,b]);
  };
  if(!links){
    await add(4,6,30,'Alpha');await add(1,0,22,'Zulu');
    await show(1);await choose('Zulu');
    const get=()=>d.node(list,'({names:Array.from(n.options,o=>o.value),selected:n.value})');
    const byPosition=await get();assert.deepEqual(byPosition,{names:['Zulu','Alpha'],selected:'Zulu'});
    await c.valueOf(popup+'select[aria-label="排序方式"]','name');
    const byName=await get();assert.deepEqual(byName,{names:['Alpha','Zulu'],selected:'Zulu'});
    await c.valueOf(field,'zULu');assert.ok(await d.node(ok,'n.disabled'));
    const duplicate=await d.node(popup+'[role=alert]','n.textContent');assert.match(duplicate,/同名/u);
    note('list',{byPosition,byName,duplicate});await c.shot('name-sort');await wait(depth);
    await d.click(action(popup,'定位'));await locate(found('Zulu'),'located');
    await show(4);await choose('Alpha');await d.click(action(popup,'删除书签'));
    const remove='.menu [role=menuitem][aria-label^="确认删除，受影响的引用域"]';
    await d.observe(remove);await c.shot('delete-confirmation');await wait(depth);
    await edit('removed',()=>d.click(remove));assert.ok(!found('Alpha'));
  }else{
    const link=async(n,from,to,group,name,tag)=>{
      await show(n,from,to,'链接');await d.click(action(dialog,'本文档中的位置'));await d.observe(choices);
      const submit=dialog+'button[type=submit]';
      assert.equal(await d.node(submit,'n.disabled'),true);
      const options=await d.node(choices,'Array.from(n.options,o=>({group:o.parentElement.label,name:o.text,value:o.value}))');
      const item=options.find(o=>o.group===group&&o.name===name);assert.ok(item);
      await c.valueOf(choices,item.value);await d.observe(submit+':enabled');
      note(tag+'-choices',{options,item});await c.shot(tag+'-choices');
      await edit('link-'+tag,()=>d.click(submit));
      const p=current.paragraphs.find(p=>p.n===n);
      assert.equal(p.links.length,1);assert.equal(p.links[0][0],p.text.slice(from,to));
      const mark=found(p.links[0][1].slice(1));assert.ok(mark);return mark;
    };
    const original=await link(1,4,10,'书签','PermitRange','bookmark');
    assert.equal(original.name,'PermitRange');await route('jump-bookmark',original,true);
    const heading=await link(0,6,17,'标题','Inspection route','heading');
    assert.equal(heading.startParagraphId,ps[7].id);assert.equal(heading.endOffset,'Inspection route'.length);
    await route('jump-heading',heading,true);
    await show(1);await choose(original.name);await d.click(action(popup,'重命名书签'));await d.observe(field);
    await c.valueOf(field,'NorthPermit');await d.observe(ok+':enabled');await c.shot('rename');
    await edit('renamed',()=>d.click(ok));assert.ok(!found(original.name));const renamed=found('NorthPermit');
    assert.equal(renamed.id,original.id);assert.deepEqual(current.paragraphs[1].links,[['permit','#NorthPermit']]);
    assert.ok(!current.fields.some(f=>f[1]?.includes('PermitRange')));
    await route('renamed-link',renamed,true);
  }
  await t.pages('live');await t.reopen();await t.pages('reopened');
  assert.deepEqual(await state(),current);await c.shot('reopened');
  if(links){
    await route('cold-bookmark',found('NorthPermit'),false);
    await route('cold-heading',current.bookmarks.find(b=>b.name.startsWith('_Ref')),false);
  }else{
    await d.click('button.document-mode[aria-label="编辑"]');await show(1);await choose('Zulu');
    await d.click(action(popup,'定位'));await locate(found('Zulu'),'cold-bookmark');
  }
  c.passed(links?'UI-T146':'UI-T148');
}

export const form=['docx-06-content-controls.docx'];
export const library=['docx-43-east-canal-shift-register.docx'];

export async function checkDocParts(c){
  const key=process.env.MOKREW_DOCX_SCENARIO,existing=key==='savedDocParts';
  const forms=key==='quickForms',general=forms||key==='quickText';
  const name=general?book[0]:existing?library[0]:form[0];
  const {t,d,note,wait,history}=await session(c,key,name);
  await c.resize(1790,976);
  const state=async()=>({
    body:(await t.read({scope:'body',limit:90})).items,
    controls:(await t.read({scope:'controls',limit:90})).items,
  });
  let current=await state(),depth=(await d.status()).cursor;
  const initial=current;note('initial',initial);
  const spot=initial.body.find((p,i)=>i>0&&p.type==='paragraph'&&p.length>6&&!p.parentContentControlId);
  const menu=title=>'.menu [role^=menuitem][aria-label="'+title+'"]';
  const list=()=>c.evaluate('Array.from(document.querySelectorAll(\'.menu [role^=menuitem]\'),n=>n.ariaLabel)');
  const show=async label=>{
    const target=paper(spot.id);await d.observe(target);await d.clickGlyph(target,2);await d.idle();
    const tab=active+'[data-office-tab=insert]';
    if(!await d.node(tab,'n.ariaSelected==="true"'))await d.click(tab);
    await d.tool('文档部件');await d.observe(menu('自动图文集'));
    const entries=await list();assert.deepEqual(entries,['日期','窗体','自动图文集','域…']);
    const submenu=menu(forms?'窗体':'自动图文集');
    if(general)await c.call('Input.dispatchMouseEvent',{type:'mouseMoved',...await c.mousePoint(submenu),buttons:0});
    else await d.click(submenu);
    await d.observe(menu(forms?'复核日期':'复核意见'));
    const library=(await list()).filter(item=>!entries.includes(item));
    note(label,{entries,library});
    assert.deepEqual(library,forms?['文本','复核日期','复选框']:['摘要','联系信息','复核意见',...(existing?['Gate release note']:[])]);
    await c.shot(label);
  };
  const edit=async(label,fn)=>{
    await fn();await wait(depth+1);await d.idle();
    const after=await state();note(label,after);await c.shot(label);
    await history('撤销',depth);assert.deepEqual(await state(),current);
    await history('重做',++depth);assert.deepEqual(await state(),after);current=after;
  };
  await show('catalog');
  await d.press('Escape','Escape',27);await d.idle();
  if(await d.node(menu('自动图文集'),'!!n'))await d.press('Escape','Escape',27);
  await wait(depth);assert.deepEqual(await state(),initial);
  await show('chosen');
  const at=initial.body.findIndex(p=>p.id===spot.id)+1;
  if(forms){
    await edit('inserted',()=>d.click(menu('文本')));
    const child=current.controls.find(ctrl=>ctrl.type==='plain-text'&&ctrl.title==='文本');
    assert.ok(child.showingPlaceholder);assert.equal(child.text,'请在此处输入文字');
    assert.equal(current.body[at].parentContentControlId,child.id);
    const input='.office-page [data-word-control-id="'+child.id+'"]';
    await d.observe(input);await d.clickGlyph(input,2);
    const value='北岸检查完成';
    await edit('filled',()=>d.typing(value));
    const filled=current.controls.find(ctrl=>ctrl.id===child.id);
    assert.equal(filled.text,value);assert.ok(!filled.showingPlaceholder);
    assert.deepEqual(current.body.filter((_,i)=>i!==at),initial.body);
    const back=paper(spot.id);await d.clickGlyph(back,2);await d.select(back,back,2,2);
    const pos=await d.cursor();assert.equal(pos.id,spot.id);assert.equal(pos.offset,2);
    await edit('outside',()=>d.typing('核'));
    assert.equal(current.body[at-1].preview,spot.preview.slice(0,2)+'核'+spot.preview.slice(2));
    assert.deepEqual(current.controls.find(ctrl=>ctrl.id===child.id),filled);
    await t.pages('live');await t.reopen();await t.pages('reopened');
    const cold=await state();note('cold',cold);assert.deepEqual(cold,current);await c.shot('reopened');
    c.passed('UI-I118');return;
  }
  const title=existing?'Gate release note':'复核意见';
  await edit('inserted',()=>d.click(menu(title)));
  const part=current.controls.find(item=>item.type==='building-block'&&item.title===title);
  assert.ok(part);
  const category=existing?{gallery:'autoText',category:'Shift handover',unique:false}:{gallery:'Quick Parts',category:'General',unique:false};
  assert.deepEqual(part.buildingBlock,category);
  assert.equal(current.body[at].preview,title);
  const formatting=async()=>{
    const group=[];
    for(const item of current.body.slice(at,at+2)){
      const p=await t.read({scope:'paragraph',id:item.id});
      group.push(p.runs.map(r=>[r.text,!!r.bold]));
    }
    note('styles',{group});
    assert.deepEqual(group[0],[[title,true]]);assert.ok(group[1].every(r=>!r[1]));
    assert.deepEqual(current.body.filter((_,i)=>i<at||i>at+1),initial.body);
  };
  await formatting();
  assert.equal(current.body[at].parentContentControlId,part.id);
  if(!existing){
    const prompt='请填写复核意见',value='复核完毕，资料齐全。';
    const child=current.controls.find(item=>item.parentContentControlId===part.id);
    const input='.office-page [data-word-control-id="'+child.id+'"]';
    assert.equal(child.text,prompt);assert.ok(child.showingPlaceholder);assert.ok(child.placeholderDocumentPart);
    const fill=async()=>{
      await d.observe(input);await d.clickGlyph(input,2);await d.idle();await d.typing(value);
    };
    await edit('filled',fill);
    const filled=current.controls.find(item=>item.id===child.id);
    assert.equal(filled.text,value);assert.ok(!filled.showingPlaceholder);
    assert.equal(filled.placeholderDocumentPart,child.placeholderDocumentPart);
    await edit('cleared',()=>t.edit({kind:'word.updateContentControl',contentControlId:child.id,value:''}));
    assert.deepEqual(current.controls.find(item=>item.id===child.id),child);
    await edit('refilled',fill);
    assert.deepEqual(current.controls.find(item=>item.id===child.id),filled);
    assert.deepEqual(current.controls.find(item=>item.id===part.id).buildingBlock,category);
  }
  for(const old of initial.controls)assert.deepEqual(current.controls.find(p=>p.id===old.id),old);
  await t.pages('live');await t.reopen();await t.pages('reopened');
  const cold=await state();note('cold',cold);assert.deepEqual(cold,current);await c.shot('reopened');
  await formatting();c.passed('UI-T149','UI-I119');
}
