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
import {createHash} from 'node:crypto';
import {readFileSync,statSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {strFromU8,strToU8,unzipSync,zipSync} from 'fflate';
import {localDocxDriver} from './check-docx-visual-desktop.mjs';

export const fixtures=['docx-01-operations-handbook.docx','docx-08-long-document-breaks.docx'];
const ribbon='.document-ribbon:not([hidden])', dialog='dialog.word-settings[open]';
const tab=id=>ribbon+' [data-office-tab="'+id+'"]';
const action=name=>ribbon+' button[aria-label="'+name+'"]:enabled';
const button=name=>dialog+' button[aria-label="'+name+'"]';
const field=k=>dialog+' [name="'+k+'"]';
const sha=file=>createHash('sha256').update(readFileSync(file)).digest('hex');
const build=buildId;
const close=(a,b,tolerance=.2)=>assert.ok(Math.abs(a-b)<=tolerance,a+' differs from '+b);
const fmt=b=>b.paragraphFormat??{};
const round=n=>Math.round(n*100)/100;
const subset=(w,indices)=>indices.map(i=>{
  const {id,styleId,outlineLevel,paragraphFormat}=w.blocks[i];
  return {id,styleId,outlineLevel,paragraphFormat};
});
function visualGeometry(sel) {
  const r=n=>Math.round(n*100)/100;
  const pages=[...document.querySelectorAll('.document-body .office-page[data-document-page]')];
  const pieces=[...document.querySelectorAll(sel)].map(p=>{
    const page=p.closest('[data-document-page]'),ref=page.getBoundingClientRect(),box=p.getBoundingClientRect();
    const s=getComputedStyle(p);
    const walker=document.createTreeWalker(p,NodeFilter.SHOW_TEXT);
    const run=new Range(),lines=[];
    while(walker.nextNode()) {
      const n=walker.currentNode;
      if(n.parentElement.closest('button,[aria-hidden=true],[hidden],rt'))continue;
      for(let i=0;i<n.length;i++) {
        run.setStart(n,i);run.setEnd(n,i+1);
        const glyph=run.getBoundingClientRect();
        if(!glyph.width||!glyph.height)continue;
        const x=r(glyph.left-ref.left),y=r(glyph.top-ref.top),right=r(glyph.right-ref.left);
        let row=lines.at(-1);
        if(!row||Math.abs(row.y-y)>glyph.height*.65) {
          row={y,start:x,left:x,right,count:0};
          lines.push(row);
        }
        // Compare like glyphs when the first character on a line changes
        // between Latin and Han. Their ink boxes have different ascents.
        if(row.hanY===undefined&&/\p{Script=Han}/u.test(n.data[i]))row.hanY=y;
        row.left=Math.min(row.left,x);row.right=Math.max(row.right,right);row.count++;
      }
    }
    return {page:Number(page.dataset.documentPage),start:Number(p.dataset.wordFragmentStart??0),length:p.textContent.length,
      x:r(box.left-ref.left),y:r(box.top-ref.top),width:r(box.width),height:r(box.height),
      indent:parseFloat(s.textIndent),align:s.textAlign,direction:s.direction,
      before:s.marginTop,after:s.marginBottom,leading:s.lineHeight,
      count:lines.length,first:lines[0],second:lines[1],last:lines.at(-1)};
  });
  return {pages:pages.length,pieces};
}
function anchor() {
  const sel=getSelection();
  const at=(node,n)=>{
    const p=(node instanceof Element?node:node?.parentElement)?.closest('[data-paragraph]');
    if(!p)return null;
    const r=new Range();r.selectNodeContents(p);r.setEnd(node,n);
    return [p.dataset.paragraph,Number(p.dataset.wordFragmentStart??0)+r.toString().length];
  };
  return {anchor:at(sel.anchorNode,sel.anchorOffset),focus:at(sel.focusNode,sel.focusOffset),length:sel.toString().length};
}
function readDraft(){
  const form=document.querySelector('dialog.word-settings[open] form');
  const fields=Object.fromEntries([...form.querySelectorAll('[name]')].map(n=>[n.name,n.type==='checkbox'?n.checked:n.value]));
  const preview=form.querySelector('.word-settings-preview'),s=getComputedStyle(preview);
  return {fields,amountDisabled:form.elements.amount.disabled,unitDisabled:form.elements.indentUnit.disabled,
    ruleDisabled:form.elements.lineSpacing.disabled,unit:form.querySelector('.word-paragraph-line-unit')?.textContent,
    direction:form.querySelector('input[name=paragraphDirection]:checked')?.value,
    preview:{indent:s.textIndent,left:s.paddingInlineStart,right:s.paddingInlineEnd,before:s.paddingTop,after:s.paddingBottom,
      leading:s.lineHeight,alignment:s.textAlign,direction:s.direction}};
}
async function setup(context,label,file=0,prepare) {
  const name=fixtures[file],d=localDocxDriver(context);
  const {project,mediaFixture,evaluate,mouseClick,resize,ui,activeDocument,saveDocument,reopenSavedOffice,shot}=context;
  const source=join(mediaFixture,'__echoink_document_fixtures__','docx',name),copy=join(project,name);
  assert.notEqual(statSync(source).ino,statSync(copy).ino);
  const report={name,build:build(),source:sha(source),steps:[]};
  assert.equal(sha(copy),report.source);
  if(prepare) {
    const parts=unzipSync(readFileSync(copy));
    parts['word/document.xml']=strToU8(prepare(strFromU8(parts['word/document.xml'])));
    writeFileSync(copy,zipSync(parts,{mtime:new Date(2001,0,1)}));
  }
  report.initial=sha(copy);
  await resize(1760,980);
  await d.scenario(name);
  const original=await d.word(),p=i=>d.line(original.blocks[i].id.split(':').at(-1));
  const idle=()=>evaluate('new Promise(r=>requestAnimationFrame(()=>requestAnimationFrame(r)))');
  const click=async q=>{await d.observe(q);await mouseClick(q);await idle()};
  const visible=async q=>evaluate('!!'+ui(q)+'?.getClientRects().length');
  const position=()=>evaluate('('+anchor+')()');
  const sample=()=>evaluate('('+readDraft+')()');
  const geometry=i=>evaluate('('+visualGeometry+')('+JSON.stringify(p(i))+')');
  const pick=async(i,n=2)=>{
    await d.clickGlyph(p(i),n);await idle();
    const pos=await position();
    assert.deepEqual(pos.focus,[original.blocks[i].id,n]);
    return pos;
  };
  const choose=async(a,b,n=2,m=8,reverse=false)=>{
    await d.select(p(a),p(b),n,m,reverse);
    return position();
  };
  const open=async()=>{await click(action('段落设置'));await d.observe(dialog)};
  const put=async pairs=>{for(const [key,value] of Object.entries(pairs)) await d.fill(key,value);await idle()};
  const cancel=()=>click(button('取消'));
  const note=(step,data)=>{
    console.log(step,JSON.stringify(data).slice(0,260));
    report.steps.push({step,...data});
    d.record(label,undefined,report);
  };
  const edit=async(step,indices,operation)=>{
    const before=await d.word(),old=subset(before,indices),previous=(await d.status()).cursor;
    const pos=await position(),layoutBefore=await Promise.all(indices.map(geometry));
    const draft=await operation();
    await context.until(async()=>(await d.status()).cursor===previous+1,'one transaction '+step);
    await idle();
    const current=await d.word(),after=subset(current,indices);
    const focused=await position(),paint=await Promise.all(indices.map(geometry));
    assert.deepEqual(current.blocks.map(p=>p.text),original.blocks.map(p=>p.text));
    const eq=(w,snapshot)=>{assert.deepEqual(subset(w,indices),snapshot);return true};
    console.log(step,JSON.stringify({pos,focused,after}).slice(0,500));
    await d.roundtrip(async w=>{
      const ok=eq(w,old);
      await idle();
      assert.deepEqual(await Promise.all(indices.map(geometry)),layoutBefore);
      return ok;
    },w=>eq(w,after));
    const replay=await Promise.all(indices.map(geometry));
    assert.deepEqual(replay,paint);
    note(step,{previous,pos,old,layoutBefore,draft,after,focused,paint,undo:true,redo:true});
    return {before,current,after,focused,pos,paint,draft};
  };
  const apply=async(step,indices,pairs)=>edit(step,indices,async()=>{
    await open();await put(pairs);const sampleBefore=await sample();await d.submit();return sampleBefore;
  });
  const cold=async(step,indices,more=false)=>{
    const before=await d.word(),prior=await activeDocument();
    const selected=subset(before,indices);
    const paint=await Promise.all(indices.map(geometry));
    await saveDocument();
    await reopenSavedOffice(name,p(indices[0]));
    const current=await d.word();
    assert.notEqual(await activeDocument(),prior);
    assert.deepEqual(subset(current,indices),selected);
    assert.deepEqual(current.blocks.map(p=>p.text),original.blocks.map(p=>p.text));
    assert.equal(sha(source),report.source);
    if(await visible('button.document-mode[aria-label="编辑"]'))await click('button.document-mode[aria-label="编辑"]');
    await d.observe(action('段落设置').replace(':enabled',''));
    await idle();
    const reopened=await Promise.all(indices.map(geometry));
    assert.deepEqual(reopened,paint);
    note(step,{saved:sha(copy),reopened,selected,originalIntact:true});
    if(!more){
      report.finishBuild=build();
      d.record(label,name,report);
      await evaluate(ui(p(indices[0]))+'.scrollIntoView({block:"center"})');await idle();
      await shot(label+'-reopened');
    }
  };
  await click(tab('home'));
  return {...d,click,pick,choose,p,position,geometry,report,edit,apply,cold,sample,open,put,cancel,visible,original,idle,note};
}


export async function draft(context) {
  const d=await setup(context,'paragraph-draft');
  const {click,choose,pick,open,put,sample,status,position,geometry,note,original,word,cancel}=d;
  const {shot,evaluate,passed}=context;
  await pick(4);
  await open();
  const initial=await sample(),f=initial.fields;
  assert.deepEqual([f.alignment,f.outlineLevel,f.leftIndent,f.leftIndentUnit,f.rightIndent,f.rightIndentUnit,
    f.special,f.amount,f.indentUnit,f.spaceBefore,f.spaceBeforeUnit,f.spaceAfter,f.spaceAfterUnit,
    f.lineRule,f.lineSpacing,initial.unit,initial.direction,f.adjustRightIndent,f.snapToGrid],
    ['left','9','0','chars','0','chars','none','','chars','0','lines','7','pt','auto','1.18','倍','ltr',true,true]);
  assert.ok(initial.amountDisabled&&initial.unitDisabled);
  note('D008-initial',{initial});
  await shot('paragraph-h147');
  await cancel();
  const h=await status(),before=await choose(1,5,2,6,true);
  const pages=async()=>Promise.all([1,4,5].map(geometry));
  const layout=await pages();
  assert.ok(layout[0].pieces[0].page<layout[2].pieces[0].page);
  await open();
  const pairs={alignment:'center',special:'firstLineIndent',amount:2,spaceAfter:18,spaceBeforeUnit:'pt',spaceBefore:6};
  const oldPreview=await sample();await put(pairs);
  const pending=await sample();
  assert.equal(pending.preview.alignment,'center');
  assert.ok(parseFloat(pending.preview.indent)>0);
  assert.notEqual(pending.preview.after,oldPreview.preview.after);
  await click(button('换行和分页'));await put({keepLines:true,keepWithNext:true});
  await shot('paragraph-h147-pagination');
  await click(button('缩进和间距'));
  const retained=await sample();
  for(const [key,value] of Object.entries(pairs))assert.equal(retained.fields[key],String(value));
  assert.equal(retained.fields.keepLines,true);
  assert.deepEqual(retained.preview,pending.preview);
  await click(dialog+' .word-settings-footer [aria-label="制表位"]');
  await put({tab0:133});await shot('paragraph-h163-tabs');
  await d.press('Escape','Escape',27);
  await context.until(()=>evaluate('document.activeElement.ariaLabel==="制表位"'),'return from tab stops to the open paragraph draft');
  const restored=await sample();
  assert.equal(restored.fields.tab0,'0');
  assert.deepEqual(restored.fields,retained.fields);
  assert.equal(await evaluate('document.activeElement.ariaLabel'),'制表位');
  await shot('paragraph-h162-pending');
  assert.deepEqual(await word(),original);
  assert.equal((await status()).cursor,h.cursor);
  await d.press('Escape','Escape',27);
  await context.until(()=>evaluate('!document.querySelector("dialog.word-settings[open]")'),'second escape dismisses the draft');
  const focus=await position();
  assert.deepEqual(focus,before);
  assert.deepEqual(await pages(),layout);
  assert.equal((await status()).cursor,h.cursor);
  assert.deepEqual(await word(),original);
  note('H147-H162-H163-H164',{before,layout,oldPreview,pending,retained,restored,focus,undoDepth:h.cursor});
  await choose(4,5,3,10,true);
  const applied=await d.apply('H148-H165',[4,5],{alignment:'center',special:'firstLineIndent',amount:1.5,spaceAfter:15});
  for(const b of applied.after){
    const x=fmt(b);
    assert.deepEqual([x.alignment,x.firstLineChars,x.spaceAfter],['center',1.5,15]);
  }
  assert.deepEqual(applied.focused,applied.pos);
  assert.equal(applied.draft.preview.alignment,'center');
  assert.ok(applied.paint.every(r=>r.pieces.every(p=>p.align==='center'&&p.indent>0&&
    Math.abs((p.last.left+p.last.right)/2-(p.x+p.width/2+(p.count===1?p.indent/2:0)))<2)));
  await pick(4);
  assert.ok(await d.visible(action('居中')+'[aria-pressed=true]'));
  await shot('paragraph-h148-center');
  await click(tab('view'));
  const tree='.word-heading-tree [data-word-heading]';
  if(!(await d.visible(tree)))await click(action('导航窗格'));
  await d.observe(tree);
  await click(tab('home'));
  const headline=tree.replace('[data-word-heading]','[data-word-heading="'+original.blocks[4].id+'"]');
  for(const [level,step] of [[1,'promote'],[9,'body']]){
    await pick(4);
    const applied=await d.apply('H149-'+step,[4],{outlineLevel:level});
    const heading=applied.current.outline.find(h=>h.paragraphId===original.blocks[4].id);
    const treeLevel=await evaluate('document.querySelector('+JSON.stringify(headline)+')?.getAttribute("aria-level")??null');
    assert.equal(treeLevel,level===1?'2':null);
    assert.equal(heading?.level,level===1?1:undefined);
    assert.equal(applied.after[0].styleId,original.blocks[4].styleId);
    note('H149-'+step+'-tree',{treeLevel,heading,style:applied.after[0].styleId??null});
    await shot('paragraph-h149-'+step);
    if(level===1)await d.cold('H149-heading-reopen',[4,5],true);
  }
  await d.cold('H148-H149-H165-body-reopen',[4,5]);
  passed('UI-H147','UI-H148','UI-H149','UI-H162','UI-H163','UI-H164','UI-H165');
}

export async function spacing(context) {
  const d=await setup(context,'paragraph-spacing',1);
  const {evaluate,shot,passed}=context;
  const {word,choose,original,position,geometry,pick,click,apply,report,cold,note,edit,idle,press,status}=d;
  const labels=['1.0','1.5','2.0','2.5','3.0'];
  const readMenu=async(value,closeMenu=true)=>{
    await click(action('行距'));
    const items=await evaluate('Array.from(document.querySelectorAll("[role=menuitemradio]"),n=>({name:n.ariaLabel,checked:n.ariaChecked==="true",key:n.querySelector("kbd")?.textContent}))');
    assert.deepEqual(items.slice(0,5).map(i=>i.name),labels);
    assert.deepEqual(items.slice(0,3).map(i=>i.key),['⌘1','⌘5','⌘2']);
    assert.deepEqual(items.filter(i=>i.checked).map(i=>i.name),[value]);
    if(closeMenu){await press('Escape','Escape',27);await idle()}
    return items;
  };
  const long=133,tail=134;
  const selectMenu=async(step,indices,current,value)=>{
    const result=await edit(step,indices,async()=>{
      const menu=await readMenu(current,false);
      await click('[role=menuitemradio][aria-label="'+value+'"]');
      return menu;
    });
    for(const b of result.after){
      assert.equal(fmt(b).lineSpacing,Number(value));assert.equal(fmt(b).lineRule,'auto');
      const prior=fmt(result.before.blocks.find(t=>t.id===b.id));
      assert.deepEqual([fmt(b).spaceBefore,fmt(b).spaceAfter],[prior.spaceBefore,prior.spaceAfter]);
    }
    return result;
  };
  await pick(4);
  await selectMenu('H051-menu',[4],'1.18','1.0');
  await pick(4);
  const menu=await readMenu('1.0',false);await shot('paragraph-h051-single');
  await press('Escape','Escape',27);await idle();
  note('H051-first-menu',{menu});
  await choose(4,4,2,10);
  const selected=await selectMenu('H052-selected',[4],'1.0','1.5');
  assert.deepEqual(subset(selected.current,[3,5]),subset(original,[3,5]));
  assert.deepEqual(selected.focused,selected.pos);
  await pick(4);
  const check=await readMenu('1.5',false);
  await shot('paragraph-h052');
  const depth=(await status()).cursor;
  await click('[role=menuitem][aria-label="其他…"]');
  const initial=await d.sample();
  assert.equal(initial.fields.lineRule,'oneAndHalf');assert.equal(initial.fields.lineSpacing,'1.5');
  assert.ok(initial.ruleDisabled&&initial.unit==='倍');
  await d.put({lineRule:'exact',lineSpacing:23.5});
  const changed=await d.sample();
  assert.ok(!changed.ruleDisabled&&changed.unit==='磅');
  await shot('paragraph-h056');
  await d.cancel();
  assert.equal((await status()).cursor,depth);
  await pick(4);assert.deepEqual(await readMenu('1.5'),check);
  note('H056-change-cancel',{initial,changed,check,depth});
  await cold('H052-cold',[4,5],true);
  for(const [key,label] of [['2','2.0'],['5','1.5'],['1','1.0']]){
    await pick(4);
    const result=await edit('H051-key-'+key,[4],async()=>{await press(key,'Digit'+key,key.charCodeAt(0),4);return key});
    assert.equal(fmt(result.after[0]).lineSpacing,Number(label));
    assert.equal(fmt(result.after[0]).spaceAfter,fmt(original.blocks[4]).spaceAfter);
    await pick(4);await readMenu(label);
  }
  const ids=[132,long,tail];
  const before=await geometry(long);
  await choose(132,tail,4,6);
  const double=await selectMenu('H053-cross',ids,'1.18','2.0');
  const after=double.paint[1];
  // A browser selection spanning paper pages includes repeated page furniture
  // in Selection.toString(). Check the actual endpoints and the AST text, and
  // retain both full DOM lengths so a new page does not hide a bad endpoint.
  assert.deepEqual(double.focused.anchor,double.pos.anchor);
  assert.deepEqual(double.focused.focus,double.pos.focus);
  const content=w=>w.blocks[132].text.slice(4)+w.blocks[133].text+w.blocks[134].text.slice(0,6);
  assert.equal(content(double.current),content(double.before));
  assert.ok(after.pages>before.pages||after.pieces.length>before.pieces.length);
  await shot('paragraph-h053-double');
  note('H053-reflow',{before,after});
  await cold('H053-cold',[4,...ids],true);
  await pick(long);
  await selectMenu('H054-decimal',[long],'2.0','2.5');
  await cold('H054-cold',[long,tail],true);
  await pick(long);await readMenu('2.5',false);await shot('paragraph-h054-opened');
  await press('Escape','Escape',27);await idle();
  await pick(long);const single=await selectMenu('H055-reference',[long],'2.5','1.0');
  const end=async()=>{
    const selector=d.p(long);
    await evaluate('(()=>{const p=[...document.querySelectorAll('+JSON.stringify(selector)+')].at(-1);p.scrollIntoView({block:"center"});const walker=document.createTreeWalker(p,NodeFilter.SHOW_TEXT);let last;while(walker.nextNode())if(!walker.currentNode.parentElement.closest("[aria-hidden=true],button,[hidden]"))last=walker.currentNode;p.closest(".document-body").focus();getSelection().collapse(last,last.length);p.dispatchEvent(new PointerEvent("pointerup",{bubbles:true}));return p.textContent.length})()');
    await idle();
    const caret=await position();
    assert.deepEqual(caret.focus,[original.blocks[long].id,original.blocks[long].text.length]);
  };
  await end();const triple=await selectMenu('H055-triple',[long],'1.0','3.0');
  assert.deepEqual(triple.focused,triple.pos);
  const lead=g=>g.pieces[0].second.y-g.pieces[0].first.y;
  // Glyph baseline growth accounts for the two added copies of the run
  // em. The line strut shared by CJK fallback and Latin glyphs stays fixed.
  const sizes=new Set(original.blocks[long].runs.map(r=>r.fontSize));
  assert.equal(sizes.size,1);
  const added=2*[...sizes][0]*4/3;
  close(lead(triple.paint[0])-lead(single.paint[0]),added,.1);
  close(parseFloat(triple.paint[0].pieces[0].leading),3*parseFloat(single.paint[0].pieces[0].leading));
  note('H055-baselines',{single:lead(single.paint[0]),triple:lead(triple.paint[0]),added});
  assert.ok(triple.paint[0].pages>single.paint[0].pages);
  await shot('paragraph-h055-triple');
  await end();const back=await selectMenu('H055-back',[long],'3.0','1.0');
  assert.deepEqual(back.paint,single.paint);
  await cold('H055-cold',[long,tail]);
  passed('UI-H051','UI-H052','UI-H053','UI-H054','UI-H055','UI-H056');
}

const verse='春江潮水连海平海上明月共潮生滟滟随波千万里何处春江无月明';
const run=(text,size=22)=>'<w:r><w:rPr><w:sz w:val="'+size+'"/></w:rPr><w:t xml:space="preserve">'+text+'</w:t></w:r>';
const para=(body,extra='',b=0,a=0)=>'<w:p><w:pPr><w:widowControl w:val="0"/>'+extra+
  '<w:spacing w:before="'+b+'" w:after="'+a+'" w:line="240" w:lineRule="auto"/></w:pPr>'+body+'</w:p>';
const model=(blocks,grid='',height=12960,width=8640)=>xml=>xml.replace(/<w:body>[\s\S]*?<\/w:body>/u,
  '<w:body>'+blocks+'<w:sectPr><w:pgSz w:w="'+width+'" w:h="'+height+'"/>'+
  '<w:pgMar w:top="720" w:bottom="720" w:left="720" w:right="720" w:header="360" w:footer="360" w:gutter="0"/>'+
  grid+'</w:sectPr></w:body>');
const docGrid='<w:docGrid w:type="linesAndChars" w:linePitch="480" w:charSpace="4096"/>';
const measureLead=piece=>(piece.second.hanY??piece.second.y)-(piece.first.hanY??piece.first.y);
export async function grid(context) {
  const d=await setup(context,'paragraph-grid',0,model(para(run(verse+'江i '+verse.repeat(2)))+para(run(verse)),docGrid));
  const {pick,apply,geometry,open,sample,cancel,note,original}=d;
  const {shot,passed}=context;
  await pick(0);
  const report=original.sections[0].pageLayout??original.pageLayout;
  note('grid-input',{report,layout:await geometry(0)});
  const off=await apply('H156-grid-clear',[0],{rightIndentUnit:'pt',rightIndent:1,adjustRightIndent:false});
  await shot('paragraph-h156-clear');
  await pick(0);
  const on=await apply('H156-grid-set',[0],{adjustRightIndent:true});
  await shot('paragraph-h156-set');
  const plain=off.paint[0].pieces[0],snapped=on.paint[0].pieces[0];
  assert.equal(fmt(on.after[0]).rightIndent,1);
  assert.equal(fmt(off.after[0]).rightIndent,1);
  assert.ok(snapped.width<plain.width&&snapped.first.right<plain.first.right&&snapped.first.count<plain.first.count);
  close(snapped.width,29*16,.3);
  close(measureLead(snapped),32);
  await pick(0);await open();
  const readback=await sample();
  assert.equal(readback.fields.rightIndent,'1');
  assert.equal(readback.fields.rightIndentUnit,'pt');
  assert.equal(readback.fields.adjustRightIndent,true);
  assert.equal(readback.fields.snapToGrid,true);
  await cancel();
  await pick(0);
  const manual=await apply('H161-free',[0],{snapToGrid:false});
  assert.ok(measureLead(manual.paint[0].pieces[0])<30);
  assert.equal(fmt(manual.after[0]).adjustRightIndent,true);
  await shot('paragraph-h161-clear');
  await pick(0);
  const restored=await apply('H161-align',[0],{snapToGrid:true});
  assert.deepEqual(restored.paint,on.paint);
  assert.equal(fmt(restored.after[0]).adjustRightIndent,true);
  note('H156-H161-grid-readback',{readback,manual:measureLead(manual.paint[0].pieces[0]),initial:measureLead(snapped)});
  await d.cold('H156-H161-cold',[0,1]);
  passed('UI-H156','UI-H161');
}

const arabic='مرحبا (123) ساعة 45';
export async function indents(context){
  const d=await setup(context,'paragraph-indents',0,model(para(run(verse.repeat(4)))+para(run(arabic))));
  const {pick,choose,open,put,click,sample,apply,edit,geometry,note,cancel,idle,press,position}=d;
  const {evaluate,shot,passed}=context;
  const showRuler=async()=>{
    await click(tab('view'));
    if(!await d.visible('.word-ruler-x:not([hidden])'))await click(action('标尺'));
    await click(tab('home'));
  };
  await showRuler();
  const ruler=()=>evaluate('Object.fromEntries([...document.querySelectorAll(".word-ruler-x [data-word-indent]")].map(n=>[n.dataset.wordIndent,{value:Number(n.ariaValueNow),left:parseFloat(n.style.left),hidden:n.hidden}]))');
  await pick(0);
  const origin=(await geometry(0)).pieces[0],first=await ruler();
  note('H152-initial',{origin,first});
  const negative=await edit('H152-negative',[0],async()=>{
    await open();await put({leftIndentUnit:'chars',leftIndent:-2});
    await click(field('leftIndent'));await press('ArrowUp','ArrowUp',38);await idle();
    const result=await sample();
    assert.equal(result.fields.leftIndent,'-1');
    await d.submit();return result;
  });
  let x=negative.paint[0].pieces[0];
  const afterNegative=await ruler();
  note('H152-negative-ruler',{afterNegative,x});
  close(x.x-origin.x,-11*4/3);
  assert.equal(afterNegative.left.value,-11);
  assert.ok(!afterNegative.left.hidden&&afterNegative.left.left<first.left.left);
  await pick(0);
  const positive=await apply('H152-positive',[0],{leftIndent:2});
  const start=positive.paint[0].pieces[0],afterPositive=await ruler();
  close(start.x-origin.x,22*4/3);
  assert.equal(afterPositive.left.value,22);
  assert.ok(afterPositive.left.left>first.left.left);
  await shot('paragraph-h152-ruler');
  await pick(0);
  const right=await apply('H153-end',[0],{rightIndent:5});
  const end=right.paint[0].pieces[0],rightMark=await ruler();
  note('H152-H153-ruler',{afterPositive,rightMark});
  close(end.x,start.x);close(end.width,start.width-55*4/3);
  assert.ok(end.first.count<start.first.count&&end.count>start.count);
  assert.equal(rightMark.right.value,55);
  await pick(0);
  const raw=await apply('H156-no-grid',[0],{adjustRightIndent:false});
  assert.equal(fmt(raw.after[0]).adjustRightIndent,false);
  assert.deepEqual(raw.paint,right.paint);
  await pick(0);await open();
  const entry=await sample();await cancel();
  assert.equal(entry.fields.rightIndent,'5');
  assert.equal(entry.fields.adjustRightIndent,false);
  note('H156-no-grid-readback',{entry});
  await d.cold('H152-H153-H156-reopen',[0],true);
  for(const [mode,chars] of [['firstLineIndent',2.5],['hangingIndent',1],['none',0]]){
    await showRuler();await pick(0);
    const result=await apply('H154-H155-'+mode,[0],{special:mode,...(chars?{indentUnit:'chars',amount:chars}:{})});
    await pick(0);
    const p=result.paint[0].pieces[0],mark=await ruler(),pt=chars*11*(mode==='hangingIndent'?-1:1);
    console.log('ruler',mode,JSON.stringify(mark));
    assert.ok(!mark.first.hidden);
    close(p.first.start-p.second.start,pt*4/3);
    close(parseFloat(result.draft.preview.indent),pt*4/3);
    close(mark.first.value,pt);
    assert.equal(result.draft.amountDisabled,!chars);
    assert.equal(result.draft.unitDisabled,!chars);
    assert.equal(result.draft.fields.amount,chars?String(chars):'');
    note('H155-ruler-'+mode,{mark,pt});
    await shot('paragraph-h154-'+mode);
    await d.cold('H154-reopen-'+mode,[0],mode!=='none');
  }
  passed('UI-H152','UI-H153','UI-H154','UI-H155');
}
export async function direction(context){
  const d=await setup(context,'paragraph-direction',0,model(para(run(verse))+para(run(arabic))));
  const {choose,open,put,click,sample,edit,note,idle,press,position}=d;
  const {evaluate,shot,passed}=context;
  const mixed=()=>evaluate('('+function(sel){
    const p=document.querySelector(sel),walker=document.createTreeWalker(p,NodeFilter.SHOW_TEXT);
    const rect=p.getBoundingClientRect(),s=getComputedStyle(p),range=new Range();
    const glyphs=[];
    while(walker.nextNode()){
      const n=walker.currentNode;
      if(n.parentElement.closest('button,[hidden],[aria-hidden=true]'))continue;
      for(let i=0;i<n.length;i++){
        range.setStart(n,i);range.setEnd(n,i+1);const g=range.getBoundingClientRect();
        glyphs.push({c:n.data[i],x:Math.round((g.left-rect.left)*100)/100});
      }
    }
    return {direction:s.direction,indent:s.marginInlineStart,end:s.marginInlineEnd,glyphs};
  }+')('+JSON.stringify(d.p(1))+')');
  for(const rtl of [true,false]){
    const direction=rtl?'rtl':'ltr',id=rtl?'H150':'H151';
    await choose(1,1,2,2);
    const result=await edit(id+'-'+direction,[1],async()=>{
      await open();await click(dialog+' input[value="'+direction+'"]');
      if(rtl)await put({leftIndent:2,leftIndentUnit:'chars'});
      const preview=await sample();
      assert.equal(preview.direction,direction);
      assert.equal(preview.preview.direction,direction);
      await shot('paragraph-'+direction);await d.submit();return preview;
    });
    assert.equal(fmt(result.after[0]).bidi,rtl);
    assert.equal(result.current.blocks[1].text,arabic);
    const glyph=await mixed(),g=glyph.glyphs;
    note(id+'-glyphs',{glyph});
    assert.equal(g.map(r=>r.c).join(''),arabic);
    assert.equal(glyph.direction,direction);
    assert.ok(g[0].x>g[1].x&&g[7].x<g[8].x&&g[8].x<g[9].x);
    assert.ok(g[6].x>g[9].x&&g[10].x<g[7].x);
    await choose(1,1,2,2);
    const path=[await position()];
    for(const key of ['ArrowLeft','ArrowRight']){
      await press(key,key,key==='ArrowLeft'?37:39);await idle();path.push(await position());
    }
    note(id+'-bidi',{glyph,path});
    assert.equal(path[1].focus[1],3);
    assert.equal(path[2].focus[1],2);
    await d.cold(id+'-reopened',[1],rtl);
  }
  passed('UI-H150','UI-H151');
}

export async function baseline(context){
  const content=para(run('前段'))+para(run('中段示例'))+para(run('后段示例'))+
    para(run('单独页首'),'<w:pageBreakBefore/>')+
    para(run('甲乙丙')+run('混排',44)+run(verse.repeat(2)))+para(run('后继段落'));
  const d=await setup(context,'paragraph-baseline',0,model(content,'',3840));
  const {apply,geometry,pick,cold,open,put,sample,cancel,note,edit}=d;
  const {shot,passed}=context;
  await pick(1);
  const middle=await apply('H157-before-lines',[0,1,2],{spaceBeforeUnit:'lines',spaceBefore:1.5});
  const prev=middle.paint[0].pieces[0],curr=middle.paint[1].pieces[0];
  assert.equal(fmt(middle.after[1]).spaceBeforeLines,1.5);
  close(curr.y-prev.y-prev.height,11*1.2*1.5*4/3);
  await pick(3);
  const top=(await geometry(3)).pieces[0];
  const atTop=await apply('H157-page-top',[3],{spaceBeforeUnit:'pt',spaceBefore:12});
  const second=atTop.paint[0].pieces[0];
  note('H157-explicit-break',{top,second});
  assert.equal(second.page,top.page);
  close(second.y-top.y,16);
  await cold('H157-reopen',[1,3],true);
  await pick(1);
  const small=await apply('H158-after',[1,2],{spaceAfterUnit:'pt',spaceAfter:15});
  const [mid,after]=small.paint.map(g=>g.pieces[0]);
  close(after.y-mid.y-mid.height,20);
  await pick(1);
  const big=await apply('H158-reflow',[1,2],{spaceAfter:95});
  assert.ok(big.paint[1].pieces[0].page>after.page);
  assert.equal(fmt(big.after[0]).spaceAfter,95);
  await shot('paragraph-h158-reflow');
  await cold('H158-reopen',[1,2,3],true);
  await pick(4);
  const rules=await edit('H159-H160-multiple',[4],async()=>{
    await open();
    const states=[];
    for(const [key,value] of [['single',1],['oneAndHalf',1.5],['double',2],['atLeast',null],
      ['exact',null],['auto',null]]) {
      await put({lineRule:key});
      const s=await sample();states.push(s);
      assert.equal(s.ruleDisabled,value!==null);
      assert.equal(s.unit,key==='atLeast'||key==='exact'?'磅':'倍');
      if(value!==null)assert.equal(Number(s.fields.lineSpacing),value);
    }
    await put({lineSpacing:1.65});
    const prior=await sample();
    await put({lineRule:'exact',lineSpacing:19.25});
    const exact=await sample();
    await shot('paragraph-h160-exact');
    await put({lineRule:'auto'});
    const after=await sample();
    assert.equal(after.fields.lineSpacing,'1.65');
    close(parseFloat(exact.preview.leading),19.25*4/3);
    close(parseFloat(prior.preview.leading),11*1.2*1.65*4/3);
    assert.deepEqual(prior.preview,after.preview);
    await d.submit();return {states,prior,exact,after};
  });
  assert.equal(fmt(rules.after[0]).lineSpacing,1.65);
  await cold('H160-cold',[4],true);
  const physical=[];
  for(const [lineRule,lineSpacing] of [['single',1],['oneAndHalf',1.5],['double',2],['exact',19.25],['atLeast',19.25]]){
    await pick(4);
    const r=await apply('H159-'+lineRule,[4],{lineRule,...(lineSpacing>2?{lineSpacing}:{})});
    assert.equal(fmt(r.after[0]).lineSpacing,lineSpacing);
    physical.push(r.paint[0].pieces[0]);
    await cold('H159-'+lineRule+'-cold',[4],lineRule!=='atLeast');
  }
  note('H159-mixed-height',{physical});
  assert.ok(physical[0].height<physical[1].height&&physical[1].height<physical[2].height);
  assert.ok(physical[3].height<physical[4].height);
  passed('UI-H157','UI-H158','UI-H159','UI-H160');
}
