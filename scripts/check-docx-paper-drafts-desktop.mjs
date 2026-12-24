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
import { localCompareFixtures, localDocxDriver, paperVisualFixtures } from './check-docx-visual-desktop.mjs';
import { setupWordRibbon } from './check-docx-top-desktop.mjs';

export const tailSaveFixtures = [paperVisualFixtures[0]];
export const twoDraftFixtures = localCompareFixtures;
export const mixedStyleFixtures = ['docx-04-multilingual-formatting.docx'];
export const firstLetterFixtures = ['docx-86-empty-paper.docx'];
export const lineSeamFixtures = ['docx-08-long-document-breaks.docx'];
export const zoomGlyphFixtures = ['docx-38-intake-typography-log.docx'];
const dirty = '.tab[data-active=true] .tab-dirty:not([hidden])';
const paper = '.document-body[data-word-paper-editor]';
const primary = process.platform==='darwin'?4:2;

export async function checkPaperZoomGlyphs(context){
  const {resize,mouseClick,evaluate,until,call,shot,saveDocument,reopenSavedOffice,passed}=context;
  const {scenario,line,select,typing,press,observe,status,history,word,expect,cursor,record}=localDocxDriver(context);
  const [name]=zoomGlyphFixtures;
  await resize(1530,970);
  await scenario(name);
  const target=line('38100005'), id='word:para:38100005';
  const get=async()=>(await word()).blocks.find(b=>b.id===id);
  const baseline=await get(),original=baseline.text;
  assert.match(original,/^H2O = 3 m3/u);
  assert.equal(await select(target,target,2,3),'O');
  await mouseClick('.document-ribbon:not([hidden]) input[aria-label="字号"]');
  await observe('.word-font-combo-menu input[aria-label="输入字号"]:focus');
  await typing('7');
  await press('Enter','Enter',13);
  const small=p=>p.runs.some(r=>r.text==='O'&&r.fontSize===7);
  await until(async()=>small(await get()),'small ordinary glyph inserted in the formula');
  const mark=(await status()).cursor, results=[];
  const scale=()=>evaluate('parseInt(document.querySelector(".word-zoom-controls input[data-zoom]").value,10)');
  const idle=()=>evaluate('new Promise(r=>requestAnimationFrame(()=>requestAnimationFrame(r)))');
  await mouseClick('.word-zoom-controls button[aria-label="原始大小"]');
  await until(async()=>await scale()===100,'normal zoom');
  for(const step of [0,1]) {
    if(step) {
      await mouseClick('.word-zoom-controls button[aria-label="放大"]');
      await until(async()=>await scale()>100,'enlarge glyphs');
    }
    const zoom=await scale();
    await idle();
    for(const offset of [0,1,2,9])for(const trailing of [false,true]){
      const geometry=await evaluate(`(()=>{
        const p=document.querySelector(${JSON.stringify(target)});
        p.scrollIntoView({block:'center'});
        const nodes=document.createTreeWalker(p,NodeFilter.SHOW_TEXT);
        let i=${offset};
        while(nodes.nextNode()){
          const n=nodes.currentNode;
          if(i>=n.length){i-=n.length;continue}
          const r=new Range();
          r.setStart(n,i);r.setEnd(n,i+1);
          const b=r.getBoundingClientRect();
          const style=getComputedStyle(n.parentElement);
          return {letter:n.data[i],size:style.fontSize,alignment:style.verticalAlign,x:b.left+b.width*${trailing?.8:.2},y:b.top+b.height/2};
        }
      })()`);
      assert.equal(geometry.letter,original[offset]);
      if(offset===1||offset===9)assert.equal(geometry.alignment,offset===1?'sub':'super');
      for(const type of ['mousePressed','mouseReleased'])await call('Input.dispatchMouseEvent',{
        type,x:geometry.x,y:geometry.y,button:'left',buttons:type==='mousePressed'?1:0,clickCount:1});
      const pos=await cursor(),at=offset+Number(trailing);
      assert.equal(pos?.id,id);
      assert.equal(pos.offset,at,JSON.stringify({geometry,pos,at,zoom}));
      const expected=original.slice(0,at)+'Q'+original.slice(at);
      await typing('Q');
      await expect(target,expected);
      assert.equal((await get()).text,expected);
      await history('撤销');
      await expect(target,original);
      assert.equal((await status()).cursor,mark);
      await history('重做');
      await expect(target,expected);
      await history('撤销');
      await expect(target,original);
      results.push({...geometry,zoom,at,trailing,expected});
    }
    await shot('glyph-hit-'+zoom);
  }
  await history('重做');
  await expect(target,results.at(-1).expected);
  await saveDocument();
  await reopenSavedOffice(name,target);
  const reopened=await get();
  assert.ok(small(reopened));
  assert.equal(reopened.text,results.at(-1).expected);
  await expect(target,reopened.text);
  record('zoom-glyphs',name,{original,results,reopened:reopened.text});
  passed('UI-E025');
}

export async function checkPaperLineSeam(context){
  const {resize,evaluate,until,shot,saveDocument,reopenSavedOffice,passed}=context;
  const {scenario,clickGlyph,typing,press,cursor,word,record,roundtrip,status}=localDocxDriver(context);
  const [name]=lineSeamFixtures;
  await resize(1540,980);
  await scenario(name);
  const baseline=await status();
  const p=(await word()).blocks.find(b=>b.text?.startsWith('长段落开始'));
  const target='.office-page p[data-paragraph="'+p.id+'"]';
  const first=target+':not([data-word-fragment-start])';
  const geometry=await evaluate(`(()=>{
    const [before,after]=document.querySelectorAll(${JSON.stringify(target)});
    if(!after)return {lines:[],length:before.textContent.length};
    before.scrollIntoView({block:'center'});
    const nodes=document.createTreeWalker(before,NodeFilter.SHOW_TEXT);
    const range=new Range(),lines=[];
    let position=0;
    while(nodes.nextNode()){
      const node=nodes.currentNode;
      for(let n=0;n<node.length;n++,position++){
        range.setStart(node,n); range.setEnd(node,n+1);
        const rect=range.getBoundingClientRect();
        if(!rect.height)continue;
        if(!lines.length||Math.abs(lines.at(-1).y-rect.top)>3)lines.push({y:rect.top,start:position});
        lines.at(-1).end=position+1;
      }
    }
    const page=n=>Number(n.closest('[data-document-page]').dataset.documentPage);
    return {lines,length:position,seam:Number(after.dataset.wordFragmentStart),from:page(before),to:page(after)};
  })()`);
  const {lines,length,seam,from,to}=geometry;
  assert.ok(lines.length>=3,JSON.stringify(geometry));
  assert.equal(length,seam);
  assert.equal(to,from+1);
  const {start,end}=lines[Math.floor(lines.length/2)],mid=Math.floor((start+end)/2);
  assert.ok(start>0&&end<seam&&start<mid&&mid<end);
  const checkpoints=[];
  for(const [key,code,endpoint] of [['ArrowLeft',37,start],['ArrowRight',39,end]]){
    for(const shift of [false,true]){
      await clickGlyph(first,mid);
      assert.equal((await cursor()).offset,mid);
      await press(key,key,code,primary|(shift?8:0));
      const result=await evaluate(`(()=>{
        const s=getSelection(),p=document.querySelector(${JSON.stringify(first)});
        const offset=(node,n)=>{
          if(!p.contains(node))return -1;
          const r=new Range();r.selectNodeContents(p);r.setEnd(node,n);return r.toString().length;
        };
        return {start:offset(s.anchorNode,s.anchorOffset),end:offset(s.focusNode,s.focusOffset),value:s.toString()};
      })()`);
      checkpoints.push({key,shift,...result});
      assert.equal(result.end,endpoint,JSON.stringify({start,end,mid,result}));
      assert.equal(result.start,shift?mid:endpoint);
      assert.equal(result.value,shift?p.text.slice(Math.min(mid,endpoint),Math.max(mid,endpoint)):'');
    }
  }
  await shot('line-mid-shift');
  await clickGlyph(first,seam);
  const pages=[];
  for(const [key,code,page] of [['',0,from],['ArrowRight',39,to],['ArrowLeft',37,from]]){
    if(key)await press(key,key,code);
    const at=await until(async()=>{const c=await cursor();return c?.page===page&&c},'focus at natural page '+page);
    assert.equal(at.offset,seam);
    assert.equal(at.id,p.id);
    pages.push(at);
  }
  assert.equal((await status()).cursor,baseline.cursor);
  await typing('甲');
  const changed=p.text.slice(0,seam)+'甲'+p.text.slice(seam);
  const onPaper=()=>evaluate('Array.from(document.querySelectorAll('+JSON.stringify(target)+'),p=>p.textContent).join("")');
  const content=w=>w.blocks.find(b=>b.id===p.id)?.text;
  await until(async()=>await onPaper()===changed,'adjacent characters at the split are intact');
  assert.equal((await cursor()).offset,seam+1);
  await roundtrip(w=>content(w)===p.text,w=>content(w)===changed);
  await saveDocument();
  await reopenSavedOffice(name,first);
  assert.equal(content(await word()),changed);
  assert.equal(await onPaper(),changed);
  await shot('line-seam-reopened');
  record('line-seam',name,{geometry,mid,checkpoints,pages,surroundings:changed.slice(seam-6,seam+7)});
  passed('UI-E013','UI-E015');
}

export async function checkPaperFirstLetter(context) {
  const {resize,until,evaluate,mouseClick,shot,passed,saveDocument,reopenSavedOffice}=context;
  const {scenario,press,typing,cursor,word,record,history}=localDocxDriver(context);
  const [name]=firstLetterFixtures;
  const target='.document-body .office-page[data-document-page="1"] p[data-paragraph]';
  await resize(1380,930);
  await scenario(name);
  const probes=[];
  const check=async text=>{
    const active=await until(async()=>{
      const c=await cursor();
      if(c?.page!==1||c?.offset!==text.length)return false;
      const p=(await word()).blocks;
      if(p.length!==1||p[0].text!==text||p[0].id!==c.id)return false;
      return c;
    },'first line caret after '+JSON.stringify(text));
    const state=await evaluate(`(()=>{
      const para=document.querySelector(${JSON.stringify(target)}),sel=getSelection();
      const bounds=para.getBoundingClientRect();
      const range=sel.getRangeAt(0).cloneRange();
      if(para.textContent.length)range.selectNodeContents(para);
      const caret=range.getClientRects()[0]??para.querySelector('br')?.getBoundingClientRect();
      return {left:bounds.left,top:bounds.top,height:bounds.height,x:caret?.left,y:caret?.top,
        focus:document.activeElement===para.closest('.document-body'),color:getComputedStyle(para).caretColor,
        marker:!!para.querySelector('br'),collapsed:sel.isCollapsed};
    })()`);
    assert.ok(state.height>0&&state.focus&&state.collapsed&&state.color!=='transparent',JSON.stringify(state));
    assert.ok(Math.abs(state.left-state.x)<2&&Math.abs(state.top-state.y)<state.height,JSON.stringify(state));
    if(probes.length)assert.ok(Math.abs(state.top-probes[0].top)<2);
    probes.push({text,...active,...state});
  };
  await mouseClick(target);
  await check('');
  await typing('A');
  await check('A');
  await press('Backspace','Backspace',8);
  await check('');
  await shot('first-letter-deleted');
  await history('撤销');await check('A');
  await history('重做');await check('');
  await typing('B');
  await check('B');
  await saveDocument();
  await reopenSavedOffice(name,target);
  assert.equal((await word()).blocks[0].text,'B');
  assert.equal(await evaluate('document.querySelector('+JSON.stringify(target)+').textContent'),'B');
  await shot('first-letter-reopened');
  record('first-letter',name,{probes});
  passed('UI-E001');
}

export async function checkPaperCompoundLetters(context) {
  const {resize,until,shot,passed,saveDocument,reopenSavedOffice}=context;
  const {scenario,press,clickGlyph,expect,line,typing,cursor,word,record,history}=localDocxDriver(context);
  const [name]=mixedStyleFixtures;
  await resize(1580,970);
  await scenario(name);
  const p=(await word()).blocks[4],target=line(p.id.slice(-8));
  const accent='A\u0301',family='👨‍👩‍👧‍👦',han='𠮷';
  assert.ok(p.text.endsWith(accent));
  const prefix=p.text.slice(0,-accent.length),pieces=[accent,family,han];
  const text=n=>prefix+pieces.slice(0,n).join('');
  const probes=[];
  const check=async(label,count,offset)=>{
    await expect(target,text(count));
    await until(async()=> (await cursor())?.offset===text(offset).length,label);
    const current=(await word()).blocks[4];
    assert.equal(current.text,text(count));
    assert.ok(current.text.isWellFormed()&&!current.text.includes('\uFFFD'));
    probes.push({label,offset:text(offset).length,tail:current.text.slice(prefix.length)});
  };
  await clickGlyph(target,p.text.length);
  await typing(family+han);
  await check('insert',3,3);
  await shot('compound-end');
  for(const [key,code,steps] of [['ArrowLeft',37,[2,1,0]],['ArrowRight',39,[1,2,3]]]){
    for(const boundary of steps){
      await press(key,key,code);
      await check(key,3,boundary);
    }
  }
  for(let n=3;n>0;n--){
    await press('Backspace','Backspace',8);
    await check('delete',n-1,n-1);
    await history('撤销');
    await check('undo',n,n);
    await history('重做');
    await check('redo',n-1,n-1);
  }
  for(let count=1;count<=3;count++){await history('撤销');await check('restore',count,count)}
  await saveDocument();
  await reopenSavedOffice(name,target);
  await expect(target,text(3));
  const reopened=(await word()).blocks[4];
  assert.equal(reopened.text,text(3));
  assert.equal(reopened.runs.at(-1).color,p.runs.at(-1).color);
  await shot('compound-reopened');
  record('compound-letters',name,{probes});
  passed('UI-E017');
}

export async function checkPaperMixedStyles(context) {
  const {call,resize,until,evaluate,mousePoint,shot,project,passed,saveDocument,reopenSavedOffice}=context;
  const [name]=mixedStyleFixtures;
  const {line,click,select,word,observe,status,record,idle,roundtrip,exit}=await setupWordRibbon(context,name);
  const ribbon='.document-ribbon:not([hidden])';
  const target=line('E0000003'), original=(await word()).blocks[3];
  const before=await status(), bytes=readFileSync(join(project,name));
  const start=original.text.indexOf('Bold'),end=original.text.indexOf('Italic')+6;
  assert.ok(start>0&&end>start);
  const pick=async()=>assert.equal(await select(target,target,start,end,true),original.text.slice(start,end));
  const properties=()=>evaluate(`Array.from(document.querySelectorAll(${JSON.stringify(target+' .word-run')}),e=>{
    const css=getComputedStyle(e);
    return [e.textContent,css.fontWeight,css.fontSize,css.fontStyle];
  })`);
  const runs=await properties();
  assert.ok(runs.some(r=>r[1]==='700')&&runs.some(r=>r[3]==='italic'),JSON.stringify(runs));
  await pick();
  const gallery='.word-style-gallery[role=dialog]',preview='.word-font-hover-preview';
  await click(ribbon+' .word-quick-styles button[aria-label="样式图库"]');
  await observe(gallery);
  const styles=await evaluate(`Array.from(document.querySelectorAll('.word-style-gallery [data-word-paragraph-style]'))
    .filter(e=>e.offsetWidth&&!e.disabled).map(e=>e.dataset.wordParagraphStyle)`);
  const points=[];
  for(const id of styles.filter(s=>s!=='Normal').slice(0,2)){
    const tile=gallery+' [data-word-paragraph-style='+JSON.stringify(id)+']';
    await evaluate('document.querySelector('+JSON.stringify(tile)+').scrollIntoView({block:"nearest"})');
    const at=await mousePoint(tile);
    await call('Input.dispatchMouseEvent',{type:'mouseMoved',...at});
    await observe(target+' '+preview);
    points.push({id,...at});
    assert.equal((await status()).cursor,before.cursor);
  }
  assert.equal(points.length,2);
  await shot('mixed-paper-style-preview');
  const insert=ribbon+' [data-office-tab="insert"]';
  await click(insert);
  await until(()=>evaluate('!document.querySelector(".word-font-hover-preview,.word-style-gallery")'),'style preview and gallery removed');
  if(!await evaluate('document.querySelector('+JSON.stringify(insert)+').matches("[aria-selected=true]")'))await click(insert);
  await observe(insert+'[aria-selected=true]');
  for(const point of points)assert.equal(await evaluate('!!document.elementFromPoint('+point.x+','+point.y+')?.closest(".word-style-gallery")'),false);
  assert.deepEqual(await properties(),runs);
  assert.equal((await status()).revision,before.revision);
  assert.deepEqual(readFileSync(join(project,name)),bytes);
  await shot('mixed-paper-preview-exit');
  await click(ribbon+' [data-office-tab="home"]');
  await pick();
  await resize(464,950);
  await idle();
  const width=await until(async()=>{
    const w=await evaluate('document.querySelector(".document-ribbon:not([hidden])").closest(".dock").getBoundingClientRect().width');
    return Math.abs(w-416)<1&&w;
  },'416 px dock');
  const overflow=ribbon+' .office-group-overflow';
  await click(overflow);
  const menu=await evaluate('Array.from(document.querySelectorAll(".menu [role=menuitem]"),b=>b.ariaLabel)');
  assert.ok(menu.includes('字体'));
  await click('.menu [role=menuitem][aria-label="字体"]');
  const grow='.office-group-popup button[aria-label="增大字号"]';
  await observe(grow+':enabled');
  await shot('mixed-paper-narrow-size');
  const chars=p=>p.runs.flatMap(r=>Array.from(r.text,ch=>[ch,r.fontSize,!!r.bold,!!r.italic]));
  const old=chars(original);
  const sizes=new Map([[10,10.5],[10.5,11],[11,12],[12,14],[14,16]]);
  const changed=old.map((r,i)=>i>=start&&i<end?[r[0],sizes.get(r[1]??11),r[2],r[3]]:r);
  assert.ok(changed.slice(start,end).every(r=>r[1]));
  await click(grow);
  const matches=(w,which)=>JSON.stringify(chars(w.blocks[3]))===JSON.stringify(which);
  await until(async()=>matches(await word(),changed),'size applied to the exact mixed range').catch(async error=>{
    console.log('range sizes',original.runs,(await word()).blocks[3].runs);
    throw error;
  });
  if(await evaluate('!!document.querySelector(".office-group-popup")'))await exit('.office-group-popup');
  await resize(1760,950);
  await idle();
  assert.equal((await status()).cursor,before.cursor+1);
  assert.equal(await evaluate('!!document.querySelector(".word-font-combo-menu,.office-group-popup,.word-style-gallery")'),false);
  await roundtrip(w=>matches(w,old),w=>matches(w,changed));
  await saveDocument();
  await reopenSavedOffice(name,target);
  assert.deepEqual(chars((await word()).blocks[3]),changed);
  record('mixed-styles',name,{width,menu,points,start,end,runs,old,changed});
  passed('UI-E041','UI-E039');
}

export async function checkPaperTailSave(context) {
  const {resize,until,evaluate,shot,reopenSavedOffice,project,passed}=context;
  const {scenario,line,word,clickGlyph,press,typing,cursor,status,record,expect,history}=localDocxDriver(context);
  const [name]=tailSaveFixtures;
  const path=join(project,name), suffix=' 07尾词甲', next='未保存乙';
  const archive=()=>unzipSync(readFileSync(path));
  const contents=()=>strFromU8(archive()['word/document.xml']);
  const original=archive();
  await resize(1490,915);
  await scenario(name);
  const p=(await word()).blocks.at(-1);
  assert.ok(p.id.endsWith('00004615'));
  const tail=line('00004615');
  await evaluate(`document.querySelector(${JSON.stringify(tail)}).scrollIntoView({block:'center'})`);
  await clickGlyph(tail,p.text.length);
  const before=await status();
  assert.equal((await cursor()).offset,p.text.length);
  const visibleDirty=()=>evaluate('!!document.querySelector('+JSON.stringify(dirty)+')');
  const focused=()=>evaluate('document.activeElement.matches('+JSON.stringify(paper)+')');
  assert.equal(await focused(),true);
  await typing(suffix);
  await press('s','KeyS',83,primary);
  await until(async()=>contents().includes(suffix) && !(await status()).dirty && !(await visibleDirty()),'last character saved and dirty indicator cleared');
  const saved=await status();
  await expect(tail,p.text+suffix);
  assert.equal((await cursor()).offset,p.text.length+suffix.length);
  assert.ok(saved.revision>before.revision);
  assert.equal(await focused(),true);
  const bytes=readFileSync(path);
  await typing(next);
  await expect(tail,p.text+suffix+next);
  await until(visibleDirty,'second edit marked as unsaved');
  const draft=await status();
  assert.equal(draft.dirty,true);
  assert.deepEqual(readFileSync(path),bytes);
  await shot('docx-tail-save-dirty');
  for(const redo of [false,true,false]){
    await history(redo?'重做':'撤销');
    await expect(tail,p.text+suffix+(redo?next:''));
    await until(async()=>(await status()).dirty===redo && (await visibleDirty())===redo,'return to or leave the savepoint');
  }
  await reopenSavedOffice(name,tail);
  await expect(tail,p.text+suffix);
  assert.equal((await word()).blocks.at(-1).text,p.text+suffix);
  assert.deepEqual(readFileSync(path),bytes);
  assert.equal(contents().split(suffix).length,2);
  assert.equal(contents().includes(next),false);
  assert.deepEqual(archive()['word/styles.xml'],original['word/styles.xml']);
  await shot('docx-tail-save-reopened');
  const snapshot=({cursor,revision,dirty})=>({cursor,revision,dirty});
  record('tail-save',name,{before:snapshot(before),saved:snapshot(saved),draft:snapshot(draft),
    reopened:snapshot(await status()),suffix,next,expected:p.text+suffix});
  passed('UI-E085');
}

export async function checkPaperTwoDrafts(context) {
  const {resize,until,evaluate,shot,mouseClick,activeDocument,host,toggleMax,project,saveDocument,reopenSavedOffice,passed}=context;
  const {scenario,line,select,word,clickGlyph,typing,record,expect,history,observe}=localDocxDriver(context);
  const target=line('00006002'), zoom='.word-zoom-controls input[data-zoom]';
  const info=id=>host.runtime.dispatch('document.status',{id});
  const title=name=>'.tab button.title[aria-label='+JSON.stringify(name)+']';
  const entries=[], steps=[];
  await resize(1630,975);
  const visible=()=>evaluate(`(()=>{
    const p=document.querySelector(${JSON.stringify(target)}),s=getSelection();
    return {paragraph:p?.textContent,zoom:document.querySelector(${JSON.stringify(zoom)})?.value,
      text:s.toString(),direction:s.direction,owner:p?.contains(s.anchorNode),
      dirty:Array.from(document.querySelectorAll('.tab:has(.tab-dirty:not([hidden])) button.title'),b=>b.ariaLabel)};
  })()`);
  const check=async (item,label,allDirty=true)=>{
    await expect(target,item.changed);
    const value=await until(async()=>{
      const state=await visible();
      return state.text===item.selected && state.owner && state.direction==='backward' && state;
    },'return to reverse selection in '+item.selected).catch(async err=>{
      console.error(label,await visible());
      throw err;
    });
    assert.equal(value.zoom,item.zoom);
    for(const doc of entries){
      const {cursor,dirty}=await info(doc.id);
      assert.equal(cursor,doc.cursor);
      if(allDirty){
        assert.equal(dirty,true);
        assert.ok(value.dirty.includes(doc.name));
        assert.deepEqual(readFileSync(join(project,doc.name)),doc.original);
      }
    }
    steps.push({label,...value});
  };
  for(const [i,name] of twoDraftFixtures.entries()){
    if(i)await toggleMax(false);
    const original=readFileSync(join(project,name));
    await scenario(name);
    const id=await activeDocument();
    const old=(await word()).blocks[1].text;
    assert.equal(old,(i?'South':'North')+' gate draft witness');
    const mark=i?'南02':'北01', offset=old.indexOf(' witness');
    await mouseClick('.word-zoom-controls button[aria-label="'+(i?'缩小':'放大')+'"]');
    const scale=(await visible()).zoom;
    await clickGlyph(target,offset);
    await typing(mark);
    const changed=old.slice(0,offset)+mark+old.slice(offset);
    await expect(target,changed);
    const selected=i?'gate':'North',start=old.indexOf(selected);
    assert.equal(await select(target,target,start,start+selected.length,true),selected);
    const item={id,name,original,old,changed,selected,zoom:scale,cursor:(await info(id)).cursor};
    entries.push(item);
    await check(item,'edit '+i);
  }
  const [north,south]=entries;
  assert.notEqual(north.zoom,south.zoom);
  const switchTo=async item=>{
    await mouseClick(title(item.name));
    await until(async()=>await activeDocument()===item.id,'switched draft owner');
    await observe(target);
  };
  await switchTo(north);
  await check(north,'return north');
  await mouseClick(title(north.name)+' ~ .tab-close');
  const close='.editor-close-dialog[open]';
  await observe(close);
  await mouseClick(close+' button[aria-label="取消"]');
  await until(()=>evaluate('!document.querySelector(".editor-close-dialog[open]")'),'dismiss close');
  await check(north,'cancel close');
  await shot('draft-pair-cancel');
  await switchTo(south);
  await check(south,'return south');
  for(const [i,item] of entries.entries()){
    const other=entries[1-i];
    await switchTo(item);
    await check(item,'resume '+i,!i);
    const peer=await info(other.id);
    const insert=i?'south-gate':'North-verified';
    const next=item.changed.replace(item.selected,insert);
    await typing(insert);
    await expect(target,next);
    await history('撤销');
    await expect(target,item.changed);
    await history('重做');
    await expect(target,next);
    assert.equal((await info(other.id)).cursor,peer.cursor);
    assert.equal((await info(other.id)).revision,peer.revision);
    await saveDocument();
    item.cursor=(await info(item.id)).cursor;
    item.expected=next;
    await shot('draft-pair-saved-'+i);
  }
  for(const item of [south,north]){
    if(await activeDocument()!==item.id) await mouseClick(title(item.name));
    await reopenSavedOffice(item.name,target);
    await expect(target,item.expected);
    assert.equal((await word()).blocks[1].text,item.expected);
    await toggleMax(false);
  }
  record('two-drafts',north.name,{steps,expected:entries.map(d=>d.expected)});
  passed('UI-E086');
}
