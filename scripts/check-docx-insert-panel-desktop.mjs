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
import {strFromU8} from 'fflate';
import {open,book,action,ribbon,page,q} from './check-docx-story-paper-desktop.mjs';
import {installMemoryClipboard} from './docx-memory-clipboard.mjs';
import {clickWordRibbon} from './docx-ribbon-controls.mjs';

export {book};
export const mixed=['docx-04-multilingual-formatting.docx'];
export const reservoir=['docx-20-reservoir-table-register.docx'];
const para=p=>'.document-body p[data-paragraph="'+p.id+'"]';
const tab=name=>ribbon+' [data-office-tab="'+name+'"]';
const button=name=>'button[aria-label="'+name+'"]';
const picker='.word-table-picker ';
const custom='.word-table-dimensions ';
const grid=(r,c)=>picker+button(r+' 行 × '+c+' 列');
const tbls=w=>w.blocks.filter(b=>b.type==='table');
const texts=t=>t.rows.map(row=>row.cells.map(c=>c.blocks.map(b=>b.text).join('\n')));
const measure=t=>[t.rows.length,t.rows[0].cells.length,t.width,t.layout,t.columns,texts(t)];
const same=w=>w.blocks.map(p=>p.type==='table'?measure(p):[p.text,p.styleId,p.runs?.map(r=>[r.text,r.bold,r.italic,r.color,r.fontSize])]);
const caret=(p,x)=>({id:p.id,offset:x});
async function initialize(ctx,key,files=book,index=1,start){
  const clip=await installMemoryClipboard(ctx);
  const c=await open(ctx,files[0],key);
  const {d,idle,click,word,log,edit,round,save}=c;
  const p=word.blocks[index];
  const line=para(p);
  const offset=start??p.text.length;
  await d.clickGlyph(line,offset);
  const point=async()=>{
    const r=await d.cursor();return r&&{id:r.id,offset:r.offset};
  };
  const aim=async (p,i)=>{
    const want=caret(p,i);
    await ctx.until(async()=>q(await point())===q(want),'paper target '+q(want));
  };
  await aim(p,offset);
  const launch=async name=>{
    await click(tab('insert'));await clickWordRibbon(ctx,button(name));await idle();
  };
  const move=async s=>{await ctx.call('Input.dispatchMouseEvent',{type:'mouseMoved',...await ctx.mousePoint(s)});await idle()};
  const fill=async(s,val)=>{
    await click(s);
    await ctx.call('Input.dispatchKeyEvent',{type:'keyDown',key:'a',code:'KeyA',modifiers:4,windowsVirtualKeyCode:65,commands:['selectAll']});
    await ctx.call('Input.dispatchKeyEvent',{type:'keyUp',key:'a',code:'KeyA',modifiers:4,windowsVirtualKeyCode:65});
    await d.typing(String(val));await idle();
    assert.equal(await ctx.evaluate('document.querySelector('+q(s)+').value'),String(val));
  };
  const press=async(key='Escape',code=27)=>{await d.press(key,key,code);await idle()};
  const change=async(label,run,check=same)=>{
    const before=check(await d.word());
    await edit(run);
    const w=await d.word(),after=check(w);
    assert.notDeepEqual(after,before);
    await ctx.shot(key+'-'+label);
    log(label,{cursor:await point()});
    await round(async phase=>{
      assert.deepEqual(check(await d.word()),phase==='undo'?before:after);
      log(phase,{step:label,caret:await point()});
    });
    return w;
  };
  const reopen=async(check=same)=>{
    const before=check(await d.word());
    const saved=await save();
    const w=await d.word();
    assert.deepEqual(check(w),before);
    await ctx.shot(key+'-reopened');
    return {w,...saved,xml:strFromU8(saved.b['word/document.xml'])};
  };
  return {...c,launch,move,fill,press,aim,point,change,reopen,p,line,offset,clip};
}
export const checkGrid=ctx=>tablePanel(ctx,'grid',3,4);
export const checkMatrix=ctx=>tablePanel(ctx,'matrix',2,3);
export const checkConvert=ctx=>tablePanel(ctx,'convert',2,2);
export const checkMore=ctx=>tablePanel(ctx,'more',12,3,'default');
export const checkFixed=ctx=>tablePanel(ctx,'fixed',12,4,'fixed');
export const checkWindow=ctx=>tablePanel(ctx,'window',12,4,'window');
export const checkContents=ctx=>tablePanel(ctx,'contents',12,4,'contents');
async function tablePanel(ctx,name,rows,cols,sizing){
  const key='insert-'+name;
  const {click,launch,idle,move,d,log,press,change,fill,aim,word,p,line,offset,reopen,point}=await initialize(ctx,key,sizing&&sizing!=='default'?reservoir:book);
  const launchTable=async()=>{
    await launch('表格');await d.observe(picker+'[role=grid]');
  };
  const openCustom=async()=>{
    await click(picker+button('更多行列'));await d.observe(custom+'input');
  };
  const next=picker+button('表格转换成文本');
  await launchTable();
  await d.observe(next+':disabled');
  const preview=async (r,c)=>{
    await move(grid(r,c));
    const caption=await d.text('.word-table-picker-size');
    assert.equal(caption,r+' 行 × '+c+' 列');
    const active=await ctx.evaluate('Array.from(document.querySelectorAll(".word-table-picker-row"),row=>Array.from(row.children,cell=>cell.hasAttribute("data-preview")))');
    assert.deepEqual(active,Array.from({length:8},(_,i)=>Array.from({length:24},(_,j)=>i<r&&j<c)));
    log('preview',{caption,rows:r,cols:c});
    await ctx.shot(key+'-'+r+'x'+c);
  };
  const submit=custom+'button[type=submit]';
  const row=custom+'input[aria-label="行数"]',column=custom+'input[aria-label="列数"]';
  if(!sizing){
    if(name==='matrix'){await preview(1,1);await preview(2,3);await preview(8,24)}
    await preview(rows,cols);
    await move(picker+button('更多行列'));
    assert.equal(await ctx.evaluate('document.querySelectorAll(".word-table-picker [data-preview]").length'),0);
    assert.equal(await d.text('.word-table-picker-size'),'插入表格');
    await ctx.shot(key+'-leave');
  }else{
    await openCustom();
    await fill(row,rows);await fill(column,cols);
    await click(custom+button('取消'));
    assert.equal((await d.status()).cursor,0);
    assert.deepEqual(same(await d.word()),same(word));
    await d.clickGlyph(line,offset);await launchTable();await openCustom();
    if(name==='fixed'){
      for(const [s,v] of [[row,0],[row,1001],[column,64]]){
        await fill(s,v);await click(submit);
        assert.equal((await d.status()).cursor,0);
        assert.equal(await ctx.evaluate('document.querySelector('+q(s)+').validity.valid'),false);
        await ctx.shot(key+'-invalid-'+v);
        await fill(s,3);
      }
    }
    await fill(row,rows);await fill(column,cols);
    const select=custom+'select';
    if(sizing!=='default'){
      await ctx.evaluate('(()=>{const s=document.querySelector('+q(select)+');s.value='+q(sizing)+';s.dispatchEvent(new Event("change",{bubbles:true}));return true})()');
      assert.equal(await ctx.evaluate('document.querySelector('+q(select)+').value'),sizing);
      if(sizing==='fixed')await fill(custom+'input[aria-label="列宽（厘米）"]',2.1);
    }
    await ctx.shot(key+'-confirm');
  }
  const changed=await change('table',()=>click(sizing?submit:grid(rows,cols)));
  const t=tbls(changed)[0];
  assert.equal(tbls(changed).length,tbls(word).length+1);
  assert.deepEqual(measure(t).slice(0,2),[rows,cols]);
  assert.deepEqual(tbls(changed).slice(1).map(measure),tbls(word).map(measure));
  const first=t.rows[0].cells[0].blocks[0];
  log('new table',{table:measure(t),first:first.id,caret:await point()});
  await aim(first,0);
  await d.observe(tab('table'));
  if(name==='convert'){
    for(const [i,value] of [...'甲乙丙丁'].entries()){
      const target=t.rows[Math.floor(i/2)].cells[i%2].blocks[0];
      if(i)await click(para(target));
      await aim(target,0);
      await change('cell-'+i,()=>d.typing(value));
    }
    const original=[['甲','乙'],['丙','丁']];
    assert.deepEqual(texts(tbls(await d.word())[0]),original);
    await launchTable();
    await d.observe(next+':enabled');await click(next);
    await d.observe('.word-table-conversion-preview');
    await ctx.shot(key+'-separators');
    assert.equal(await ctx.evaluate('document.querySelector(".word-table-conversion-preview").closest("form").querySelector("select").value'),'tab');
    const result=await change('text',()=>click('form:has(.word-table-conversion-preview) button[type="submit"]'));
    log('converted',{text:result.blocks.slice(2,4).map(b=>b.text)});
    assert.deepEqual(result.blocks.slice(2,4).map(b=>b.text),['甲\t乙','丙\t丁']);
    assert.deepEqual(tbls(result).map(measure),tbls(word).map(measure));
  }else{
    if(name==='more'){
      await change('first',()=>d.typing('首格'));
      assert.equal(texts(tbls(await d.word())[0])[0][0],'首格');
    }
    if(sizing==='fixed')assert.equal(t.layout,'fixed');
    if(sizing==='window')assert.equal(t.width.value,100);
    if(sizing==='contents')assert.notEqual(t.layout,'fixed');
    await click(para(first));await d.observe(tab('table')+'.office-context-tab');
    await click(tab('table'));await d.observe(tab('table')+'[aria-selected=true]');
    await ctx.shot(key+'-context');
  }
  const {xml}=await reopen();
  if(name==='convert')assert.match(xml,/<w:tab[ />]/u);
  ctx.passed(key);
}


const panel='.word-symbol-panel ';
const recentSel=panel+'[data-word-symbol-section=recent] ';
const standardSel=panel+'[data-word-symbol-section=common] ';
const glyphs=ctx=>ctx.evaluate('Array.from(document.querySelectorAll('+q(recentSel+'[data-word-symbol]')+'),n=>n.dataset.wordSymbol)');
export const checkRecent=ctx=>symbols(ctx,'recent','①→①');
export const checkUnit=ctx=>symbols(ctx,'unit','÷㎏');
export const checkGreek=ctx=>symbols(ctx,'greek','β℃');
export const checkMarks=ctx=>symbols(ctx,'marks','©‰…');
export const checkBoxes=ctx=>symbols(ctx,'boxes','☐☑☒');
export const checkNumber=ctx=>symbols(ctx,'number','⑫');
export const checkSymbol=ctx=>symbols(ctx,'detail','∑');
export const checkSubset=ctx=>symbols(ctx,'subset','∇↑',mixed);
async function symbols(ctx,mode,sequence,files=book){
  const key='insert-'+mode;
  const c=await initialize(ctx,key,files,1,4);
  const {click,launch,idle,move,d,log,press,change,fill,aim,word,p,line,offset,reopen,point,clip}=c;
  const compare=w=>w.blocks.map(b=>[b.type,b.text,b.styleId,b.runs?.filter(r=>r.symbol).map(r=>r.symbol)]);
  const paper=i=>p.text.slice(0,offset)+sequence.slice(0,i)+p.text.slice(offset);
  const expect=async i=>{
    await d.expect(line,paper(i));
    await aim(p,offset+i);
  };
  const gallery=async()=>{
    await launch('符号');
    await d.observe(panel+button('其他符号…'));
  };
  let initial;
  for(const [i,item] of [...sequence].entries()){
    await gallery();
    const displayed=await glyphs(ctx);
    initial??=displayed;
    if(i===0)await ctx.shot(key+'-open');
    let commit;
    if(mode==='detail'||mode==='subset'){
      for(const cancel of i||mode==='subset'?[false]:[true,false]){
        if(!cancel&&mode==='detail')await gallery();
        await click(panel+button('其他符号…'));
        await d.fill('font','Songti SC');await d.fill('subset',i?'arrows':'math');await d.fill('common',item);
        const preview=await ctx.evaluate('(()=>{const n=document.querySelector("dialog .word-settings-preview");return [n.textContent,n.style.fontFamily]})()');
        log('symbol-dialog',{item,preview});
        assert.ok(preview[0].includes('U+'+item.codePointAt(0).toString(16).toUpperCase().padStart(4,'0')));
        assert.match(preview[1],/Songti/u);
        await ctx.shot(key+'-dialog-'+i+(cancel?'-cancel':''));
        if(cancel){
          await press();assert.equal((await d.status()).cursor,0);await d.expect(line,p.text);
          await d.clickGlyph(line,offset);
        }
      }
      commit=d.submit;
    }else if(mode==='number'){
      await click(panel+button('编号'));
      await d.fill('number','12');await d.fill('kind','circle');
      assert.equal(await d.text('.word-settings-preview'),item);
      await ctx.shot(key+'-preview');commit=d.submit;
    }else{
      const section=mode==='recent'?recentSel:standardSel;
      commit=()=>click(section+button(item));
    }
    await change('item-'+i,commit,compare);
    const current=await d.word();
    log('character',{item,displayed,point:await point(),text:current.blocks[1].text,slots:current.blocks[1].runs.filter(r=>r.symbol).map(r=>r.symbol)});
    await expect(i+1);
    if(mode!=='boxes')assert.equal(current.blocks[1].text,paper(i+1));
    if(mode==='number')assert.deepEqual(current.blocks[1].numbering,p.numbering);
  }
  if(mode==='recent'){
    await gallery();
    assert.deepEqual(await glyphs(ctx),initial);
    assert.equal(new Set(initial).size,initial.length);
    await ctx.shot(key+'-order');
    await press();
    const added=[...'＋－÷㎏㎜㎝㎡ɑɡαβθ℃©®＠＆'];
    for(const [i,v] of added.entries()){
      await gallery();await c.edit(()=>click(standardSel+button(v)));
      await aim(p,offset+sequence.length+i+1);
    }
    await gallery();
    const final=await glyphs(ctx);
    assert.equal(final.length,32);assert.deepEqual(final,[...added.reverse(),...initial].slice(0,32));
    await ctx.shot(key+'-capacity');log('capacity',{initial,final});await press();
    await c.round(async phase=>log(phase,{text:(await d.word()).blocks[1].text}));
  }
  if(mode==='unit'){
    assert.equal(await d.select(line,line,offset,offset+sequence.length),sequence);
    await click(tab('home'));await clickWordRibbon(ctx,button('复制'));
    await ctx.until(async()=> (await clip.read())['text/plain']===sequence,'exact clipboard characters');
    log('clipboard',{text:(await clip.read())['text/plain']});
    await d.clickGlyph(line,offset+sequence.length);await aim(p,offset+2);
    await change('delete',()=>d.press('Backspace','Backspace',8),compare);
    await d.expect(line,paper(1));
    const index=(await d.status()).cursor;
    await d.history('撤销');await c.wait(index-1);
    await d.expect(line,paper(2));
  }
  if(mode==='greek'){
    const style=()=>ctx.evaluate('(()=>{const p=document.querySelector('+q(line)+');return Array.from(p.querySelectorAll("span"),s=>[s.textContent,getComputedStyle(s).fontSize,getComputedStyle(s).verticalAlign]).filter(t=>t[0])})()');
    await change('type',()=>d.typing('测温'),compare);
    await d.expect(line,p.text.slice(0,offset)+sequence+'测温'+p.text.slice(offset));
    const runs=await style();log('style',{runs});
    const selected=runs.filter(r=>/[β℃测温]/u.test(r[0]));
    assert.ok(selected.length);assert.equal(new Set(selected.map(r=>q(r.slice(1)))).size,1);
  }
  if(mode==='boxes'){
    for(let i=0;i<3;i++){
      await d.clickGlyph(line,offset+i);
      assert.equal(await d.select(line,line,offset+i,offset+i+1),sequence[i]);
    }
    assert.equal((await d.status()).cursor,3);
  }
  const {w,xml}=await reopen(compare);
  assert.equal(w.blocks[0].text,word.blocks[0].text);
  if(mode==='boxes'){
    assert.deepEqual([...xml.matchAll(/<w:sym w:font="Wingdings 2" w:char="(\w+)"\/>/gu)].map(m=>m[1]),['00A3','0052','0051']);
    await d.expect(line,paper(3));
  }
  if(mode==='detail'||mode==='subset')assert.match(xml,/<w:sym [^>]*Songti SC/u);
  if(mode==='marks'||mode==='unit')await d.expect(line,paper(sequence.length));
  ctx.passed(key);
}


export const review=['docx-05-tracked-changes-comments.docx'];
export async function checkComment(ctx){
  const c=await initialize(ctx,'insert-comment',review,1,2);
  const {d,p,line,word,idle,click,change,log,reopen,press}=c;
  const pop='.form-popover';
  const before=w=>w.comments.map(({text,startParagraphId,startOffset,endParagraphId,endOffset,referenceOffset})=>[text,startParagraphId,startOffset,endParagraphId,endOffset,referenceOffset]);
  const original=before(word);
  const note='核准记录表';
  const open=async(source,action)=>{
    assert.equal(await d.select(line,line,2,11,true),p.text.slice(2,11));
    await click(tab(source));await clickWordRibbon(ctx,button(action));
    await d.observe(pop+' textarea');await idle();
    const controls=await ctx.evaluate('Array.from(document.querySelectorAll(".form-popover textarea,.form-popover input,.form-popover button"),n=>[n.tagName,n.type,n.placeholder,n.value])');
    await click(pop+' textarea');await d.typing(note);
    if(!prior||source==='review')await ctx.shot('insert-comment-'+source);
    return controls;
  };
  let prior;
  for(const [source,action] of [['insert','批注'],['review','新建批注']]){
    const controls=await open(source,action);
    if(prior)assert.deepEqual(controls,prior);
    prior=controls;
    await press();
    assert.equal((await d.status()).cursor,0);
    assert.deepEqual(before(await d.word()),original);
    log('cancel',{source,controls});
  }
  await open('insert','批注');
  const after=await change('add',()=>click(pop+' button[type=submit]'),before);
  const comments=before(after);
  const extra=comments.find(x=>x[0]===note);
  assert.deepEqual(extra,[note,p.id,2,p.id,11,11]);
  assert.deepEqual(comments.filter(x=>x[0]!==note),original);
  log('comment',{extra,original,selection:p.text.slice(2,11)});
  const appearance=w=>w.blocks.map(b=>[b.text,b.styleId,b.runs?.flatMap(r=>Array.from(r.text,g=>[g,r.bold,r.italic,r.color,r.fontSize,r.fontFamily,r.styleId]))]);
  const {w}=await reopen(before);assert.deepEqual(appearance(w),appearance(word));
  ctx.passed('insert-comment');
}
export const checkLink=ctx=>hyperlink(ctx,false);
export const checkWrite=ctx=>hyperlink(ctx,true);
async function hyperlink(ctx,span){
  const key=span?'insert-selection':'insert-link';
  const c=await initialize(ctx,key,book,4,2);
  const {d,p,line,word,idle,click,launch,change,log,reopen,fill}=c;
  const form='dialog.word-link-dialog[open] ';
  const field=label=>form+'input[aria-label="'+label+'"]';
  const ok=form+'button[type=submit]';
  const url='https://example.org/manual';
  const display=span?p.text.slice(1,12):'操作指南';
  const tip='查看指南';
  const style=p=>p.runs.flatMap(r=>[...r.text].map(c=>[c,r.bold,r.italic,r.fontSize,r.fontFamily,r.eastAsiaFont,r.asciiFont,r.color,r.underlineStyle]));
  const props=w=>w.blocks[4].runs.map(r=>[r.text,r.href,r.linkTip]);
  const assertTarget=async()=>{
    log('after-close',{selection:await ctx.evaluate('getSelection().toString()'),cursor:await c.point(),runs:props(await d.word())});
    await ctx.until(()=>ctx.evaluate('getSelection().toString()==='+q(display)),'reselect hyperlink '+display);
    const actual=await ctx.evaluate('getSelection().toString()');
    log('reselection',{actual});
  };
  if(span){
    assert.equal(await d.select(line,line,1,12,true),display);
    assert.ok(new Set(style(p).slice(1,12).map(r=>q(r.slice(1)))).size>1);
  }
  await launch('链接');await d.observe(ok+':disabled');
  const modes=await ctx.evaluate('Array.from(document.querySelectorAll(".word-link-modes button"),n=>n.ariaLabel)');
  assert.deepEqual(modes,['原有文件或网页','本文档中的位置','电子邮件地址']);
  assert.equal(await ctx.evaluate('document.querySelector('+q(field('要显示的文字'))+').value'),span?display:'');
  if(!span)await fill(field('要显示的文字'),display);
  await click(form+button('屏幕提示…'));await fill(field('屏幕提示'),tip);
  await d.observe(ok+':disabled');await ctx.shot(key+'-empty');
  await fill(field('网址'),url);await d.observe(ok+':enabled');await ctx.shot(key+'-ready');
  const apply=async stage=>change(stage,async()=>{
    await click(ok);await ctx.until(()=>ctx.evaluate('!document.querySelector("dialog.word-link-dialog")'),'close link form');
    await idle();await assertTarget();await ctx.shot(key+'-target-'+stage);
  },props);
  const changed=await apply('add');
  const linked=(w,url,tip)=>w.blocks[4].runs.filter(r=>r.href===url&&r.linkTip===tip).map(r=>r.text).join('');
  assert.equal(linked(changed,url,tip),display);
  if(span)assert.deepEqual(style(changed.blocks[4]),style(p));
  else assert.equal(changed.blocks[4].text,p.text.slice(0,2)+display+p.text.slice(2));
  log('link',{modes,runs:props(changed)});
  if(span){
    await d.select(line,line,2,4);await launch('链接');
    await d.observe('dialog.word-link-dialog[aria-label=编辑超链接]');
    await click(form+button('屏幕提示…'));
    await fill(field('屏幕提示'),'新提示');await fill(field('网址'),url+'2');
    const modified=await apply('edit');
    assert.equal(linked(modified,url+'2','新提示'),display);
    assert.deepEqual(style(modified.blocks[4]),style(p));
  }
  const {w,xml}=await reopen(props);
  assert.match(xml,/<w:hyperlink /u);if(span)assert.deepEqual(style(w.blocks[4]),style(p));
  ctx.passed(key);
}


export const pictures=[book[0],'docx-23-valve-marker-pictures.docx'];
export const checkPicture=ctx=>picture(ctx,false);
export const checkGallery=ctx=>picture(ctx,true);
async function picture(ctx,both){
  const key=both?'insert-gallery':'insert-picture';
  const {readFileSync,writeFileSync}=await import('node:fs');
  const {join}=await import('node:path');
  const {unzipSync}=await import('fflate');
  const c=await initialize(ctx,key,both?[pictures[1]]:book,1,4);
  const {p,line,word,launch,d,click,press,log,change,reopen,idle}=c;
  const picker='.path-picker[open] ';
  const row=path=>picker+'.path-picker-list[aria-busy=false] .path-picker-row[data-path='+q(path)+']';
  const data=pictures.slice(0,both?2:1).map((n,i)=>{
    const file=unzipSync(readFileSync(join(ctx.project,n)))['word/media/image1.png'];
    const path=join(ctx.project,'local-'+i+'.png');
    writeFileSync(path,file,{flag:'wx'});
    const size=new DataView(file.buffer,file.byteOffset,file.length);
    return {file,width:size.getUint32(16),height:size.getUint32(20),path};
  });
  const openFiles=async()=>{
    await launch('插入图片选项');
    const menu='[role=menuitem][aria-label=本地图片]';
    await d.observe(menu);
    await ctx.shot(key+'-local-'+(firstOpen?'initial':'return'));
    firstOpen=false;
    await click(menu);await d.observe(row(data[0].path));
  };
  const pics=w=>w.blocks[1].runs.filter(r=>r.image).map(r=>r.image);
  const fingerprint=w=>w.blocks.map(b=>[b.text,b.styleId,b.runs?.filter(r=>r.image).map(r=>[r.image.resourceId,r.image.width,r.image.height,r.image.placement])]);
  let firstOpen=true;
  await openFiles();await ctx.shot(key+'-cancel');await press();
  assert.deepEqual(fingerprint(await d.word()),fingerprint(word));assert.equal((await d.status()).cursor,0);
  await d.clickGlyph(line,4);await openFiles();
  await click(row(data[0].path));
  if(both){
    const at=await ctx.mousePoint(row(data[1].path));
    for(const type of ['mousePressed','mouseReleased'])await ctx.call('Input.dispatchMouseEvent',{type,...at,modifiers:4,button:'left',buttons:+(type==='mousePressed'),clickCount:1});
  }
  for(const {path} of data)await d.observe(row(path)+'[aria-selected=true]');
  await ctx.shot(key+'-files');
  const changed=await change('insert',async()=>{
    await click(picker+'.path-picker-accept:enabled');
    await d.observe(line+' [data-word-picture][data-selected]');
    await d.observe(tab('picture')+'[aria-selected=true]');
    await idle();
    assert.equal(await ctx.evaluate('document.querySelectorAll('+q(line+' [data-word-picture][data-selected]')+').length'),1);
  },fingerprint);
  const images=pics(changed);
  log('inline',{input:data.map(d=>[d.width,d.height]),images:images.map(i=>[i.resourceId,i.width,i.height,i.placement])});
  assert.equal(images.length,data.length);assert.equal(changed.blocks[1].text,p.text);
  assert.equal(changed.blocks[1].runs[0].text,p.text.slice(0,4));
  for(const [i,image] of images.entries()){
    assert.equal(image.placement,'inline');
    assert.ok(Math.abs(image.width/image.height-data[i].width/data[i].height)<.005);
  }
  const {b,w}=await reopen(fingerprint);
  const rel=strFromU8(b['word/_rels/document.xml.rels']);
  pics(w).forEach(({resourceId:id},i)=>{
    assert.deepEqual(b[id],data[i].file);assert.ok(rel.includes(id.slice(5)));
  });
  ctx.passed(key);
}


export const registers=['docx-40-field-register.docx'];
export const fieldFiles=['docx-56-field-context-register.docx'];
const fieldsOf=(w,p)=>w.fields.filter(f=>f.paragraphId===p.id).map(f=>[f.instruction.trim(),f.result,f.representation]);
const updateOne=async(ctx,c,p)=>{
  const {click,d,idle}=c;
  const f=(await d.word()).fields.find(f=>f.paragraphId===p.id);
  assert.ok(f);
  await click(tab('reference'));
  await clickWordRibbon(ctx,button('更新选定域'));
  const s='.form-popover select';
  await d.observe(s);
  await ctx.evaluate('(()=>{const n=document.querySelector('+q(s)+');n.value='+q(f.id)+';n.dispatchEvent(new Event("change",{bubbles:true}));return true})()');
  assert.equal(await ctx.evaluate('document.querySelector('+q(s)+').value'),f.id);
  await click('.form-popover button[type=submit]');await idle();
};
export const checkStatic=ctx=>insertDate(ctx,'static',book,false);
export const checkDynamic=ctx=>insertDate(ctx,'dynamic',book,true);
export const checkDate=ctx=>insertDate(ctx,'dated',registers,false);
export const checkDateField=ctx=>insertDate(ctx,'english',registers,true);
async function insertDate(ctx,name,files,update){
  const key='insert-'+name;
  const c=await initialize(ctx,key,files,1,4);
  const {d,p,line,click,idle,launch,change,log,reopen,word}=c;
  const english=name==='english',mask=english?'MM/dd/yyyy':'yyyy年M月d日';
  await launch('日期和时间');
  await d.fill('locale',english?'en-US':'zh-CN');
  await d.fill('mask',mask);await d.fill('update',update);
  const preview=await d.text('.word-settings-preview');
  const date=preview.split(' · ')[0];
  assert.match(date,english?/^\d\d\/\d\d\/\d{4}$/u:/^\d{4}年\d+月\d+日$/u);
  await ctx.shot(key+'-form');
  const inspect=w=>[w.blocks[1].text,fieldsOf(w,p)];
  const after=await change('add',d.submit,inspect);
  const [text,fields]=inspect(after);
  assert.equal(text,p.text.slice(0,4)+date+p.text.slice(4));
  assert.deepEqual(fields,update?[[String.raw`DATE \@ "${mask}"`,date,'simple']]:[]);
  log('date',{preview,text,fields});
  if(english){
    await updateOne(ctx,c,p);
    await ctx.until(()=>ctx.evaluate('!document.querySelector(".form-popover")'),'finish refreshing date');
    await idle();
    const current=await d.word();
    log('refresh',{fields:fieldsOf(current,p),cursor:(await d.status()).cursor});
    assert.deepEqual(same(current).slice(2),same(word).slice(2));
    assert.deepEqual(inspect(current),inspect(after));
    await ctx.shot(key+'-refreshed');
  }
  const {w,xml}=await reopen(inspect);
  assert.deepEqual(same(w).slice(2),same(word).slice(2));
  if(update)assert.ok(xml.includes(mask));
  ctx.passed(key);
}

export const checkMark=ctx=>insertPageField(ctx,false);
export const checkCodes=ctx=>insertPageField(ctx,true);
async function insertPageField(ctx,custom){
  const key=custom?'insert-code':'insert-page';
  const c=await initialize(ctx,key,custom?fieldFiles:book,1,5);
  const {d,click,idle,launch,log,p,line,change,reopen,word}=c;
  const code=custom?'PAGE \\q "GaugeAudit"':'PAGE';
  const check=w=>[w.blocks.map(b=>b.text),fieldsOf(w,p)];
  await launch('域');await d.fill('category','pages');await d.fill('fieldName','PAGE');
  assert.equal(await ctx.evaluate('document.querySelector("dialog.word-settings input[name=result]").value'),'1');
  if(custom){
    await d.fill('instruction',code);await d.fill('result','1');await d.fill('complex',true);
  }
  const preview=await d.text('.word-settings-preview');
  assert.ok(preview.includes(code)&&preview.endsWith('1'));
  await ctx.shot(key+'-dialog');
  const added=await change('field',d.submit,check);
  assert.deepEqual(fieldsOf(added,p),[[code,'1',custom?'complex':'simple']]);
  log('field',{preview,added:fieldsOf(added,p)});
  if(custom){
    await click(tab('reference'));await clickWordRibbon(ctx,button('显示域代码'));
    await d.observe(line+' [data-word-field-code]');
    assert.ok((await d.text(line+' [data-word-field-code]')).includes(code));
    await ctx.shot(key+'-code');
    await clickWordRibbon(ctx,button('显示域代码'));await idle();await ctx.shot(key+'-result');
    assert.ok(!(await d.text(line)).includes('GaugeAudit'));
  }else{
    const title=word.blocks[0];
    await d.clickGlyph(para(title),3);
    const paged=await change('page',async()=>{await launch('分页符')},check);
    const at=()=>ctx.evaluate('document.querySelector('+q(line)+').closest("[data-document-page]").dataset.documentPage');
    assert.equal(await at(),'2');assert.deepEqual(fieldsOf(paged,p),[[code,'1','simple']]);
    const refreshed=await change('refresh',()=>updateOne(ctx,c,p),check);
    assert.deepEqual(fieldsOf(refreshed,p),[[code,'2','simple']]);
    log('refresh',{page:await at(),fields:fieldsOf(refreshed,p)});
  }
  const {xml,w}=await reopen(check);
  if(custom)assert.ok(xml.includes('GaugeAudit'));
  await d.expect(line,w.blocks.find(b=>b.id===p.id).text);
  ctx.passed(key);
}


export const storyInput=['docx-90-spillway-separate-stories.docx'];
export const countRows=['docx-81-spillway-review-count-and-anchors.docx'];
export const checkCountBox=ctx=>countStory(ctx,'box');
export const checkCountFoot=ctx=>countStory(ctx,'footnote');
export const checkCountEnd=ctx=>countStory(ctx,'endnote');
export const checkCountBody=ctx=>countStory(ctx,'body',false);
export const checkCountTable=ctx=>countStory(ctx,'table',false);
async function countStory(ctx,kind,extra=true){
  const key='count-story-'+kind;
  const c=await initialize(ctx,key,extra?storyInput:countRows);
  const {d,click,idle,word,line,launch,change,log,press,reopen}=c;
  const target=kind==='body'?line:kind==='table'?para(tbls(word)[0].rows[0].cells[0].blocks[0]):
    kind==='box'?'[data-word-text-box="900"] [data-word-box-paragraph="0"]':
      '[data-word-note-key="'+kind+':'+(kind==='footnote'?9:11)+'"] [data-word-paper-text]';
  const report=w=>[w.blocks.filter(p=>p.type==='paragraph').map(p=>p.text),tbls(w).map(texts),
    w.blocks.flatMap(b=>b.runs?.flatMap(r=>r.image?.box?.paragraphs?.map(b=>b.text)??[])??[]),
    w.footnotes.map(n=>n.text),w.endnotes.map(n=>n.text)];
  const panel='dialog.word-count-panel[open] ';
  const read=async label=>{
    await d.clickGlyph(line,3);
    await click(tab('review'));await clickWordRibbon(ctx,button('字数统计'));
    await d.observe(panel+'input[type=checkbox]');
    const state=()=>ctx.evaluate('({included:document.querySelector("dialog.word-count-panel input[type=checkbox]").checked,value:Number(document.querySelectorAll("[data-word-count]")[1].textContent.replaceAll(",","")),status:document.querySelector(".word-count-status").textContent})');
    const full=await state();
    assert.equal(full.included,true);await ctx.shot(key+'-'+label+'-full');
    await click(panel+'input[type=checkbox]');const body=await state();
    assert.equal(body.included,false);assert.equal(full.status,body.status);
    await ctx.shot(key+'-'+label+'-body');
    await click(panel+'input[type=checkbox]');assert.deepEqual(await state(),full);
    log(label,{full,body});await press();return {full,body};
  };
  const before=await read('before');
  await d.observe(target);await d.clickGlyph(target,2);await idle();
  const after=await change('type',()=>d.typing('验'),report);
  const which=['body','table','box','footnote','endnote'].indexOf(kind);
  const previous=report(word);report(after).forEach((v,i)=>{
    if(i===which){assert.ok(q(v).includes('验'));assert.equal(q(v).replace('验',''),q(previous[i]))}
    else assert.deepEqual(v,previous[i]);
  });
  const added=await read('added');
  // Each target is inside a Latin word. One Chinese glyph splits it into
  // two Latin words, adding two counted units, but only one character.
  const changed=q(report(after)[which]).match(/[A-Za-z]+验[A-Za-z]+/u)?.[0];
  assert.ok(changed);log('split-word',{changed});
  assert.equal(added.full.value,before.full.value+2);
  assert.equal(added.body.value,before.body.value+(extra?0:2));
  await d.history('撤销');await c.wait(0);
  assert.deepEqual(await read('undo'),before);
  await d.history('重做');await c.wait(1);
  await reopen(report);
  await click('button.document-mode[aria-label="编辑"]');
  assert.deepEqual(await read('reopened'),added);
  ctx.passed(key);
}
