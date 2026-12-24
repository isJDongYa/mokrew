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
import {strFromU8,strToU8,unzipSync} from 'fflate';
import {readFileSync} from 'node:fs';
import {join} from 'node:path';
import {book,open,ribbon,q} from './check-docx-story-paper-desktop.mjs';
import {installMemoryClipboard} from './docx-memory-clipboard.mjs';
export {book,start as openTitleSelection};

const bar='.word-selection-toolbar', button=(label,selector=bar)=>selector+' button[aria-label='+q(label)+']';
const combo=(name,selector=bar)=>selector+' input[aria-label='+q(name)+']';
const title='北湾观测站运行手册', picked='观测站';
const properties=['fontSize','color','bold','italic','eastAsiaFont','asciiFont','underlineStyle','highlightName','highlight','href','characterSpacing','themeColor'];
const chars=p=>p.runs.flatMap(r=>[...r.text].map(text=>Object.fromEntries([['text',text],...properties.filter(k=>r[k]!=null).map(k=>[k,r[k]])])));
const snapshot=w=>w.blocks.slice(0,2).map(p=>({chars:chars(p),paragraph:p.paragraphFormat}));
const rich={'text/plain':'水位','text/html':'<span style="color:#A63021"><a href="https://example.invalid/title">水位</a></span>'};
const menu='.overlay-layer [role="menu"]';
const items=menu+' [role^="menuitem"]';
const palette='.word-font-palette';
export function surface(css){
  const p=document.querySelector(css), result=[];
  const nodes=document.createTreeWalker(p,NodeFilter.SHOW_TEXT);
  while(nodes.nextNode()){
    const node=nodes.currentNode;
    if(node.parentElement.closest('[aria-hidden=true],button,[hidden]'))continue;
    const s=getComputedStyle(node.parentElement);
    for(let i=0;i<node.length;i++){
      const r=new Range();r.setStart(node,i);r.setEnd(node,i+1);
      const rect=r.getBoundingClientRect();
      result.push({c:node.data[i],x:rect.x,y:rect.y,w:rect.width,h:rect.height,font:s.fontFamily,size:s.fontSize,
        color:s.color,weight:s.fontWeight,italic:s.fontStyle,background:s.backgroundColor,line:s.textDecorationLine});
    }
  }
  return result;
}
async function start(ctx,key,{data,prepare,context=false}={}){
  const {evaluate,until,shot,call,passed}=ctx;
  const s=await open(ctx,book[0],key,prepare);
  const {d,idle,log,click,word,save,round,edit}=s;
  const clip=await installMemoryClipboard(ctx);
  if(data)await clip.write(data);
  const head=d.line('E0000000'), body=d.line('E0000001');
  assert.equal(word.blocks[0].text,title);
  const glyphs=(selector=head)=>evaluate('('+surface+')('+q(selector)+')');
  const selected=()=>evaluate('getSelection()?.toString()');
  const visible=selector=>evaluate('!!document.querySelector('+q(selector)+')?.offsetWidth');
  const value=(selector,attr='value')=>evaluate('document.querySelector('+q(selector)+')?.['+q(attr)+']??null');
  const shotAt=async stage=>{await idle();await shot(key+'-'+stage)};
  const event=(type,xy,button='left')=>call('Input.dispatchMouseEvent',{type,button,clickCount:1,buttons:type==='mouseReleased'?0:button==='left'?1:2,...xy});
  const select=async(selector=head,from=2,to=5)=>{
    const boxes=await glyphs(selector);
    const pos=i=>({x:boxes[i].x+1,y:boxes[i].y+boxes[i].h/2});
    const a=pos(from),b=pos(to);
    await event('mousePressed',a);
    for(let i=1;i<=6;i++)await event('mouseMoved',{x:a.x+(b.x-a.x)*i/6,y:a.y+(b.y-a.y)*i/6});
    await event('mouseReleased',b);
    await idle();
    assert.equal(await selected(),boxes.slice(from,to).map(b=>b.c).join(''));
    return pos(from+1);
  };
  const right=async pos=>{
    for(const type of ['mousePressed','mouseReleased'])await event(type,pos,'right');
    await d.observe(menu);await idle();
  };
  const list=()=>evaluate('Array.from(document.querySelectorAll('+q(items)+'),n=>[n.ariaLabel,n.textContent,n.disabled,n.ariaChecked])');
  const choose=async label=>{
    const all=await list();
    const idx=all.findIndex(([name,text])=>name===label||text.trim().startsWith(label));
    assert.ok(idx>=0,'Missing '+label+' in '+q(all));
    const query=await evaluate('(()=>{const item=document.querySelectorAll('+q(items)+')['+idx+'];return "button:nth-child("+([...item.parentNode.children].indexOf(item)+1)+")"})()');
    await click(menu+' '+query+':enabled');
  };
  const esc=async()=>{await d.press('Escape','Escape',27);await idle()};
  const before=snapshot(word),original=await glyphs();
  const pos=await select();
  await d.observe(bar);
  const controls=await evaluate('Array.from(document.querySelectorAll(".word-selection-toolbar button,.word-selection-toolbar input"),n=>[n.ariaLabel,n.value,n.disabled,n.ariaPressed])');
  log('selection',{text:await selected(),controls,original});
  assert.equal(await selected(),picked);
  assert.equal(await value(combo('字号')),'一号');
  assert.equal(await value(combo('字体')),'Arial Unicode MS');
  if(context)await right(pos);
  await shotAt('selection');
  const inspect=async(stage)=>{
    const w=await d.word(),state=snapshot(w);
    await until(async()=>(await glyphs()).map(b=>b.c).join('')===w.blocks[0].text,'paper reflects the current transaction');
    await idle();
    const visual=await glyphs();
    assert.equal(visual.map(b=>b.c).join(''),w.blocks[0].text);
    assert.ok(visual.every(b=>b.w>0 && b.h>0));
    assert.equal(w.blocks[0].styleId,'Title');
    assert.deepEqual(state[0].paragraph.borders,before[0].paragraph.borders);
    log(stage,{text:await selected(),runs:w.blocks[0].runs,paragraph:state[0].paragraph,visual,body:w.blocks[1].runs,bodyStart:(await glyphs(body))[0]});
    return {state,w,visual};
  };
  const finish=async(ids,prior=before,validate=()=>{})=>{
    const now=await inspect('applied');
    if(!ids.includes('097'))assert.notDeepEqual(now.state,prior);
    await validate(now);
    await shotAt('applied');
    await round(async stage=>{
      const current=await inspect(stage);
      assert.deepEqual(current.state,stage==='undo'?prior:now.state);
      if(ids.includes('087') && stage==='undo')assert.equal(await selected(),picked);
      if(ids.includes('097'))assert.equal(current.w.comments.length,stage==='undo'?0:1);
    });
    const {b,changed}=await save();
    const reopened=await inspect('reopened');
    assert.deepEqual(reopened.state,now.state);
    await validate(reopened);
    const xml=strFromU8(b['word/document.xml']);
    log('package',{changed,title:xml.match(/<w:p[ >][\s\S]*?<\/w:p>/u)?.[0]});
    await shotAt('reopened');
    await clip.dispose();
    for(const number of ids)passed('UI-'+(String(number).startsWith('H')?number:'F'+number));
    return {b,xml,changed};
  };
  const run=label=>click((['字体','字号'].includes(label)?combo(label):button(label))+':enabled');
  return {...s,before,original,head,body,clip,select,selected,right,visible,list,choose,value,shotAt,inspect,finish,esc,run,glyphs,pos};
}
function sameOutside(now,before,count=3){
  assert.deepEqual(now[1],before[1]);
  assert.deepEqual(now[0].paragraph,before[0].paragraph);
  const target=now[0].chars, old=before[0].chars;
  assert.deepEqual(target.slice(0,2),old.slice(0,2));
  assert.deepEqual(target.slice(2+count),old.slice(5));
  return target.slice(2,2+count);
}
async function clipboard(ctx,which){
  const paste=which==='paste',cut=which==='cut';
  const {clip,run,log,edit,finish,before,selected,visible,shotAt,d}=await start(ctx,'mini-'+which,{data:paste?{'text/plain':'水位'}:undefined});
  if(!paste){
    if(cut)await edit(()=>run('剪切'));else await run('复制');
    await ctx.until(async()=>!!(await clip.read())['text/html'],'clipboard contains HTML');
    const data=await clip.read();
    log('clipboard',data);
    assert.equal(data['text/plain'],picked);
    assert.match(data['text/html'],/观测站/u);
    assert.doesNotMatch(data['text/html'],/北湾|运行手册|<br/iu);
    assert.match(data['text/html'],/26pt|34\.66|font-size:\s*26/iu);
    if(!cut){
      assert.equal(await selected(),picked);
      assert.equal((await d.status()).cursor,0);
      await shotAt('copied');await clip.dispose();return ctx.passed('UI-F101');
    }
  }else await edit(()=>run('粘贴'));
  assert.equal(await visible(bar),false);
  await ctx.until(async()=>await selected()==='', 'collapse the replaced paper range after the edit is painted');
  await finish([cut?108:102],before,async ({state})=>{
    assert.equal(await selected(),'');
    assert.equal(sameOutside(state,before,cut?0:2).map(c=>c.text).join(''),cut?'':'水位');
  });
}
export const checkCopy=ctx=>clipboard(ctx,'copy');
export const checkPaste=ctx=>clipboard(ctx,'paste');
export const checkCut=ctx=>clipboard(ctx,'cut');

export async function checkOptions(ctx){
  const {d,run,list,log,shotAt,esc,selected,clip}=await start(ctx,'mini-options',{data:rich});
  await run('粘贴选项');await d.observe('.word-paste-preview');
  const choices=await list();
  assert.ok(choices.some(a=>a[1].includes('保留源格式')&&!a[2]),q(choices));
  log('html modes',{choices});await shotAt('modes');
  await esc();assert.equal(await selected(),picked);
  assert.equal((await d.status()).cursor,0);
  await shotAt('cancel');await clip.dispose();ctx.passed('UI-F103');
}
const inherited=(xml,parts)=>{
  const name='word/styles.xml';
  const old=strFromU8(parts[name]);
  const next=old.replace(/(<w:style [^>]*w:styleId="Title"[^>]*>[\s\S]*?<w:rPr>)/u,'$1<w:b/>');
  assert.notEqual(old,next);
  parts[name]=strToU8(next);
  return xml;
};
async function format(ctx,key,number,openCommand,prop,expected,flags={}){
  const {before,run,d,edit,finish,inspect,head,shotAt,selected,click,select,esc,log,value,choose,list,original,idle}=await start(ctx,'mini-'+key,flags);
  const both=async label=>{
    for(const selector of [ribbon,bar])assert.equal(await value(button(label,selector),'ariaPressed'),String(label==='加粗'||label==='斜体'?expected:true));
  };
  if(prop==='bold')assert.ok(before[0].chars.every(r=>r.bold));
  if(flags.option){
    await run(openCommand);await d.observe(flags.popup);
    await shotAt('choices');
    if(flags.popup===menu)log('choices',{items:await list()});
    if(flags.popup===palette){
      const available=await ctx.evaluate('Array.from(document.querySelectorAll(".word-palette-swatch"),n=>[n.ariaLabel,n.ariaPressed,n.dataset.wordThemeColor])');
      log('palette',{available});
      assert.ok(available.some(a=>a[1]==='true'));
    }
    if(flags.popup==='.word-font-combo-menu'){
      const options=await ctx.evaluate('Array.from(document.querySelectorAll(".word-font-combo-option"),n=>[n.ariaLabel,n.textContent,n.ariaSelected])');
      log('font list',{options});
      assert.ok(options.some(a=>a[2]==='true'));
    }
    await esc();
    assert.equal(await selected(),picked);assert.equal((await d.status()).cursor,0);
    await shotAt('cancel');
    await d.clickGlyph(head,1);await idle();await select();await d.observe(bar);
    await run(openCommand);await d.observe(flags.popup);
    if(prop==='eastAsiaFont'){
      await d.observe('.word-font-combo-menu [data-word-font-ready]');
      await ctx.evaluate('document.querySelector('+q(flags.option)+').scrollIntoView({block:"center"});true');
      await idle();
    }
    await edit(()=>flags.popup===menu?choose(flags.option):click(flags.option));
  }else await edit(()=>run(openCommand));
  await d.observe(bar);
  assert.equal(await selected(),picked);
  if(['bold','italic','underlineStyle'].includes(prop))await both(openCommand);
  if(prop==='fontSize'||prop==='eastAsiaFont'){
    const label=prop==='fontSize'?'字号':'字体';
    for(const selector of [ribbon,bar])assert.equal(await value(combo(label,selector)),prop==='fontSize'?'小一':expected);
  }
  if(prop==='color'){
    const bars=await ctx.evaluate('Array.from(document.querySelectorAll(".word-selection-toolbar .word-color-trigger,.document-ribbon .word-color-trigger"),el=>el.style.getPropertyValue("--office-swatch"))');
    log('pen feedback',{bars});assert.ok(bars.filter(b=>b.toUpperCase()===expected).length>=2,q(bars));
  }
  const validate=({state,visual})=>{
    const target=sameOutside(state,before);
    assert.deepEqual(target.map(c=>c[prop]),Array(3).fill(expected));
    for(const [i,box] of visual.entries()){
      const hit=i>=2&&i<5;
      if(!hit)for(const k of ['color','size','font','italic','weight','background','line'])assert.equal(box[k],original[i][k],i+' '+k);
      else if(prop==='bold')assert.ok(Number(box.weight)<600);
      else if(prop==='italic')assert.equal(box.italic,'italic');
      else if(prop==='fontSize')assert.equal(box.size,'32px');
      else if(prop==='underlineStyle')assert.match(box.line,/underline/u);
      else if(prop==='highlightName')assert.equal(box.background,expected==='yellow'?'rgb(255, 255, 0)':'rgb(0, 255, 255)');
      else if(prop==='color')assert.equal(box.color,expected==='#FF0000'?'rgb(255, 0, 0)':'rgb(0, 112, 192)');
    }
  };
  if(prop==='italic'){
    validate(await inspect('on'));await shotAt('on');
    await edit(()=>run(openCommand));
    const off=await inspect('off');
    for(const c of sameOutside(off.state,before))assert.ok(!c.italic&&!c.bold&&c.fontSize===26);
    await edit(()=>run(openCommand));
    return finish([number],off.state,validate);
  }
  if(prop==='highlightName'){await d.clickGlyph(head,1);await idle();assert.equal(await selected(),'')}
  const {xml}=await finish([number],before,validate);
  if(prop==='bold')assert.match(xml,/<w:b w:val="(?:false|0)"\s*\/>/u);
}
export const checkBold=ctx=>format(ctx,'bold',110,'加粗','bold',false,{prepare:inherited});
export const checkItalic=ctx=>format(ctx,'italic',111,'斜体','italic',true);
export const checkUnderline=ctx=>format(ctx,'underline',112,'下划线','underlineStyle','single');
export const checkMark=ctx=>format(ctx,'mark',113,'文字高亮','highlightName','yellow');
export const checkMarkOptions=ctx=>format(ctx,'mark-options',114,'文字高亮选项','highlightName','cyan',{option:'青色',popup:menu});
export const checkColor=ctx=>format(ctx,'color',115,'字体颜色','color','#FF0000');
export const checkColorOptions=ctx=>format(ctx,'color-options',116,'字体颜色选项','color','#0070C0',{option:palette+' button[aria-label="#0070C0"]',popup:palette});
export const checkFamily=ctx=>format(ctx,'family',104,'字体','eastAsiaFont','宋体',{option:'.word-font-combo-option[aria-label="宋体"]',popup:'.word-font-combo-menu'});
export const checkSize=ctx=>format(ctx,'size',105,'字号','fontSize',24,{option:'.word-font-combo-option[aria-label^="小一"]',popup:'.word-font-combo-menu'});

async function steps(ctx,grow){
  const {run,edit,d,finish,inspect,before,selected,shotAt,log,value}=await start(ctx,grow?'mini-grow':'mini-shrink');
  const change=async(label,pt,stage)=>{
    await edit(()=>run(label));
    await d.observe(bar);
    assert.equal(await selected(),picked);
    const now=await inspect(stage);
    for(const c of sameOutside(now.state,before))assert.equal(c.fontSize,pt);
    const feedback=await value(combo('字号'));
    assert.equal(feedback,await value(combo('字号',ribbon)));
    log('lines',{pt,feedback,lines:now.visual.map(c=>c.y+c.h)});
    await shotAt(stage);
    return now.state;
  };
  const first=await change(grow?'增大字号':'减小字号',grow?28:24,'step1');
  const second=await change('增大字号',grow?30:26,'step2');
  if(!grow)assert.deepEqual(second,before);
  await finish([grow?106:107],first);
}
export const checkGrow=ctx=>steps(ctx,true);
export const checkShrink=ctx=>steps(ctx,false);
async function paragraph(ctx,spacing){
  const {run,edit,d,finish,before,log,list,choose,shotAt,original,value}=await start(ctx,spacing?'mini-spacing':'mini-align');
  const name=spacing?'行距':'对齐方式';
  assert.equal(await value(button(name),'title'),name);
  await run(name);await d.observe(menu);
  const choices=await list();log('choices',{choices});
  assert.ok(choices.some(a=>a[3]==='true'&&a[1].startsWith(spacing?'1.0':'左对齐')),q(choices));
  await shotAt('choices');
  await edit(()=>choose(spacing?'1.5':'居中'));
  await finish([spacing?117:118],before,({state,visual})=>{
    assert.deepEqual(state[1],before[1]);
    assert.deepEqual(state[0].chars,before[0].chars);
    assert.deepEqual(state[0].paragraph,{...before[0].paragraph,...(spacing?{lineSpacing:1.5}:{alignment:'center'})});
    if(!spacing)assert.ok(visual[0].x>original[0].x+50);
  });
}
export const checkSpacing=ctx=>paragraph(ctx,true);
export const checkAlign=ctx=>paragraph(ctx,false);
async function painter(ctx,context){
  const {body,log,choose,run,select,edit,idle,shotAt,finish,before,esc,selected}=await start(ctx,context?'mini-context-brush':'mini-brush',{context});
  const pointer=()=>ctx.evaluate('(()=>{const node=document.querySelector('+q(body)+');return [node.closest(".document-body").dataset.wordFormatBrush,getComputedStyle(node).cursor]})()');
  if(context)await choose('格式刷');else await run('格式刷');
  await ctx.until(async()=>(await pointer())[0]==='once','one-shot painter');
  const armed=await pointer();
  log('armed',{armed});await shotAt('armed');
  await edit(()=>select(body,2,6));await idle();
  const cleared=await pointer();log('cleared',{cleared});
  assert.ok(!cleared[0]&&cleared[1]!==armed[1]);
  await esc();await select(body,6,8);assert.equal(await selected(),'用于');
  await finish([context?'094':109],before,({state})=>{
    assert.deepEqual(state[0],before[0]);assert.deepEqual(state[1].paragraph,before[1].paragraph);
    const c=state[1].chars;
    assert.deepEqual(c.slice(0,2),before[1].chars.slice(0,2));assert.deepEqual(c.slice(6),before[1].chars.slice(6));
    for(const v of c.slice(2,6))assert.ok(v.fontSize===26&&v.color==='#000000',q(v));
  });
}
export const checkBrush=ctx=>painter(ctx,false);
export const checkContextBrush=ctx=>painter(ctx,true);

export async function checkPlain(ctx){
  const {choose,list,log,edit,before,finish}=await start(ctx,'mini-plain',{data:rich,context:true});
  log('clipboard commands',{menu:await list(),data:rich});
  await edit(()=>choose('只粘贴文本'));
  await finish(['084'],before,({state})=>{
    const c=sameOutside(state,before,2);
    assert.deepEqual(c,[...'水位'].map(text=>({...before[0].chars[2],text})));
  });
}
export async function checkSpecial(ctx){
  const {choose,selected,d,log,esc,shotAt,list,edit,before,finish,click}=await start(ctx,'mini-special',{data:rich,context:true});
  const formats=async where=>{
    await d.observe(menu+' button[aria-label="无格式文本"]');
    const choices=await list();
    log(where,{choices});await shotAt(where);
    assert.equal(choices.length,3);
    return choices;
  };
  await choose('选择性粘贴');
  const first=await formats('context');
  await esc();
  assert.equal(await selected(),picked);
  await d.press('v','KeyV',86,6);
  assert.deepEqual(await formats('shortcut'),first);
  await esc();
  assert.equal((await d.status()).cursor,0);assert.equal(await selected(),picked);
  await click(button('粘贴选项',ribbon));
  await d.observe(menu+' button[aria-label="选择性粘贴"]');
  await choose('选择性粘贴');
  assert.deepEqual(await formats('ribbon'),first);
  await edit(()=>choose('无格式文本'));
  await finish(['085'],before,({state})=>{
    const c=sameOutside(state,before,2);
    assert.deepEqual(c,[...'水位'].map(text=>({...before[0].chars[2],text})));
  });
  ctx.passed('UI-H004');
}
export async function checkContextParagraph(ctx){
  const {choose,d,log,shotAt,before,finish,value}=await start(ctx,'mini-context-paragraph',{context:true});
  await choose('段落');
  await d.observe('dialog.word-settings[open]');
  const val=await value('dialog [name="spaceAfter"]');
  log('original paragraph',{val});
  await d.fill('spaceAfter','24');await shotAt('dialog');
  await d.submit();
  await finish(['087'],before,({state})=>{
    assert.deepEqual(state[1],before[1]);
    assert.deepEqual(state[0].chars,before[0].chars);
    assert.equal(state[0].paragraph.spaceAfter,24);
  });
}
export async function checkContextFont(ctx){
  const {choose,d,log,shotAt,before,finish,value,select,head,idle,esc}=await start(ctx,'mini-context-font',{context:true});
  await choose('字体');await d.observe('dialog.word-font-dialog[open]');
  const values=await Promise.all(['eastAsiaFont','asciiFont','fontSize'].map(n=>value('dialog [name='+q(n)+']')));
  log('original fonts',{values});
  assert.deepEqual(values,['Arial Unicode MS','Calibri','26']);
  await d.fill('fontSize','20');await shotAt('dialog');await d.submit();
  await d.clickGlyph(head,1);await idle();await select(head,1,6);
  await d.press('d','KeyD',68,4);await d.observe('dialog.word-font-dialog[open]');
  const mixed=await value('dialog [name="fontSize"]');
  log('mixed sizes',{mixed});assert.equal(mixed,'');
  await shotAt('mixed');await esc();
  assert.equal((await d.status()).cursor,1);
  await finish(['086'],before,({state})=>{
    assert.ok(sameOutside(state,before).every(c=>c.fontSize===20));
  });
}

export async function checkContextLink(ctx){
  const prepare=xml=>xml.replace(/(<w:r><w:t>设备交接<\/w:t><\/w:r>)/u,
    '<w:bookmarkStart w:id="901" w:name="DeviceHandover"/>$1<w:bookmarkEnd w:id="901"/>');
  const {choose,word,d,edit,click,log,shotAt,before,finish,value,head,selected}=await start(ctx,'mini-context-link',{context:true,prepare});
  assert.equal(word.bookmarks[0].name,'DeviceHandover');
  await choose('超链接');
  const dialog='dialog.word-link-dialog[open]';
  await d.observe(dialog);
  assert.equal(await value(dialog+' input[aria-label="要显示的文字"]'),picked);
  await click(button('本文档中的位置',dialog));
  await ctx.evaluate('(()=>{const control=document.querySelector(".word-link-dialog select");control.selectedIndex=Array.from(control.options).findIndex(o=>o.text==="DeviceHandover");control.dispatchEvent(new Event("change",{bubbles:true}));return true})()');
  await shotAt('bookmark');
  await edit(()=>click(dialog+' button[type=submit]:enabled'));
  const {xml}=await finish(['096'],before,({state})=>{
    const c=sameOutside(state,before);assert.equal(c.map(v=>v.text).join(''),picked);
    assert.ok(c.every(v=>v.href==='#DeviceHandover'));
  });
  assert.match(xml,/<w:hyperlink[^>]*w:anchor="DeviceHandover"/u);
  const link=head+' a[data-word-bookmark-ref="DeviceHandover"]';
  assert.equal(await value(link,'textContent'),picked);
  await click(link);
  await ctx.until(async()=>(await selected())==='设备交接','bookmark jump');
  log('jump',{selected:await selected()});await shotAt('jump');
}
export async function checkContextComment(ctx){
  const {choose,d,click,log,shotAt,edit,esc,head,select,right,before,finish,idle}=await start(ctx,'mini-context-comment',{context:true});
  const form='.form-popover form',message='复核观测站名称';
  const draft=async()=>{await choose('新建批注');await click(form+' textarea');await d.typing(message);await idle()};
  await draft();await shotAt('draft');await esc();
  assert.equal((await d.status()).cursor,0);
  assert.equal((await d.word()).comments.length,0);
  await d.clickGlyph(head,1);await idle();await right(await select());
  await draft();
  await edit(()=>click(form+' button[type=submit]'));
  const {b,xml}=await finish(['097'],before,({state,w})=>{
    assert.deepEqual(state,before);
    const [c]=w.comments;
    assert.equal(c.text,message);
    assert.deepEqual([c.startParagraphId,c.endParagraphId,c.startOffset,c.endOffset],[w.blocks[0].id,w.blocks[0].id,2,5]);
    log('comment',{comment:c});
  });
  assert.match(xml,/<w:commentRangeStart [^>]+\/>[\s\S]*?观测站[\s\S]*?<w:commentRangeEnd /u);
  assert.ok(strFromU8(b['word/comments.xml']).includes(message));
  const {id}=(await d.word()).comments[0];
  await click(button('批注窗格','.document-reading-controls'));
  await click('[data-word-comment-locate="'+id+'"]');
  const target=await ctx.evaluate('Array.from(CSS.highlights.get("word-comment-selected")??[],m=>{const r=new Range();r.setStart(m.startContainer,m.startOffset);r.setEnd(m.endContainer,m.endOffset);return r.toString()}).join("")');
  assert.equal(target,picked);
  log('located',{target});await shotAt('located');
}

const url='https://example.invalid/title';
const sourceRuns=(xml,parts)=>{
  const rel='word/_rels/document.xml.rels';
  parts[rel]=strToU8(strFromU8(parts[rel]).replace('</Relationships>',
    '<Relationship Id="rIdLocalClipboard" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="'+url+'" TargetMode="External"/></Relationships>'));
  return xml.replace('<w:r><w:t>这份测试手册',
    '<w:r><w:rPr><w:rFonts w:ascii="Georgia" w:hAnsi="Georgia"/><w:b/></w:rPr><w:t>AB</w:t></w:r>'+
    '<w:hyperlink r:id="rIdLocalClipboard"><w:r><w:rPr><w:rFonts w:ascii="Verdana" w:hAnsi="Verdana"/></w:rPr><w:t>CD</w:t></w:r></w:hyperlink><w:r><w:t>手册');
};
async function modes(ctx,source){
  const {click,choose,edit,select,head,body,clip,log,d,finish,before,shotAt,list}=await start(ctx,source?'mini-source':'mini-destination',{prepare:source?sourceRuns:undefined});
  await select(body,0,4);
  await click(button('复制',ribbon));
  const expected=source?'ABCD':'这份测试';
  await ctx.until(async()=>(await clip.read())['text/plain']===expected,'copied body text');
  const data=await clip.read();
  log('copy',{data});
  if(source){
    assert.ok(data['text/html'].includes(url));assert.match(data['text/html'],/Georgia/u);assert.match(data['text/html'],/Verdana/u);
  }
  await select(head);await click(button('粘贴选项',ribbon));
  await d.observe('.word-paste-preview');
  log('options',{options:await list()});await shotAt('menu');
  await edit(()=>choose(source?'保留源格式':'匹配目标格式'));
  const {b,xml}=await finish([source?'H001':'H002'],before,({state})=>{
    const target=sameOutside(state,before,4);
    assert.equal(target.map(c=>c.text).join(''),expected);
    if(source){
      assert.deepEqual(target.map(c=>c.asciiFont),['Georgia','Georgia','Verdana','Verdana']);
      assert.deepEqual(target.map(c=>!!c.bold),[true,true,false,false]);
      assert.deepEqual(target.map(c=>c.href),[undefined,undefined,url,url]);
    }else assert.deepEqual(target,[...expected].map(text=>({...before[0].chars[2],text})));
  });
  if(source){
    assert.ok(strFromU8(b['word/_rels/document.xml.rels']).includes(url));
    assert.ok(xml.match(/<w:hyperlink /gu)?.length>=2);
  }
}
export const checkSource=ctx=>modes(ctx,true);
export const checkDestination=ctx=>modes(ctx,false);
async function plainMultiline(ctx,shortcut){
  const media=unzipSync(readFileSync(join(ctx.project,book[0])))['word/media/image1.png'];
  assert.ok(media.length);
  const data={'text/plain':'水位\n复核','text/html':'<p><a href="'+url+'">水位</a></p><p><b>复核</b></p>','image/png':{base64:Buffer.from(media).toString('base64')}};
  const {d,click,choose,edit,before,finish,log,shotAt,word,idle}=await start(ctx,shortcut?'mini-plain-shortcut':'mini-plain-menu',{data});
  log('clipboard',{html:data['text/html'],plain:data['text/plain'],png:media.length});
  if(shortcut)await edit(()=>d.press('V','KeyV',86,13));
  else{
    await click(button('粘贴选项',ribbon));await d.observe('.word-paste-preview');
    await shotAt('menu');await edit(()=>choose('仅保留文本'));
  }
  await idle();
  const position=await ctx.evaluate('(()=>{const s=getSelection();const p=s.focusNode?.parentElement?.closest("[data-paragraph]");if(!p)return null;const range=new Range();range.selectNodeContents(p);range.setEnd(s.focusNode,s.focusOffset);return [p.textContent,s.isCollapsed,range.toString()]})()');
  log('insertion',{position});
  assert.deepEqual(position,['复核运行手册',true,'复核']);
  const {changed}=await finish(['H003'],before,({w})=>{
    assert.equal(w.blocks.length,word.blocks.length+1);
    assert.deepEqual(w.blocks.slice(0,3).map(p=>p.text),['北湾水位','复核运行手册',word.blocks[1].text]);
    assert.ok(w.blocks.slice(0,2).flatMap(p=>p.runs).every(r=>!r.href&&!r.image&&!r.drawing&&!r.bold));
  });
  assert.ok(!changed.some(s=>s.includes('/media/')||s.endsWith('.rels')));
}
export const checkPlainMenu=ctx=>plainMultiline(ctx,false);
export const checkPlainShortcut=ctx=>plainMultiline(ctx,true);

const formatted={'text/plain':'AB','text/html':'<b style="color:#A63021;font-family:Georgia">AB</b>'};
const pasteMenu=async s=>{
  await s.click(button('粘贴选项',ribbon));await s.d.observe('.word-paste-preview');await s.idle();
};
const preference=async(s,expected,choice,stage)=>{
  await pasteMenu(s);await s.choose('设置默认粘贴…');
  await s.d.observe(menu+' [role=menuitemradio][aria-checked=true]');
  const labels=await s.list();
  s.log(stage,{labels});await s.shotAt(stage);
  assert.equal(labels.length,3);
  assert.ok(labels.find(l=>l[3]==='true')[1].includes(expected));
  await s.choose(choice);
  assert.equal(await s.selected(),picked);
};
export async function checkDefaults(ctx){
  const s=await start(ctx,'mini-defaults',{data:formatted});
  const {edit,d,click,choose,head,select,inspect,log,finish,before,idle,shotAt}=s;
  await preference(s,'保留源格式','仅保留文本','default');
  const paste=async(main)=>{
    if(!main)await pasteMenu(s);
    await edit(()=>main?click(button('粘贴',ribbon)):choose('保留源格式'));
    const {state}=await inspect(main?'default paste':'override paste');
    for(const c of sameOutside(state,before,2))assert.equal(!!c.bold,!main);
    await shotAt(main?'plain':'source');
    await d.history('撤销');await s.wait(0);
    await ctx.until(async()=>(await s.glyphs()).map(c=>c.c).join('')===title,'restore title');
    await d.clickGlyph(head,1);await idle();await select();
    log('undo',{selection:await s.selected()});
  };
  await paste(true);await paste(false);
  await preference(s,'仅保留文本','保留源格式','restore');
  await edit(()=>click(button('粘贴',ribbon)));
  await finish(['H005'],before,({state})=>{for(const c of sameOutside(state,before,2))assert.ok(c.bold&&c.color==='#A63021')});
};
export async function checkRich(ctx){
  const s=await start(ctx,'mini-rich',{data:{'text/plain':'AB'},context:true});
  const {d,esc,right,pos,clip,shotAt,log,list,edit,choose,before,finish}=s;
  await d.observe(button('带格式粘贴',menu)+':disabled');
  await d.observe(button('粘贴',menu)+':enabled');
  log('plain',{choices:await list()});await shotAt('plain');await esc();
  await clip.write(formatted);
  await preference(s,'保留源格式','仅保留文本','default');
  await right(pos);
  await d.observe(button('保留源格式粘贴',menu)+':enabled');
  log('rich',{choices:await list()});await shotAt('rich');
  await edit(()=>choose('保留源格式粘贴'));
  await finish(['083'],before,({state})=>{for(const c of sameOutside(state,before,2))assert.ok(c.bold&&c.color==='#A63021')});
}
export async function checkPersistent(ctx){
  const s=await start(ctx,'mini-persistent',{context:true});
  const {choose,log,body,edit,select,shotAt,esc,selected,before,finish,right,value,inspect}=s;
  const buttonCss=button('持续格式刷',menu);
  const cursor=()=>ctx.evaluate('(()=>{const p=document.querySelector('+q(body)+');return [p.closest(".document-body").dataset.wordFormatBrush,getComputedStyle(p).cursor]})()');
  const normal=await cursor();
  assert.equal(await value(buttonCss,'ariaPressed'),'false');
  assert.equal(await value(buttonCss,'title'),'持续格式刷');
  await choose('持续格式刷');
  await ctx.until(async()=>(await cursor())[0]==='persistent','persistent painter');
  log('armed',{normal,pointer:await cursor()});
  const apply=async(a,b)=>{
    let pos;
    await edit(async()=>{pos=await select(body,a,b)});
    assert.equal((await cursor())[0],'persistent');
    log('persisted',{a,b,pointer:await cursor()});
    return pos;
  };
  const pos=await apply(2,6);
  const first=await inspect('first');
  await right(pos);assert.equal(await value(buttonCss,'ariaPressed'),'true');
  await shotAt('active');await esc();
  assert.equal((await cursor())[0],'persistent');
  await apply(8,10);await esc();assert.deepEqual(await cursor(),normal);
  await select(body,6,8);assert.equal(await selected(),'用于');
  await finish(['095'],first.state,({state})=>{
    assert.deepEqual(state[0],before[0]);assert.deepEqual(state[1].paragraph,before[1].paragraph);
    assert.ok(state[1].chars.every((v,i)=>v.fontSize===(i>=2&&i<6||i>=8&&i<10?26:11)));
  });
}
