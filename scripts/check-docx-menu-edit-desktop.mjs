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
// Exercise document commands through the application's installed Edit menu.
import assert from 'node:assert/strict';
import {runNativeMenu} from './check-docx-menu-pages-desktop.mjs';
import {setup} from './check-docx-status-reading-desktop.mjs';
import {book} from './check-docx-story-paper-desktop.mjs';
export {book};
const paper='.document-body .office-page';
const p=b=>paper+' p[data-paragraph="'+b.id+'"]';
const read=w=>w.blocks.slice(0,3).map(b=>({text:b.text,style:b.styleId,runs:b.runs?.map(r=>({
  text:r.text,color:r.color,bold:r.bold,italic:r.italic,font:r.font,size:r.size,fontSize:r.fontSize,
}))}));
function prepare(xml){
  return xml.replace('<w:t>北湾观测站运行手册','<w:rPr><w:b/><w:color w:val="23608B"/></w:rPr><w:t>北湾观测站运行手册')
    .replace('<w:p><w:r><w:t>这份测试','<w:p><w:r><w:t></w:t></w:r></w:p><w:p><w:r><w:t>这份测试');
}
export async function checkNativeEdit(c){
  const key=process.env.MOKREW_DOCX_SCENARIO;
  await runNativeMenu(c,key,async(press,rows,send)=>{
    const id=key.slice(10),transfer=['Copy','Cut','Paste','Special'].includes(id);
    const edit=label=>press('编辑',label);
    const t=await setup(c,book[0],key,transfer?prepare:id==='Marks'?line:undefined);
    const {d}=t;
    const select=async(block,start=2,end=5)=>{
      const target=p(block);await d.observe(target);
      assert.equal(await d.select(target,target,start,end),block.text.slice(start,end));await t.idle();
      return t.read('selected-'+start+'-'+end);
    };
    const available=async(expect,label)=>{
      const entries=await c.until(()=>{
        const entries=rows('编辑');
        return Object.entries(expect).every(([name,ok])=>entries.some(r=>r.route[1]===name&&r.enabled===ok))&&entries;
      },label);
      t.log(label,{entries});return entries;
    };
    if(id==='ClearFormat'||id==='ClearText'){
      await clearTitle(c,t,press,select,id==='ClearFormat');return;
    }
    if(transfer){
      await send('pasteboard/title');
      try{await clipboard(c,t,id,edit,select,available,send)}
      finally{await send('pasteboard/restore');t.log('pasteboard-restored',{})}
      await t.cold('exchange',read);
      c.passed('UI-N0'+({Copy:32,Cut:33,Paste:34,Special:35}[id]));return;
    }
    await ({Clear:clear,All:all,Find:find,Replace:replace,Go:go,Marks:marks}[id])(c,t,edit,select,press,rows,send);
  });
}
async function clipboard(c,t,id,edit,select,available,send){
  const {d}=t;
  const [title,blank,body]=t.word.blocks;
  assert.equal(title.text,'北湾观测站运行手册');assert.equal(blank.text,'');
  const first=read(t.word);t.log('original',{first});
  await t.focus();
  await available({复制:false,剪切:false,粘贴:false,'选择性粘贴…':false},'empty');
  await select(title);
  await available({复制:true,剪切:true,粘贴:false,'选择性粘贴…':false},'empty-with-selection');
  await t.shot('source');
  const cut=id==='Cut';
  await edit(cut?'剪切':'复制');await send('pasteboard/check');
  if(cut){
    await t.wait(1);const cursor=await c.until(async()=>{const point=await d.cursor();return point?.id===title.id&&point.offset===2&&point},'caret at the cut');
    const now=read(await d.word());t.log('cut',{now,cursor});
    assert.equal(now[0].text,'北湾运行手册');
    assert.equal(cursor.id,title.id);assert.equal(cursor.offset,2);
  }else{
    assert.equal((await d.status()).cursor,0);
    assert.deepEqual(read(await d.word()),first);
    assert.equal((await t.read('copy')).selected,'观测站');
  }
  if(id==='Paste'){
    await send('清除/dismiss');
    await available({粘贴:true,'选择性粘贴…':true},'same selection after opening edit menu');
  }
  if(id==='Copy'||cut){
    await t.click(p(blank));await t.idle();
  }else await select(body,0,3);
  await available({粘贴:true,'选择性粘贴…':true},'filled');
  const expected=id==='Copy'||cut?'观测站':'观测站'+body.text.slice(3);
  const index=id==='Copy'||cut?1:2;
  if(id==='Special')return special(c,t,edit,select,expected,first);
  await edit('粘贴');await t.wait(cut?2:1);
  const cursor=await c.until(async()=>{const point=await d.cursor();return point?.id===t.word.blocks[index].id&&point.offset===3&&point},'caret after the three pasted characters');
  const now=read(await d.word());t.log('pasted',{now,cursor});
  assert.equal(now[index].text,expected);
  assert.equal(now[index].runs[0].color,first[0].runs[0].color);assert.equal(now[index].runs[0].bold,true);
  assert.equal(cursor.id,t.word.blocks[index].id);assert.equal(cursor.offset,3);
  if(id==='Paste'){
    const options='.word-paste-result button[aria-label="粘贴选项"]';
    await d.observe(options);await t.shot('options');
    await t.click(options);
    const items=await c.evaluate("Array.from(document.querySelectorAll('.menu [role=menuitemradio]'),n=>[n.ariaLabel,n.ariaChecked])");
    t.log('options',{items});assert.deepEqual(items,[['保留源格式','true'],['匹配目标格式','false'],['仅保留文本','false']]);await t.shot('formats');await d.press('Escape','Escape',27);
  }
  await t.shot('result');
  const steps=cut?2:1;
  for(let i=steps;i>0;i--){
    await d.history('撤销');await t.wait(i-1);
    const current=read(await d.word());t.log('undo-'+i,{current});
    assert.deepEqual(current[1],first[1]);
    if(i===1)assert.deepEqual(current,first);
    else assert.equal(current[0].text,'北湾运行手册');
  }
  for(let i=1;i<=steps;i++){
    await d.history('重做');await t.wait(i);
    const current=read(await d.word());t.log('redo-'+i,{current});
    if(i===steps)assert.deepEqual(current,now);else assert.equal(current[0].text,'北湾运行手册');
  }
}
async function special(c,t,edit,select,expected,first){
  const {d}=t;
  const item=label=>'.menu [role=menuitem][aria-label="'+label+'"]';
  const list=async name=>{
    await edit('选择性粘贴…');
    for(const label of ['带格式文本（HTML）','匹配目标格式','无格式文本'])await d.observe(item(label));
    await t.shot(name);
  };
  await list('cancel');await d.press('Escape','Escape',27);
  assert.equal((await t.read('canceled')).selected,t.word.blocks[2].text.slice(0,3));
  assert.deepEqual(read(await d.word()),first);assert.equal((await d.status()).cursor,0);
  for(const rich of [false,true]){
    if(rich)await select(t.word.blocks[2],0,3);
    await list(rich?'formatted':'plain');
    const w=await t.step(rich?'rich':'plain',()=>t.click(item(rich?'带格式文本（HTML）':'无格式文本')),read);
    const now=read(w);assert.equal(now[2].text,expected);
    assert.equal(now[2].runs[0].color,(rich?first[0]:first[2]).runs[0].color);
    if(!rich){await d.history('撤销');await t.wait(0);assert.deepEqual(read(await d.word()),first)}
  }
}
async function clear(c,t,edit,select,press,rows){
  const title=await t.focus();
  const check=async label=>{
    const before=await t.read(label);
    await press('清除','dismiss');
    const entries=rows('清除');
    assert.deepEqual(entries.map(i=>i.route.at(-1)),['格式','内容']);
    assert.ok(entries.every(i=>i.enabled));
    const after=await t.read('after-'+label);
    t.log(label+'-availability',{entries});await t.shot(label);
    assert.equal(after.at,title.id);assert.equal(before.selected,after.selected);
    assert.deepEqual(read(await t.d.word()),read(t.word));
  };
  await check('caret');await select(title);await check('selection');await t.finish();
  c.passed('UI-N036');
}
async function all(c,t,edit,select,press,rows,send){
  const title=await t.focus();
  const read=async name=>{
    await t.idle();const state=await t.read(name);
    const result=await c.evaluate(`(()=>{
      const endpoint=n=>(n instanceof Element?n:n?.parentElement)?.closest('[data-document-page]')?.dataset.documentPage;
      const sel=getSelection();
      return {from:endpoint(sel.anchorNode),to:endpoint(sel.focusNode),text:sel.toString(),
        cells:document.querySelectorAll('.document-body [data-word-cell-selected]').length}
    })()`);
    result.count=state.count;t.log(name+'-coverage',result);await t.shot(name);return result;
  };
  const whole=()=>c.until(()=>c.evaluate('getSelection().toString().includes("DOCX MASTER END")'),'body selection through last page');
  await edit('全选');await whole();const original=await read('menu');
  assert.equal(original.from,'1');assert.equal(original.to,'6');assert.ok(original.text.includes(title.text));
  await t.focus();await send('select/keyboard');await whole();
  assert.deepEqual(await read('keyboard'),original);
  const inCell=paper+' table tr td p[data-paragraph]';await t.show(inCell);
  await t.d.clickGlyph(inCell,1);await t.idle();
  await edit('全选');await t.d.observe('.document-body [data-word-cell-selected]');const table=await read('table');assert.ok(table.cells>1);
  await edit('全选');await whole();const second=await read('second');assert.equal(second.text,original.text);
  await t.show(p(title));await t.focus();const exit=await read('exit');
  assert.equal(exit.text,'');assert.equal(exit.cells,0);await t.finish();c.passed('UI-N037');
}
const panel='.word-advanced-find[open] ';
const field=title=>panel+'[aria-label="'+title+'"]';
const close=async(c,t)=>{
  await t.click(field('关闭'));
  await c.until(()=>c.evaluate('!document.querySelector(".word-advanced-find[open],.word-find-outline")&&!CSS.highlights.has("echo-word-find")&&!CSS.highlights.has("echo-word-find-all")'),'all hit decorations gone');
  return t.read('closed');
};
async function search(c,t,edit,replacing){
  const {d}=t;await edit(replacing?'替换…':'查找…');await d.observe(field('查找内容'));
  const info=async label=>{
    await t.idle();
    const state=await c.evaluate(`(()=>{
      const root=document.querySelector('.word-advanced-find[open]');
      const input=l=>root.querySelector('[aria-label="'+l+'"]')?.value;
      const results=Array.from(root.querySelectorAll('[data-word-find-result]'));
      return {query:input('查找内容'),replacement:input('替换为'),scope:input('查找范围'),
        focused:document.activeElement?.ariaLabel,total:results.length,
        highlighted:CSS.highlights.get('echo-word-find-all')?.size||0,
        active:results.findIndex(n=>n.ariaSelected==='true'),status:root.querySelector('.word-find-status').textContent};
    })()`);t.log(label,state);await t.shot(label);return state;
  };
  const initial=await info('initial');assert.equal(initial.scope,'main');
  assert.equal(initial.query,replacing?'设备交接':'观测站');
  assert.equal(initial.replacement,'');
  if(!replacing){
    assert.equal(initial.focused,'查找内容');
    await c.call('Input.insertText',{text:'设备交接'});
  }
  await d.observe(panel+'[data-word-find-count="7"]');
  const ready=await info('found');assert.equal(ready.total,7);assert.equal(ready.highlighted,7);
  return info;
}
async function find(c,t,edit,select){
  await select(t.word.blocks[0]);
  const info=await search(c,t,edit,false);
  const move=async(name,title)=>{await t.click(field(title));return info(name)};
  const a=await move('first','下一处匹配'),b=await move('next','下一处匹配'),d=await move('back','上一处匹配');
  assert.ok(a.active>=0);assert.equal(b.active,(a.active+1)%7);assert.equal(d.active,a.active);
  await close(c,t);await t.finish();c.passed('UI-N038');
}
async function replace(c,t,edit,select){
  const {d}=t;
  const heading=t.block('设备交接');
  await select(heading,0,4);
  const info=await search(c,t,edit,true);
  await c.valueOf(field('替换为'),'交接试验');
  await t.click(panel+'[data-word-find-result="设备交接"]');
  const picked=await c.evaluate(`([...CSS.highlights.get('echo-word-find')][0].startContainer.parentElement.closest('[data-paragraph]').dataset.paragraph)`);
  t.log('match',{picked});
  await t.click(field('替换所选'));await t.wait(1);
  await d.observe(panel+'[data-word-find-count="6"]');
  const done=await info('done');assert.equal(done.total,6);assert.ok(done.status.includes('已替换 1'));
  const after=await close(c,t);assert.ok(after.at);assert.equal(after.selected,'设备交接');
  const strings=w=>w.blocks.map(b=>b.text);
  const result=strings(await d.word()),original=strings(t.word);
  const expected=t.word.blocks.map(b=>b.id===picked?b.text.replace('设备交接','交接试验'):b.text);
  assert.notDeepEqual(expected,original);assert.deepEqual(result,expected);
  await d.history('撤销');await t.wait(0);assert.deepEqual(strings(await d.word()),original);
  t.log('undo',{});await d.history('重做');await t.wait(1);assert.deepEqual(strings(await d.word()),result);
  t.log('redo',{});await t.cold('replace',strings);c.passed('UI-N039');
}
async function go(c,t,edit){
  await t.focus();await edit('定位…');
  const screen=panel+'.word-find-goto ',target=screen+'[name=value]';
  await t.d.observe(target);assert.equal(await t.property(screen+'[name=kind]','value'),'page');
  const jump=async value=>{
    await c.valueOf(target,value);await t.click(screen+'button[type=submit]');
    const message=await t.property(screen+'output','textContent');
    const state=await t.read('page-'+value);t.log('jump',{value,message});await t.shot('page-'+value);
    return {message,state};
  };
  const good=await jump('2');assert.match(good.message,/^P2/);assert.equal(good.state.page,'第 2 / 6');
  const bad=await jump('99');assert.match(bad.message,/找不到该位置/);assert.equal(bad.state.page,good.state.page);
  await close(c,t);
  const cursor=await t.d.cursor();t.log('final-caret',{cursor});
  assert.equal(cursor.id,t.block('设备交接').id);assert.equal(cursor.offset,0);
  await t.finish();c.passed('UI-N040');
}
function line(xml){
  return xml.replace(/<w:t>这份测试[^<]*<\/w:t>/u,'<w:t>东四站</w:t><w:br/><w:t>夜班</w:t>');
}
async function marks(c,t,edit,select,press,rows,send){
  const {d}=t;
  const [title,block]=t.word.blocks;
  assert.equal(block.text,'东四站\n夜班');
  const meter=async label=>{
    await t.idle();
    const value=await c.evaluate(`(()=>{
      const pp=document.querySelector(${JSON.stringify(p(block))});
      const pseudo=(n,where)=>n&&getComputedStyle(n,where).content;
      return {paragraph:pseudo(pp,'::after'),soft:pseudo(pp.querySelector('[data-word-soft-break]'),'::before'),
        items:Array.from(document.querySelectorAll('[data-word-format-mark]'),n=>[n.dataset.wordFormatMark,n.textContent])};
    })()`);
    t.log(label,value);await t.shot(label);
    return value;
  };
  await t.focus();
  const initial=await meter('initial');
  await press('视图','显示段落标记',{显示段落标记:false});
  await c.until(()=>rows('视图').some(r=>r.route[1]==='显示段落标记'&&r.checked),'checked after enabling');
  const active=await meter('active');
  assert.ok(active.soft?.includes('↵')||active.items.some(([k,v])=>k==='soft'&&v==='↵'));
  assert.ok(active.paragraph?.includes('¶')||active.items.some(([k,v])=>k==='paragraph'&&v==='¶'));
  await select(title);
  await send('pasteboard/title');
  try{
    await edit('复制');await send('pasteboard/check');t.log('copy',{plain:'观测站'});
  }finally{await send('pasteboard/restore');t.log('pasteboard-restored',{})}
  await t.click('button.word-preview-button:enabled');
  await d.observe('.word-print-preview[open] .word-print-paper');
  const printed=await c.evaluate(`Array.from(document.querySelectorAll('.word-print-sheets .word-print-paper'),n=>({
    marks:n.querySelectorAll('[data-word-format-mark]').length,text:n.textContent,
    pseudo:Array.from(n.querySelectorAll('p,[data-word-soft-break]'),p=>getComputedStyle(p,'::after').content+getComputedStyle(p,'::before').content).join('')
  }))`);
  t.log('preview',{printed});await t.shot('preview');
  assert.equal(printed.length,6);assert.match(printed[0].text,/东四站\s*夜班/u);
  assert.ok(printed.every(page=>!page.marks&&!/[¶↵]/u.test(page.text+page.pseudo)));
  await d.press('Escape','Escape',27);await t.idle();
  await press('视图','显示段落标记',{显示段落标记:true});
  await c.until(()=>rows('视图').some(r=>r.route[1]==='显示段落标记'&&!r.checked),'unchecked after disabling');
  assert.deepEqual(await meter('hidden'),initial);await t.finish();c.passed('UI-N051');
}

async function clearTitle(c,t,press,select,format){
  const {d}=t,heading=await t.focus();
  const details=w=>w.blocks.slice(0,2).map(b=>({
    style:b.styleId,text:b.text,ink:b.runs.flatMap(r=>r.text.split('').map(ch=>[ch,r.color,!!r.bold,r.fontSize]))
  }));
  const start=details(t.word);
  await select(heading);
  if(format){
    const applied=await t.step('red',()=>t.press('字体颜色','home'),details);
    const changed=details(applied);
    const expected=structuredClone(start);
    for(const glyph of expected[0].ink.slice(2,5))glyph[1]='#FF0000';
    assert.deepEqual(changed,expected);await t.shot('direct');
    await select(heading);
    const cleared=await t.step('remove-direct',()=>press('清除','格式'),details);
    assert.deepEqual(details(cleared),start);
  }else{
    const initial=await d.status();
    await press('清除','内容');await t.wait(initial.cursor+1);
    const cursor=await c.until(async()=>{const value=await d.cursor();return value?.id===heading.id&&value.offset===2&&value},'caret at deletion');
    const after=details(await d.word());t.log('cleared',{after,cursor});
    const expected=structuredClone(start);expected[0].text='北湾运行手册';expected[0].ink.splice(2,3);
    assert.deepEqual(after,expected);await t.shot('cleared');
    await d.history('撤销');await t.wait(initial.cursor);
    await c.until(()=>c.evaluate('getSelection().toString()==="观测站"'),'selection restored');
    assert.deepEqual(details(await d.word()),start);await t.read('restored');await t.shot('restored');
    await d.history('重做');await t.wait(initial.cursor+1);assert.deepEqual(details(await d.word()),expected);
    t.log('redone',{expected});
  }
  await t.shot('result');await t.cold('clear',details);c.passed(format?'UI-N153':'UI-N154');
}
