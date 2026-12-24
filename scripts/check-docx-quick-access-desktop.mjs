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
import {readFileSync,readdirSync} from 'node:fs';
import {join} from 'node:path';
import {unzipSync,strFromU8} from 'fflate';
import {book,openTitleSelection} from './check-docx-mini-ribbon-desktop.mjs';
import {sha,q,ribbon} from './check-docx-story-paper-desktop.mjs';
export {book};

const base=ribbon+' .office-quick-actions';
const action=id=>base+' [data-word-quick='+q(id)+']';
const arrow=base+' .word-quick-menu';
const entry=(name,root='.overlay-layer [role=menu]')=>root+' button[aria-label='+q(name)+']';
const title='北湾观测站运行手册',picked='观测站';
const standard=['save','pdf','print','preview','undo','redo'];
const menuLabels=['显示功能区','显示功能区分组名','功能区按钮居中','功能区自动折叠','自定义命令'];
const commands=['新建','打开','保存','输出为PDF','打印','打印预览','直接打印','手动双面打印','撤消','恢复','其他命令…'];
const defaultChecks=[false,false,true,true,true,true,false,false,true,true,null];
const tab=id=>ribbon+' [data-office-tab='+q(id)+']';
const panel='dialog.word-print-preview[open]';
async function start(ctx,slug){
  const s=await openTitleSelection(ctx,'quick-'+slug);
  const {d,log,visible,click,idle,selected,shotAt,clip}=s;
  const {project,evaluate,passed,until,mousePoint,call}=ctx;
  const file=join(project,book[0]);
  const source=sha(readFileSync(file));
  const initial=await d.status();
  const read=fn=>evaluate('('+fn+')()');
  const order=()=>read(()=>[...document.querySelectorAll('.office-quick-actions [data-word-quick]')].filter(n=>n.offsetWidth).map(n=>n.dataset.wordQuick));
  const key=async(name,code)=>{await d.press(name,name,code);await idle()};
  const rows=()=>read(()=>[...document.querySelectorAll('.overlay-layer [role=menu]')].map(menu=>[...menu.querySelectorAll('button')].map(b=>[b.ariaLabel,b.ariaChecked===null?null:b.ariaChecked==='true',b.disabled])));
  const menu=async()=>{
    await click(arrow);
    await d.observe(entry('自定义命令'));
    const [items]=await rows();
    assert.deepEqual(items.slice(0,5).map(x=>x[0]),menuLabels);
    return items;
  };
  const sub=async()=>{
    await menu();
    await click(entry('自定义命令'));
    await d.observe(entry('其他命令…'));
    const [,opts]=await rows();
    assert.deepEqual(opts.map(v=>v[0]),commands);
    return opts;
  };
  const change=async(id,label,on)=>{
    const opts=await sub(),old=opts.find(v=>v[0]===label);
    assert.equal(old[1],!on,label);
    await click(entry(label));
    await until(async()=>await visible(action(id))===on,'update toolbar '+id);
    log('toggle',{id,label,on,order:await order()});
  };
  const hover=async id=>{
    const point=await mousePoint(action(id));
    await call('Input.dispatchMouseEvent',{type:'mouseMoved',...point});
    const tooltip='.workbench-hint[role=tooltip]';
    await d.observe(tooltip);
    const hint=await s.value(tooltip,'textContent');
    log('hint',{id,point,hint});
    await shotAt('hint-'+id);
    return hint;
  };
  const status=async stage=>{
    const {cursor,revision,dirty}=await d.status();
    const result={stage,cursor,revision,dirty,selection:await selected(),order:await order(),
      active:await read(()=>document.activeElement.className),title:(await d.word()).blocks[0].text};
    log(stage,result);return result;
  };
  const done=async(ids,unchanged=true)=>{
    const result=await status('final');
    if(unchanged){
      assert.equal(result.revision,initial.revision);
      assert.equal(result.cursor,initial.cursor);
      assert.equal(result.dirty,false);
      assert.equal(result.title,title);
      assert.equal(sha(readFileSync(file)),source);
    }
    await shotAt('final');
    await clip.dispose();
    for(const id of ids)passed('UI-F'+id);
  };
  assert.deepEqual(await order(),standard);
  return {...s,source,file,initial,read,key,order,rows,menu,sub,change,hover,status,done};
}
export async function checkMenu(ctx) {
  const {key,menu,rows,selected,esc,shotAt,done,log,read}=await start(ctx,'menu');
  const root=await menu();
  assert.deepEqual(root.slice(0,4).map(v=>v[1]),[true,false,true,true]);
  await shotAt('root');
  await esc();
  assert.equal(await selected(),picked);
  await menu();
  await key('Home',36);
  for(let i=0;i<4;i++)await key('ArrowDown',40);
  assert.equal(await read(()=>document.activeElement.ariaLabel),'自定义命令');
  await key('ArrowRight',39);
  const [first,items]=await rows();log('custom',{first,items});
  const marks=await read(()=>[...document.querySelectorAll('[role=menuitemcheckbox]')].map(b=>{
    const check=b.querySelector('svg,.icon');
    return [b.ariaLabel,b.ariaChecked==='true',!!check&&getComputedStyle(check).visibility==='visible'&&check.getBoundingClientRect().width>0];
  }));
  log('visible check marks',{marks});
  assert.equal(marks.length,14);
  for (const [label,checked,rendered] of marks)assert.equal(checked,rendered,label);
  assert.deepEqual(items.map(v=>v[0]),commands);
  assert.deepEqual(items.map(v=>v[1]),defaultChecks);
  await shotAt('custom');
  await key('ArrowLeft',37);
  assert.equal((await rows()).length,1);
  assert.equal(await read(()=>document.activeElement.ariaLabel),'自定义命令');
  await esc();
  assert.equal((await rows()).length,0);assert.equal(await selected(),picked);
  await done(['074','079']);
}
export async function checkHistory(ctx){
  const {click,d,selected,edit,change,wait,initial,head,status,done,shotAt,save,idle}=await start(ctx,'history');
  const can=async(id,enabled)=>d.observe(action(id)+(enabled?':enabled':':disabled'));
  const undo=async()=>{
    await click(action('undo'));await wait(initial.cursor);
    await d.expect(head,title);
    await can('redo',true);
    assert.equal(await selected(),picked);
  };
  await can('undo',false);await can('redo',false);
  await edit(()=>d.typing('渔'));
  await d.expect(head,title.replace(picked,'渔'));
  await can('undo',true);await can('redo',false);
  await change('undo','撤消',false);await shotAt('no-undo');
  await change('undo','撤消',true);await can('undo',true);
  await undo();
  await status('undo');await shotAt('undo');
  await change('redo','恢复',false);await shotAt('no-redo');
  await change('redo','恢复',true);await can('redo',true);
  await click(action('redo'));await wait(initial.cursor+1);
  await d.expect(head,title.replace(picked,'渔'));await can('redo',false);
  await status('redo');await shotAt('redo');
  await undo();
  await edit(()=>d.typing('港'));
  await can('redo',false);
  await d.expect(head,title.replace(picked,'港'));
  await status('diverged');await shotAt('diverged');
  await undo();await click(action('redo'));await wait(initial.cursor+1);
  await save();await idle();assert.equal((await d.word()).blocks[0].text,title.replace(picked,'港'));
  await done(['072','073','149','150'],false);
}

export const checkSave=ctx=>saveTitle(ctx,false);
export const checkFileSave=ctx=>saveTitle(ctx,true);
async function saveTitle(ctx,fromFile){
  const {d,source,file,head,change,click,edit,round,order,initial,status,done,shotAt,select,selected,idle,read,log}=await start(ctx,fromFile?'file-save':'save');
  const mark='澜',changed=title.replace(picked,mark);
  await edit(()=>d.typing(mark));
  await d.expect(head,changed);
  await round(async stage=>{await status(stage);await d.expect(head,stage==='undo'?title:changed)});
  const before=(await d.word()).blocks[0];
  if(!fromFile){
    await change('save','保存',false);
    await shotAt('hidden');
    await change('save','保存',true);
    assert.deepEqual(await order(),standard);
  }
  assert.equal(sha(readFileSync(file)),source);
  await select(head,2,3);
  assert.equal(await selected(),mark);
  await shotAt('before');
  if(fromFile){
    await click(ribbon+' .office-file-menu');
    await click(entry('保存','.word-file-menu'));
  }else await click(action('save'));
  await ctx.until(async()=>!(await d.status()).dirty,'clean');
  await idle();
  const after=await status('saved');
  assert.equal(after.cursor,initial.cursor+1);
  assert.equal(after.selection,mark);
  assert.ok(await read(()=>document.activeElement.matches('.document-body')||document.activeElement.closest('.document-body')!==null));
  const bytes=readFileSync(file);
  const xml=strFromU8(unzipSync(bytes)['word/document.xml']);
  assert.notEqual(sha(bytes),source);
  assert.equal(xml.split(mark).length,2);
  log('disk',{sha:sha(bytes),title:xml.match(/<w:p[ >][\s\S]*?<\/w:p>/u)?.[0]});
  await shotAt('saved');
  await ctx.reopenSavedOffice(book[0],head);
  await d.expect(head,changed);
  const reopened=(await d.word()).blocks[0];
  assert.equal(reopened.styleId,before.styleId);
  const props=p=>p.runs.map(({text,bold,fontSize,eastAsiaFont,color})=>({text,bold,fontSize,eastAsiaFont,color}));
  assert.deepEqual(props(reopened),props(before));
  log('reopened',{style:reopened.styleId,runs:props(reopened)});
  await done(fromFile?['022']:['068','143'],false);
}
async function ribbonSetup(ctx,key){
  const s=await start(ctx,key);
  const {read,shotAt,log,idle,menu,click,visible}=s;
  const state=async step=>{
    await idle();
    const data=await read(()=>{
      const r=document.querySelector('[data-word-ribbon]'),b=r.querySelector('.office-ribbon-body'),g=r.querySelector('.office-group-track');
      const root=document.querySelector('.document-body');
      const rect=n=>{const {x,y,width:w,height:h}=n.getBoundingClientRect();return {x,y,w,h}};
      const captions=[...g.querySelectorAll('.office-group-slot[data-office-group=inline]:not([inert]) .office-group-caption')].filter(n=>n.offsetWidth&&getComputedStyle(n).visibility!=='hidden')
        .map(n=>({label:n.textContent,box:rect(n),controls:rect(n.previousElementSibling)}));
      const hits=[...g.querySelectorAll('.office-group-slot[data-office-group=inline]:not([inert]) button:enabled')].filter(n=>n.offsetWidth&&getComputedStyle(n).visibility!=='hidden').map(n=>{
        const {x,y,w,h}=rect(n);return [n.ariaLabel,x,y,w,h,n.contains(document.elementFromPoint(x+w/2,y+h/2))];
      });
      return {body:rect(b),root:rect(root),group:rect(g),room:rect(g.parentElement),peek:r.hasAttribute('data-word-peek'),sheet:root.scrollTop,
        tab:r.querySelector('[aria-selected=true][data-office-tab]')?.dataset.officeTab,captions,hits};
    });
    log(step,data);
    await shotAt(step);return data;
  };
  const flip=async(i,from)=>{
    const items=await menu();
    assert.equal(items[i][1],from);
    await click(entry(menuLabels[i]));await idle();
    assert.ok(!await visible(entry('自定义命令')));
  };
  return {...s,state,flip};
}
export async function checkNames(ctx){
  const {flip,state,click,selected,done,idle}=await ribbonSetup(ctx,'names');
  const a=await state('before');
  assert.equal(a.captions.length,0);assert.ok(a.body.h>50);
  await flip(0,true);
  const hidden=await state('folded');
  assert.equal(hidden.body.h,0);assert.ok(hidden.root.h>a.root.h+50);
  assert.equal(hidden.sheet,a.sheet);
  await click(tab('home'));
  const transient=await state('peek');
  assert.ok(transient.peek&&transient.body.h>50&&transient.hits.length);
  await flip(0,false);
  const restored=await state('restored');
  assert.equal(restored.root.h,a.root.h);assert.equal(restored.sheet,a.sheet);assert.ok(!restored.peek);
  assert.equal(await selected(),picked);
  await flip(1,false);
  for(const width of [1790,850,640]){
    if(width!==1790){await ctx.resize(width,959);await idle()}
    const b=await state('names-'+width);
    if(width===1790)assert.ok(b.captions.length>=4);
    assert.ok(b.body.h>a.body.h+10);
    for(const {label,box,controls} of b.captions){
      assert.ok(label.trim());assert.ok(box.y+0.5>=controls.y+controls.h);
      assert.ok(box.y+box.h<=b.body.y+b.body.h+0.5);
    }
  }
  await flip(1,true);await done(['075','076']);
}
export async function checkCenter(ctx){
  const {flip,state,click,done,idle}=await ribbonSetup(ctx,'center');
  for(const width of [1790,760]){
    await ctx.resize(width,980);await idle();
    await click(tab('review'));
    for(const [mode,centered] of [['center',true],['start',false]]){
      const b=await state(mode+width);
      const spare=b.room.w-b.group.w;
      assert.ok(Math.abs(b.group.x-b.room.x-(centered?Math.max(0,spare/2):0))<2);
      if(width===1790)assert.ok(spare>60);
      assert.ok(b.hits.length>0);
      assert.deepEqual(b.hits.filter(h=>!h[5]),[]);
      await click(tab('home'));
      assert.equal((await state(mode+'-home-'+width)).tab,'home');
      await click(tab('review'));
      await flip(2,centered);
    }
  }
  await done(['077']);
}
export async function checkAuto(ctx) {
  const {click,flip,done,state,idle,head,d,visible}=await ribbonSetup(ctx,'auto');
  for(const enabled of [true,false]){
    await ctx.resize(1760,990);await idle();
    if(!enabled)await flip(3,true);
    await flip(0,true);
    await click(tab('insert'));
    const a=await state('insert-'+enabled);
    assert.equal(a.peek,enabled);assert.equal(a.tab,'insert');
    await ctx.resize(819,970);await idle();
    await click(tab('home'));
    const b=await state('home-'+enabled);assert.equal(b.peek,enabled);
    await d.clickGlyph(head,4);await idle();
    const result=await state('paper-'+enabled);
    assert.equal(result.peek,false);assert.equal(result.body.h===0,enabled);
    assert.equal(await visible('.overlay-layer [role=menu]'),false);
    if(enabled)await flip(0,false);
  }
  await done(['078']);
}
export async function checkLayout(ctx){
  const {sub,change,click,shotAt,log,order,selected,key,done,read}=await start(ctx,'layout');
  const dialog='dialog.word-quick-editor[open]';
  const lists=()=>read(()=>[...document.querySelectorAll('.word-quick-editor select')].map(s=>[...s.options].map(o=>o.value)));
  const open=async()=>{await sub();await click(entry('其他命令…'))};
  await open();
  const initial=await lists();
  log('lists',{initial});
  assert.deepEqual(initial,[['new','open','direct','manual','save-as'],standard]);
  await click(entry('下移',dialog));await click(entry('下移',dialog));
  await click(entry('添加',dialog));
  const draft=await lists();log('draft',{draft});
  assert.deepEqual(draft[1],['pdf','print','save','preview','undo','redo','new']);
  await shotAt('draft');
  await click(entry('取消',dialog));assert.deepEqual(await order(),standard);
  await open();assert.deepEqual(await lists(),initial);
  await click(entry('下移',dialog));await click(entry('确定',dialog));
  assert.deepEqual(await order(),['pdf','save','print','preview','undo','redo']);
  await shotAt('moved');await open();await click(entry('下移',dialog));
  await key('Escape',27);assert.deepEqual(await order(),['pdf','save','print','preview','undo','redo']);
  await click(arrow);await click(entry('恢复默认快捷工具栏'));
  assert.deepEqual(await order(),standard);assert.equal(await selected(),picked);
  await done(['151']);
}
export async function checkDirect(ctx) {
  const {change,hover,log,order,done,shotAt}=await start(ctx,'direct');
  for(const [id,label] of [['direct','直接打印'],['manual','手动双面打印']]) {
    await change(id,label,true);
    const hint=await hover(id);assert.equal(hint,label);
    const ids=await order();assert.ok(ids.includes('print')&&ids.includes('preview')&&ids.includes(id));
    log('direct action',{hint,ids,printed:false});
    await change(id,label,false);
    assert.deepEqual(await order(),standard);
  }
  await done(['147','148']);
}
const scope=panel+' [data-word-print-scope]';
const printed=panel+' .word-print-sheets .word-print-paper';
const pages=()=>[...document.querySelectorAll('.word-print-sheets .word-print-paper')].map(p=>+p.dataset.wordPrintPage);
const fileButton=ribbon+' .office-file-menu';
const submenu='.word-file-submenu:not([hidden])';
async function printSetup(ctx,slug){
  const s=await start(ctx,slug);
  const {idle,d,read,visible,value,click,log,shotAt,selected}=s;
  const {until,project}=ctx;
  const history=()=>readdirSync(project).sort();
  const files=history();
  const editor=()=>read(()=>{
    const body=document.querySelector('.document-body');
    const heading=body.querySelector('[data-paragraph]');
    const {x,y,width,height}=heading.getBoundingClientRect();
    return {top:body.scrollTop,left:body.scrollLeft,scale:getComputedStyle(heading).fontSize,rect:[x,y,width,height],
      pages:[...body.querySelectorAll('.office-page[data-document-page]')].map(p=>+p.dataset.documentPage)};
  });
  const before=await editor();log('before',{before});
  const ready=async(label,stage)=>{
    await d.observe(panel+(label==='导出 PDF'?' [data-word-print-export-pdf]:enabled':' [data-word-print]:enabled'));await idle();
    const info=await read(()=>{
      const d=document.querySelector('dialog.word-print-preview[open]');
      return {name:d.ariaLabel,scope:d.querySelector('[data-word-print-scope]')?.value,copies:d.querySelector('[data-word-print-copies]')?.value,
        direction:d.querySelector('.word-print-orientation')?.textContent,duplex:d.querySelector('[data-word-print-duplex]')?.value,
        summary:d.querySelector('.word-print-status-manual:not([hidden])')?.textContent,
        pages:[...d.querySelectorAll('.word-print-sheets .word-print-paper')].map(p=>({i:+p.dataset.wordPrintPage,label:p.dataset.wordPrintLabel,width:p.style.inlineSize,height:p.style.blockSize,text:p.textContent.slice(0,28)}))};
    });
    log(stage,info);assert.equal(info.name,label);
    assert.deepEqual(info.pages.map(p=>p.i),before.pages);
    assert.ok(info.pages.length>1);assert.match(info.pages[0].text,/北湾观测站运行手册/u);
    await shotAt(stage);
    return info;
  };
  const close=async stage=>{
    await click(entry('关闭',panel));
    await until(async()=>!await visible(panel),'closed print dialog');
    await idle();const after=await editor();
    log(stage,{after,text:await selected(),newFiles:history().filter(f=>!files.includes(f))});
    assert.deepEqual(before,after);assert.equal(await selected(),picked);
    assert.deepEqual(history(),files);
  };
  return {...s,ready,close,before};
}
export async function checkPrint(ctx){
  const {change,click,hover,ready,close,done,log,order,d}=await printSetup(ctx,'print');
  await change('print','打印',false);
  await change('print','打印',true);
  assert.deepEqual(await order(),standard);
  assert.match(await hover('print'),/打印.*(⌘|Ctrl\+)P/u);
  await click(action('print'));
  const left=await ready('打印','quick');
  assert.equal(left.copies,'1');assert.equal(left.duplex,'simplex');
  await close('cancel');
  await click(fileButton);
  await click(entry('打印','.word-file-commands'));
  const right=await ready('打印','file');
  assert.deepEqual(left,right);
  await close('back');
  await d.press('p','KeyP',80,process.platform==='darwin'?4:2);
  const shortcut=await ready('打印','shortcut');
  assert.deepEqual(shortcut,right);
  await close('shortcut-back');
  await change('direct','直接打印',true);
  const hint=await hover('direct');assert.equal(hint,'直接打印');
  log('compare',{ordinary:'打印',hint,printSubmitted:false});
  await change('direct','直接打印',false);
  await done(['070','145']);
}
export async function checkPreview(ctx){
  const {change,click,hover,ready,close,done,order,d}=await printSetup(ctx,'preview');
  await change('preview','打印预览',false);
  await change('preview','打印预览',true);
  assert.deepEqual(await order(),standard);
  assert.match(await hover('preview'),/打印预览.*(⌘⌥|Ctrl\+Alt\+)P/u);
  await click(action('preview'));
  const first=await ready('打印预览','preview');
  await close('return');
  await d.press('p','KeyP',80,process.platform==='darwin'?5:3);
  const shortcut=await ready('打印预览','shortcut');
  assert.deepEqual(shortcut,first);
  await close('shortcut-return');
  await done(['071','146']);
}
export async function checkPdf(ctx){
  const {change,click,hover,ready,close,done,order,d}=await printSetup(ctx,'pdf');
  await change('pdf','输出为PDF',false);
  await change('pdf','输出为PDF',true);
  assert.deepEqual(await order(),standard);
  assert.equal(await hover('pdf'),'输出为 PDF');
  await click(action('pdf'));
  const left=await ready('导出 PDF','quick');
  await d.observe(panel+' [data-word-print-export-pdf].primary-button');
  await close('cancel');
  await click(fileButton);await click(entry('导出 PDF','.word-file-commands'));
  const right=await ready('导出 PDF','file');
  assert.deepEqual(left,right);
  await close('back');
  await done(['069','144']);
}
async function fileSection(s){
  const {click,key,read,log,shotAt}=s;
  await click(fileButton);await key('Home',36);
  const label=()=>read(()=>document.activeElement.ariaLabel);
  for(let i=0;i<15 && await label()!=='打印';i++)await key('ArrowDown',40);
  assert.equal(await label(),'打印');
  await key('ArrowRight',39);
  const children=await read(()=>[...document.querySelectorAll('.word-file-submenu > button')].map(n=>[n.ariaLabel,n.textContent,n.matches(':focus')]));
  log('print submenu',{children});
  assert.deepEqual(children.map(n=>n[0]),['打印','打印预览','手动双面打印']);
  assert.ok(children[0][2]);assert.equal(children[0][1],'打印…');
  await shotAt('submenu');
}
export async function checkFilePrint(ctx){
  const s=await printSetup(ctx,'file-print');
  const {click,key,read,log,shotAt,ready,close,done,before,idle,visible,value}=s;
  await fileSection(s);
  await key('ArrowLeft',37);assert.equal(await visible(submenu),false);
  assert.equal(await read(()=>document.activeElement.ariaLabel),'打印');
  await key('ArrowRight',39);await key('Enter',13);
  const main=await ready('打印','print');
  assert.equal(main.copies,'1');assert.equal(main.scope,'all');assert.match(main.direction,/\d+ × \d+ mm/u);
  await ctx.valueOf(scope,'range');await idle();
  const input=panel+' [data-word-print-range]';
  await click(input);
  await ctx.evaluate('document.querySelector('+q(input)+').select()');
  await ctx.call('Input.insertText',{text:'2-3'});
  await ctx.until(async()=>q(await read(pages))==='[2,3]','range 2-3');
  log('selected range',{pages:await read(pages),scope:await value(scope)});
  await shotAt('range');
  await close('cancel');
  await click(fileButton);await click(entry('打印','.word-file-commands')+' + .word-file-expand');
  await click(entry('手动双面打印',submenu));
  const info=await ready('打印','duplex');
  assert.equal(info.duplex,'manual');
  const front=before.pages.filter((_,i)=>i%2===0),back=before.pages.filter((_,i)=>i%2===1).reverse();
  assert.ok(info.summary.includes(front.join(', '))&&info.summary.includes(back.join(', '))&&info.summary.includes('翻面'));
  await close('return');
  await done(['048','049','051']);
}
export async function checkFilePreview(ctx){
  const s=await printSetup(ctx,'file-preview');
  const {click,read,log,shotAt,ready,close,done,idle}=s;
  await fileSection(s);
  await click(entry('打印预览',submenu));
  const info=await ready('打印预览','preview');
  for (const i of [info.pages.length-1,0]){
    const thumb=panel+' [data-word-print-thumbnail='+q(String(i))+']';
    await ctx.evaluate('document.querySelector('+q(thumb)+').scrollIntoView({block:"center"})');
    await click(thumb);await idle();
    const visible=await read(()=>{
      const view=document.querySelector('.word-print-sheets').getBoundingClientRect();
      return [...document.querySelectorAll('.word-print-sheets .word-print-paper')].filter(p=>{
        const r=p.getBoundingClientRect();return r.bottom>view.top+8&&r.top<view.bottom-8;
      }).map(p=>+p.dataset.wordPrintPage);
    });
    log('jump',{i,visible});assert.ok(visible.includes(i+1));
    await shotAt('page-'+i);
  }
  await close('return');await done(['050']);
}
export async function checkOpen(ctx) {
  const {d,click,change,shotAt,selected,done,log,visible,order,read,edit,round,initial,source,file,save,head}=await start(ctx,'open');
  const dialog='.word-open-document[open]';
  const owner=await ctx.activeDocument();
  const verify=async name=>{
    await d.observe(dialog+' .path-picker-accept');
    await shotAt(name);
    await click(entry('取消',dialog));
    assert.ok(!await visible(dialog));
    assert.equal(await selected(),picked);
    assert.equal(await ctx.activeDocument(),owner);
  };
  await change('open','打开',true);await click(action('open'));
  await verify('quick-open');
  await change('open','打开',false);
  assert.deepEqual(await order(),standard);
  await click(fileButton);
  await click(entry('打开','.word-file-commands'));
  await verify('file-open');
  await edit(()=>d.typing('站房'));
  const after=title.replace(picked,'站房');
  await d.expect(head,after);
  await click(fileButton);
  const item=entry(book[0],'.word-file-recent');
  await d.observe(item);await shotAt('recent');
  await click(item);
  await d.expect(head,after);
  const {dirty,cursor}=await d.status();
  const tabs=await read(()=>document.querySelectorAll('.tab[data-document-id]').length);
  log('recent target',{sameDocument:await ctx.activeDocument()===owner,tabs,dirty,cursor,text:after});
  assert.equal(await ctx.activeDocument(),owner);
  assert.equal(sha(readFileSync(file)),source);
  assert.ok(dirty);assert.equal(cursor,initial.cursor+1);assert.equal(tabs,1);
  await round(stage=>d.expect(head,stage==='undo'?title:after));
  await save();assert.equal((await d.word()).blocks[0].text,after);
  await done(['019','020','142'],false);
}

export const checkNew=ctx=>draft(ctx,'quick');
export const checkFileNew=ctx=>draft(ctx,'file');
export const checkPlus=ctx=>draft(ctx,'plus');
async function draft(ctx,mode){
  const {d,read,click,shotAt,log,wait,selected,edit,round,initial,head,save,order,change,esc,select,idle,done,visible}=await start(ctx,'new-'+mode);
  const owner=await ctx.activeDocument();
  const active='.tab[data-active=true][data-document-id]';
  const fileNew=entry('新建…','.word-file-commands');
  const paper='.document-body .office-page p[data-paragraph]';
  const empty='首行风速';
  const orig=mode==='plus'?title+'测':title;
  if(mode==='plus'){
    await d.clickGlyph(head,title.length);
    await d.select(head,head,title.length,title.length);
    await edit(()=>d.typing('测'));await d.expect(head,orig);
    await select();
  }
  if(mode==='quick'){
    await change('new','新建',true);
    await click(tab('insert'));assert.ok(await visible(action('new')));
    await click(action('new'));
  }else if(mode==='file'){
    await click(fileButton);
    await click(fileNew+' + .word-file-expand');
    await d.observe(submenu+' .menu-label');
    await shotAt('menu');
    await esc();
    assert.ok(!await visible(submenu));assert.equal(await ctx.activeDocument(),owner);
    await esc();assert.equal(await selected(),picked);
    await click(fileButton);
    await click(fileNew+' + .word-file-expand');
    await click(entry('新建…',submenu));
  }else{
    await click('.word-draft-options');await shotAt('submenu');await click(entry('文字'));
  }
  const templates=[];
  const documents=new Set([owner]);
  const confirm=async index=>{
    await ctx.until(async()=>await ctx.activeDocument()!==owner&&await visible(paper)&&await visible(ribbon),'new editable draft');
    await idle();
    const id=await ctx.activeDocument();assert.ok(!documents.has(id));documents.add(id);
    const w=await d.word(),b=w.blocks[0];
    const activeInput=await read(()=>({focus:document.activeElement.className,at:(getSelection()?.anchorNode instanceof Element?getSelection().anchorNode:getSelection()?.anchorNode?.parentElement)?.closest('[data-paragraph]')?.dataset.paragraph,offset:getSelection()?.anchorOffset,
      dirty:[...document.querySelectorAll('.tab[data-document-id]')].map(t=>!t.querySelector('.tab-dirty').hidden)}));
    log('draft-'+index,{id,activeInput,blocks:w.blocks,layout:w.sections[0].pageLayout});
    await shotAt('empty-'+index);
    assert.equal(w.blocks.length,1);assert.equal(b.text,'');
    assert.ok(activeInput.focus.includes('document-body'));
    const cursor=await d.cursor();log('first insertion point '+index,{cursor});
    assert.equal(activeInput.at,b.id);
    assert.deepEqual(cursor,{id:b.id,offset:0,page:1,visible:true});
    assert.equal(activeInput.dirty[0],mode==='plus');
    templates.push([b.styleId,w.sections[0].pageLayout]);
    if(index===0){
      await edit(()=>d.typing(empty));
      await d.expect(paper,empty);
      await round(stage=>d.expect(paper,stage==='undo'?'':empty));
      await shotAt('first-line');
    }
    await click(active+' .tab-close');
    if(await visible('dialog[open] [aria-label="不保存"]')){
      await shotAt('discard-'+index);
      await click('dialog[open] [aria-label="不保存"]');
    }
    await ctx.until(async()=>await ctx.activeDocument()===owner&&await visible(head),'original after closing draft');
    await idle();await d.expect(head,orig);
    await shotAt('returned-'+index);
    assert.equal(await selected(),picked);
    assert.equal((await d.status()).dirty,mode==='plus');
    log('returned-'+index,{selected:await selected(),original:orig});
  };
  await confirm(0);
  if(mode==='quick'){
    await change('new','新建',false);
    assert.deepEqual(await order(),standard);await done(['141']);
  }else{
    if(mode==='plus')await click('[data-word-new-draft]');
    else {await click(fileButton);await click(fileNew)}
    await confirm(1);
    assert.deepEqual(templates[0],templates[1]);
    if(mode==='plus'){
      await round(stage=>d.expect(head,stage==='undo'?title:orig));
      await save();assert.equal((await d.word()).blocks[0].text,orig);
      await done([],false);ctx.passed('UI-Z007');
    }else await done(['014','015']);
  }
}
export async function checkSaveAs(ctx){
  const {d,click,shotAt,edit,round,source,file,head,log,esc,initial,value,done,visible,selected,select,idle,order}=await start(ctx,'save-as');
  const {project,waitForFolder,evaluate,until,activeDocument}=ctx;
  const folder=()=>readdirSync(project).sort(),clean=folder();
  const target='docx-quick-handbook-copy.docx',dest=join(project,target);
  const saveAs=entry('另存为','.word-file-commands');
  const format=entry('Word 文件 (*.docx)',submenu);
  const name=d.picker+' .path-picker-details input';
  const owner=await activeDocument();
  const savedText=title.replace(picked,'码头');
  await edit(()=>d.typing('码头'));
  await round(stage=>d.expect(head,stage==='undo'?title:savedText));
  const current=await d.status();
  assert.equal(current.cursor,initial.cursor+1);
  await click(fileButton);
  await click(saveAs);
  await waitForFolder(project);
  assert.equal(await value(name),book[0]);
  await shotAt('picker');await esc();
  await until(async()=>!await visible(d.picker),'picker dismissed');
  assert.deepEqual(folder(),clean);assert.equal((await d.status()).revision,current.revision);
  await click(fileButton);
  await click(saveAs+' + .word-file-expand');await d.observe(format+' .icon');
  await shotAt('format');await click(format);
  await waitForFolder(project);assert.equal(await value(name),book[0]);
  await evaluate('document.querySelector('+q(name)+').select()');await d.typing(target);
  assert.equal(await value(name),target);
  await click(d.picker+' .path-picker-accept:enabled');
  await until(async()=>(await d.status()).path===dest&&!await visible(d.picker),'saved with new name');
  await d.observe('.tab[data-active=true] button.title[aria-label='+q(target)+']');
  assert.equal(await activeDocument(),owner);
  const xml=()=>strFromU8(unzipSync(readFileSync(dest))['word/document.xml']);
  assert.equal(sha(readFileSync(file)),source);
  assert.equal(xml().split('码头').length,2);
  assert.equal((await d.status()).dirty,false);
  assert.equal((await d.word()).blocks[0].text,savedText);
  log('save as',{hash:sha(readFileSync(dest)),target,source,revision:current.revision});
  await shotAt('new-name');
  await select(head,2,4);assert.equal(await selected(),'码头');
  const later=title.replace(picked,'港口');
  await edit(()=>d.typing('港口'));
  await round(stage=>d.expect(head,stage==='undo'?savedText:later));
  await click(action('save'));
  await until(async()=>!(await d.status()).dirty,'save new target only');
  assert.equal(sha(readFileSync(file)),source);
  assert.equal(xml().split('港口').length,2);
  const before=(await d.word()).blocks[0];
  await ctx.reopenSavedOffice(target,head);await idle();
  const after=(await d.word()).blocks[0];
  assert.equal(after.text,later);
  assert.equal(after.styleId,before.styleId);
  assert.deepEqual(after.runs.map(r=>r.fontSize),before.runs.map(r=>r.fontSize));
  assert.equal((await d.status()).path,dest);
  log('new target',{hash:sha(readFileSync(dest)),original:sha(readFileSync(file)),style:after.styleId,runs:after.runs});
  await done(['023','028'],false);
}
export const pair=[...book,'docx-02-mixed-sections.docx'];
export async function checkTabs(ctx) {
  const {d,log,shotAt,click,read,head,edit,round,save,done,select,selected,visible,idle}=await start(ctx,'tabs');
  const {activeDocument,toggleMax,openOffice,project,until}=ctx;
  const original=await activeDocument(),otherPath=join(project,pair[1]),otherHash=sha(readFileSync(otherPath));
  const tabs=()=>read(()=>[...document.querySelectorAll('.tab[data-document-id]')].map(n=>[n.dataset.documentId,n.dataset.active==='true',!n.querySelector('.tab-dirty').hidden]));
  const current='.tab[data-active=true][data-document-id]';
  const switchTo=async id=>{
    await click('.tab[data-document-id='+q(id)+'] button.title');
    await until(async()=>await activeDocument()===id&&await visible('.document-body .office-page'),'switch to '+id);
    await idle();
  };
  const draftTitle=title+'新';
  await d.clickGlyph(head,title.length);await d.select(head,head,title.length,title.length);
  await edit(()=>d.typing('新'));await d.expect(head,draftTitle);
  await select();
  await toggleMax(false);
  await openOffice(pair[1],'.document-body .office-page');
  const second=await activeDocument();assert.notEqual(second,original);
  const capture=async(stage,expected)=>{
    const strip=await tabs();
    log(stage,{strip,selection:await selected(),otherHash});await shotAt(stage);
    assert.deepEqual(strip,expected);
  };
  const firstActive=[[original,true,true],[second,false,false]];
  const secondActive=[[original,false,true],[second,true,false]];
  await capture('second',secondActive);
  await switchTo(original);
  await d.expect(head,draftTitle);await select();await capture('first',firstActive);
  await click('[data-word-new-draft]');
  await until(async()=>!([original,second].includes(await activeDocument()))&&await visible(ribbon),'new tab');
  const third=await activeDocument();
  await capture('draft',[[original,false,true],[second,false,false],[third,true,false]]);
  assert.equal((await d.word()).blocks[0].text,'');
  await click(current+' .tab-close');
  await until(async()=>(await tabs()).length===2,'blank tab dismissed');
  const back=await activeDocument();
  log('active after close',{id:back});
  assert.equal(back,original);
  await d.expect(head,draftTitle);
  await until(async()=>await selected()===picked,'return to title selection in the tab that created the draft');
  await select();
  await click(current+' .tab-close');
  const dialog='dialog.editor-close-dialog[open][data-word-close]';
  await d.observe(dialog);await shotAt('prompt');
  await click(entry('取消',dialog));
  await until(async()=>await selected()===picked,'restore original title selection');
  await capture('cancel',firstActive);
  await switchTo(second);
  await capture('again',secondActive);
  await switchTo(original);await d.expect(head,draftTitle);
  await round(stage=>d.expect(head,stage==='undo'?title:draftTitle));
  await save();assert.equal((await d.word()).blocks[0].text,draftTitle);
  assert.equal(sha(readFileSync(otherPath)),otherHash);
  await done([],false);ctx.passed('UI-T001');
}
