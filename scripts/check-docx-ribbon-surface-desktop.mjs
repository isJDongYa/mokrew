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
import { chooseWorkbenchTheme,localDocxDriver } from './check-docx-visual-desktop.mjs';
import { installMemoryClipboard } from './docx-memory-clipboard.mjs';
import { setupWordRibbon } from './check-docx-top-desktop.mjs';

export const files=['docx-01-operations-handbook.docx'];
const ribbon='.document-ribbon:not([hidden]) ';
const action=name=>ribbon+'button[aria-label="'+name+'"]';
const zoom='.word-status-tools input[data-zoom]';
const expected='设备交接  接班后先核对站点';
const measure = selector => {
  const root=document.querySelector(selector);
  const rect=e=>{const r=e.getBoundingClientRect();return [r.left,r.top,r.width,r.height].map(n=>+n.toFixed(2))};
  const box=e=>{
    const [x,y,w,h]=rect(e);
    const art=e.querySelectorAll('.icon');
    const icon=[...art].find(a=>a.getBoundingClientRect().width);
    const text=e.querySelector('.office-action-label');
    const style=getComputedStyle(e);
    const probes=[[2,h/2],[w/2,h/2],[w-2,h/2],[w/2,2],[w/2,h-2]];
    return {label:e.ariaLabel,xywh:[x,y,w,h],font:style.fontSize,icon:icon?.dataset.icon,iconBox:icon&&rect(icon),
      text:text?.innerText,textBox:text&&rect(text),hit:probes.map(([dx,dy])=>e.contains(document.elementFromPoint(x+dx,y+dy))),
      pressed:e.ariaPressed,expanded:e.ariaExpanded,disabled:e.disabled};
  };
  const visible=e=>e.offsetWidth && !e.closest('[inert]') && getComputedStyle(e).visibility==='visible';
  const controls=el=>[...el.querySelectorAll('button[aria-label],input[aria-label],select[aria-label]')].filter(visible).map(box);
  const groups=[...root.querySelectorAll('.office-group-slot')].filter(visible).map(g=>({
    name:g.querySelector('[role=group]')?.ariaLabel,xywh:rect(g),mode:g.dataset.officeGroup,buttons:controls(g)
  }));
  return {width:innerWidth,dpr:devicePixelRatio,lang:document.documentElement.lang,theme:document.documentElement.dataset.theme,
    zoom:document.querySelector('.word-status-tools input[data-zoom]').value,doc:rect(document.querySelector('.document-body')),
    dock:rect(root.closest('.dock')),ribbon:rect(root),row:rect(root.querySelector('.office-ribbon-body')),
    tabs:controls(root.querySelector('.office-ribbon-head')),groups,selection:getSelection().toString(),direction:getSelection().direction};
};

async function begin(c,width=1686){
  const d=await setupWordRibbon(c,files[0]);
  const original=await d.word(),base=await d.status();
  const path=join(c.project,d.name),bytes=readFileSync(path);
  await chooseWorkbenchTheme(c,'light');
  await c.resize(width,960);
  await d.idle();
  await c.valueOf(zoom,'100%');
  await d.clickGlyph(d.p,3);
  assert.equal(await d.select(d.p,d.p,0,14),expected);
  await d.idle();
  const read=(fn,arg)=>c.evaluate('('+fn.toString()+')('+JSON.stringify(arg)+')');
  const inspect=()=>read(measure,ribbon);
  const move=async (label,type='mouseMoved')=>{
    const [x,y,w,h]=(await inspect()).groups.flatMap(g=>g.buttons).find(b=>b.label===label).xywh;
    await c.call('Input.dispatchMouseEvent',{type,x:x+w/2,y:y+h/2,...(type==='mouseMoved'?{}:{button:'left',buttons:+(type==='mousePressed'),clickCount:1})});
  };
  const pristine=async()=>{
    assert.deepEqual(await d.word(),original);
    assert.equal((await d.status()).cursor,base.cursor);
    assert.deepEqual(readFileSync(path),bytes);
  };
  return {...d,inspect,move,pristine,snapshot:read};
}

export async function checkHome(c){
  const d=await begin(c);
  const view=await d.inspect();
  await c.shot('surface-wide');
  d.record('surface-wide',d.name,view);
  const controls=view.groups.flatMap(g=>g.buttons);
  console.log(JSON.stringify({groups:view.groups.map(g=>[g.name,g.mode,g.xywh,g.buttons.map(b=>b.label)]),tab:view.tabs.find(t=>t.label==='开始'),issues:controls.filter(b=>b.hit.includes(false)).map(b=>b.label)}));
  assert.equal(view.width,1686);
  assert.equal(view.dpr,1);
  assert.equal(view.theme,'light');
  assert.equal(view.zoom,'100%');
  assert.equal(view.selection,expected);
  assert.deepEqual(view.groups.slice(0,7).map(g=>g.name),['剪贴板','字体','段落','快速样式','编辑','选择','样式与布局']);
  const names=controls.map(b=>b.label);
  let previous=-1;
  for (const name of ['格式刷','粘贴','粘贴选项','剪切','复制','字体','字号','下划线','下划线样式','项目符号','左对齐','正文','标题 1','标题 2','标题 3','样式集','查找','选择','版式','排列']) {
    const i=names.indexOf(name);
    assert.ok(i>previous,name+' after '+names[previous]);
    assert.ok(controls[i].hit.every(Boolean),name);
    previous=i;
  }
  const [brush,paste,,cut,copy]=controls;
  const center=b=>b.xywh[1]+b.xywh[3]/2;
  assert.equal(center(brush),center(paste));
  assert.equal((center(cut)+center(copy))/2,center(brush));
  assert.ok(brush.xywh[3]>cut.xywh[3]*2-1);
  assert.equal(cut.xywh[0],copy.xywh[0]);
  for (const b of [brush,paste,cut,copy]){
    await d.move(b.label);
    await d.idle();
    assert.ok(await d.read(action(b.label),'matches(":hover")'),b.label);
    await c.shot('surface-hover-'+b.label);
  }
  await d.pristine();
  c.passed('UI-T404','UI-G001','UI-G002');
}

export async function checkCaptions(c){
  const d=await begin(c);
  const check=[];
  const selector=label=>ribbon+'[role=group][aria-label="'+label+'"] .office-group-caption';
  const button=label=>action(label+'设置');
  const trigger=ribbon+'.word-quick-menu';
  const menu='.overlay-layer [role=menu] button[aria-label="显示功能区分组名"]';
  const checkMode=async names=>{
    await d.idle();
    const layout=await d.inspect();
    assert.equal(layout.selection,expected);
    for (const label of ['字体','段落']) {
      const caption=selector(label);
      const h=await d.read(caption,'offsetHeight');
      assert.equal(!!h,names);
      const g=layout.groups.find(g=>g.name===label),cmd=g.buttons.find(b=>b.label===label+'设置');
      const [x,y,w,ht]=cmd.xywh;
      assert.ok(cmd.hit.every(Boolean) && x+w<=g.xywh[0]+g.xywh[2] && y+ht<=g.xywh[1]+g.xywh[3],JSON.stringify(cmd));
      if(names){
        const point=await c.mousePoint(caption);
        for (const clickCount of [1,2]) for(const type of ['mousePressed','mouseReleased']){
          await c.call('Input.dispatchMouseEvent',{type,...point,button:'left',buttons:+(type==='mousePressed'),clickCount});
        }
        await d.idle();
        assert.ok(await d.read(ribbon+'.office-ribbon-body','offsetHeight'));
        assert.equal(await c.evaluate('document.querySelectorAll("dialog[open]").length'),0);
      }
      await c.call('Input.dispatchMouseEvent',{type:'mouseMoved',...await c.mousePoint(button(label))});
      const tip=await c.until(async()=>{
        const t=await d.read('.workbench-hint[role=tooltip]','textContent');
        return t?.includes(label+'设置')&&t;
      },'settings launcher hint '+label);
      assert.ok(tip);
      check.push({label,names,tip,h,cmd,group:g.xywh});
      await c.shot('surface-caption-'+label+'-'+Number(names));
      await c.call('Input.dispatchMouseEvent',{type:'mouseMoved',x:4,y:4});
    }
    return layout;
  };
  const toggle=async names=>{
    await d.click(trigger);
    await d.click(menu);
    await c.until(async()=>await d.read(ribbon,'hasAttribute("data-word-group-names")')===names,'toggle names');
  };
  const off=await checkMode(false);
  await toggle(true);
  const on=await checkMode(true);
  await toggle(false);
  await d.idle();
  const again=await d.inspect();
  assert.deepEqual(again.groups,off.groups);
  assert.equal(again.selection,expected);
  assert.ok(on.row[3]>off.row[3]);
  await d.pristine();
  d.record('surface-captions',d.name,{check,off,on,again});
  c.passed('UI-G004');
}

export const narrowFiles=['docx-46-cedar-well-input-clipboard.docx'];
async function reverse(c){
  const d=localDocxDriver(c),name=narrowFiles[0];
  const p=d.line('00004602');
  await c.resize(1760,940);
  await d.scenario(name);
  await d.clickGlyph(p,6);
  const original=await d.word(),base=(await d.status()).cursor;
  assert.equal(original.blocks[1].text,'Alpha bravo charlie delta');
  const pick=async()=>{
    const actual=await d.select(p,p,6,11,true);
    assert.equal(actual,'bravo');
  };
  await pick();
  const inspect=()=>c.evaluate('('+measure.toString()+')('+JSON.stringify(ribbon)+')');
  const first=await inspect();
  const wait=()=>c.evaluate('new Promise(resolve=>requestAnimationFrame(()=>requestAnimationFrame(()=>resolve(true))))');
  const layout=async width=>{
    await c.resize(width,940);
    await wait();
    const v=await inspect();
    assert.equal(v.dock[2],width-48);
    assert.equal(v.selection,'bravo');
    assert.equal(v.direction,'backward');
    return v;
  };
  return {...d,original,p,name,pick,first,layout,inspect,base,wait};
}

export async function checkNarrow(c){
  const mem=await installMemoryClipboard(c);
  try{
    const d=await reverse(c);
    const target=w=>w.blocks[1].runs.flatMap(r=>Array.from(r.text,x=>[x,r.fontFamily,r.fontSize,!!r.bold]));
    const resize=await d.layout(464);
    const steps=[resize];
    const state=async(label,source,step=1)=>{
      const row=await c.until(async()=>{
        const w=await d.word();
        return JSON.stringify(target(w))===JSON.stringify(source)&&(await d.status()).cursor===d.base+step&&target(w);
      },label);
      steps.push({label,step,row});
    };
    const edit=async(label,expect,perform)=>{
      const before=target(await d.word()),after=before.map((r,i)=>i>=6&&i<11?expect(r):r);
      await perform();
      await state(label,after);
      await c.shot('surface-narrow-'+label);
      for(const [button,want,depth] of [['撤销',before,0],['重做',after,1],['撤销',before,0]]){
        await d.history(button);
        await state(label+button,want,depth);
      }
      await d.pick();
    };
    const combo=async(label,text)=>{
      const entry=label==='字体'?'.word-font-picker input[aria-label="筛选字体"]':'.word-font-combo-menu input[aria-label="输入字号"]';
      await c.mouseClick(ribbon+'input[aria-label="'+label+'"]');
      await d.observe(entry+':focus');
      await d.typing(text);
      if(label==='字体')await d.observe('.word-font-combo-options [aria-label="Verdana"]');
      await d.press('Enter','Enter',13);
    };
    await edit('font',([x,,n,b])=>[x,'Verdana',n,b],()=>combo('字体','Verdana'));
    await edit('size',([x,f,,b])=>[x,f,16,b],()=>combo('字号','16'));
    await edit('bold',([x,f,n])=>[x,f,n,true],()=>c.mouseClick(action('加粗')));
    const old=target(d.original),value='Dock9';
    await mem.write({'text/plain':value});
    await c.mouseClick(action('粘贴'));
    const pasted=old.map((r,i)=>i>=6&&i<11?[value[i-6],...r.slice(1)]:r);
    await state('paste',pasted);
    await c.shot('surface-narrow-paste');
    await d.history('撤销');await state('undo paste',old,0);
    await d.wait();
    const reflow=await d.layout(1760);
    assert.deepEqual(reflow.groups,d.first.groups);
    await c.shot('surface-width-return');
    await d.history('重做');await state('redo paste',pasted);
    await c.saveDocument();
    await c.reopenSavedOffice(d.name,d.p);
    const saved=await d.word();
    assert.deepEqual(target(saved),pasted);
    assert.deepEqual(saved.blocks.map(b=>b.text),d.original.blocks.map((b,i)=>i===1?'Alpha Dock9 charlie delta':b.text));
    await c.shot('surface-width-reopen');
    d.record('surface-narrow',d.name,{steps,first:d.first,reflow,pasted:target(saved)});
    c.passed('UI-G019 commands');
  }finally{await mem.dispose()}
}

export async function checkBackdrop(c){
  const d=await begin(c);
  const menu=['.word-font-palette','.overlay-layer .menu:has(button[aria-label="下框线"])','.word-numbering-menu'];
  const points=()=>d.snapshot(([ribbon,p])=>{
    const center=e=>{const r=e.getBoundingClientRect();return {x:r.x+r.width/2,y:r.y+r.height/2}};
    const coords=['字体颜色选项','段落边框选项','编号选项'].map(label=>center(document.querySelector(ribbon+'button[aria-label="'+label+'"]')));
    const it=document.createTreeWalker(document.querySelector(p),NodeFilter.SHOW_TEXT);
    let t,offset=34;
    while((t=it.nextNode())){
      if(t.parentElement.closest('button,[hidden],[aria-hidden=true]'))continue;
      if(t.length>offset)break;
      offset-=t.length;
    }
    const a=document.createRange();
    a.setStart(t,offset);a.setEnd(t,offset+1);
    const r=a.getBoundingClientRect();
    return [...coords,{x:r.left+1,y:r.y+r.height/2}];
  },[ribbon,d.p]);
  const coords=await points();
  const logs=[];
  const stage=async(label,expectedPanel)=>{
    await d.idle();
    const state=await d.snapshot(menu=>({
      present:menu.map(s=>document.querySelectorAll(s).length),
      backdrop:document.querySelectorAll('.overlay-layer > .backdrop').length,
      direction:getSelection().direction,selected:getSelection().toString(),
      target:document.activeElement.ariaLabel
    }),menu);
    console.log(label,JSON.stringify(state));
    assert.deepEqual(state.present,menu.map((_,i)=>+(i===expectedPanel)),label);
    assert.equal(state.backdrop,+(expectedPanel>=0));
    if(expectedPanel!==-2)assert.equal(state.selected,expected);
    logs.push({label,state});
  };
  const click=async i=>{
    for(const type of ['mousePressed','mouseReleased'])await c.call('Input.dispatchMouseEvent',
      {type,...coords[i],button:'left',buttons:+(type==='mousePressed'),clickCount:1});
  };
  for(let i=0;i<3;i++){
    if(i){
      await click(i);
      await stage('dismiss previous '+i,-1);
    }
    await click(i);
    await stage('open '+i,i);
    await c.shot('surface-layer-'+i);
  }
  assert.ok(await d.snapshot(pt=>document.elementFromPoint(pt.x,pt.y)?.matches('.backdrop'),coords[3]));
  await click(3);await stage('first paper click',-1);
  const fresh=await points();
  console.log('target',coords[3],fresh[3],await d.snapshot(([at,p])=>{
    const caret=document.caretRangeFromPoint(at.x,at.y);
    const a=document.createRange();
    a.selectNodeContents(document.querySelector(p));
    a.setEnd(caret.startContainer,caret.startOffset);
    return [a.toString().slice(-40),a.toString().length];
  },[fresh[3],d.p]));
  assert.deepEqual(fresh[3],coords[3]);
  await click(3);await stage('second paper click',-2);
  const cursor=await d.cursor();
  assert.equal(cursor.id,(await d.word()).blocks[4].id);
  assert.equal(cursor.offset,34);
  await d.select(d.p,d.p,0,14,true);
  for(let i=0;i<3;i++){
    await click(i);await stage('reopen '+i,i);
    await d.press('Escape','Escape',27);
    await stage('escape '+i,-1);
  }
  await d.pristine();
  await c.shot('surface-no-layer');
  d.record('surface-layers',d.name,{coords,cursor,logs});
  c.passed('UI-G013');
}

export async function checkSweep(c){
  const {inspectRibbon,homeFolds}=await import('./check-docx-t405-desktop.mjs');
  const d=await reverse(c);
  const read=(fn,arg)=>c.evaluate('('+fn.toString()+')('+JSON.stringify(arg)+')');
  const snapshot=()=>read(inspectRibbon,ribbon);
  function check(v,width){
    assert.equal(v.width,width);
    assert.equal(v.dock,width-48);
    assert.equal(v.active,'home');
    assert.equal(v.selection,'bravo');
    assert.equal(v.direction,'backward');
    assert.deepEqual(v.issue,[],JSON.stringify({width,issue:v.issue}));
  }
  const {seen,changes}=await homeFolds({read,resize:c.resize,snapshot,check});
  const frames=[];
  const points=[...new Set([1760,464,...changes.flat().map(p=>p.width)])].sort((a,b)=>b-a);
  for (const width of points) {
    await c.resize(width,940);
    await read(s=>new Promise(resolve=>{
      const listener=new ResizeObserver(()=>{listener.disconnect();resolve(true)});
      listener.observe(document.querySelector(s));
    }),ribbon);
    const v=await snapshot();
    check(v,width);
    assert.equal(v.tail,seen.get(width).tail);
    assert.deepEqual(v.tabs.map(t=>t.id).join(' '),seen.get(width).tabs);
    frames.push({width,view:v});
    await c.shot('surface-switch-'+v.dock);
  }
  const last=await d.layout(1760);
  assert.deepEqual(last.groups,d.first.groups);
  assert.deepEqual(await d.word(),d.original);
  assert.equal((await d.status()).cursor,d.base);
  d.record('surface-switches',d.name,{changes,frames,measured:[...seen.values()]});
  c.passed('UI-G019 widths');
}

// Follow the original paper range separately from the native input's selection.
export const focusFiles = [...files,...narrowFiles];
export async function checkFocus(c) {
  const {evaluate,ui,until,mouseClick,shot,call}=c;
  const d=localDocxDriver(c),log=[];
  const wait=()=>evaluate('new Promise(r=>requestAnimationFrame(()=>requestAnimationFrame(()=>r(true))))');
  const input=async (css,text)=>{
    await mouseClick(css);
    await d.observe(css+':focus');
    const modifiers=process.platform==='darwin'?4:2;
    for(const type of ['keyDown','keyUp'])await call('Input.dispatchKeyEvent',{
      type,key:'a',code:'KeyA',windowsVirtualKeyCode:65,modifiers,...(type==='keyDown'?{commands:['selectAll']}:{})});
    await d.typing(text);
    assert.equal(await evaluate(ui(css)+'.value'),text);
  };
  const esc=()=>d.press('Escape','Escape',27);
  const enter=()=>d.press('Enter','Enter',13);
  const find='dialog.word-advanced-find[open]';
  const query=find+' [aria-label="查找内容"]';
  const pane='.office-properties:not([hidden])';
  const field=pane+' input[aria-label="段前间距"]';
  const size='.word-font-combo-menu input[aria-label="输入字号"]';
  const format=w=>w.blocks.map(p=>[p.text,p.paragraphFormat?.spaceBefore??0,
    p.runs?.flatMap(r=>Array.from(r.text,x=>[x,r.fontSize,r.fontFamily,!!r.bold]))]);
  await c.resize(1780,950);
  for(const [index,name] of focusFiles.entries()){
    await d.scenario(name);
    const p=d.line(index?'00004602':'E0000004'),start=index?6:0,end=index?11:4;
    await d.clickGlyph(p,2);
    const original=await d.word(),base=(await d.status()).cursor;
    const before=format(original),block=index?1:4,text=before[block][0].slice(start,end);
    assert.equal(text,index?'bravo':'设备交接');
    const pick=async()=>{assert.equal(await d.select(p,p,start,end,true),text);await wait()};
    const read=async (tag,expected,offset=0,range=true)=>{
      await wait();
      const info=await evaluate(`(()=>{
        const s=getSelection(),a=document.activeElement;
        const owner=n=>n?.parentElement?.closest('[data-paragraph]')?.dataset.paragraph;
        return {text:s.toString(),direction:s.direction,anchor:owner(s.anchorNode),focus:owner(s.focusNode),
          input:a.ariaLabel||a.className,value:a.value,content:a.isContentEditable};
      })()`);
      const state=await d.status();
      const row={name,tag,info,cursor:state.cursor,block:expected[block]};
      log.push(row);d.record('surface-focus',name,log);
      assert.equal(state.cursor,base+offset,tag);
      assert.deepEqual(format(await d.word()),expected,tag);
      if(range)assert.deepEqual([info.text,info.direction],[text,'backward'],tag+' '+JSON.stringify(info));
    };
    await pick();
    await read('paper',before);
    for(const finish of ['escape','blur']){
      await mouseClick(ribbon+'input[aria-label="字号"]');
      await d.observe(size+':focus');
      await d.typing('31');await read('size draft',before,0,false);
      if(finish==='escape')await esc();
      else await mouseClick(ribbon+'[data-office-tab=home]');
      await until(()=>evaluate('!'+ui(size)),'size draft closed');
      await read('size '+finish,before);
    }
    await mouseClick(action('查找'));
    await d.observe(query);
    assert.equal(await evaluate(ui(query)+'.value'),text);
    await input(query,index?'Alpha':'设备');
    await enter();await read('find entered',before,0,false);
    await shot('focus-'+index+'-find');
    await mouseClick(find+' button[aria-label="下一处匹配"]');
    await read('find blur',before,0,false);
    await esc();await until(()=>evaluate('!'+ui(find)),'find closed');
    await read('find escape',before);
    await mouseClick(ribbon+'.office-file-menu');
    await c.hit('properties','[role=menuitem][aria-label="文档属性"]');
    await d.observe(field);
    await input(field,'25');
    await read('spacing draft',before,0,false);
    await esc();await read('spacing escape',before);
    const space=structuredClone(before);
    space[block][1]=21;
    for(const finish of ['enter','blur']){
      await input(field,'21');
      if(finish==='enter')await enter();else await d.press('Tab','Tab',9);
      await until(async()=>(await d.status()).cursor===base+1,'one spacing edit on '+finish);
      await read('spacing '+finish,space,1,finish==='enter');
      await shot('focus-'+index+'-space-'+finish);
      await d.history('撤销');await read('undo '+finish,before);
    }
    await d.history('重做');await read('redo',space,1);
    await mouseClick(ribbon+'input[aria-label="字号"]');
    await d.observe(size+':focus');await d.typing('17');
    await shot('focus-'+index+'-size');
    await enter();
    await until(async()=>(await d.status()).cursor===base+2,'size entered');
    const after=structuredClone(space);
    for(let i=start;i<end;i++)after[block][2][i][1]=17;
    await read('size enter',after,2);
    await d.history('撤销');await read('undo size',space,1);
    await d.history('重做');await read('redo size',after,2);
    await c.saveDocument();
    await c.reopenSavedOffice(name,p);
    assert.deepEqual(format(await d.word()),after);
    await shot('focus-'+index+'-reopened');
    await c.toggleMax(false);
  }
  c.passed('UI-G014');
}

export async function checkSides(c){
  const {mouseClick,shot,evaluate,resize,ui,until,toggleMax}=c;
  const d=localDocxDriver(c),name=files[0],log=[];
  await resize(2048,980);
  await d.scenario(name);
  const p=d.line('E0000000');
  await d.clickGlyph(p,1);
  const before=await d.status(),word=await d.word(),bytes=readFileSync(join(c.project,name));
  const offset=word.blocks[0].text.length;
  const field='.office-properties:not([hidden]) input[aria-label="段前间距"]';
  await mouseClick(ribbon+'.office-file-menu');
  await c.hit('properties','[role=menuitem][aria-label="文档属性"]');
  await d.observe(field);
  await toggleMax(false);
  const tree='.file-row[aria-label="'+name+'"]';
  const idle=()=>evaluate('new Promise(r=>requestAnimationFrame(()=>requestAnimationFrame(()=>r(true))))');
  const info=()=>evaluate(`(()=>{
    const rect=e=>{if(!e)return;const {left,top,right,bottom,width,height}=e.getBoundingClientRect();return {left,top,right,bottom,width,height}};
    const visible=e=>{if(!e?.getClientRects().length)return false;
      const r=rect(e);return e.contains(document.elementFromPoint(r.left+r.width/2,r.top+r.height/2))};
    const line=${ui(p)},body=line.closest('.document-body'),page=line.closest('.office-page'),z=${ui(zoom)},file=${ui(tree)},side=${ui(field)};
    const v=getSelection(),r=v.rangeCount&&v.getRangeAt(0);
    return {width:innerWidth,zoom:z?.value,visible:[file,side,z].map(visible),file:rect(file),side:rect(side?.closest('.office-properties')),
      doc:rect(body),page:rect(page),z:rect(z),caret:r&&rect(r),scroll:[body.scrollLeft,body.scrollTop],
      viewport:[body.clientWidth,body.clientHeight],extent:[body.scrollWidth,body.scrollHeight]};
  })()`);
  for(const [width,scale] of [[2048,100],[1690,85],[1450,120],[1320,68],[1750,140],[2048,100]]){
    await resize(width,980);await idle();
    await c.valueOf(zoom,scale+'%');
    await until(()=>evaluate(ui(zoom)+'.value==="'+scale+'%"'),'zoom '+scale);
    await idle();
    const pt=await d.clickGlyph(p,offset);
    await idle();
    const state=await info(),caret=await d.cursor();
    log.push({width,scale,pt,state,caret});d.record('surface-sides',name,log);
    await shot('sides-'+width+'-'+scale+'-'+log.length);
    console.log(JSON.stringify(log.at(-1)));
    assert.deepEqual(state.visible,[true,true,true]);
    assert.equal(caret?.id,word.blocks[0].id);
    assert.equal(caret.offset,offset);
    assert.ok(state.file.right<=state.doc.left+1&&state.doc.right<=state.side.left+1);
    assert.ok(state.page.left<state.doc.right&&state.page.right>state.doc.left);
    assert.ok(state.scroll.every((n,i)=>n>=-1&&n<=state.extent[i]-state.viewport[i]+1));
    assert.ok(pt.x>state.doc.left&&pt.x<state.doc.left+state.viewport[0]&&pt.y>state.doc.top&&pt.y<state.doc.top+state.viewport[1]);
    assert.ok(Math.abs(state.caret.left-pt.x)<2&&Math.abs((state.caret.top+state.caret.bottom)/2-pt.y)<2);
    assert.equal((await d.status()).cursor,before.cursor);
  }
  assert.deepEqual(await d.word(),word);
  assert.deepEqual(readFileSync(join(c.project,name)),bytes);
  c.passed('UI-G022');
}

function appearance(selector){
  const line=document.querySelector(selector),run=line.querySelector('.word-run')||line;
  const paper=line.closest('.office-page'),bar=document.querySelector('.word-selection-toolbar');
  const button=bar?.querySelector('[aria-label="加粗"]');
  const body=line.closest('.document-body');
  const css=n=>n&&getComputedStyle(n);
  const box=n=>n&&[...['x','y','width','height'].map(k=>n.getBoundingClientRect()[k])];
  const s=getSelection();
  return {theme:document.documentElement.dataset.theme,text:line.textContent,selection:s.toString(),direction:s.direction,
    focused:document.activeElement?.isContentEditable,anchor:s.anchorOffset,focus:s.focusOffset,
    page:box(paper),paper:css(paper).backgroundColor,font:css(run).fontFamily,size:css(run).fontSize,ink:css(run).color,
    background:css(run).backgroundColor,canvas:css(body).backgroundColor,caret:css(run).caretColor,
    fill:getComputedStyle(run,'::selection').backgroundColor,
    marked:[...(CSS.highlights.get('word-ime-marked')??[])].map(range=>range.toString()),
    underline:getComputedStyle(run,'::highlight(word-ime-marked)').textDecorationColor,
    decoration:getComputedStyle(run,'::highlight(word-ime-marked)').textDecorationLine,
    label:css(document.querySelector('.document-ribbon [role=tab][aria-selected=true]')).color,
    toolbar:bar&&{box:box(bar),color:css(bar).color,bg:css(bar).backgroundColor,border:css(bar).borderTopColor,
      label:button.ariaLabel,button:css(button).color,available:!button.disabled,pressed:button.ariaPressed}};
}

export async function checkThemeRange(c){
  const d=await reverse(c);
  const samples=[];
  const read=async label=>{
    await d.wait();
    await c.evaluate('Promise.all((document.querySelector(".word-selection-toolbar")?.getAnimations()??[]).map(a=>a.finished.catch(()=>{})))');
    const r=await c.evaluate('('+appearance+')('+JSON.stringify(d.p)+')');
    samples.push({step:label,...r});
    console.log(label,r.theme,r.text,r.anchor,r.focus,!!r.toolbar,r.focused);
    d.record('surface-theme',d.name,samples);
    await c.shot('surface-theme-'+label);
    return r;
  };
  // Change the isolated runtime's real preference as a second window would.
  // Opening Settings in this editor would deliberately dismiss a floating menu.
  const theme=async mode=>{
    await c.host.runtime.dispatch('settings.set',{values:{appearance:{theme:mode}}});
    await c.until(()=>c.evaluate('document.documentElement.dataset.theme==='+JSON.stringify(mode)),'preference propagated to open paper');
    await d.wait();
  };
  const other=mode=>mode==='light'?'dark':'light';
  await d.observe('.word-selection-toolbar');
  const first=await read('first');
  await theme(other(first.theme));
  const second=await read('changed');
  const properties=['paper','font','size','ink','background','page'];
  const same=r=>{for(const k of properties)assert.deepEqual(r[k],first[k],k)};
  same(second);
  assert.equal(second.selection,'bravo');
  assert.equal(second.direction,'backward');
  assert.ok(second.toolbar&&second.toolbar.available);
  assert.deepEqual(second.toolbar.box,first.toolbar.box);
  for(const k of ['bg','border','button'])assert.notEqual(second.toolbar[k],first.toolbar[k],k);
  for(const k of ['label','caret','fill','canvas'])assert.notEqual(second[k],first[k],k);
  await d.clickGlyph(d.p,6);
  const mark=text=>c.call('Input.imeSetComposition',{text,selectionStart:text.length,selectionEnd:text.length});
  await mark('zhongwen');
  const pending=await read('marked');
  await theme(first.theme);
  const after=await read('retained');
  assert.equal(pending.text,'Alpha zhongwenbravo charlie delta');
  assert.equal(after.text,pending.text);
  assert.ok(after.focused);
  for(const sample of [pending,after]){
    assert.deepEqual(sample.marked,['zhongwen']);
    assert.equal(sample.underline,sample.caret);
    assert.equal(sample.decoration,'underline');
  }
  assert.notEqual(pending.underline,after.underline);
  same(pending);same(after);
  assert.equal((await d.status()).cursor,d.base);
  assert.deepEqual(await d.word(),d.original);
  await mark('');
  const restored=await read('cancel');
  assert.equal(restored.text,first.text);
  assert.deepEqual(restored.marked,[]);
  assert.equal((await d.cursor()).offset,6);
  await mark('zhongwen');await theme(second.theme);
  await d.typing('中文');
  const result='Alpha 中文bravo charlie delta';
  await c.until(async()=>(await d.word()).blocks[1].text===result,'commit once on original line');
  assert.equal((await d.status()).cursor,d.base+1);
  assert.equal(await c.evaluate('CSS.highlights.has("word-ime-marked")'),false);
  await d.roundtrip(w=>w.blocks[1].text===first.text,w=>w.blocks[1].text===result);
  await c.saveDocument();await c.reopenSavedOffice(d.name,d.p);
  assert.equal((await d.word()).blocks[1].text,result);
  // Reopen starts in reader mode. Compare the page origin with the ribbon
  // occupying the same rows as it did before saving.
  await c.mouseClick('button.document-mode[aria-label="编辑"]');
  await d.observe(ribbon+'[data-office-tab=home]');
  await d.clickGlyph(d.p,8);
  const reopened=await read('reopened');same(reopened);
  c.passed('UI-G023');
}

export async function checkEdges(c){
  const d=await begin(c,1450),clip=await installMemoryClipboard(c);
  const rows=[];
  const settled=()=>c.evaluate('Promise.all([...document.querySelectorAll(".popup-enter")].flatMap(n=>n.getAnimations()).map(a=>a.finished.catch(()=>{}))).then(()=>true)');
  const check=async(tag,selector,entry,anchor)=>{
    await d.observe(selector);await d.idle();await settled();
    const state=await d.snapshot(([selector,item,parent])=>{
      const node=s=>s&&document.querySelector(s);
      const rect=n=>{if(n){const b=n.getBoundingClientRect();return [b.left,b.top,b.right,b.bottom]}};
      const pane=node(selector),option=node(item),trigger=node(parent);
      const probe=n=>{
        const r=n.getBoundingClientRect();
        return [r.left+3,r.x+r.width/2,r.right-3].map(x=>n.contains(document.elementFromPoint(x,r.y+r.height/2)));
      };
      return {viewport:[innerWidth,innerHeight],pane:rect(pane),item:rect(option),hit:option&&probe(option),
        anchor:rect(trigger),expanded:trigger?.ariaExpanded,side:trigger?.dataset.wordSubmenu,
        fill:trigger&&getComputedStyle(trigger).backgroundColor,arrow:trigger?.lastElementChild&&getComputedStyle(trigger.lastElementChild).transform,
        scroll:[pane.scrollTop,pane.clientHeight,pane.scrollHeight],focus:document.activeElement?.ariaLabel};
    },[selector,entry,anchor]);
    console.log(tag,JSON.stringify(state));
    rows.push({tag,...state});
    await c.shot('surface-edges-'+tag);
    const [x,y,r,b]=state.pane,[w,h]=state.viewport;
    assert.ok(x>=5 && y>=5 && r<=w-5 && b<=h-5,tag);
    if(entry)assert.ok(state.hit.every(Boolean),tag);
    return state;
  };
  const reveal=async s=>{await d.observe(s);await d.snapshot(s=>{document.querySelector(s).scrollIntoView({block:'nearest',inline:'nearest'});return true},s);await d.idle()};
  const font=ribbon+'input[aria-label="字体"]',list='.word-font-picker .word-font-combo-options';
  const paste=action('粘贴选项'),panel='.menu-with-toolbar:has(.word-paste-preview)';
  try {
    await clip.write({'text/plain':'DOCX clipboard sample'});
    await c.resize(1450,610);await d.idle();
    await d.click(font);await d.observe(list+'[data-word-font-ready]');
    for(const pos of ['last','first']){
      const target=await d.snapshot(([s,last])=>{
        const options=[...document.querySelectorAll(s+' [role=option]')].filter(o=>o.offsetWidth);
        return '#'+CSS.escape(options.at(last?-1:0).id);
      },[list,pos==='last']);
      await reveal(target);
      const r=await check('font-'+pos,'.word-font-picker',target,font);
      assert.ok(Math.abs(r.pane[1]-r.anchor[3]-4)<2);
    }
    await d.exit('.word-font-picker');
    await d.click(paste);
    await d.observe('.word-paste-preview');
    const choice=panel+' .menu button:not(:disabled):last-of-type';
    await reveal(choice);
    const r=await check('paste',panel,choice,paste);
    assert.ok(Math.abs(r.pane[1]-r.anchor[3]-4)<2);
    await d.exit(panel);
    const table='.document-body .office-page table[data-word-table] tr:last-child td:last-child p[data-paragraph]';
    await d.observe(table);
    await d.snapshot(s=>{document.querySelector(s).scrollIntoView({block:'center'});return true},table);
    await d.idle();
    const p=await c.mousePoint(table);
    for(const type of ['mousePressed','mouseReleased'])await c.call('Input.dispatchMouseEvent',{type,...p,button:'right',buttons:+(type==='mousePressed')*2,clickCount:1});
    const root='.overlay-layer .menu:has(>button[aria-label="表格工具"])';
    const tools=root+' > button[aria-label="表格工具"]',sub='.overlay-layer > .menu:has(>button[aria-label="选择"][aria-haspopup=menu])';
    const part=sub+' > button[aria-label="选择"]';
    await reveal(tools);
    const visible=await check('table','.menu-with-toolbar:has(button[aria-label="表格工具"])',tools);
    assert.ok(visible.scroll[0]>0 && visible.scroll[2]>visible.scroll[1]);
    await d.click(tools);await reveal(part);
    const branch=(r)=>{
      const left=r.pane[2]<=r.anchor[0];
      assert.equal(r.expanded,'true');
      assert.equal(r.side,left?'left':'right');
      assert.ok(left?r.anchor[0]-r.pane[2]<6:Math.abs(r.pane[0]-r.anchor[2]-4)<2);
      assert.notEqual(r.fill,'rgba(0, 0, 0, 0)');
      assert.equal(r.arrow,left?'matrix(-1, 0, 0, -1, 0, 0)':'none');
    };
    const a=await check('tools',sub,part,tools);
    branch(a);
    await d.click(part);
    const child='.overlay-layer:last-child > .menu[role=menu]';
    await d.press('End','End',35);
    const b=await check('part',child,child+' button:focus',part);
    branch(b);
    assert.ok([a.side,b.side].includes('left'));
    await d.press('ArrowLeft','ArrowLeft',37);await d.idle();
    assert.equal(await d.read(part,'ariaExpanded'),'false');
    assert.equal(await d.read(part,'matches(":focus")'),true);
    assert.equal(await d.read(tools,'ariaExpanded'),'true');
    await d.exit(sub);
    assert.equal(await d.read(tools,'ariaExpanded'),'false');
    await d.exit(root);
    assert.ok(!await c.evaluate('document.querySelector("[data-word-submenu]")!==null'));
    // D008 has two spans, including a vertical continuation with no DOM cell.
    const expected=(await d.word()).blocks.find(b=>b.rows).rows.flatMap(r=>r.cells)
      .filter(c=>c.verticalMerge!=='continue').map(c=>c.blocks[0].text);
    assert.equal(expected.length,34);
    for(const [caption,count] of [['单元格',1],['行',4],['列',9],['表格',expected.length]]){
      for(const type of ['mousePressed','mouseReleased'])await c.call('Input.dispatchMouseEvent',{type,...p,button:'right',buttons:+(type==='mousePressed')*2,clickCount:1});
      await d.observe(root);await settled();await reveal(tools);await d.click(tools);
      await reveal(part);await d.click(part);await settled();
      await d.click(child+' button[aria-label="'+caption+'"]');
      const selected=await c.evaluate('[...document.querySelectorAll(".document-body :is(td,th)[data-word-cell-selected]")].map(n=>n.textContent)');
      console.log(caption,selected.length);
      assert.equal(selected.length,count);
      if(caption==='表格')assert.deepEqual(selected,expected);
      assert.ok(selected.includes('NB-008')===(caption==='行'||caption==='表格'));
      rows.push({caption,selected});
      await d.press('Escape','Escape',27);await d.idle();
    }
    await d.pristine();d.record('surface-edges',d.name,rows);c.passed('UI-G011');
  } finally {await clip.dispose()}
}

export async function checkPaint(c){
  const {clickWordRibbon}=await import('./docx-ribbon-controls.mjs');
  const {strFromU8,unzipSync}=await import('fflate');
  const d=await setupWordRibbon(c),file=join(c.project,d.name),original=readFileSync(file);
  const tab=t=>d.click(ribbon+'[data-office-tab="'+t+'"]');
  const invoke=name=>clickWordRibbon(c,'button[aria-label="'+name+'"]:enabled');
  const form=async(name,key,value)=>{
    await invoke(name);
    const field='.form-popover [aria-label="'+key+'"]';
    await d.observe(field);
    await c.valueOf(field,value);
    await d.click('.form-popover button[type=submit]');
  };
  const cell=w=>w.blocks.find(b=>b.rows).rows.at(-1).cells[0];
  const paint=w=>({
    page:w.pageBackground??null,text:w.blocks[4].runs[0].shading?.fill?.toUpperCase()??null,
    cell:cell(w).shading?.fill?.toUpperCase()??null,
    mark:w.sections[0].headers?.flatMap(h=>h.watermarks??[]).map(m=>m.text)??[],
  });
  const steps=[],states=[];
  let target=paint(await d.word());
  const change=async(key,value,act)=>{
    const before=target,cursor=(await d.status()).cursor;
    target={...before,[key]:value};
    await act();await c.until(async()=>(await d.status()).cursor===cursor+1,'one transaction '+key);
    const equal=(a,b)=>JSON.stringify(a)===JSON.stringify(b);
    const now=paint(await d.word());
    console.log(key,now);
    assert.deepEqual(now,target);
    await d.roundtrip(w=>equal(paint(w),before),w=>equal(paint(w),target));
    steps.push({key,before,after:now,cursor});
    await d.idle();
  };
  await c.resize(2050,1000);await d.idle();
  await d.clickGlyph(d.p,2);await d.select(d.p,d.p,0,4,true);
  await change('text','#D9D9D9',()=>invoke('字符底纹'));
  await d.clickGlyph(d.line('E0000030'),1);await tab('table-style');
  await change('cell','#A5CFE8',()=>form('单元格底纹','底纹颜色','#a5cfe8'));
  await d.clickGlyph(d.p,3);await tab('layout');
  await change('page','F2E7D1',()=>c.valueOf(ribbon+'input[aria-label="页面颜色"]','#f2e7d1'));
  await tab('layout');
  await change('mark',['G025 TEST'],()=>form('文字水印','水印文字','G025 TEST'));
  const baseline=await d.status();
  const preview='.word-print-preview[open] .word-print-paper';
  const read=async(step,print=false,paper=true)=>{
    const scope=print?preview:'.document-body .office-page';
    await d.observe(scope+' [data-word-watermark]');
    await d.idle();
    const row=await c.evaluate('('+function(scope){
      const pages=[...document.querySelectorAll(scope)];
      const text=id=>pages.map(p=>p.querySelector('[data-paragraph="word:para:'+id+'"]')).find(Boolean);
      const color=n=>n&&getComputedStyle(n).backgroundColor;
      const cell=text('E0000030'),p=text('E0000004'),r=p?.querySelector('.word-run');
      const marks=pages.map(page=>page.querySelector('[data-word-watermark]')?.textContent);
      return {page:pages.map(color),mark:marks,text:color(r),shaded:r?.textContent,cell:color(cell?.closest('td')),
        theme:document.documentElement.dataset.theme,tone:document.querySelector('.office-workspace').dataset.wordPaperTone};
    }+')('+JSON.stringify(scope)+')');
    console.log(step,JSON.stringify(row));states.push({step,...row});await c.shot('surface-paint-'+step);
    assert.ok(row.page.length>=2&&row.page.every(v=>v===(paper?'rgb(242, 231, 209)':'rgb(255, 255, 255)')));
    assert.ok(row.mark.every(v=>v==='G025 TEST'));
    assert.equal(row.shaded,'设备交接');assert.equal(row.text,'rgb(217, 217, 217)');
    assert.equal(row.cell,'rgb(165, 207, 232)');
    assert.deepEqual(paint(await d.word()),target);
    return row;
  };
  await tab('view');await invoke('护眼模式');
  for(const theme of ['dark','light']){
    await chooseWorkbenchTheme(c,theme);await d.idle();
    const v=await read('warm-'+theme);assert.equal(v.theme,theme);assert.equal(v.tone,'warm');
  }
  await tab('view');await invoke('打印预览');await d.observe(preview);
  const toggle='.word-print-preview[open] [data-word-print-option=background]';
  for(const on of [false,true]){
    if(await d.read(toggle,'checked')!==on)await d.click(toggle);
    await read('print-'+on,true,on);
  }
  await d.exit(preview);await tab('view');await invoke('护眼模式');
  assert.equal((await read('original')).tone,'original');
  const end=await d.status();assert.equal(end.cursor,baseline.cursor);assert.equal(end.revision,baseline.revision);
  assert.deepEqual(readFileSync(file),original);await c.saveDocument();
  const parts=unzipSync(readFileSync(file)),xml=strFromU8(parts['word/document.xml']);
  assert.match(xml,/<w:background\b[^>]*w:color="F2E7D1"/i);
  for(const color of ['D9D9D9','A5CFE8'])assert.match(xml,new RegExp('<w:shd\\b[^>]*w:fill="'+color+'"','i'));
  assert.ok(Object.keys(parts).some(k=>/^word\/header.*\.xml$/.test(k)&&strFromU8(parts[k]).includes('G025 TEST')));
  await c.reopenSavedOffice(d.name,d.p);await read('reopened');
  d.record('surface-paint',d.name,{steps,states});c.passed('UI-G025');
}

export const registerFiles=['docx-32-river-gate-asset-register.docx'];
export async function checkReflow(c){
  const d=localDocxDriver(c),name=registerFiles[0],history=[];
  await c.resize(1560,978);
  await d.scenario(name);
  const idle=()=>c.evaluate('new Promise(r=>requestAnimationFrame(()=>requestAnimationFrame(r)))');
  const top=d.line('E0000001'),tail=d.line('E0000454');
  const table='.document-body table[data-word-table="word:table:fb314013140d382506dc6305e7dc5620"]';
  const call=(fn,arg)=>c.evaluate('('+fn.toString()+')('+JSON.stringify(arg)+')');
  const end=async()=>{
    await c.evaluate('document.querySelector(".document-body").scrollTop=1e8');
    await d.observe(tail);await idle();
  };
  const state=async(step,line=tail)=>{
    await idle();
    const info=await call(([line,table])=>{
      const doc=document.querySelector('.document-body'),nodes=Array.from(doc.querySelectorAll('.office-page'));
      const node=document.querySelector(line);
      const page=n=>+(n?.closest('.office-page')?.dataset.documentPage??0);
      const rect=n=>{const r=n?.getBoundingClientRect();return r&&[r.left,r.top,r.width,r.height]};
      const s=getSelection(),size=document.querySelector('.document-ribbon:not([hidden]) input[aria-label="字号"]');
      const at=n=>n?.parentElement?.closest('[data-paragraph]')?.dataset.paragraph;
      return {pages:nodes.length,number:page(node),rect:rect(node),table:page(document.querySelector(table)),
        scroll:doc.scrollTop,body:rect(doc),extent:doc.scrollHeight,active:document.activeElement?.ariaLabel,
        selected:s.toString(),direction:s.direction,focus:at(s.focusNode),offset:s.focusOffset,anchor:at(s.anchorNode),
        menu:rect(document.querySelector('.word-font-combo-menu')),button:rect(size),
        marks:[...doc.querySelectorAll('[data-word-cell-selected],[data-selected],[data-word-active-tool]')].length,
        oldTableConnected:window.docxPriorTable?.isConnected,
        oldTailConnected:window.docxPriorTail?.isConnected,
        inactive:[...(CSS.highlights.get('word-paper-inactive')??[])].map(r=>[r.toString(),at(r.startContainer)]),
        texts:node&&[...node.querySelectorAll('.word-run')].map(r=>[r.textContent,getComputedStyle(r).fontSize])};
    },[line,table]);
    history.push({step,...info});
    console.log(step,JSON.stringify(info));await c.shot('surface-reflow-'+step);return info;
  };
  await d.observe(top);
  const first=await state('before',top);
  await end();const original=await state('last-before');
  await call(s=>{window.docxPriorTail=document.querySelector(s);return true},tail);
  await c.evaluate('document.querySelector(".document-body").scrollTop=0');await d.observe(top);
  await d.clickGlyph(top,0);await idle();
  await call(s=>{window.docxPriorTable=document.querySelector(s);return true},table);
  const initial=await d.word();
  const addition='巡检数据核验与现场交接。'.repeat(195);
  const old=initial.blocks[1].text;
  const written=w=>w.blocks[1].text===addition+old;
  await d.typing(addition);await c.until(async()=>written(await d.word()),'reflow at first record');
  const updated=await state('updated',top);
  assert.equal(first.table,1);assert.ok(updated.table>first.table);
  assert.equal(updated.oldTableConnected,false);assert.equal(updated.oldTailConnected,false);
  await d.roundtrip(w=>w.blocks[1].text===old,written);
  await end();const last=await state('last-moved');
  assert.ok(last.number>original.number && last.pages>first.pages);
  const base=initial.blocks.at(-1),from=base.text.indexOf('RG-123');
  assert.ok(from>0);
  await d.clickGlyph(tail,from+3);
  assert.equal(await d.select(tail,tail,from,from+6,true),'RG-123');
  await idle();
  const range=await state('range');
  assert.equal(range.direction,'backward');assert.equal(range.focus,base.id);
  const size=ribbon+'input[aria-label="字号"]',menu='.word-font-combo-menu';
  await c.mouseClick(size);await d.observe(menu);await idle();
  await c.evaluate('Promise.all([...document.querySelectorAll(".popup-enter")].flatMap(e=>e.getAnimations()).map(a=>a.finished.catch(()=>{}))).then(()=>true)');
  const active=await state('size');
  assert.deepEqual(active.inactive,[['RG-123',base.id]]);assert.equal(active.active,'输入字号');
  assert.ok(Math.abs(active.menu[0]-active.button[0])<1&&Math.abs(active.menu[1]-active.button[1]-active.button[3]-4)<1);
  const option=menu+' .word-font-combo-option[aria-label^="小一"]';
  await d.observe(option);
  await call(s=>{document.querySelector(s).scrollIntoView({block:'nearest'});return true},option);
  await idle();await c.mouseClick(option);
  const styled=w=>written(w)&&w.blocks.at(-1).runs.some(r=>r.text==='RG-123'&&r.fontSize===24);
  await c.until(async()=>styled(await d.word()),'only last code enlarged');
  const changed=await state('enlarged');
  assert.equal(changed.menu,undefined);
  assert.equal(changed.focus,base.id);assert.equal(changed.selected,'RG-123');assert.equal(changed.direction,'backward');
  assert.equal(changed.marks,0);
  const checkView=r=>{assert.ok(r.rect[1]>=r.body[1]-1&&r.rect[1]+r.rect[3]<=r.body[1]+r.body[3]+1);assert.ok(r.scroll>r.extent*.9)};
  checkView(changed);
  await d.press('ArrowRight','ArrowRight',39);await idle();
  await d.typing('验');
  const continued=w=>w.blocks.at(-1).text===base.text.replace('RG-123','RG-123验');
  await c.until(async()=>continued(await d.word()),'correct edge after reflow');
  const caret=await state('continued');checkView(caret);
  await d.roundtrip(styled,continued);
  await d.history('撤销');await c.until(async()=>styled(await d.word()),'remove typing probe');
  // Redo must remain available for the separate typing probe.
  const sizeRevision=(await d.status()).cursor;
  await d.history('撤销');
  await c.until(async()=>{
    const w=await d.word();
    return (await d.status()).cursor===sizeRevision-1 && written(w) &&
      w.blocks.at(-1).runs[0].fontSize===11 && w.blocks.at(-1).runs.length===1;
  },'undo size alone');
  await d.history('重做');
  await c.until(async()=>(await d.status()).cursor===sizeRevision && styled(await d.word()),'redo size alone');
  assert.equal((await d.status()).canRedo,true);
  await c.saveDocument();await c.reopenSavedOffice(name,top);
  await end();const saved=await state('reopened');checkView(saved);
  const final=await d.word();
  assert.ok(styled(final));assert.equal(final.blocks.at(-1).text,base.text);
  assert.equal(final.blocks.length,initial.blocks.length);
  assert.deepEqual(final.blocks.at(-1).runs.map(r=>[r.text,r.fontSize]),[[base.text.slice(0,from),11],['RG-123',24],['.',11]]);
  assert.equal(saved.number,changed.number);
  d.record('surface-reflow',name,history);c.passed('UI-G026');
}
