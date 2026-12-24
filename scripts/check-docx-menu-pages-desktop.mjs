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
// Exercise the installed macOS menu on a working copy. AX limits every route
// to its owning test process; the Electron menu snapshot is evidence only.
import assert from 'node:assert/strict';
import {existsSync,readFileSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {useMacInput} from './check-pdf-ime-desktop.mjs';
import {layoutRibbonScenario, enableBreakMarks, previewSections, addSection} from './check-docx-ribbon-breaks-desktop.mjs';
import {openNumberPresets,book} from './check-docx-story-presets-desktop.mjs';
import * as rails from './check-docx-line-choices-desktop.mjs';
import {values} from './check-docx-story-paper-desktop.mjs';
import {clickWordRibbon} from './docx-ribbon-controls.mjs';
export {book};
const separator='分隔符',empty='空白页',preset='页码';
const options={
  水印:['插入水印…','删除文档中的水印'],
  图片:['本地图片…','插入画布…','艺术字'],
  文本框:['横向','竖向'],
  行号:['无行号','连续','每页重新开始','每节重新开始','','禁止用于当前段落','空行不显示行号','','行编号选项…'],
  导航窗格:['靠左','靠右','隐藏'],
  [separator]:['分页符','分栏符','换行符','','分节符（下一页）','分节符（连续）','分节符（偶数页）','分节符（奇数页）'],
  [empty]:['纵向空白页','横向空白页'],
  [preset]:['无页码','','顶端居左','顶端居中','顶端居右','顶端内侧','顶端外侧','','底端居左','底端居中','底端居右','底端内侧','底端外侧','','页码…'],
};
export {native as runNativeMenu};
const native=async(c,key,run)=>{
  const helper=process.env.MOKREW_DOCX_NATIVE_MENU_HELPER;
  assert.ok(helper&&process.platform==='darwin'&&process.env.DOCX_LOCAL_PAPER_MENU==='1'&&process.env.MOKREW_TEST_DESKTOP_VISIBLE==='1');
  const path=join(c.savedChecklistSamples,'menu-items.json'),report=join(c.savedChecklistSamples,'accessibility.json');
  const info={key,build:buildId(),events:[]};
  // A cancelled dialog and a later confirmation can use separate AX sessions.
  // Retain the evidence from each invocation in this isolated test run.
  if(existsSync(report)){
    const prior=JSON.parse(readFileSync(report,'utf8'));
    assert.equal(prior.key,key);assert.equal(prior.build,info.build);
    assert.equal(prior.restored,prior.original);
    info.events.push(...prior.events);
  }
  const log=event=>{info.events.push(event);writeFileSync(report,JSON.stringify(info,null,2))};
  const rows=group=>existsSync(path)?JSON.parse(readFileSync(path,'utf8')).filter(row=>
    (group==='中文版式'||group==='背景')?row.route[0]==='格式'&&row.route[1]===group:
    group==='格式菜单'?row.route[0]==='格式'&&row.route.length===2:
    key.startsWith('nativeWindow')?row.route[0]==='窗口'&&(group==='窗口'?row.route.length===2:row.route[1]===group):
    key.startsWith('nativeInsert')?row.route[0]==='插入'&&(group==='插入菜单'?row.route.length===2:row.route[1]===group):
    key==='nativeHeaderRule'?row.route[0]==='插入'&&row.route[1]==='页眉横线'&&row.route[2]==='页眉横线颜色':
    key.startsWith('nativeTool')?row.route[0]==='工具'&&row.route.length===2:
    key==='nativeFileIdentity'&&group==='工作区'?row.route[0]===group&&row.route.length===2:
    key.startsWith('nativeFile')?row.route[0]==='文件'&&row.route.length===2:
    key.startsWith('nativeEdit')&&group!=='视图'?row.route[0]==='编辑'&&(group==='编辑'?row.route.length===2:row.route[1]===group):
    (key.startsWith('nativeView')||key.startsWith('nativeEdit'))?row.route[0]==='视图'&&(group==='视图'?row.route.length===2:row.route[1]===group):
    key.startsWith('nativeFlow')?row.route[0]==='工具'&&row.route[1]==='排版'&&
      (group==='排版'?row.route.length===3:row.route.length===4&&row.route[2]===(group==='删除文字'?'删除':group)):
    key.startsWith('nativeGrid')?row.route[0]==='表格'&&(group==='表格工具'?row.route.length===2:row.route[1]===group):
    row.route.length===3&&row.route[0]===(['行号','导航窗格'].includes(group)?'视图':'插入')&&row.route[1]===group):[];
  info.restored=await useMacInput(helper,c.desktopPid,async(send,source)=>{
    info.original=source;
    await run(async(group,title,expected={})=>{
      if(key==='nativeFileIdentity'||key.startsWith('nativeWindow'))await send('document/focus');
      const entries=await c.until(()=>{
        const r=rows(group);
        return r.some(i=>i.visible&&(title==='dismiss'||i.enabled&&i.route.at(-1)===title))&&
          Object.entries(expected).every(([label,checked])=>r.some(item=>item.route.at(-1)===label&&item.checked===checked))&&r;
      },'enabled native command '+group+'/'+title);
      log({group,title,entries});
      if(options[group])assert.deepEqual(entries.map(e=>e.type==='separator'?'':e.route.at(-1)),options[group]);
      await send(group+'/'+title);
      log({pressed:[group,title]});
    },rows,send);
  });
  assert.equal(info.restored,info.original);log({complete:true});
};
export async function checkNativePages(c){
  const key=process.env.MOKREW_DOCX_SCENARIO;
  if(key.startsWith('nativeRail')){
    const name=key.slice('nativeRail'.length).toLowerCase();
    const ids={continuous:['N157','N158'],exceptions:['N161','N162'],page:['N053','N159'],section:['N160','N163']};
    return native(c,key,press=>rails[name]({...c,nativeRail:press,passed:()=>c.passed(...ids[name].map(id=>'UI-'+id))}));
  }
  if(key==='nativeDock')return dock(c,key);
  if(key==='nativeHeaderRule')return headerRule(c,key);
  if(key.startsWith('nativeNumber'))return numbers(c,key);
  const d=await layoutRibbonScenario(c,key,book[0]),ids=[];
  await native(c,key,async(press)=>{
    const insert=(id,title)=>d.edit(id,()=>press(separator,title));
    if(key==='nativeLines'){
      const title=d.line('E0000000');
      await d.clickGlyph(title,2);await d.select(title,title,2,5,true);await d.idle();
      const selected=()=>c.evaluate('({text:getSelection().toString(),direction:getSelection().direction})');
      assert.deepEqual(await selected(),{text:'观测站',direction:'backward'});
      await press(separator,'dismiss');await d.idle();
      const restored=await selected();d.note('title-after-dismiss',{restored});
      assert.deepEqual(restored,{text:'观测站',direction:'backward'});
      const p=await d.choose(0,2),before=await d.focused();
      await press(separator,'dismiss');await d.idle();
      assert.deepEqual(await d.focused(),before);assert.deepEqual((await d.word()).sections,d.original.sections);
      const pick=await insert('N169','换行符');
      const line=pick.after.blocks[0];
      assert.equal(line.text,p.text.slice(0,2)+'\n'+p.text.slice(2));assert.equal(line.id,p.id);
      assert.equal(line.styleId,p.styleId);assert.equal(line.numberingId,p.numberingId);
      assert.equal(pick.after.blocks.length,d.original.blocks.length);
      d.note('split-title',{before,line});await d.cold('N169');ids.push('N061','N169');
    }else if(key==='nativeColumns'){
      const p=await d.choose(4,10);
      const setup=await d.edit('columns',()=>d.action('layout','分栏','两栏','columns'));
      assert.equal(setup.after.sections[0].pageLayout.columns.count,2);await d.choose(4,10);
      const split=await insert('N168','分栏符'),parts=await d.pieces(split.after.blocks[4]);
      assert.deepEqual(split.after.sections,setup.after.sections);
      assert.equal(parts.length,2);assert.equal(parts[1].n,parts[0].n);
      assert.equal(parts[0].text,p.text.slice(0,10));assert.equal(parts[1].text,p.text.slice(10));
      assert.equal(parts[1].hard,'column');assert.ok(parts[1].atColumnStart);
      assert.ok(parts[1].x>parts[0].x+parts[0].width-2);assert.ok(parts[1].y<parts[0].y);
      d.note('next-column',{parts});await d.cold('N168');ids.push('N168');
    }else if(key==='nativeBreaks'){
      const p=await d.choose(3,0),old=(await d.pieces(p))[0];
      assert.equal(p.text,'设备交接');
      const direct=await d.edit('N063',()=>press('页面与正文','分页符'));
      const split=await d.pieces(direct.after.blocks[3]);d.note('direct-position',{split,old});
      assert.equal(split.at(-1).text,p.text);assert.equal(split.at(-1).n,old.n+1);
      await d.travel('撤销',direct.depth,d.original);await d.choose(3,0);
      const nested=await insert('compare','分页符');
      assert.deepEqual(await d.pieces(nested.after.blocks[3]),split);assert.deepEqual(nested.paper,direct.paper);
      await d.cold('N063',true);
      const para=await d.choose(4,10),edited=await insert('N167','分页符');
      const parts=await d.pieces(edited.after.blocks[4]);
      assert.equal(parts[1].n,parts[0].n+1);assert.equal(parts[1].hard,'page');
      assert.equal(parts[1].text,para.text.slice(10));
      await enableBreakMarks(c,d);
      const marker='button[data-word-format-mark=page][data-word-format-break="'+para.id+':0"]';
      await c.evaluate('document.querySelector('+JSON.stringify('[data-word-hard-break-paragraph="'+para.id+'"]')+').scrollIntoView({block:"center"})');
      await d.observe(marker);d.note('break-marker',{parts,marker});await c.shot('native-break-marker');
      await d.cold('N167');ids.push('N063','N167');
    }else if(key==='nativeBlankPair'){
      for(const side of ['纵向','横向']){
        const p=await d.choose(4),old=(await d.pieces(p))[0];
        const added=await d.edit(side,()=>press(empty,side+'空白页'));
        const [above,blank,below]=added.after.blocks.slice(4,7);
        const frames=await Promise.all([above,blank,below].map(d.pieces));
        d.note(side+'-boundary',{old,frames,focus:added.focus});
        assert.equal(blank.text,'');assert.equal(added.focus.paper?.id,blank.id);
        assert.equal(added.focus.paper?.page,old.n+1);
        assert.deepEqual(frames.map(g=>g[0].n),[old.n,old.n+1,old.n+2]);
        assert.deepEqual(added.after.sections.map(s=>s.pageLayout.width>s.pageLayout.height),[false,side==='横向',false]);
        assert.deepEqual(values(added.after).filter((_,i)=>i!==5),values(d.original));
        if(side==='纵向'){
          await d.travel('撤销',added.depth,d.original);assert.deepEqual(await d.pageState(),d.initial);
        }
      }
      await d.cold('N062');ids.push('N062');
    }else if(['nativePortrait','nativeLandscape'].includes(key)){
      const wide=key==='nativeLandscape',id=wide?'N175':'N174';
      const p=await d.choose(4),old=(await d.pieces(p))[0];
      const added=await d.edit(id,()=>press(empty,wide?'横向空白页':'纵向空白页'));
      const [first,middle,last]=added.after.blocks.slice(4,7),section=added.after.sections;
      const frames=await Promise.all([first,middle,last].map(d.pieces));
      d.note('three-pages',{old,section,frames});
      assert.equal(first.text,p.text);assert.equal(middle.text,'');assert.equal(last.text,d.original.blocks[5].text);
      assert.deepEqual(values(added.after).filter((_,i)=>i!==5),values(d.original));
      assert.deepEqual(frames.map(g=>g[0].n),[old.n,old.n+1,old.n+2]);
      assert.equal(added.focus.paper?.id,middle.id);assert.equal(added.focus.paper?.page,old.n+1);
      assert.deepEqual(section.map(s=>s.pageLayout.width>s.pageLayout.height),[false,wide,false]);
      for(let n=old.n;n<=old.n+2;n++){
        assert.equal(added.paper[n-1].footer,'Echo Ink QA  ·  '+n);
        assert.equal(added.paper[n-1].header,d.initial[0].header);
      }
      await d.travel('撤销',added.depth,d.original);assert.deepEqual(await d.pageState(),d.initial);
      await d.travel('重做',added.depth+1,added.after);await d.cold(id);ids.push(id);
    }else{
      await sections(c,d,key,press,ids);
    }
  });
  d.finish(...ids);
}
async function sections(c,d,key,press,ids){
  const menu={...d,action:(_tab,_group,label)=>press(separator,label)};
  if(key==='nativeNext'){
    const a=await addSection(c,menu,'nextPage',4,undefined,'N170');
    assert.equal(a.frame.n,a.old.n+1);
    await d.choose(5,2);
    const result=await d.edit('margin',async()=>{
      await d.tab('layout');await d.button('页边距预设');
      await d.click('.overlay-layer [role=menuitemradio][aria-label^="窄 "]');
    });
    const layouts=result.after.sections.map(s=>s.pageLayout);
    assert.deepEqual(layouts[0],a.after.sections[0].pageLayout);
    assert.notDeepEqual(layouts[1].margins,a.after.sections[1].pageLayout.margins);
    d.note('margins',{layouts});await d.cold('margin');ids.push('N170');
  }else if(key==='nativeContinuous'){
    const a=await addSection(c,menu,'continuous',4,undefined,'N171');assert.equal(a.frame.n,a.old.n);
    assert.equal(a.paper.length,d.initial.length);
    await enableBreakMarks(c,d);
    await c.evaluate('document.querySelector('+JSON.stringify('[data-word-section-break-before="'+a.after.sections[0].id+'"]')+').scrollIntoView({block:"center"})');
    const marker='button[data-word-format-mark=section]';await d.observe(marker);
    assert.match(await c.evaluate('document.querySelector('+JSON.stringify(marker)+').textContent'),/连续/);
    await c.shot('N171-continuous');await d.cold('N171');ids.push('N171');
  }else{
    const even=key==='nativeEven';assert.ok(even||key==='nativeOdd');
    const id=even?'N172':'N173';
    for(const pad of [false,true]){
      const r=await addSection(c,menu,even?'evenPage':'oddPage',even===pad?4:13,10,pad?'padded':'natural');
      assert.equal(r.frame.n,r.old.n+(pad?2:1));assert.equal(r.frame.n%2,even?0:1);
      const print=await previewSections(c,d,id+'-'+pad,r.old.n+1);
      assert.equal(print[r.old.n].empty,pad);assert.equal(print[r.frame.n-1].empty,false);
      assert.deepEqual(print.map(p=>p.n),r.paper.map(p=>p.n));assert.ok(print.every(p=>!p.mark));
      if(!pad){await d.travel('撤销',r.depth,d.original);assert.deepEqual(await d.pageState(),d.initial)}
    }
    await d.cold(id);ids.push(id);
  }
}
async function numbers(c,key){
  const t=await openNumberPresets(c,book[0],key),{d,trace,step,frame,cold,resume,verify}=t;
  const ids=[],original=await frame();
  await native(c,key,async press=>{
    async function position(id,story,side,caption){
      await t.toBody();
      const source=values(await d.word());
      await step(id,()=>press(preset,caption));
      const rows=await verify(story,side,id);
      assert.deepEqual(values(await d.word()),source);
      if(story==='header')assert.deepEqual((await frame()).map(r=>r.lines),original.map(r=>r.lines));
      await c.shot(id+'-layout');ids.push(id);return rows;
    }
    const spread=async(story,side)=>{
      await t.leave();await t.tabTo('view');await t.press('多页');
      const rows=await verify(story,side,'spread');
      assert.ok(new Set(rows.map(p=>p.x)).size>=2);
      await clickWordRibbon(c,'.page-controls .page-mode-controls button:first-child');
      if(await c.evaluate('!!document.querySelector(".office-group-popup")'))await d.press('Escape','Escape',27);
      await t.idle();await t.tabTo('view');await t.press('100%');return rows;
    };
    const preview=async(story,side)=>{
      const print='.word-print-preview[open] .word-print-paper .office-page';
      await t.click('.document-reading-controls button[aria-label="打印预览"]');await d.observe(print);
      const count=(await frame()).length;
      await c.until(()=>c.evaluate('document.querySelectorAll("'+print+'").length==='+count),'all print pages');
      const rows=await verify(story,side,'preview',print);
      await c.shot(key+'-preview');await d.press('Escape','Escape',27);
      await c.until(()=>c.evaluate('!document.querySelector(".word-print-preview[open]")'),'close preview');
      return rows;
    };
    if(key==='nativeNumberTop'){
      await position('N177','header','left','顶端居左');
      await cold('N177');await verify('header','left','left cold');await resume();
      const a=await position('N178','header','center','顶端居中');
      await t.toBody();await t.tabTo('layout');
      await step('wide',async()=>{await t.press('纸张方向');await t.click('[role^=menuitem][aria-label="横向"]')});
      const b=await verify('header','center','wide');assert.ok(b[0].width>a[0].width);
      await step('narrow',async()=>{await t.press('页边距预设');await t.click('[role=menuitemradio][aria-label^="窄 "]')},w=>w.sections.map(s=>s.pageLayout));
      const changed=await verify('header','center','new margins');
      assert.ok(Math.abs(changed[0].page[0].left-b[0].page[0].left)>5);
      const clear=await c.evaluate('Array.from(document.querySelectorAll(".document-body .office-page[data-document-page]"),p=>{const mark=p.querySelector("header [data-word-page-field]"),line=p.querySelector("p[data-paragraph]:not(header p,footer p)");return !mark||!line||mark.getBoundingClientRect().bottom<line.getBoundingClientRect().top})');
      trace('header clearance',{clear});assert.ok(clear.every(Boolean));
      await cold('N178');await verify('header','center','center cold');await resume();
      const old=await position('N179','header','right','顶端居右');
      await t.addPage(7);assert.equal((await verify('header','right','repaginated')).length,old.length+1);
      await cold('N179');await verify('header','right','right cold');
    }else if(key==='nativeNumberBottom'){
      await position('N182','footer','left','底端居左');await cold('N182');await verify('footer','left','left cold');await resume();
      const old=await position('N183','footer','center','底端居中');await t.addPage(7);
      assert.equal((await verify('footer','center','repaginated')).length,old.length+1);
      await cold('N183');await verify('footer','center','center cold');await resume();
      await position('N184','footer','right','底端居右');await cold('N184');await verify('footer','right','right cold');
      await preview('footer','right');
    }else if(key==='nativeNumberInside'||key==='nativeNumberOutside'){
      const header=key==='nativeNumberInside',story=header?'header':'footer';
      const pair=header?'顶端':'底端',a=header?'N180':'N185',b=header?'N181':'N186';
      await position(a,story,'inside',pair+'内侧');
      const before=await spread(story,'inside');
      if(!header){
        const locate=()=>c.evaluate('Array.from(document.querySelectorAll(".document-body .office-page")).findIndex(p=>p.textContent.includes("设备交接"))');
        const index=await locate();assert.equal(index,1);
        await t.addPage(6);assert.equal(await locate(),2);
        const moved=await verify(story,'inside','repaginated');
        assert.ok(Math.abs(before[1].page[0].left-moved[2].page[0].left)>100);
      }
      await cold(a);await verify(story,'inside','inside cold');await resume();
      await position(b,story,'outside',pair+'外侧');
      const after=await spread(story,'outside');
      for(const i of [0,1])assert.ok(Math.abs(before[i].page[0].left-after[i].page[0].left)>100);
      await cold(b);await verify(story,'outside','outside cold');
    }else if(key==='nativeNumberScope'){
      const table=async(page,scope,format,number)=>{
        const title=scope+'-'+number;
        await t.toBody(page);await press(preset,'页码…');await d.observe('dialog.word-settings[open] [name=scope]');
        const available=await c.evaluate('Array.from(document.querySelector("dialog[open] select[name=scope]").options,o=>o.value)');
        assert.deepEqual(available,['document','following','section']);
        await d.fill('scope',scope);await d.fill('numberFormat',format);
        await d.fill('numbering','restart');await d.fill('start',String(number));
        await c.shot(title+'-draft');await step(title,d.submit,w=>w.sections.map(s=>s.pageLayout));
        const rows=await frame(),labels=rows.map(r=>r.page.map(m=>m.value));
        trace(title,{available,rows});await c.shot(title+'-painted');
        assert.ok(rows.every(p=>p.lines[0].includes('Echo Ink QA')));
        await cold(title);assert.deepEqual((await frame()).map(r=>r.page.map(m=>m.value)),labels);
        await resume();
        return labels.slice(0,3);
      };
      assert.deepEqual(await table(2,'following','upperRoman',4),[['1'],['IV'],['V']]);
      assert.deepEqual(await table(1,'section','decimal',7),[['7'],['IV'],['V']]);
      assert.deepEqual(await table(1,'document','decimal',8),[['8'],['9'],['10']]);
      ids.push('N187');
    }else{
      assert.equal(key,'nativeNumberSettings');
      const settings=async stage=>{
        await t.toBody();await press(preset,'页码…');await d.observe('dialog.word-settings[open] [name=story]');
        const draft=await c.evaluate('Object.fromEntries(Array.from(document.querySelectorAll("dialog[open] select,dialog[open] input"),s=>[s.name,{value:s.value,options:s.options?Array.from(s.options,o=>o.value):[]}]))');
        assert.ok(draft.numberFormat.options.includes('upperRoman'));assert.ok(draft.variant.options.includes('default'));
        assert.deepEqual(draft.numbering.options,['continue','restart']);assert.equal(draft.story.value,'footer');
        trace(stage,{draft});await c.shot(key+'-'+stage);return draft;
      };
      const header=await frame('header');
      const first=await settings('before');
      assert.deepEqual(first.scope.options,['document','following','section']);assert.equal(first.scope.value,'document');
      await d.fill('numbering','restart');await d.fill('start','8');
      for(const side of ['header','footer']){
        await d.fill('story',side);await d.fill('side','center');await t.idle();
        const preview=await c.evaluate('Array.from(document.querySelectorAll("dialog[open] .word-number-sample"),p=>[p.style.alignItems,p.textContent])');
        trace('preview-'+side,{preview});assert.deepEqual(preview,[[side==='header'?'start':'end','8']]);
        await c.shot('native-preview-'+side);
        assert.deepEqual((await frame()).map(r=>r.lines),original.map(r=>r.lines));
      }
      await d.fill('side','keep');
      await step('start',d.submit);
      const check=async()=>{
        const rows=await frame();trace('page fields',{rows});
        assert.deepEqual(rows.map(p=>p.page.map(m=>m.value)),original.map((_,i)=>[String(8+i)]));
        assert.ok(rows.every(p=>p.lines[0].includes('Echo Ink QA')));
      };
      await check();await cold('N187');await check();await resume();
      const echo=await settings('echo');assert.equal(echo.start.value,'8');assert.equal(echo.numbering.value,'restart');
      await d.press('Escape','Escape',27);
      await c.until(()=>c.evaluate('!document.querySelector("dialog[open]")'),'dismiss number settings');
      await t.toBody();await step('N176',()=>press(preset,'无页码'));await cold('N176');
      const rows=await frame();assert.ok(rows.every(p=>!p.page.length&&p.lines.join('').includes('Echo Ink QA  ·')));
      assert.deepEqual((await frame('header')).map(p=>p.lines),header.map(p=>p.lines));
      trace('field removed',{rows,header});ids.push('N064','N176');
    }
  });
  c.passed(...ids.map(id=>'UI-'+id));
}
async function dock(c,key){
  const d=await layoutRibbonScenario(c,key,book[0]);
  const before=await d.status(),heading=d.original.blocks[3],pane='.office-workspace > .office-nav';
  assert.equal(heading.text,'设备交接');
  const inspect=async tag=>{
    const state=await c.evaluate('('+function(selector,id){
      const nav=document.querySelector(selector),rect=node=>{
        const {x,y,width,height}=node.getBoundingClientRect();
        return {x,y,width,height};
      };
      const body=document.querySelector('.office-center');
      const p=document.querySelector('p[data-paragraph="'+id+'"]');
      return {panes:document.querySelectorAll(selector).length,hidden:nav.hidden,area:rect(nav),center:rect(body),
        title:rect(p),page:+p.closest('[data-document-page]').dataset.documentPage,
        active:nav.querySelector('[data-word-heading][aria-current=location]')?.dataset.wordHeading,
        mode:nav.querySelector('[data-word-nav-tab][aria-pressed=true]')?.dataset.wordNavTab,
        query:nav.querySelector('.word-navigation-find input')?.value,focus:document.activeElement?.className,
        focusedOnHidden:nav.hidden&&nav.contains(document.activeElement)};
    }+')('+JSON.stringify(pane)+','+JSON.stringify(heading.id)+')');
    assert.equal(state.panes,1);d.note(tag,state);return state;
  };
  await c.resize(1350,790);await d.idle();await d.choose(0,2);
  const initial=await inspect('initial');assert.equal(initial.hidden,true);
  await native(c,key,async press=>{
    const show=async(expected,next)=>{
      await press('导航窗格',next,{[expected]:true});await d.idle();
      await d.observe(pane+(next==='隐藏'?'[hidden]':':not([hidden])'));
      if(next!=='隐藏')await c.until(()=>c.evaluate('document.querySelector(".office-workspace").hasAttribute("data-word-nav-right")==='+String(next==='靠右')),'navigation dock '+next);
      await d.idle();
    };
    await show('隐藏','靠左');await d.click('[data-word-nav-tab=outline]');
    await d.click('[data-word-heading="'+heading.id+'"]');
    const left=await inspect('left');
    assert.ok(left.area.x+left.area.width<=left.center.x+1);assert.equal(left.active,heading.id);
    assert.equal(left.page,2);assert.ok(left.title.y>0&&left.title.y<790);
    await c.shot('native-nav-left');
    await d.click('[data-word-nav-tab=find]');await d.click('.word-navigation-find input');
    await c.call('Input.insertText',{text:'交接'});await d.idle();
    await d.click('[data-word-nav-tab=outline]');
    await show('靠左','靠右');
    const right=await inspect('right');assert.ok(right.center.x+right.center.width<=right.area.x+1);
    assert.equal(right.active,heading.id);await d.click('[data-word-nav-tab=find]');
    assert.equal((await inspect('find')).query,'交接');await c.shot('native-nav-right');
    await d.click('[data-word-nav-tab=outline]');await show('靠右','隐藏');
    const hidden=await inspect('hidden');assert.equal(hidden.area.width,0);assert.equal(hidden.focusedOnHidden,false);
    assert.equal(hidden.center.width,initial.center.width);assert.ok(hidden.center.width>right.center.width);
    assert.equal(await c.evaluate('document.elementFromPoint('+(right.area.x+15)+','+(right.area.y+60)+')?.closest(".office-nav")==null'),true);
    await d.choose(3,2);await c.shot('native-nav-closed');
  });
  const after=await d.status();assert.equal(after.cursor,before.cursor);assert.equal(after.revision,before.revision);
  assert.deepEqual(values(await d.word()),values(d.original));d.finish('N054','N164','N165','N166');
}

async function headerRule(c,key){
  const border='<w:pBdr><w:bottom w:val="single" w:sz="8" w:color="336699"/></w:pBdr>';
  const t=await openNumberPresets(c,book[0],key,xml=>xml.replace('<w:pStyle w:val="Title"/>','$&'+border));
  const {d}=t,first='.document-body .office-page[data-document-page="1"]';
  const area=first+' > header.word-page-story',heading=first+' p[data-paragraph="'+t.word.blocks[0].id+'"]';
  const edge=w=>w.sections[0].headers.find(h=>h.type==='default')?.blocks[0].paragraphFormat?.borders?.bottom??null;
  const projection=w=>({title:w.blocks[0],footer:w.sections[0].footers,edge:edge(w)});
  const visual=async label=>{
    const row=await c.evaluate('('+function(title,head){
      const p=document.querySelector(title);
      const bottom=node=>{const e=node.querySelector('[data-word-border-edge="bottom"]');return e&&getComputedStyle(e).borderBottomColor};
      return {title:p.textContent,color:getComputedStyle(p.querySelector('span')??p).color,
        border:bottom(p),header:bottom(document.querySelector(head))};
    }+')('+JSON.stringify(heading)+','+JSON.stringify(area)+')');
    t.log(label,{row});return row;
  };
  const initial=await visual('initial');assert.equal(initial.border,'rgb(51, 102, 153)');assert.ok(!initial.header);
  await t.enter(1,'header');await t.press('页眉横线');await d.observe('.form-popover select');
  await c.valueOf('.form-popover select','double');await c.valueOf('.form-popover input[type=color]','#236944');
  await t.step('create header line',()=>t.click('.form-popover button[type=submit]'),projection);
  await t.leave();await t.cold('before',projection);await t.resume();
  const title=async()=>{await d.clickGlyph(heading,2);await t.idle();assert.equal((await d.cursor()).id,t.word.blocks[0].id)};
  await title();
  const before=await visual('colored header'),status=await d.status(),unchanged=projection(await d.word());
  assert.deepEqual(before,{...initial,header:'rgb(35, 105, 68)'});
  const dialog='dialog.word-settings[open]',control=dialog+' [name=ruleColor]';
  const check=async label=>{
    await t.idle();const state=await d.status();assert.equal(state.cursor,status.cursor);assert.equal(state.revision,status.revision);
    assert.equal(state.dirty,false);assert.deepEqual(projection(await d.word()),unchanged);assert.deepEqual(await visual(label),before);
  };
  await native(c,key,async press=>{
    await press('页眉横线','dismiss');await check('dismiss rule');
    await press('页眉横线颜色','dismiss');await check('dismiss color');
    for(const caption of ['cancel','accept']){
      await title();await press('页眉横线颜色','更多颜色');await d.observe(control);
      const dialogState=await c.evaluate('({color:document.querySelector('+JSON.stringify(control)+').value,text:document.querySelector('+JSON.stringify(dialog)+').innerText})');
      t.log('custom '+caption,{dialogState});assert.equal(dialogState.color,'#236944');assert.match(dialogState.text,/第 1 节.*页眉/u);
      await d.fill('ruleColor','#b14422');await c.shot('native-header-rule-'+caption);
      if(caption==='cancel'){
        await d.press('Escape','Escape',27);await check('cancel picker');continue;
      }
      await t.step('recolor existing header rule',d.submit,projection);
    }
  });
  const after=await visual('applied');assert.deepEqual(after,{...initial,header:'rgb(177, 68, 34)'});
  const result=projection(await d.word());assert.equal(result.edge.style,'double');
  assert.deepEqual({...result,edge:unchanged.edge},unchanged);
  await t.cold('changed',projection);
  const changed=t.report.events.at(-1).changed;
  assert.deepEqual(changed,['word/header1.xml']);
  assert.deepEqual(await visual('cold'),after);
  c.passed('UI-N065','UI-N188','UI-N189');
}
