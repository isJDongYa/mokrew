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
import { setupWordRibbon } from './check-docx-top-desktop.mjs';

export const t404Fixtures = ['docx-01-operations-handbook.docx'];
export async function checkDocxT404(context) {
  const {evaluate, resize, shot, valueOf, until, passed} = context;
  const {name,p,click,word,select,status,record,idle} = await setupWordRibbon(context, t404Fixtures[0]);
  const ribbon='.document-ribbon:not([hidden]) ';
  const zoom='.word-status-tools input[data-zoom]';
  const result=[], initial=await status(), original=await word();
  await valueOf(zoom,'104%');
  const sample=await select(p,p,0,14);
  assert.equal(sample,'设备交接  接班后先核对站点');
  const inspect = () => evaluate('('+ (selector => {
    const panel=document.querySelector(selector);
    const dock=panel.closest('.dock').getBoundingClientRect();
    const hit=e=>{
      const r=e.getBoundingClientRect();
      if(e.closest('[inert]')||!r.width||!r.height||getComputedStyle(e).visibility==='hidden')return;
      const center=document.elementFromPoint(r.x+r.width/2,r.y+r.height/2);
      return {label:e.ariaLabel, disabled:e.matches(':disabled'), inside:r.left>=dock.left-1 && r.right<=dock.right+1,
        rect:[r.x,r.y,r.width,r.height].map(Math.round), center:e.contains(center), icon:e.querySelector('.icon')?.dataset.icon};
    };
    const groups=[...panel.querySelectorAll('.office-group-slot')].map(slot=>({
      name:slot.querySelector('[role=group]')?.ariaLabel,mode:slot.dataset.officeGroup,
      controls:[...slot.querySelectorAll('button[aria-label],input[aria-label]')].map(hit).filter(Boolean)
    }));
    return { width:innerWidth, dock:dock.width, active:panel.querySelector('[data-office-tab][aria-selected=true]')?.dataset.officeTab,
      zoom:document.querySelector('.word-status-tools input[data-zoom]').value, groups,
      tabs:[...panel.querySelectorAll('[data-office-tab]')].map(hit).filter(Boolean), selection:getSelection().toString()};
  }).toString()+')('+JSON.stringify(ribbon)+')');
  const order=['home','insert','layout','reference','review','view','tools','home'];
  const titles=['开始','插入','页面','引用','审阅','视图','工具','开始'];
  const visit=async (id,index)=>{
    const tab=ribbon+'[data-office-tab="'+id+'"]';
    const visible=await evaluate('(()=>{const b=document.querySelector('+JSON.stringify(tab)+');return !!b?.offsetWidth&&!b.closest("[inert]")&&b.contains(document.elementFromPoint(b.getBoundingClientRect().x+b.offsetWidth/2,b.getBoundingClientRect().y+10))})()');
    if(visible)await click(tab);
    else {
      await click(ribbon+'button[aria-label="更多选项卡"]');
      await click('[role=menuitem][aria-label="'+titles[index]+'"]');
    }
    await until(async()=>(await inspect()).active===id,'activate '+id);
    await idle();
  };
  for(const width of [1760,1440,1280,886,464]){
    await resize(width,980);
    await idle();
    for(const [i,id] of order.entries()){
      await visit(id,i);
      const view=await inspect();
      assert.equal(view.width,width);
      assert.equal(view.zoom,'104%');
      assert.equal(view.selection,sample);
      if(width===464)assert.equal(view.dock,416);
      const escaped=view.groups.flatMap(g=>g.controls).filter(b=>!b.inside);
      assert.deepEqual(escaped,[]);
      assert.ok(view.tabs.some(tab=>tab.label===titles[i] && tab.center));
      if (id==='home') {
        const face=await evaluate('document.querySelector(\'.document-ribbon:not([hidden]) input[aria-label="字体"]\').value');
        assert.equal(face,'Arial Unicode MS', 'the selected Chinese text uses the declared East Asian family');
        view.face=face;
      }
      if (id==='home' && width>=886) {
        for (const label of ['字体','段落','快速样式','编辑']) {
          const group=view.groups.find(g=>g.name===label);
          assert.ok(group && group.mode!=='hidden' && group.controls.some(c=>c.center), label+' at '+width);
        }
        const styles=view.groups.find(g=>g.name==='快速样式');
        assert.equal(styles.mode,width<=1280?'compact':'inline');
        if (width===886) assert.equal(view.groups.find(g=>g.name==='段落').mode,'compact');
      }
      if(i<7)await shot('t404-'+width+'-'+i+'-'+id);
      if(!i || i===6)console.log(width,id,view.groups.map(g=>[g.name,g.mode,g.controls.at(-1)?.label].join('/')).join(', '));
      result.push(view);
    }
  }
  await resize(369,980);
  await idle();
  const tabState = () => evaluate(`(() => {
    const strip = document.querySelector('.document-ribbon:not([hidden]) .document-ribbon-tabs');
    const tab = strip.querySelector('[aria-selected=true]');
    const view = strip.getBoundingClientRect();
    const box = tab.getBoundingClientRect();
    return {id:tab.dataset.officeTab, focused:document.activeElement===tab, inert:tab.inert,
      left:box.left, right:box.right, start:view.left, end:view.right,
      dock:strip.closest('.dock').getBoundingClientRect().width};
  })()`);
  await evaluate("document.querySelector('.document-ribbon:not([hidden]) .document-ribbon-tab[aria-selected=true]').focus({preventScroll:true})");
  const keyboard = [];
  for (const [key,code,index] of [['End',35,-1],['Home',36,0]]) {
    const expected = await evaluate(`[...document.querySelectorAll('.document-ribbon:not([hidden]) .document-ribbon-tab')].at(${index}).dataset.officeTab`);
    for (const type of ['rawKeyDown','keyUp']) {
      await context.call('Input.dispatchKeyEvent',{type,key,code:key,windowsVirtualKeyCode:code});
    }
    await until(async () => {
      const t = await tabState();
      return t.id === expected && t.focused && !t.inert && t.left>=t.start-1 && t.right<=t.end+1;
    },'the focused tab fits the narrowest strip after '+key);
    const state = await tabState();
    assert.ok(state.dock <= 322 && state.dock > 300);
    keyboard.push({key,...state});
    await shot('t404-narrow-'+key);
  }
  await resize(1760,980);
  await idle();
  assert.deepEqual(await word(),original);
  assert.equal((await status()).cursor,initial.cursor);
  assert.equal((await inspect()).selection,sample);
  record('t404-tabs',name,{sample,result,keyboard});
  passed('DOCX-T-404 104% at four EXTERNAL window widths, 416 Dock, matching selection, direct tab visits and group footprints');
}
