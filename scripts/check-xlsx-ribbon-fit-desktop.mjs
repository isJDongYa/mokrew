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
// MOKREW_XLSX_SCENARIO_ONLY=1 MOKREW_XLSX_SCENARIO=ribbonFit node scripts/check-desktop.mjs
import assert from 'node:assert/strict';
import {setTimeout as delay} from 'node:timers/promises';

const source = 'xlsx-04-tables-validation-review.xlsx';
export const ribbonFitFixtures = [source];
export async function checkRibbonFit({resize, openOffice, activeDocument, evaluate, ui, until, host,
  call, mouseClick, pressEnter, shot, passed, mousePoint}) {
  const grid = '.worksheet-grid:not([hidden])';
  const name = '.worksheet-formula-editing > input:first-child';
  const button = label => ' button[aria-label="'+label+'"]';
  const tool = label => '.sheet-ribbon'+button(label);
  const group = key => '.office-group-slot[data-office-group-key='+key+'] > .office-group-trigger';
  const panel = '.office-group-popup';
  const popups = '#overlays .menu:not(.hint)';
  const item = label => '[role=menu]'+button(label);
  const shown = selector => evaluate('Boolean(' + ui(selector) + '?.getClientRects().length)');
  const wait = selector => until(() => shown(selector), selector);
  const gone = selector => until(async () => !await shown(selector), 'closed '+selector);
  const invoke = async selector => {
    await wait(selector+':not(:disabled)');
    await until(()=>evaluate('(() => { const n='+ui(selector)+'; if (!n) return false; const r=n.getBoundingClientRect();return n.contains(document.elementFromPoint(r.x+r.width/2,r.y+r.height/2)) })()'),'pointer accepts '+selector);
    await mouseClick(selector);
    await delay(120);
  };
  const key = async (key,windowsVirtualKeyCode) => {
    for (const type of ['keyDown','keyUp']) await call('Input.dispatchKeyEvent',{type,key,code:key,windowsVirtualKeyCode,
      ...(key==='Enter' && type==='keyDown' ? {text:'\r',unmodifiedText:'\r'} : {})});
    await delay(90);
  };
  const escape = () => key('Escape',27);
  const inspect = async () => {
    await delay(100);
    const clipped = await evaluate(`Array.from(document.querySelectorAll('${popups},.sheet-format-options,.sheet-format-choice,.office-command-results'),node=>{
      const b=node.getBoundingClientRect();
      if (node.scrollWidth>node.clientWidth+1 || b.left<0 || b.right>innerWidth+1 ||
        (node.matches('.menu') && (b.top<0 || b.bottom>innerHeight+1)))
        return [node.className,node.clientWidth,node.scrollWidth,b.x,b.y,b.right,b.bottom];
    }).filter(Boolean)`);
    assert.deepEqual(clipped,[]);
  };
  const select = async ref=>{
    await pressEnter(name,ref);
    await wait(grid+' td[data-cell="'+ref.split(':')[0]+'"].worksheet-active-cell');
    await delay(120);
  };
  const setWidth = async width=>{ await resize(width+48,880); await delay(250) };
  const label = selector=>evaluate(ui(selector)+'.textContent.trim()');
  const type = text=>call('Input.insertText',{text});
  await setWidth(1685);
  await openOffice(source,grid);
  if (!await shown(name)) await invoke('.document-mode[aria-label="编辑"]');
  await wait(name);
  const id = await activeDocument();
  const state = () => host.runtime.dispatch('document.status',{id});
  const initial = await state();

  for (const width of [1685,1382,1052,886]) {
    await setWidth(width);
    await select('C5');
    await until(async()=>await label(tool('字体'))==='Arial','C5 Arial');
    await select('H4');
    await until(async()=>await label(tool('字体'))==='Carlito','H4 Carlito');
    const layout = await evaluate(`(()=>{
      const node=s=>document.querySelector(s), rect=s=>node(s).getBoundingClientRect();
      const body=rect('.office-ribbon-body');
      const groups=Array.from(document.querySelectorAll('.office-group-slot[data-office-group-key]'));
      return {
        width:rect('.sheet-ribbon').width, vertical:[body.top,body.bottom,rect('.worksheet-formula').top,rect('.worksheet-grid').top],
        fonts:['.office-font-family','.office-font-size'].map(s=>[node(s).textContent,rect(s).width,node(s+' span').scrollWidth<=node(s+' span').clientWidth+1]),
        compact:groups.filter(n=>n.dataset.officeGroup==='compact').map(n=>n.dataset.officeGroupKey),
        hidden:groups.filter(n=>n.inert).length,
        rows:new Set(Array.from(node('.office-tool-group[data-office-group-key=data]').querySelectorAll('.sheet-split'),n=>n.offsetTop)).size,
        search:rect('.sheet-command-field input').width>0,
        prompt:node('.sheet-command-field input').placeholder,
        clipped:['.sheet-ribbon','.office-ribbon-head','.office-ribbon-body'].filter(s=>node(s).scrollWidth>node(s).clientWidth+1),
        overflow:rect('.office-group-overflow').width,
      };
    })()`);
    assert.equal(layout.width,width);
    assert.deepEqual(layout.vertical,[74,150,156,191]);
    assert.deepEqual(layout.fonts,[['Carlito',153,true],['11',61,true]]);
    assert.equal(layout.search,width>=1382);
    assert.equal(layout.prompt,'查找命令');
    assert.deepEqual(layout.clipped,[]);
    assert.equal(layout.hidden+layout.overflow,0);
    assert.deepEqual(layout.compact,[
      ...(width<=886?['alignment']:[]), ...(width<=1052?['numbers','cells','styles','data']:[]), 'sheets','edit',
    ]);
    await shot('xlsx-fit-'+width);
    if (width>=1382) {
      assert.equal(layout.rows,width===1685?1:2);
      for (const [main,arrow,target] of [
        ['填充','填充选项','向下填充'],['自动求和','常用函数','平均值'],['排序','排序选项','降序'],
        ['自动筛选','筛选选项','高级筛选'],['冻结窗格','冻结选项','冻结首行'],['查找','查找与选择','替换'],
      ]) {
        await mousePoint(tool(main));
        await invoke(tool(arrow));
        await wait(item(target));await inspect();await escape();
      }
      await invoke(tool('冻结窗格'));await wait(item('冻结首列'));await escape();
      await invoke(tool('查找'));await wait(item('替换'));await escape();
    } else {
      for(const [key,control] of [['numbers','自定义格式'],['cells','行高'],['styles','条件格式'],['data','填充']]){
        await invoke(group(key));
        await mousePoint(panel+button(control));await inspect();await escape();
      }
    }
    for (const action of ['字体','字号','填充颜色']) {
      await invoke(tool(action));
      await wait('.sheet-picker');
      await inspect();
      if (action==='字体') {
        const last='.sheet-format-options > .sheet-font-row:last-child .sheet-format-choice .sheet-family-arrow';
        await evaluate('(() => {const list=document.querySelector(".sheet-format-options");list.scrollTop=list.scrollHeight})()');
        await until(()=>evaluate('(() => {const list=document.querySelector(".sheet-format-options");return Math.abs(list.scrollTop+list.clientHeight-list.scrollHeight)<2})()'),'last available font row');
        await mousePoint(last);
        const long='.sheet-format-choice[data-style-choice="Times New Roman"]';
        await evaluate(ui(long)+'.scrollIntoView({block:"nearest"})');
        await invoke(long+' .sheet-family-arrow');
        await wait(item('Times New Roman · 粗斜体'));await inspect();
        if(width===886) await shot('xlsx-fit-font');
        await escape();
      }
      await escape();
      await gone('.sheet-picker');
    }
    console.log('XLSX layout',width,layout.compact.join(','));
  }
  passed('U-A20','U-A22','U-A23','U-A24','U-A25','U-A26','U-A30','U-B14');
  await invoke(tool('更多快捷命令'));
  await wait(item('撤销'));await wait(item('恢复'));
  await invoke(item('自定义快速访问工具栏'));await wait(item('显示功能区'));await escape();
  await invoke(group('alignment'));
  await mousePoint(panel+button('右对齐'));await escape();
  await invoke(group('data'));await invoke(panel+button('查找与选择'));await invoke(item('定位'));
  const lastCell='.sheet-find-dialog[open] input[value="last"]';
  await wait(lastCell);await inspect();
  await shot('xlsx-fit-find');
  await invoke(lastCell);await invoke('.sheet-find-dialog[open]'+button('定位'));await gone('.sheet-find-dialog[open]');
  await select('H4');
  await invoke(tool('边框预设'));
  await invoke(item('线条颜色'));await inspect();
  await shot('xlsx-fit-border');
  await invoke(item('#FF0000'));
  await wait('[data-border-tool=frame]');await escape();
  await gone('[data-border-tool=frame]');
  passed('U-A27','U-A29');

  for(const width of [1685,886]) {
    await setWidth(width);
    await invoke(width>1000?'.sheet-command-field input':tool('查找命令'));
    await type('冻结');
    await wait('.office-command-result[aria-label="冻结窗格"]');
    const hits=await label('.office-command-results');
    assert.match(hits,/开始.*视图/);
    assert.deepEqual(await evaluate('Array.from(document.querySelectorAll(".office-command-result"),item=>item.getAttribute("aria-label"))'),
      ['冻结','冻结首列','冻结表头','冻结窗格']);
    await inspect();
    await shot('xlsx-fit-search-'+width);
    await key('ArrowDown',40);await key('Enter',13);
    await wait(item('冻结首行'));await escape();
    await invoke(tool('查找命令'));await type('字体');
    const fontScheme='.office-command-result[aria-label="主题字体"][aria-haspopup=menu]';
    await wait(fontScheme);
    await key('ArrowDown',40);
    await wait(fontScheme+'[aria-selected=true]');
    await key(width===886?'Enter':'ArrowRight',width===886?13:39);
    await wait(item('Office · 等线'));
    await inspect();
    if (width===886) await shot('xlsx-fit-theme-fonts');
    await escape();
    await until(()=>evaluate('document.activeElement.value==="字体"'),'return from themes with search intact');
    await invoke('.office-command-result[aria-label="字体"]');
    await wait('.sheet-font-list');await escape();
    await invoke(tool('查找命令'));await type('取消合并');
    await wait('.office-command-result[aria-label="取消合并"]:disabled');
    await key('Enter',13);
    await wait('.office-command-results');
    if (width===1685) await shot('xlsx-fit-disabled');
    await escape();
    await gone('.office-command-results');
    await until(()=>evaluate('document.activeElement.matches(".worksheet-cell-input")'),'focus returns to the worksheet');
  }
  // Changing dock width must keep the active query and keyboard selection.
  await setWidth(1685);
  await invoke('.sheet-command-field input');
  await type('冻结');
  await key('ArrowUp',38);
  for (const width of [1685,886,470,1382]) {
    await setWidth(width);
    await until(()=>evaluate(`(()=>{
      const popup=document.querySelector('.menu.office-command-search')?.getBoundingClientRect();
      return popup && popup.right<=innerWidth && popup.left>=0;
    })()`),'search panel follows the resized dock '+width);
    const query = await evaluate(`(()=>{
      const head=document.querySelector('.sheet-ribbon .office-ribbon-head');
      const input=head.querySelector('.sheet-command-field input');
      const result=document.getElementById(input.getAttribute('aria-activedescendant'));
      return {value:input.value,focused:document.activeElement===input,
        expanded:input.getAttribute('aria-expanded'), selected:result?.textContent,
        clipped:head.scrollWidth>head.clientWidth+1};
    })()`);
    assert.deepEqual(query,{value:'冻结',focused:true,expanded:'true',selected:'冻结窗格视图 · 窗格',clipped:false});
    await inspect();
    if (width===470) await shot('xlsx-fit-active-470');
  }
  await key('Enter',13);
  await wait('[data-office-tab=view][aria-selected=true]');
  await wait(item('冻结首行'));
  await escape();
  await invoke('[data-office-tab=home]');
  await invoke(tool('查找命令'));
  await type('没有这条本机命令');
  await wait('.office-command-empty');
  await key('Enter',13);
  await wait('.office-command-empty');
  await escape();
  await gone('.office-command-results');
  assert.equal(await evaluate(ui(name)+'.value'),'H4');
  assert.equal((await state()).revision,initial.revision);
  await setWidth(1685);
  await select('H4');
  await invoke('.sheet-command-field input');
  await type('冻结');
  await key('ArrowDown',40);
  await key('ArrowRight',39);
  await wait(item('冻结至第3行'));
  await wait(item('冻结至G列'));
  await inspect();
  await shot('xlsx-fit-freeze-menu');
  await key('Enter',13);
  const moving = grid+' .worksheet-window:not([data-fixed-rows]):not([data-fixed-columns])';
  const freezeAt = (row,column) => wait(moving+'[data-start-row="'+row+'"][data-start-column="'+column+'"]');
  await freezeAt(4,8);
  await wait(grid+' td[data-cell="H4"].worksheet-active-cell');
  await shot('xlsx-fit-freeze');
  await until(()=>evaluate('document.activeElement.matches(".worksheet-cell-input,.worksheet-scroll")'),'focus restored after freeze');
  await key('ArrowRight',39);
  await wait(grid+' td[data-cell="I4"].worksheet-active-cell');
  await shot('xlsx-fit-move-right');
  const scroller = grid+' .worksheet-scroll';
  const unfreeze = async () => {
    await invoke(tool('冻结窗格'));
    await wait(item('取消冻结窗格'));
    assert.equal(await evaluate(ui('[role=menu] button')+'.getAttribute("aria-label")'),'取消冻结窗格');
    await invoke(item('取消冻结窗格'));
    await gone(grid+' .worksheet-window[data-fixed-rows]');
    await gone(grid+' .worksheet-window[data-fixed-columns]');
  };
  await unfreeze();
  await select('C5');
  await invoke(tool('查找命令'));
  await type('冻结');
  await invoke('.office-command-result[aria-label="冻结首列"]');
  await freezeAt(1,2);
  await unfreeze();
  for (const [command,row,column] of [
    ['冻结至第4行B列',5,3],['冻结至第4行',5,1],['冻结至B列',1,3],
    ['冻结表头',4,1],['冻结首行',2,1],['冻结首列',1,2],
  ]) {
    await select('C5');
    await invoke(tool('冻结窗格'));
    await wait(item(command));
    if (row===5 && column===3) await shot('xlsx-fit-freeze-c5');
    await invoke(item(command));
    await freezeAt(row,column);
    const top = row > 1;
    const edge = top ? row===2 ? 'G1' : 'A'+(row-1) : (column===3?'B':'A')+'4';
    const cell = grid+' .worksheet-window[data-fixed-'+(top?'rows':'columns')+'] td[data-cell="'+edge+'"]';
    const axis = top ? 'y':'x';
    const before = (await until(()=>mousePoint(cell),'visible edge '+edge))[axis];
    await evaluate(ui(scroller)+'.scrollTo('+(top?'0,440':'360,0')+')');
    await until(()=>evaluate(ui(scroller)+(top?'.scrollTop':'.scrollLeft')+'>200'),'scroll past '+edge);
    await until(async()=>Math.abs((await mousePoint(cell))[axis]-before)<1,command+' keeps '+edge+' fixed');
    if (command==='冻结至第4行' || command==='冻结至B列') {
      await shot('xlsx-fit-fixed-'+axis);
      await mouseClick(cell);
      await wait(cell+'.worksheet-active-cell');
    }
    await evaluate(ui(scroller)+'.scrollTo(0,0)');
    await until(()=>evaluate(ui(scroller)+'.scrollTop===0 && '+ui(scroller)+'.scrollLeft===0'),'scroll reset');
    await unfreeze();
  }
  passed('U-A21','U-I15','U-I19','U-I21','U-I22');

  const value=ref=>label(grid+' td[data-cell='+ref+']');
  for(const width of [1685,1382,1052,886]) {
    await setWidth(width);
    await select('C5:C6');
    assert.equal(await value('C6'),'18.2');
    await delay(280);
    const folded=width<=1052;
    if (folded) await invoke(group('data'));
    await invoke((folded?panel:'.sheet-ribbon')+button(width===886?'填充选项':'填充'));
    await invoke(item('向下填充'));
    await until(async()=>await value('C6')==='17.6','fill down at '+width);
    if (width===886) { await invoke(tool('更多快捷命令'));await invoke(item('撤销')) }
    else await invoke('.office-quick-actions'+button('撤销'));
    await until(async()=>await value('C6')==='18.2','undo fill at '+width);
  }
  await invoke('[data-office-tab=data]');
  const outline = '.office-tool-group[aria-label="分组"]';
  const mode = await evaluate(ui(outline)+'.closest(".office-group-slot").dataset.officeGroup');
  if (mode==='hidden') { await invoke('.office-group-overflow');await invoke(item('分组')) }
  if (mode==='compact') await invoke('.office-group-trigger[aria-label="分组"]');
  await invoke(outline+button('取消组合选项'));
  await wait(item('清除分级显示'));await inspect();await escape();
  await invoke('[data-office-tab=home]');
  passed('U-A28');
}
