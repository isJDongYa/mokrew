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
import {homeFixtures,homeTools} from './check-xlsx-home-tools-desktop.mjs';

export const cellEdgeFixtures=homeFixtures;
const labels=['无框线','▦ 所有框线','□ 外侧框线','粗匣框线','全表框线','⊔ 下框线','上框线','左框线','右框线'];
const variants=['none','all','outside','thickOutside','table','bottom','top','left','right'];
const rows=['H4','I4','J4','H5','I5','J5','H6','I6','J6'];
const sides=['top','right','bottom','left'];
const modeKey=mode=>rows.map((_,i)=>sides.map((side,j)=>{
  const outer=[i<3,i%3===2,i>5,i%3===0][j];
  if (!outer) return ['table','all'].includes(mode)?1:0;
  return ['table','thickOutside'].includes(mode)?3:mode===side||['all','outside'].includes(mode)?1:0;
}).join('')).join('-');
const previewKey=cells=>rows.map(ref=>sides.map(side=>parseFloat(cells[ref]?.style?.['border'+side[0].toUpperCase()+side.slice(1)])||0).join('')).join('-');
const decode=ref=>sides.map(s=>'border'+s[0].toUpperCase()+s.slice(1)).map(key=>ref?.style?.[key]??'');
export async function checkCellEdges(ctx) {
  const {read,status,select,esc,click,wait,gone,tool,menu,grid,prove,roundtrip,painted,finish,ui,until,evaluate,shot,call}=await homeTools(ctx,'cell-edges');
  const before=await read();
  const edgeKey=async()=>previewKey(await read());
  const stable=async()=>{
    const now=await read();
    for(const ref of ['H3','I3','J3','G4','G5','G6','K4','K5','K6','H7','I7','J7','C5']){
      assert.deepEqual(decode(now[ref]),decode(before[ref]),'adjacent edge '+ref);
      assert.equal(now[ref]?.value,before[ref]?.value);
    }
  };
  const open=async()=>{await click(tool('边框预设'));await wait(menu('无框线'))};
  await select('H4:J6');
  await open();
  const order=await evaluate('Array.from(document.querySelectorAll("[role=menu] button"),n=>n.getAttribute("aria-label"))');
  assert.deepEqual(order.slice(0,labels.length),labels);
  assert.ok(order.includes('┼ 内部框线'));
  await shot('cell-edge-menu');await esc();
  await prove('U-B34',{order});
  const trace={};
  const preset=async mode=>{
    const prior=await edgeKey();
    await select('H4:J6');
    await open();await click(menu(labels[variants.indexOf(mode)]));
    const expected=modeKey(mode);
    console.log('draw',mode,'before',prior,'after',await edgeKey(),'expect',expected);
    await roundtrip(prior,expected,edgeKey);
    await stable();
    assert.equal(await evaluate(ui(tool('边框'))+'.dataset.borderPreset'),mode);
    trace[mode]=expected;
    await shot('edge-'+mode);
  };
  assert.equal(await edgeKey(),modeKey('none'));
  for(const kind of ['bottom','top','left','right']){
    await preset(kind);await preset('none');
  }
  await prove('U-B35',{trace:{...trace}});
  for(const kind of ['all','outside','thickOutside','table']){
    await preset(kind);await preset('none');
  }
  await prove('U-B36',{trace:{...trace}});
  const point=(ref,side)=>evaluate(`(()=>{const r=${ui(grid+' td[data-cell='+ref+']')}.getBoundingClientRect();
    return {x:r.x+${side==='left'?'2':'r.width/2'},y:r.y+r.height/2}})()`);
  const paint=async(mode,source,target,expected,side)=>{
    await open();
    await click(menu({frame:'绘制边框',grid:'绘制边框网格',erase:'擦除边框'}[mode]));
    await wait('[data-border-tool='+mode+']');
    const from=await point(source,side),to=await point(target,side);
    const rev=(await status()).revision;
    const prior=await edgeKey();
    const send=(type,coords,buttons)=>call('Input.dispatchMouseEvent',{type,...coords,button:'left',buttons,clickCount:1});
    await send('mousePressed',from,1);await send('mouseMoved',to,1);
    await wait('.worksheet-border-trace[data-pen='+mode+']');
    const inspect=await evaluate(`(()=>{const node=document.querySelector('.worksheet-border-trace');return {
       strokes:node.children.length,color:getComputedStyle(node).borderColor,width:node.offsetWidth,height:node.offsetHeight};})()`);
    console.log('trace',mode,inspect);
    assert.equal(inspect.strokes,mode==='grid'?4:0);
    if(mode==='erase')assert.notEqual(inspect.color,'rgb(214, 80, 54)');
    assert.equal((await status()).revision,rev);
    await shot('drag-'+mode+'-'+target);
    await send('mouseReleased',to,0);
    await gone('.worksheet-border-trace');
    await until(async()=>await edgeKey()===expected,'commit '+mode);
    await painted();await esc();await gone('[data-border-tool]');
    await roundtrip(prior,expected,edgeKey);
    return {source,target,inspect,prior,expected};
  };
  const frame=await paint('frame','H4','J6',modeKey('outside'));
  await preset('none');
  const mesh=await paint('grid','H4','J6',modeKey('all'));
  await prove('U-B39',{frame,mesh});
  const erase=await paint('erase','H4','H6',modeKey('all').split('-').map((s,i)=>i%3===0?s.slice(0,3)+'0':s).join('-'),'left');
  const erasePoint=await paint('erase','J5','J5',erase.expected.split('-').map((s,i)=>i===4?'1011':i===5?'1110':s).join('-'),'left');
  await select('C5');
  await wait(grid+' td[data-cell=C5].worksheet-active-cell');
  await prove('U-B40',{erase,erasePoint});
  await finish(async native=>{
    const after=await read();
    assert.equal(previewKey(after),erasePoint.expected);
    assert.equal(after.C5.value,before.C5.value);
    const result={};
    for(const ref of rows){
      const border=native.cellPresentations.get(ref).resolvedStyle.border;
      const value=sides.map(s=>border[s]?.style==='thin'?1:0).join('');
      assert.equal(value,erasePoint.expected.split('-')[rows.indexOf(ref)]);
      result[ref]=value;
    }
    return result;
  });
}
