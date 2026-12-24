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
import {homeTools,homeFixtures as statusFixtures} from './check-xlsx-home-tools-desktop.mjs';
export {statusFixtures};
const bar='.sheet-status-tools',summary=bar+' .worksheet-summary';
const labels=['平均值','计数','数值计数','最小值','最大值','求和','带中文单位分隔','使用千位分隔符','按万位分隔','只统计可见单元格'];
async function setup(ctx,id){
  const t=await homeTools(ctx,id);
  const {ui,evaluate,until,click,call,wait,shot,menu,gone,field,frame}=t;
  const values=()=>evaluate('Array.from('+ui(summary)+'.children,n=>[n.dataset.summary,n.dataset.value,n.textContent])');
  const expect=async metrics=>{
    const expected=Object.entries(metrics).map(([key,value])=>[key,String(value)]);
    try {
      await until(async()=>JSON.stringify((await values()).map(([key,v])=>[key,v]))===JSON.stringify(expected),'metrics '+JSON.stringify(expected));
    }catch(e){throw new Error(e.message+' '+JSON.stringify(await values())+' '+await t.value(field),{cause:e})}
    if(expected.length)await wait(summary+':not([hidden])');
    else await gone(summary);
    return values();
  };
  const edit=async(ref,value)=>{
    await t.select(ref);await ctx.pressEnter(t.bar,String(value));
    await until(async()=>String((await t.read())[ref]?.value)===String(value),'enter '+ref);
    await t.painted();
  };
  const rightClick=async()=>{
    const point=await ctx.mousePoint(summary);
    for(const type of ['mousePressed','mouseReleased'])await call('Input.dispatchMouseEvent',{type,...point,button:'right',buttons:type==='mousePressed'?2:0,clickCount:1});
    await wait(menu(labels[0]));await frame();
    const state=await evaluate('Array.from('+ui(menu(labels[0]))+'.closest("[role=menu]").querySelectorAll("button"),n=>[n.ariaLabel,n.ariaChecked,n.querySelector("kbd")?.textContent??null])');
    assert.deepEqual(state.map(x=>x[0]),labels);
    return state;
  };
  const toggle=async i=>{
    const previous=await rightClick();
    await click(menu(labels[i]));await gone(menu(labels[i]));
    return previous;
  };
  const reopen=async ref=>{
    if(!await t.shown(field))await ctx.hit('resume XLSX editing','.document-mode[aria-label="编辑"]');
    await wait(field);await t.select(ref);
  };
  const layout=async()=>{
    const value=await evaluate('(()=>{const s='+ui(summary)+',limit='+ui(bar+' .worksheet-view-switches')+'.getBoundingClientRect(),b=s.getBoundingClientRect(),items=Array.from(s.children,i=>{const r=i.getBoundingClientRect();return [i.dataset.summary,r.x,r.right,i.scrollWidth,i.clientWidth]});return {start:b.x,end:b.right,total:b.width,view:limit.left,items,width:innerWidth}})()');
    console.log('status layout',JSON.stringify(value));return value;
  };
  return {...t,values,expect,edit,rightClick,toggle,reopen,layout};
}

export async function checkStatusValues(ctx){
  const {select,expect,prove,shot,layout,click,tool,menu,preview,roundtrip,call,grid,field,value,finish,reopen,toggle,frame}=await setup(ctx,'status-values');
  await select('C5');
  const single=await expect({sum:17.6});assert.equal(single[0][2],'17.6');
  const first=await layout();assert.ok(first.start<first.width*.35);
  await shot('status-one');
  await select('H4');await frame();await expect({});
  await select('C4:C7');
  const baseline={average:17.9,count:4,sum:71.6};
  const all=await expect(baseline);
  const wide=await layout();
  await ctx.resize(650,880);await frame();
  const narrow=await layout(),sum=narrow.items.at(-1);
  await shot('status-narrow');
  assert.ok(narrow.end<=narrow.view&&sum[1]>=narrow.start-1&&sum[2]<=narrow.end+1&&sum[4]>=sum[3]-1);
  await ctx.resize(440,720);await frame();
  const compact = await layout();
  const visible = compact.items.filter(item => item[4] > 0);
  assert.ok(visible.some(item => item[0] === 'sum'));
  assert.ok(visible.every(item => item[3] <= item[4] && item[2] <= compact.end + 1), 'show whole statistics on a narrow sheet');
  await ctx.resize(1730,940);
  await prove('U-P18',{single,blank:[],all,wide,narrow});
  await select('C5');await expect({sum:17.6});
  const point=await ctx.mousePoint(grid+' td[data-cell="J6"]');
  for(const type of ['mousePressed','mouseReleased'])await call('Input.dispatchMouseEvent',{type,...point,button:'left',modifiers:4,buttons:type==='mousePressed'?1:0,clickCount:1});
  await frame();
  // The name box displays the active cell and describes the entire selection.
  assert.equal(await value(field),'J6');
  const area=await ctx.evaluate(ctx.ui(field)+'.getAttribute("aria-description")');
  assert.equal(area,'C5,J6');
  const disjoint=await expect({average:17.6,count:1,sum:17.6});
  await shot('status-disjoint');
  await select('C5');await click(tool('行和列'));await click(menu('隐藏与取消隐藏'));await click(menu('隐藏行'));
  const hidden=async()=>!!(await preview('workbench')).workbook.sheets[0].layout.rows.find(r=>r.row===5)?.hidden;
  await roundtrip(false,true,hidden);
  await select('C4:C7');
  const filtered={average:18,count:3,sum:54};
  const after=await expect(filtered);await shot('status-hidden');
  await toggle(9);await expect(baseline);await toggle(9);await expect(filtered);
  await prove('U-P22',{area,disjoint,all,after});
  await finish(async()=>{
    assert.equal(await hidden(),true);await reopen('C4:C7');
    return {hidden:5,after:await expect(filtered)};
  });
}

export async function checkStatusGrouping(ctx){
  const {edit,select,expect,shot,toggle,rightClick,esc,prove,finish,reopen,roundtrip,read,status,layout,frame}=await setup(ctx,'status-grouping');
  await select('C4:C7');
  const defaults=await expect({average:17.9,count:4,sum:71.6});
  assert.deepEqual(defaults.map(row=>row[2]),['平均值=17.9','计数=4','求和=71.6']);
  const initial=await rightClick();
  assert.deepEqual(initial.map(x=>x[1]==='true'),[true,true,false,false,false,true,true,false,false,true]);
  await shot('status-preferences');await esc();
  await edit('J5',123456789.125);await edit('J6',2);
  await roundtrip('', '2',async()=>String((await read()).J6?.value??''));
  await select('J5');const amount=await expect({sum:123456789.125});
  assert.equal(amount[0][2],'1亿2345万6789.125');
  await select('J5:J6');
  const base={average:61728395.5625,count:2,sum:123456791.125};
  const all={average:base.average,count:2,numeric:2,minimum:2,maximum:123456789.125,sum:base.sum};
  const before=(await status()).revision;
  const chinese=await expect(base);
  assert.deepEqual(chinese.map(row=>row[2]),['平均值=6172万8395.5625','计数=2','求和=1亿2345万6791.125']);
  const previews=await toggle(2);assert.deepEqual(previews.slice(0,6).map(x=>x[2]),['6172万8395.5625','2','2','2','1亿2345万6789.125','1亿2345万6791.125']);
  await toggle(3);await toggle(4);
  const expanded=await expect(all);await shot('status-all');
  const formats=[];
  for(const [index,display] of [[7,'123,456,791.125'],[8,'1 2345 6791.125'],[8,'123456791.1'],[6,'1亿2345万6791.125']]){
    await toggle(index);
    const result=(await expect(all)).at(-1)[2];assert.equal(result,'求和='+display);
    formats.push({action:labels[index],result});await shot('grouping-'+formats.length);
  }
  await toggle(0);await toggle(1);await toggle(5);
  await expect({numeric:2,minimum:2,maximum:123456789.125});
  await toggle(1);await toggle(5);await toggle(7);
  const retained={count:2,numeric:2,minimum:2,maximum:123456789.125,sum:base.sum};
  const changed=await expect(retained);
  const last=await rightClick();
  await shot('status-choices');await esc();
  assert.deepEqual(last.map(x=>x[1]==='true'),[false,true,true,true,true,true,false,true,false,true]);
  assert.equal((await status()).revision,before);
  await ctx.resize(620,900);await frame();
  const narrow=await layout(),sum=narrow.items.at(-1);
  await shot('status-priority');
  assert.ok(narrow.end<=narrow.view&&sum[1]>=narrow.start-1&&sum[2]<=narrow.end+1&&sum[4]>=sum[3]-1);
  await ctx.resize(1730,940);await frame();
  await prove('U-P20',{defaults,initial,expanded,changed});
  await prove('U-P21',{previews,formats,last,narrow});
  await finish(async()=>{
    await reopen('J5:J6');
    const fresh=await expect(retained);assert.deepEqual(fresh,changed);
    const menu=await rightClick();assert.deepEqual(menu,last);
    await shot('status-reopened');await esc();
    return {values:fresh,preferences:menu};
  });
}

export async function checkStatusView(ctx){
  const {button,click,select,wait,expect,shot,evaluate,ui,value,until,prove,finish,reopen,esc,frame,history,grid,status,edit,roundtrip,read}=await setup(ctx,'status-view');
  const views=bar+' .worksheet-view-switches',zoom=bar+' .zoom-controls:not([hidden])';
  const level=zoom+' input[data-zoom]',slider=zoom+' .worksheet-zoom-slider',full=bar+' .worksheet-status-fullscreen';
  const percentage=async n=>until(async()=>await value(level)===n+'%'&&await value(slider)===String(n)&&
    Math.abs((await evaluate('Number('+ui(grid)+'.style.zoom)'))-n/100)<.001,'scale '+n+'%');
  await select('C4:C7');await expect({average:17.9,count:4,sum:71.6});await percentage(100);
  const targets=[summary,...['普通','页面布局','分页预览'].map(k=>views+' '+button(k)),level,zoom+' '+button('缩小'),slider,zoom+' '+button('放大'),full];
  const positions=async()=>{
    const result=[];
    for(const selector of targets){
      await wait(selector);
      result.push(await evaluate('(()=>{const n='+ui(selector)+',b=n.getBoundingClientRect();return {name:n.ariaLabel,x:b.x,end:b.right,hit:n.contains(document.elementFromPoint(b.x+b.width/2,b.y+b.height/2))}})()'));
    }
    console.log('status controls',JSON.stringify(result));
    assert.ok(result.every((r,i)=>r.hit&&(!i||r.x>=result[i-1].end-.5)));
    return result;
  };
  const before=await positions();await shot('status-order');
  for(const view of targets.slice(2,4).concat(targets[1])){
    await click(view);await wait(view+'[aria-pressed=true]');
  }
  await click(targets[5]);await percentage(90);
  await click(targets[7]);await percentage(100);
  await evaluate('(()=>{const n='+ui(slider)+';n.focus();n.value="125";n.dispatchEvent(new Event("input",{bubbles:true}));n.dispatchEvent(new Event("change",{bubbles:true}))})()');
  await percentage(125);await frame();
  await click('.office-quick-actions '+button('保存'));
  await until(async()=>{const s=await status();return s.cursor>0&&!s.dirty},'persist zoom through sheet view AST');await frame();
  await history('撤销');await percentage(100);await history('重做');await percentage(125);
  await click(full);await wait('.worksheet:fullscreen .worksheet-exit-fullscreen');await wait('.worksheet:fullscreen .worksheet-tab');
  await shot('status-fullscreen');
  await esc();await until(()=>evaluate('!document.fullscreenElement'),'leave fullscreen');
  await percentage(125);
  await edit('J9',137);await roundtrip('','137',async()=>String((await read()).J9?.value??''));
  await prove('U-P24',{before,views:['页面布局','分页预览','普通'],scales:[100,90,100,125,100,125],exit:'Escape'});
  await finish(async()=>{
    await reopen('C4:C7');await expect({average:17.9,count:4,sum:71.6});await percentage(125);
    return {zoom:125,controls:await positions()};
  });
}
