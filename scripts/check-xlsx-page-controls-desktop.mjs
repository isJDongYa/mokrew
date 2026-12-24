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
import {homeTools,homeFixtures} from './check-xlsx-home-tools-desktop.mjs';
export {homeFixtures};

const tab='.document-ribbon [data-office-tab=layout]';
const dialog='dialog.sheet-page-setup[open]';
const field=name=>dialog+' [aria-label='+JSON.stringify(name)+']';
const paper='.worksheet-print:not([hidden]) .sheet-paper-surface';
const sheet=async t=>(await t.preview('workbench')).workbook.sheets[0];
const settings=async t=>(await sheet(t)).printSettings??{};
const setup=async t=>(await settings(t)).pageSetup??{};
const inspect=async(t,css)=>t.evaluate('Array.from(document.querySelectorAll('+JSON.stringify(css)+'),b=>b.ariaLabel).filter(Boolean)');
const labels=async t=>inspect(t,'[role=menu] button');
async function prepare(ctx,name,ref='C5',fixture) {
  const t=await homeTools(ctx,name,fixture);
  await t.select(ref);
  await t.click(tab);
  const menu=async(name,item)=>{
    await t.click(t.tool(name));
    await t.click(t.menu(item));
  };
  const change=async(name,value)=>{
    const control=field(name);
    await t.wait(control);
    await ctx.valueOf(control,value);
    await t.evaluate(t.ui(control)+'.dispatchEvent(new Event("input",{bubbles:true}))');
  };
  const confirm=async()=>{
    await t.click(dialog+' '+t.button('确定'));
    await t.gone(dialog);
  };
  return {...t,choose:menu,change,confirm};
}
const quantize=a=>Math.round(Number(a)*10000)/10000;
const cm=[['上','top'],['下','bottom'],['左','left'],['右','right'],['页眉','header'],['页脚','footer']];
async function margins(t){return Promise.all(cm.map(async ([name])=>Number(await t.value(field(name+' (cm)')))))}
export async function checkPageControls(ctx){
  const t=await prepare(ctx,'page-controls');
  const {click,tool,wait,ui,evaluate,prove,esc,shot,select,choose,change,confirm,roundtrip}=t;
  const order=['打印预览','页边距','纸张方向','纸张大小','打印区域','打印缩放','主题','背景图片','水印','表格美化'];
  const ribbon=await inspect(t,'.sheet-ribbon [data-office-command]');
  console.log('Page commands',ribbon);
  for(let i=0;i<order.length;i++)assert.ok(ribbon.includes(order[i])&&(!i||ribbon.indexOf(order[i])>ribbon.indexOf(order[i-1])),order[i]);
  await shot('xlsx-page-order');await prove('U-E01',{order,ribbon});
  const before=await t.status();
  await click('.sheet-ribbon [data-office-command-id="Print preview"]');await wait(paper);await shot('xlsx-page-preview');
  await esc();await wait(t.grid+' td[data-cell="C5"].worksheet-active-cell');
  await t.frame();
  assert.equal(await evaluate(ui(t.grid)+'.contains(document.activeElement)'),true);
  assert.equal((await t.status()).revision,before.revision);
  await prove('U-E02',{active:'C5',unchanged:before.revision});
  await click(tool('纸张大小'));await wait(field('打印质量'));
  const defaults=await Promise.all(['纸张大小','打印比例 (%)','打印质量','起始页码'].map(n=>t.value(field(n))));
  assert.deepEqual(defaults,['9','100','600','']);
  assert.equal(await evaluate(ui(field('起始页码'))+'.placeholder'),'自动');
  const selected=()=>evaluate(ui(dialog+' [role=radio][aria-checked=true]')+'.ariaLabel');
  assert.equal(await selected(),'纵向');await shot('xlsx-paper-defaults');
  await prove('U-E09',{defaults,first:'自动',orientation:'纵向'});
  await click(field('页边距'));
  const initial=await margins(t);assert.deepEqual(initial,[1.91,1.91,1.78,1.78,.76,.76]);
  await shot('xlsx-margins-original');await click(field('取消'));
  await click(tool('页边距'));
  const menu=await labels(t);assert.deepEqual(menu,['常规','窄','宽','上次设置','自定义页边距…']);
  const presets=await evaluate('Array.from(document.querySelectorAll(".worksheet-margin-values"),g=>Array.from(g.children,n=>n.textContent))');
  assert.deepEqual(presets.map(p=>p.length),[6,6,6,0]);
  assert.equal(await evaluate('document.querySelectorAll(".worksheet-margin-icon").length'),4);
  await shot('xlsx-page-presets');await prove('U-E03',{menu,presets});
  const top=async()=>quantize((await settings(t)).margins?.top??.75);
  await click(t.menu('常规'));await roundtrip(.75,1,top);
  await choose('页边距','自定义页边距…');
  const normal=await margins(t);assert.deepEqual(normal,[2.54,2.54,1.91,1.91,1.27,1.27]);
  await shot('xlsx-margins-normal');await prove('U-E04',{initial,normal});
  const custom=[1.31,1.32,1.33,1.34,.51,.52];
  for(const [i,[caption]] of cm.entries())await change(caption+' (cm)',String(custom[i]));
  for(const name of ['水平居中','垂直居中'])await click(field(name));
  const geometry=await evaluate('(()=>{const box=n=>{const r=n.getBoundingClientRect();return [r.x+r.width/2,r.y+r.height/2]};return Array.from(document.querySelectorAll(".sheet-margin-layout input[type=number],.sheet-margin-layout .sheet-setup-paper"),box)})()');
  const [[,y1],[,y2],[x1],[x2],,,[x,y]]=geometry;
  assert.ok(x1<x&&x<x2&&y1<y&&y<y2);
  await shot('xlsx-margins-custom');await confirm();await roundtrip(1,quantize(1.31/2.54),top);
  const opts=(await settings(t)).options;assert.ok(opts.horizontalCentered&&opts.verticalCentered);
  await choose('页边距','窄');await roundtrip(quantize(1.31/2.54),.75,top);
  await choose('页边距','上次设置');await roundtrip(.75,quantize(1.31/2.54),top);
  await choose('页边距','自定义页边距…');assert.deepEqual(await margins(t),custom);
  await click(field('取消'));await prove('U-E06',{custom,geometry,opts});
  const orientation=async()=>(await setup(t)).orientation;
  const original=await orientation();
  await choose('纸张方向','横向');await roundtrip(original,'landscape',orientation);
  await click(tool('纸张大小'));await wait(field('纵向'));assert.equal(await selected(),'横向');
  await click(field('纵向'));assert.equal(await selected(),'纵向');
  await click(field('横向'));assert.equal(await selected(),'横向');
  await prove('U-E08',{original,selected:await selected()});
  await change('打印质量','300');await change('起始页码','7');
  await shot('xlsx-paper-numbering');
  const quality=async()=>(await setup(t)).horizontalDpi??600;
  await confirm();await roundtrip(600,300,quality);
  const applied=await setup(t);
  assert.equal(applied.verticalDpi,300);assert.equal(applied.firstPageNumber,7);assert.ok(applied.useFirstPageNumber);
  const page=await t.preview('print',{sheet:(await sheet(t)).id,page:1});
  assert.equal(page.number,7);await prove('U-E10',{quality:applied.horizontalDpi,first:page.number});
  await select('C5');
  await t.finish(async native=>{
    const {pageSetup,pageMargins,printOptions}=native;
    assert.ok(printOptions.horizontalCentered&&printOptions.verticalCentered);
    assert.deepEqual(cm.map(([,key])=>Number((pageMargins[key]*2.54).toFixed(2))),custom);
    assert.deepEqual([pageSetup.orientation,pageSetup.horizontalDpi,pageSetup.verticalDpi,pageSetup.firstPageNumber],['landscape',300,300,7]);
    return {pageSetup,pageMargins,printOptions};
  });
}
export async function checkPageAreas(ctx){
  const t=await prepare(ctx,'page-areas','H4:J6');
  const {click,tool,wait,ui,evaluate,prove,shot,choose,roundtrip,select}=t;
  const area=async()=>(await sheet(t)).printArea??'';
  const set="'Review'!$H$4:$J$6";
  await click(tool('打印区域'));
  assert.deepEqual(await labels(t),['设置打印区域','取消打印区域']);
  await shot('xlsx-page-area-menu');await click(t.menu('设置打印区域'));
  await roundtrip('',set,area);
  const edges=async()=>evaluate('Array.from(document.querySelectorAll(".worksheet-print-edge"),n=>n.parentElement.dataset.cell).sort()');
  await select('C5');
  const outline=await edges();
  assert.deepEqual(outline,['H4','H5','H6','I4','I6','J4','J5','J6']);
  await shot('xlsx-page-area');
  await choose('打印区域','取消打印区域');await roundtrip(set,'',area);assert.deepEqual(await edges(),[]);
  await t.history('撤销');await t.until(async()=>await area()===set,'Restore area');await t.painted();
  assert.deepEqual(await edges(),outline);await prove('U-E11',{area:set,outline,removed:true});
  const scale=async()=>(await setup(t)).scale??100;
  await click(tool('打印缩放'));await wait('.worksheet-scale input');
  const menu=await labels(t);
  assert.deepEqual(menu,['无缩放','将工作表调整为一页','将所有列调整为一页','将所有行调整为一页','自定义缩放…']);
  assert.equal(await t.value('.worksheet-scale input'),'100');
  await shot('xlsx-page-stepper-start');
  await click('.worksheet-scale input');await t.key('ArrowUp','ArrowUp',38);
  assert.equal(await t.value('.worksheet-scale input'),'101');
  await shot('xlsx-page-stepper');await click('.worksheet-scale button');await roundtrip(100,101,scale);
  for(const [label,w,h] of [[menu[1],1,1],[menu[2],1,0],[menu[3],0,1],[menu[0],0,0]]){
    const fit=async()=>{const data=await sheet(t); const options=data.printSettings.pageSetup;
      return data.fitToPage?[options.fitToWidth,options.fitToHeight].join(','):'0,0'};
    const before=await fit();
    await choose('打印缩放',label);await roundtrip(before,[w,h].join(','),fit);
  }
  assert.equal(await scale(),100);
  await choose('打印缩放',menu[4]);await wait(field('打印比例 (%)'));
  await t.change('打印比例 (%)','87');await t.confirm();await roundtrip(100,87,scale);
  await prove('U-E12',{menu,step:101,custom:87});
  await t.finish(async(native,ast)=>{
    assert.equal(native.pageSetup.scale,87);
    assert.equal(ast.workbook.definedNames.find(n=>n.type==='printArea').formula,set);
    assert.equal(await area(),set);
    const grid=await t.preview('print',{sheet:(await sheet(t)).id,page:1});
    assert.deepEqual(grid.rows.map(r=>r.index),[4,5,6]);
    assert.deepEqual(grid.columns.map(r=>r.index),[8,9,10]);
    return {area:set,scale:native.pageSetup.scale,rows:grid.rows,columns:grid.columns};
  });
}
const breaks=async t=>{
  const data=await settings(t);
  return ['rowBreaks','columnBreaks'].map(key=>(data[key]?.breaks??[]).filter(b=>b.manual).map(b=>b.position).join(',')).join('/');
};
export async function checkPageBreaks(ctx){
  const t=await prepare(ctx,'page-breaks');
  const {click,tool,menu,shot,prove,roundtrip,wait,ui,evaluate,select,esc}=t;
  const lines=tool('显示分页符');
  const state=()=>evaluate('['+ui(lines)+'.disabled,'+ui(lines)+'.ariaPressed]');
  assert.deepEqual(await state(),[false,'false']);
  await click(tool('分页预览'));await wait(t.grid+'[data-page-preview]');
  assert.deepEqual(await state(),[true,'true']);
  await ctx.mouseClick(lines);await ctx.mouseClick(lines);
  assert.deepEqual(await state(),[true,'true']);await shot('xlsx-page-breaks-locked');
  await click('.worksheet-view-switches button[aria-label="普通"]');await wait(t.grid+':not([data-page-preview])');
  assert.deepEqual(await state(),[false,'false']);
  await click(lines);assert.deepEqual(await state(),[false,'true']);await click(lines);
  assert.deepEqual(await state(),[false,'false']);
  await prove('U-E21',{preview:[true,'true'],normal:await state(),lockedClicks:2});
  const entries=['插入分页符','删除分页符','重置所有分页符'];
  const open=async(disabled)=>{
    await click(tool('分页符'));await wait(menu(entries[0]));
    assert.deepEqual(await labels(t),entries);
    assert.deepEqual(await evaluate('Array.from(document.querySelectorAll("[role=menu] button"),node=>node.disabled)'),disabled);
  };
  const get=()=>breaks(t);
  const change=async(i,initial,expected)=>{
    await click(menu(entries[i]));
    await roundtrip(initial,expected,get);
  };
  await open([false,true,true]);await shot('xlsx-page-break-menu');
  await change(0,'/','4/2');await select('C5');await open([false,false,false]);await change(1,'4/2','/');
  await click(t.grid+' .worksheet-row-heads [data-index="10"]');await open([false,true,true]);await change(0,'/','9/');
  await click(t.grid+' .worksheet-column-heads [data-index="5"]');await open([false,true,false]);await change(0,'9/','9/4');
  await prove('U-E22',{entries,cell:'4/2',row:'9/',column:'9/4'});
  await select('C5');await open([false,true,false]);await change(2,'9/4','/');
  await select('C5');await open([false,true,true]);await esc();
  await t.choose('分页和区域选项','插入行分页符');await roundtrip('/','4/',get);
  await click(tool('分页预览'));await wait(t.grid+' [data-break-after="4"][data-axis=row][data-break-type=manual]');
  await shot('xlsx-page-manual-line');await prove('U-E23',{entries,afterReset:'/',axisOnly:await get()});
  await t.finish(async native=>{
    assert.deepEqual(native.rowBreaks.breaks.map(item=>item.position),[4]);assert.equal(await get(),'4/');
    return {row:native.rowBreaks.breaks,column:[]};
  });
}
export async function checkPageTitles(ctx){
  const t=await prepare(ctx,'page-titles','A10');
  const {click,tool,wait,ui,evaluate,prove,shot,choose,change,confirm,roundtrip}=t;
  const opts=async()=>JSON.stringify([(await settings(t)).options?.headings===true,(await settings(t)).options?.gridLines===true]);
  await click(tool('打印行号列标'));await roundtrip('[false,false]','[true,false]',opts);
  assert.equal(await evaluate(ui(tool('打印行号列标'))+'.ariaPressed'),'true');
  assert.equal(await evaluate(ui(tool('打印网格线'))+'.ariaPressed'),'false');
  await shot('xlsx-print-headings');await prove('U-E19',{options:(await settings(t)).options});
  await click(tool('页眉和页脚'));await wait(field('页眉预设'));
  const header=async()=>(await settings(t)).headerFooter?.oddHeader?.raw??'';
  await change('页眉预设','&C&A');await change('页脚预设','&C&P / &N');
  await click(field('自定义页脚'));
  assert.equal(await evaluate('document.activeElement.ariaLabel'),'页脚 odd');
  assert.equal(await t.value(field('页眉 odd')),'&C&A');
  assert.equal(await t.value(field('页脚 odd')),'&C&P / &N');
  const band=b=>dialog+' [data-band="'+b+'"]';
  await t.until(async()=>(await t.text(band('header'))).includes('Review'),'Sheet preview');
  await t.until(async()=>(await t.text(band('footer'))).includes('1 / '),'Page preview');
  await shot('xlsx-page-bands');await confirm();await roundtrip('','&C&A',header);
  const bands=(await settings(t)).headerFooter;
  assert.equal(bands.oddFooter.raw,'&C&P / &N');await prove('U-E17',{bands});
  await t.select('A10');await choose('分页符','插入分页符');await roundtrip('/','9/',()=>breaks(t));
  await click(tool('打印标题'));await wait(field('底端标题行'));
  await change('打印区域','A3:F21');
  const dock='.sheet-setup-picker';
  for(const [caption,cell,value] of [['顶端标题行','D3','$3:$3'],['左端标题列','A7','$A:$A'],['底端标题行','D21','$21:$21']]){
    await click(field(caption)+' + button');await wait(dock);
    await click(t.grid+' td[data-cell="'+cell+'"]');await t.until(async()=>await t.value(dock+' input')===value,'Pick '+caption);
    await click(dock+' '+t.button('确定'));await wait(field(caption));
    assert.equal(await t.value(field(caption)),value);
  }
  await click(field('单色打印'));await change('打印顺序','overThenDown');await change('批注','asDisplayed');await change('错误值','dash');
  await shot('xlsx-page-titles');await confirm();
  const bottom=async()=>(await sheet(t)).printBottomTitles??'';
  const footer="'Review'!$21:$21";
  await roundtrip('',footer,bottom);
  const selected=await sheet(t);
  assert.equal(selected.printTitles,"'Review'!$3:$3,'Review'!$A:$A");
  assert.equal(selected.printArea,"'Review'!$A$3:$F$21");
  const pageSetup=await setup(t);
  assert.equal(pageSetup.blackAndWhite,true);assert.equal(pageSetup.pageOrder,'overThenDown');
  assert.equal(pageSetup.cellComments,'asDisplayed');assert.equal(pageSetup.errors,'dash');
  const pages=async()=>{
    const rows=[];
    const {count}=await t.preview('print',{sheet:selected.id,page:1});
    for(let page=1;page<=count;page++){
      const print=await t.preview('print',{sheet:selected.id,page});
      const ids=print.rows.map(r=>r.index);
      assert.equal(print.columns[0].index,1);assert.equal(ids[0],3);assert.equal(ids.at(-1),21);
      assert.equal(new Set(ids).size,ids.length);
      assert.equal(print.monochrome,true);assert.equal(print.headings,true);
      rows.push(ids);
    }
    assert.equal(rows[0].at(-2),9);assert.equal(rows.at(-1)[1],10);
    return rows;
  };
  const rows=await pages();
  const selection=await t.preview('print',{sheet:selected.id,page:1,range:'B5:C7'});
  assert.deepEqual(selection.rows.map(r=>r.index),[5,6,7]);
  await prove('U-E15',{first:selected.printTitles,last:footer,area:selected.printArea,rows,selection:[5,6,7]});
  await prove('U-E20',{pageSetup,rows});
  await t.finish(async(native,ast)=>{
    const titles=ast.workbook.definedNames.find(n=>n.name==='Print_Bottom_Titles');
    assert.equal(titles.formula,footer);assert.equal(titles.scope.sheetId,selected.id);
    assert.ok(native.pageSetup.blackAndWhite&&native.printOptions.headings&&!native.printOptions.gridLines);
    assert.deepEqual([native.pageSetup.pageOrder,native.pageSetup.cellComments,native.pageSetup.errors],['overThenDown','asDisplayed','dash']);
    assert.equal(native.headerFooter.oddHeader.raw,'&C&A');assert.equal(native.headerFooter.oddFooter.raw,'&C&P / &N');
    assert.deepEqual(await pages(),rows);
    return {titles,rows,settings:await settings(t)};
  });
}
export async function checkPageThemes(ctx){
  const t=await prepare(ctx,'page-themes');
  const {click,tool,menu,shot,prove,roundtrip,wait}=t;
  const theme=async()=>(await t.preview('workbench')).workbook.theme;
  const info=async()=>{
    const data=await theme();
    return [data.name,data.fontScheme,data.effect,data.colors?.accent1].join('/');
  };
  const initial=await info();
  await click(tool('主题'));await wait(menu('配色主题'));
  assert.deepEqual(await labels(t),['主题样式','配色主题','主题字体','主题效果']);
  await shot('xlsx-theme-menus');await click(menu('主题样式'));await click(menu('海岸'));
  await roundtrip(initial,'Coast/Georgia/Soft/#1F728A',info);
  const full=await theme();
  assert.equal(full.fonts.major.latin,'Georgia');assert.equal(full.fonts.minor.latin,'Arial');
  const choose=async(category,item,expected)=>{
    const before=await info();
    await click(tool('主题'));await click(menu(category));await click(menu(item));
    await roundtrip(before,expected,info);
  };
  await choose('主题字体','Verdana · 微软雅黑','Coast/Verdana/Soft/#1F728A');
  const fonts=await theme();assert.deepEqual(fonts.colors,full.colors);
  await choose('配色主题','暖土','Clay/Verdana/Soft/#A55337');
  const colors=await theme();assert.deepEqual(colors.fonts,fonts.fonts);
  await choose('主题效果','深色阴影','Clay/Verdana/Deep/#A55337');
  const effects=await theme();assert.deepEqual(effects.colors,colors.colors);assert.deepEqual(effects.fonts,fonts.fonts);
  await click(tool('主题'));await click(menu('配色主题'));await click(menu('自定义主题颜色'));
  const accent='.form-popover [aria-label="强调色 1"]';
  await wait(accent);assert.equal(await t.value(accent),'#a55337');await shot('xlsx-theme-custom');await t.esc();
  await prove('U-E24',{initial,full:[full.name,full.fontScheme,full.effect],fonts:fonts.fontScheme,colors:colors.colors.accent1,effects:effects.effect});
  await t.finish(async(native,ast)=>{
    const {theme}=ast.textResources;
    assert.equal(await info(),'Clay/Verdana/Deep/#A55337');
    assert.deepEqual([theme.fonts.major.latin,theme.fonts.minor.latin,theme.colors.accent1.rgb,theme.formatScheme.name],['Verdana','Tahoma','FFA55337','Deep']);
    return {name:theme.colorSchemeName,major:theme.fonts.major.latin,minor:theme.fonts.minor.latin,color:theme.colors.accent1.rgb,effect:theme.formatScheme.name};
  });
}
export async function checkPageBeauty(ctx){
  const t=await prepare(ctx,'page-beauty');
  const {click,tool,button,shot,prove,roundtrip,wait,ui,evaluate}=t;
  const pane='.sheet-beautify-pane',range=pane+' input[aria-label="美化范围"]';
  const choose=name=>click(pane+' '+button(name));
  const launch=async(name)=>{
    await click('.document-ribbon [data-office-tab='+name+']');await shot('xlsx-beauty-entry-'+name);await click(tool('表格美化'));
    await wait(pane+' .sheet-beautify-preview td');
  };
  const close=async()=>{await choose('关闭');await t.gone(pane)};
  const before=await t.status();
  await launch('layout');assert.equal(await t.value(range),'A3:F21');
  await choose('橙色');await click(range);await t.type('B3:F13');
  await launch('tools');assert.equal(await t.value(range),'B3:F13');
  await wait(pane+' '+button('橙色')+'[aria-pressed=true]');
  assert.equal(await evaluate('document.querySelectorAll(".sheet-beautify-pane").length'),1);
  await shot('xlsx-page-beauty-draft');await close();assert.equal((await t.status()).revision,before.revision);
  const paint=()=>evaluate('getComputedStyle('+ui(t.grid+' td[data-cell="B3"]')+').backgroundColor');
  const orange='rgb(194, 74, 18)',blue='rgb(18, 90, 124)';
  const original=await paint();
  const apply=async(name,palette,last,next)=>{
    await launch(name);await choose(palette);
    await choose('应用 · 深色表头');
    await t.until(async()=>/样式应用成功/u.test(await t.text(pane+' output')),'Applied '+palette);
    await shot('xlsx-beauty-'+name);await close();
    await roundtrip(last,next,paint);
  };
  await apply('layout','橙色',original,orange);await apply('tools','海蓝',orange,blue);
  await click(tab);
  const auto='自动排版并打开';
  const title=()=>evaluate('getComputedStyle('+ui(t.grid+' td[data-cell="A1"]')+').backgroundColor');
  const originalTitle=await title();
  await click(tool(auto));
  await wait(pane+' output');
  await t.until(async()=>/样式应用成功.*标题行 1/u.test(await t.text(pane+' output')),'Format associated title');
  await shot('xlsx-auto-title');await close();await roundtrip(originalTitle,blue,title);
  assert.equal((await t.read()).A1.value,'Reading review and validation');
  await prove('U-E26',{originalTitle,automaticTitle:await title(),initial:'A3:F21',draft:'B3:F13',original,orange,blue});
  await t.finish(async()=>{
    await wait(t.grid+' td[data-cell="B3"]');assert.equal(await paint(),blue);
    assert.equal(await title(),blue);return {header:await paint(),title:await title(),value:(await t.read()).B3.value};
  });
}

export const headerSpaceFixtures=['xlsx-d2-headers-20261218-102740.xlsx'];
export async function checkHeaderWhitespace(ctx){
  const t=await prepare(ctx,'header-whitespace','C5',headerSpaceFixtures[0]);
  const names=['oddHeader','oddFooter','evenHeader','evenFooter','firstHeader','firstFooter'];
  const bands=(headerFooter,changed)=>{
    assert.equal(headerFooter.differentFirst,true);
    assert.equal(headerFooter.differentOddEven,true);
    return names.map((name,i)=>{
      const {raw,xmlSpace}=headerFooter[name];
      const text='  &L'+name+['\n','\r','\r\n'][i%3]+'中文 && _x000D_ &P  ';
      assert.equal(raw,i===0&&changed?'&R  新页眉\n&& &P  ':text,name+' '+JSON.stringify(raw));
      assert.equal(xmlSpace,['preserve','default',undefined][i%3]);
      return {name,raw,xmlSpace};
    });
  };
  const view=async()=>(await settings(t)).headerFooter;
  const original=bands(await view(),false);
  await t.click(t.tool('页眉和页脚'));
  await t.wait(field('页眉 odd'));
  for(const {name,raw}of original){
    const caption=(name.endsWith('Header')?'页眉 ':'页脚 ')+name.slice(0,-6);
    assert.equal(await t.value(field(caption)),raw.replace(/\r\n?/gu,'\n'));
  }
  await t.shot('xlsx-headings-source');
  await t.change('页眉 odd','&R  新页眉\n&& &P  ');
  await t.confirm();
  await t.roundtrip(original[0].raw,'&R  新页眉\n&& &P  ',async()=>(await view()).oddHeader.raw);
  const edited=bands(await view(),true);
  await t.shot('xlsx-headings-edited');
  await t.prove('S-00',{original,edited});
  await t.finish(async native=>{
    const retained=bands(native.headerFooter,true);
    assert.deepEqual(bands(await view(),true),retained);
    await t.shot('xlsx-headings-reopened');
    return {retained};
  });
}
