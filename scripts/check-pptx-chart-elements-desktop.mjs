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
import { createHash } from 'node:crypto';
import { copyFileSync,mkdirSync,readFileSync,writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync } from 'fflate';
import { numericChartFile,stockChartFile } from './pptx-chart-numeric-source.mjs';
import { pptxGuideDesktopDriver } from './check-pptx-slide-guides-desktop.mjs';

const file='pptx-07-tables-and-charts.pptx';
export const pptxChartElementFixtures=[file];
const sha=data=>createHash('sha256').update(data).digest('hex');
const page='.document-body .slide-surface:not([hidden])[data-document-page="3"]';
const chart=page+' [data-slide-shape="5"] canvas.office-chart';
const panel='.office-slide-chart-tool[data-chart-tool="elements"]';
const tile=key=>panel+' [data-chart-choice="'+key+'"]';
const control=key=>panel+' [data-chart-options] [aria-label="'+key+'"]';

async function start(context,id) {
  const {evaluate,hit,mouseClick,project,resize,saveDocument,savedChecklistSamples,shot,ui,until,reopenSavedOffice,valueOf,passed}=context;
  const {deck,status,history,tab,tool,wait,nextFrame,cancel}=pptxGuideDesktopDriver(context);
  const read=async ()=>(await deck()).slides[2].elements.find(item=>item.type==='chart');
  const model=async ()=>(await read()).chartAppearance;
  const revision=async ()=>(await status()).revision;
  const painted=async () => {
    const rev=await revision();
    await until(()=>evaluate(ui(page)+'?.dataset.documentRevision==='+JSON.stringify(String(rev))),'paint slide revision '+rev);
    await nextFrame();
  };
  const raster=()=>evaluate(ui(chart)+'.toDataURL()').then(sha);
  const rows=[];
  const select=async selector=>{
    await wait(selector,'show chart element control '+selector);
    await evaluate(ui(selector)+'.scrollIntoView({block:"nearest"})');
    await nextFrame();
    await mouseClick(selector);
    await nextFrame();
  };
  const options=async group=>{
    await tab('图表工具');
    await tool('图表元素');
    await wait(panel,'expand chart elements');
    await evaluate('Promise.all('+ui(panel)+'.getAnimations().map(a=>a.finished)).then(()=>true)');
    await select(panel+' [data-chart-group="'+group+'"]');
    await wait(panel+' [data-chart-options="'+group+'"]','expand '+group);
  };
  await resize(1880,1130);
  await context.openOffice(file,'.document-body .slide-surface:not([hidden])');
  await hit('enter chart editor','.document-mode[aria-label="编辑"]');
  await wait('.document-mode[aria-label="只读"]:not([aria-busy])','edit the presentation');
  await hit('show two-series line chart','.office-nav [data-slide-number="3"]');
  await wait(chart,'show live line chart');
  await painted();
  const original=await read();
  const archive=unzipSync(readFileSync(join(project,file)));
  await mouseClick(chart);
  await nextFrame();
  const change=async (code,group,key,test,fields={})=>{
    const before=await model(), prior=await raster(), rev=await revision();
    await options(group);
    if (key==='more') await select(tile(key));
    if (group==='trend' || group==='errors') await valueOf(control('目标系列'),group==='errors'?'1':'0');
    for (const [caption,value] of Object.entries(fields)) {
      const target=control(caption);
      await wait(target,'set '+caption);
      if (typeof value==='boolean') {
        if (await evaluate(ui(target)+'.checked')!==value) await select(target);
      } else await valueOf(target,String(value));
    }
    if (key==='more') await shot('pptx-chart-more-'+code);
    await select(tile(key==='more'?'apply':key));
    await until(async ()=>{
      const error=await evaluate(ui(panel+' output')+'?.textContent');
      if (error) throw new Error(group+' '+key+' '+error);
      return (await revision())!==rev;
    },'apply U-N'+code+' '+group+' '+key);
    await painted();
    const after=await model();
    assert.ok(test(after),'U-N'+code+' '+JSON.stringify(after));
    const changed=await raster();
    assert.notEqual(changed,prior,'U-N'+code+' visible canvas update');
    assert.deepEqual((await read()).series,original.series);
    await shot('pptx-chart-N'+code);
    await history('撤销');
    await until(async ()=>(await status()).canRedo || JSON.stringify(await model())===JSON.stringify(before),'undo '+code);
    await painted();
    assert.deepEqual(await model(),before);
    assert.equal(await raster(),prior);
    await history('重做');
    await until(async ()=>test(await model()),'redo '+code);
    await painted();
    assert.deepEqual(await model(),after);
    assert.equal(await raster(),changed);
    rows.push({code,group,key,fields,before:prior,after:changed,revision:await revision()});
  };
  const finish=async ()=>{
    const after=await read();
    await saveDocument();
    const path=join(project,file);
    const saved=readFileSync(path);
    const parts=unzipSync(saved);
    const changed=Object.keys(parts).filter(part=>!archive[part] || !Buffer.from(archive[part]).equals(Buffer.from(parts[part])));
    assert.deepEqual(changed,[original.partPath]);
    await reopenSavedOffice(file,'.document-body .slide-surface:not([hidden])');
    const cold=await read();
    assert.deepEqual(cold.series,original.series);
    assert.deepEqual(cold.chartAppearance,after.chartAppearance);
    if (savedChecklistSamples) {
      mkdirSync(savedChecklistSamples,{recursive:true});
      copyFileSync(path,join(savedChecklistSamples,id+'.pptx'));
      writeFileSync(join(savedChecklistSamples,id+'.json'),JSON.stringify({rows,changed,sha256:sha(saved),appearance:cold.chartAppearance},null,2));
    }
    passed(...rows.map(row=>'U-N'+row.code));
  };
  return {change,finish,options,cancel,rows,revision,model};
}

export async function checkPptxChartCaptionsDesktop(context) {
  const {change,finish,options,cancel,rows,revision}=await start(context,'chartCaptions');
  const before=await revision();
  await options('axis');
  const groups=await context.evaluate('Array.from('+context.ui(panel)+'.querySelectorAll("[data-chart-group]"),node=>node.dataset.chartGroup)');
  assert.deepEqual(groups,['axis','axisTitles','title','labels','table','errors','grid','legend','lines','trend','bars']);
  await context.shot('pptx-chart-N19');
  await cancel();
  await context.until(()=>context.evaluate('!'+context.ui(panel)),'cancel chart elements');
  assert.equal(await revision(),before);
  rows.push({code:19,groups,cancelledAt:before});
  await change(20,'axis','category',a=>a.hideCategory);
  await change(21,'axis','value',a=>!a.hideValue);
  await change(22,'axis','more',a=>!a.hideCategory,{'坐标轴':'category','显示轴线、刻度与标签':true});
  await change(23,'axisTitles','category',a=>a.axisTitles.category==='坐标轴标题');
  await change(24,'axisTitles','value',a=>a.axisTitles.value==='坐标轴标题');
  await change(25,'axisTitles','more',a=>a.axisTitles.value==='Flow',{'坐标轴':'value','标题文字':'Flow'});
  await change(26,'title','none',a=>!a.titlePresent);
  await change(27,'title','top',a=>a.titlePresent && !a.titleOverlay);
  await change(28,'title','overlay',a=>a.titleOverlay);
  await change(29,'title','more',a=>a.titlePresent && !a.titleOverlay,{'标题文字':'Measured flow','覆盖绘图区':false});
  await finish();
}

export async function checkPptxChartLabelsDesktop(context) {
  const {change,finish}=await start(context,'chartLabels');
  for (const [code,key] of [[31,'ctr'],[32,'l'],[33,'r'],[34,'t'],[35,'b']]) {
    await change(code,'labels',key,a=>a.labels?.position===key && a.labels.showValue);
  }
  await change(30,'labels','none',a=>!a.labels?.showValue);
  await change(36,'labels','more',a=>a.labels?.position==='t' && a.labels.showValue && a.labels.showCategory,
    {'标签位置':'t','值':true,'类别名称':true,'分隔符':' / '});
  await change(38,'table','keys',a=>a.dataTable?.keys);
  await change(39,'table','plain',a=>a.dataTable && !a.dataTable.keys);
  await change(37,'table','none',a=>!a.dataTable);
  await change(40,'table','more',a=>a.dataTable && !a.dataTable.horizontal && !a.dataTable.keys,{'水平边框':false});
  await finish();
}

export async function checkPptxChartGridsDesktop(context) {
  const {change,finish}=await start(context,'chartGrids');
  for (const [code,key] of [[46,'majorHorizontal'],[47,'majorVertical'],[48,'minorHorizontal'],[49,'minorVertical']]) {
    await change(code,'grid',key,a=>a[key==='minorHorizontal'?'minorGridlines':key]);
  }
  await change(50,'grid','more',a=>!a.minorVertical,{'网格线':'minorVertical','显示网格线':false});
  await change(51,'legend','none',a=>!a.legend);
  for (const [code,position] of [[52,'r'],[53,'t'],[54,'l'],[55,'b']]) await change(code,'legend',position,a=>a.legend?.position===position);
  await change(56,'legend','more',a=>a.legend?.position==='tr',{'图例位置':'tr'});
  await finish();
}

export async function checkPptxChartAnalysisDesktop(context) {
  const {change,finish}=await start(context,'chartAnalysis');
  for (const [code,type] of [[42,'stdErr'],[43,'percentage'],[44,'stdDev']])
    await change(code,'errors',type,a=>!a.series[0].errors && a.series[1].errors?.type===type);
  await change(45,'errors','more',a=>a.series[1].errors?.direction==='minus',{'误差量':'fixedVal','方向':'minus','值':4});
  await change(41,'errors','none',a=>!a.series[1].errors);
  await change(58,'lines','dropLines',a=>a.dropLines);
  await change(59,'lines','hiLowLines',a=>a.hiLowLines && !a.dropLines);
  await change(57,'lines','none',a=>!a.dropLines&&!a.hiLowLines);
  for (const [code,type] of [[61,'linear'],[62,'exp'],[63,'forecast'],[64,'movingAvg']])
    await change(code,'trend',type,a=>!a.series[1].trend && (type==='forecast'?a.series[0].trend?.forward===2:a.series[0].trend?.type===type));
  await change(65,'trend','more',a=>a.series[0].trend?.forward===1 && a.series[0].trend.equation,
    {'类型':'linear','向前预测期数':1,'显示公式':true});
  await change(60,'trend','none',a=>!a.series[0].trend);
  await change(67,'bars','show',a=>a.barGap===150);
  await change(66,'bars','none',a=>a.barGap===undefined);
  await change(68,'bars','more',a=>a.barGap===50,{'间隙宽度（%）':50});
  await finish();
}

export async function checkPptxChartSelectionDesktop(context) {
  const {call,evaluate,hit,mouseClick,project,resize,saveDocument,savedChecklistSamples,shot,ui,until,reopenSavedOffice,valueOf,passed}=context;
  const {deck,status,history,tab,tool,wait,nextFrame,mouse}=pptxGuideDesktopDriver(context);
  const slide=page.replace('"3"','"2"');
  const shape=slide+' [data-slide-shape="5"]';
  const canvas=shape+' canvas.office-chart';
  const read=async ()=>(await deck()).slides[1].elements.find(item=>item.type==='chart');
  const model=async ()=>(await read()).chartAppearance;
  const selection=()=>evaluate(ui(shape)+'.dataset.slideChartTarget');
  const ribbon='.document-ribbon:not([hidden]) ';
  const select=key=>ribbon+' select[aria-label="'+key+'"]';
  const verify=async (condition,description)=>{
    await until(async ()=>condition(await read()),description);
    const rev=(await status()).revision;
    await until(()=>evaluate(ui(slide)+'?.dataset.documentRevision==='+JSON.stringify(String(rev))),'paint '+description);
    await nextFrame();
  };
  const raster=()=>evaluate(ui(canvas)+'.toDataURL()').then(sha);
  const rows=[];
  const activate=async (x,y,right=false)=>{
    const point=await evaluate('(()=>{const b='+ui(canvas)+'.getBoundingClientRect(); return {x:b.x+b.width*'+x+'/640,y:b.y+b.height*'+y+'/320}})()');
    for (const type of ['mousePressed','mouseReleased']) {
      if (right) await call('Input.dispatchMouseEvent',{type,...point,button:'right',clickCount:1,buttons:type==='mousePressed'?2:0});
      else await mouse(type,point);
    }
    await nextFrame();
  };
  const setColor=async color=>{
    const form='.form-popover form';
    await wait(form+' input[type=color]','open fill editor');
    await evaluate(ui(form+' input[type=color]')+'.value='+JSON.stringify(color)+';'+ui(form)+'.requestSubmit()');
    await context.waitForForm();
  };
  const apply=async (label,run,test)=>{
    const before=await model(),prior=await raster();
    await run();
    await verify(test,label);
    const after=await model(),next=await raster();
    const series=(await read()).series;
    assert.deepEqual(series,original.series);
    await history('撤销');
    await verify(item=>JSON.stringify(item.chartAppearance)===JSON.stringify(before),'undo '+label);
    assert.equal(await raster(),prior);
    await history('重做');
    await verify(test,'redo '+label);
    assert.equal(await raster(),next);
    assert.deepEqual(await model(),after);
    rows.push({label,prior,next,selection:await selection()});
  };
  await resize(1880,1130);
  await context.openOffice(file,'.document-body .slide-surface:not([hidden])');
  await hit('enter chart editor','.document-mode[aria-label="编辑"]');
  await wait('.document-mode[aria-label="只读"]:not([aria-busy])','edit the presentation');
  await hit('show two-series column chart','.office-nav [data-slide-number="2"]');
  await wait(canvas,'find the chart canvas');
  await verify(item=>!!item,'initial chart');
  const archive=unzipSync(readFileSync(join(project,file)));
  const original=await read();
  await activate(8,12);
  assert.equal(await selection(),'area:::');
  await tab('图表工具');
  for (const name of ['图表元素','图表样式','图表筛选']) await wait(ribbon+'button[aria-label="'+name+'"]:not(:disabled)','offer '+name);
  await apply('chart area fill',async()=>{await tool('设置所选内容格式');await setColor('#e4ebfb')},c=>c.chartAppearance.areaColor==='#E4EBFB');
  await activate(236,165);
  assert.equal(await selection(),'plot:::');
  await shot('pptx-chart-N01');
  const item=caption=>'[role=menuitem][aria-label="'+caption+'"]';
  await apply('plot fill',async()=>{
    await activate(236,165,true);
    await wait(item('设置绘图区格式'),'show plot context menu');
    await shot('pptx-chart-N03');
    await mouseClick(item('设置绘图区格式'));
    await setColor('#badcee');
  },c=>c.chartAppearance.plotColor==='#BADCEE' && c.chartAppearance.areaColor==='#E4EBFB');
  await apply('reset plot only',async()=>{
    await activate(236,165,true);
    await wait(item('重设以匹配样式')+':not(:disabled)','reset active plot');
    await mouseClick(item('重设以匹配样式'));
  },c=>!c.chartAppearance.plotColor && c.chartAppearance.areaColor==='#E4EBFB');
  await tab('图表工具');
  const picker=select('当前图表元素');
  const entries=await evaluate('Array.from('+ui(picker)+'.options,node=>[node.value,node.text])');
  assert.ok(entries.some(([key,name])=>key==='series::1:' && name.includes('Prior period')));
  await valueOf(picker,'series::1:');
  await until(async ()=>await selection()==='series::1:','activate the second series');
  await shot('pptx-chart-N02');
  await apply('series fill',async()=>{await tool('设置所选内容格式');await setColor('#6c3580')},c=>c.chartAppearance.series[1].fillColor==='#6C3580');
  await apply('compact',()=>tool('紧凑绘图区'),c=>c.chartAppearance.layout?.width===.65);
  await shot('pptx-chart-N04');
  await apply('automatic',()=>tool('自动布局'),c=>!c.chartAppearance.layout);
  for (const [name,value] of [['实色',10],['渐变',26],['单色',11],['单色渐变',27]]) {
    await apply(name,()=>tool(name),c=>c.chartAppearance.style===value);
    assert.equal((await model()).series[1].fillColor,'#6C3580');
  }
  await shot('pptx-chart-N05');
  await apply('line',()=>valueOf(select('图表类型'),'line'),c=>c.chartType==='line');
  await shot('pptx-chart-N06');
  const after=await read();
  await saveDocument();
  const path=join(project,file), saved=readFileSync(path);
  const parts=unzipSync(saved);
  const changed=Object.keys(parts).filter(part=>!archive[part] || !Buffer.from(archive[part]).equals(Buffer.from(parts[part])));
  assert.deepEqual(changed,[original.partPath]);
  await reopenSavedOffice(file,'.document-body .slide-surface:not([hidden])');
  const cold=await read();
  assert.deepEqual(cold.series,original.series);
  assert.deepEqual(cold.chartAppearance,after.chartAppearance);
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples,{recursive:true});
    copyFileSync(path,join(savedChecklistSamples,'chartSelection.pptx'));
    writeFileSync(join(savedChecklistSamples,'chartSelection.json'),JSON.stringify({entries,rows,changed,sha256:sha(saved),appearance:cold.chartAppearance},null,2));
  }
  passed('U-N01','U-N03','U-N04','U-N05','U-N06');
}

export async function checkPptxChartSourceMenuDesktop(context) {
  const {evaluate,hit,mouseClick,project,resize,saveDocument,savedChecklistSamples,shot,ui,until,reopenSavedOffice,valueOf,passed}=context;
  const {deck,status,history,tab,tool,wait,nextFrame}=pptxGuideDesktopDriver(context);
  const slide=page.replace('"3"','"2"');
  const shape=slide+' [data-slide-shape="5"]';
  const read=async ()=>(await deck()).slides[1].elements.find(item=>item.type==='chart');
  const menu='.office-chart-source-menu';
  const editor='.office-slide-chart-editor';
  const current='.document-ribbon:not([hidden]) select[aria-label="当前图表元素"]';
  const button=name=>menu+' button[aria-label="'+name+'"]:not(:disabled)';
  const input=(scope,name)=>scope+' input[aria-label="'+name+'"]';
  const select=async (index,key)=>{
    await tool('选择数据');
    await wait(menu+' select','open source selection');
    await valueOf(menu+' select',String(index));
    await nextFrame();
    if (key) await mouseClick(button(key));
  };
  const painted=async ()=>{
    const rev=(await status()).revision;
    await until(()=>evaluate(ui(slide)+'?.dataset.documentRevision==='+JSON.stringify(String(rev))),'paint '+rev);
    await nextFrame();
  };
  const rows=[];
  const check=async (label,run,expected)=>{
    const previous=(await read()).series;
    await run();
    await until(async ()=>expected((await read()).series),label);
    await painted();
    const after=(await read()).series;
    await history('撤销');
    await until(async ()=>JSON.stringify((await read()).series)===JSON.stringify(previous),'undo '+label);
    await painted();
    await history('重做');
    await until(async ()=>expected((await read()).series),'redo '+label);
    await painted();
    assert.deepEqual((await read()).series,after);
    rows.push({label,series:after.map(({name,index,categories,values,valueFormula})=>({name,index,categories,values,valueFormula}))});
  };
  const entries=async count=>{
    const available=await evaluate('Array.from('+ui(current)+'.options,o=>o.value).filter(key=>key.startsWith("series::"))');
    assert.equal(available.length,count);
    return available;
  };
  await resize(1880,1130);
  await context.openOffice(file,'.document-body .slide-surface:not([hidden])');
  await hit('enter chart editor','.document-mode[aria-label="编辑"]');
  await wait('.document-mode[aria-label="只读"]:not([aria-busy])','edit the presentation');
  await hit('show two-series column chart','.office-nav [data-slide-number="2"]');
  await wait(shape+' canvas.office-chart','show column chart');
  await painted();
  await mouseClick(shape+' canvas.office-chart');
  await nextFrame();
  await tab('图表工具');
  const original=await read();
  const rev=(await status()).revision;
  const archive=unzipSync(readFileSync(join(project,file)));
  await entries(2);
  await select(0);
  await valueOf(input(menu,'数值区域'),"'Chart Data'!$B$2:$B$3");
  await evaluate(ui(input(menu,'数值区域'))+'.dispatchEvent(new Event("input",{bubbles:true}))');
  await until(()=>evaluate(ui(menu+' button[aria-label="应用数值区域"]')+'.disabled'),'reject range with different count');
  await shot('pptx-chart-N08-invalid-range');
  await mouseClick(button('关闭'));
  assert.equal((await status()).revision,rev);
  await tool('编辑图表数据');
  await wait(editor,'edit a chart data table');
  await valueOf(input(editor,'系列 1 · 数值 · 1'),'49');
  await mouseClick(editor+' button[aria-label="取消"]');
  await until(()=>evaluate('!'+ui(editor)),'cancel local chart edit');
  assert.deepEqual((await read()).series,original.series);
  assert.equal((await status()).revision,rev);
  await check('update workbook cell, category and name',async()=>{
    await tool('编辑图表数据');
    await wait(editor,'edit chart data after cancelling');
    await valueOf(input(editor,'系列 1 · 数值 · 1'),'49');
    await valueOf(input(editor,'系列 1 · 类目 · 1'),'North gate');
    await valueOf(input(editor,'系列 1 · 名称'),'Current');
    await shot('pptx-chart-N07');
    await mouseClick(editor+' button[type=submit]');
  },s=>s[0].values[0]===49 && s[0].name==='Current' && s[1].categories[0]==='North gate');
  await check('series earlier',()=>select(1,'上移系列'),s=>s[0].name==='Prior period');
  await check('series later',()=>select(1,'下移系列'),s=>s[0].name==='Current');
  await check('series in rows',()=>select(0,'切换行列'),s=>s.length===3 && s[0].name==='North gate' && s[0].values[0]===49);
  await entries(3);
  await shot('pptx-chart-N08-transposed');
  await check('series in columns',()=>select(0,'切换行列'),s=>s.length===2&&s[0].name==='Current');
  await entries(2);
  await check('remove last series',()=>select(1,'删除系列'),s=>s.length===1);
  await entries(1);
  await check('restore second series via source range',async()=>{
    await tool('新增数据系列');
    const form='.form-popover form';
    await wait(form+' input','add series');
    await valueOf(input(form,'名称单元格（含工作表名）'),original.series[1].nameFormula);
    await valueOf(input(form,'数值区域（含工作表名）'),original.series[1].valueFormula);
    await mouseClick(form+' button[type=submit]');
  },s=>s.length===2 && s[1].name==='Prior period');
  await entries(2);
  await valueOf(current,'series::1:');
  await until(()=>evaluate(ui(shape)+'.dataset.slideChartTarget==="series::1:"'),'activate new second series');
  assert.ok(await evaluate(ui(shape+' .office-slide-chart-selection')+'.children.length>0'));
  await shot('pptx-chart-N02-restored');
  const after=await read();
  await saveDocument();
  const path=join(project,file), saved=readFileSync(path);
  const parts=unzipSync(saved);
  const changed=Object.keys(parts).filter(part=>!archive[part] || !Buffer.from(archive[part]).equals(Buffer.from(parts[part])));
  const workbook=original.sourceWorkbook.partPath;
  assert.deepEqual(changed.sort(),[original.partPath,workbook].sort());
  const sheet=unzipSync(parts[workbook]);
  const cell=Buffer.from(sheet['xl/worksheets/sheet1.xml']).toString();
  assert.match(cell,/<(?:\w+:)?c\b[^>]*\br="B2"[^>]*>[\s\S]*?<(?:\w+:)?v>49<\//u);
  await reopenSavedOffice(file,'.document-body .slide-surface:not([hidden])');
  const cold=await read();
  assert.deepEqual(cold.series,after.series);
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples,{recursive:true});
    copyFileSync(path,join(savedChecklistSamples,'chartSourceMenu.pptx'));
    writeFileSync(join(savedChecklistSamples,'chartSourceMenu.json'),JSON.stringify({rows,changed,sha256:sha(saved),sheet:sha(cell)},null,2));
  }
  passed('U-N02','U-N07','U-N08');
}

export const pptxChartXYFixtures=[numericChartFile];
export const pptxChartStockFixtures=[stockChartFile];

const typeNumbers={bar:'09',horizontal:10,line:11,radar:12,stock:13,area:14,combo:15,pie:16,scatter:17,bubble:18};
const typeId=type=>'U-N'+typeNumbers[type];
const family=chart=>chart.plots?.length===2?'combo':chart.direction==='bar'?'horizontal':chart.chartType;
async function chartTypeChecks(context,run,source,types) {
  const {evaluate,hit,mouseClick,project,resize,saveDocument,savedChecklistSamples,shot,ui,until,reopenSavedOffice,passed,valueOf}=context;
  const {deck,status,history,tab,tool,wait,nextFrame}=pptxGuideDesktopDriver(context);
  const slide=page.replace('"3"','"2"');
  const canvas=slide+' [data-slide-shape="5"] canvas.office-chart';
  const menu='.office-slide-chart-types';
  const choice=key=>menu+' [data-chart-family="'+key+'"]';
  const read=async ()=>(await deck()).slides[1].elements.find(item=>item.type==='chart');
  const painted=async ()=>{
    const rev=(await status()).revision;
    await until(()=>evaluate(ui(slide)+'?.dataset.documentRevision==='+JSON.stringify(String(rev))),'paint '+rev);
    await nextFrame();
  };
  const raster=()=>evaluate(ui(canvas)+'.toDataURL()').then(sha);
  const shown=async key=>{
    await until(async()=>family(await read())===key,'see '+key+' AST');
    await painted();
    return await raster();
  };
  const open=async current=>{
    await tab('图表工具');
    await tool('更改图表类型');
    await wait(choice('bar'),'show chart type menu');
    await nextFrame();
    const entries=await evaluate('Array.from('+ui(menu)+'.querySelectorAll("[data-chart-family]"),control=>({'+
      'key:control.dataset.chartFamily,label:control.getAttribute("aria-label"),disabled:control.disabled,'+
      'reason:control.getAttribute("aria-description"),current:control.getAttribute("aria-pressed")==="true",'+
      'preview:control.querySelector("canvas")?.toDataURL()}))');
    assert.deepEqual(entries.map(row=>row.key),Object.keys(typeNumbers));
    assert.deepEqual(entries.filter(row=>row.current).map(row=>row.key),[current]);
    for (const row of entries) {
      if (row.disabled && !row.current) {
        assert.ok(row.reason);
        assert.ok(!row.preview);
      } else {
        assert.ok(row.preview && row.preview.length>1600);
        row.preview=sha(row.preview);
      }
    }
    return entries;
  };
  await resize(1920,1150);
  const path=join(project,source),input=readFileSync(path),archive=unzipSync(input);
  await context.openOffice(source,'.document-body .slide-surface:not([hidden])');
  await hit('enter chart editor','.document-mode[aria-label="编辑"]');
  await wait('.document-mode[aria-label="只读"]:not([aria-busy])','edit the presentation');
  await hit('show column chart','.office-nav [data-slide-number="2"]');
  await wait(canvas,'show column chart');
  await painted();
  await mouseClick(canvas);
  await nextFrame();
  if (types.includes('pie')) {
    await tab('图表工具');
    await tool('选择数据');
    await wait('.office-chart-source-menu select','remove a series to enable pie chart');
    await valueOf('.office-chart-source-menu select','1');
    await mouseClick('.office-chart-source-menu button[aria-label="删除系列"]');
    await until(async()=>(await read()).series.length===1,'single series');
    await painted();
  }
  const original=await read(),prior=await raster(),rows=[];
  const rev=(await status()).revision;
  const menuState=await open('bar');
  await shot('pptx-'+run+'-overview');
  if (source===file && types.includes('combo')) {
    assert.deepEqual(menuState.filter(row=>row.disabled && !row.current).map(row=>row.key),['stock','pie','scatter','bubble']);
    for (const row of menuState.filter(row=>row.disabled)) await mouseClick(choice(row.key));
    assert.equal((await status()).revision,rev);
  }
  let active='bar';
  for (const [index,type] of types.entries()) {
    const choices=index===0?menuState:await open(active);
    const row=choices.find(row=>row.key===type);
    assert.ok(!row.disabled,row.label+' '+row.reason);
    const previous=await raster(),before=active;
    await mouseClick(choice(type));
    const after=await shown(type);
    assert.notEqual(previous,after,type+' updates the canvas');
    assert.equal(after,row.preview,type+' canvas matches the preview');
    const model=await read();
    if (type==='combo') assert.deepEqual(model.plots.flatMap(plot=>plot.series),original.series);
    else if (type==='bubble') {
      assert.deepEqual(model.series[0].values,original.series[0].values);
      assert.deepEqual(model.series[0].bubbleSizes,original.series[1].values);
    } else assert.deepEqual(model.series.map(s=>s.values),original.series.map(s=>s.values));
    if (type==='scatter'||type==='bubble') assert.deepEqual(model.series[0].xValues,[45101,45102,45103]);
    await shot('pptx-chart-'+typeId(type));
    await history('撤销');
    assert.equal(await shown(before),previous);
    await history('重做');
    assert.equal(await shown(type),after);
    rows.push({code:typeId(type),type,before,previous,after});
    active=type;
    if (index<types.length-1 && types[index+1]!=='bar' && type!=='bar') {
      await history('撤销');
      assert.equal(await shown('bar'),prior);
      active='bar';
    }
    if (type==='bar') assert.equal(after,prior);
  }
  const final=await read();
  await saveDocument();
  const saved=readFileSync(path), parts=unzipSync(saved);
  const changed=Object.keys(parts).filter(part=>!archive[part] || !Buffer.from(archive[part]).equals(Buffer.from(parts[part])));
  assert.deepEqual(changed,[original.partPath]);
  await reopenSavedOffice(source,'.document-body .slide-surface:not([hidden])');
  const cold=await read();
  for (const key of ['chartType','series','plots','direction','axes','plotOptions','seriesPaints']) assert.deepEqual(cold[key],final[key],key);
  await hit('enter the reopened chart editor','.document-mode[aria-label="编辑"]');
  await wait('.document-mode[aria-label="只读"]:not([aria-busy])','edit the saved presentation');
  await hit('return to the edited chart','.office-nav [data-slide-number="2"]');
  await wait(canvas,'show chart after reopening');
  assert.equal(await shown(active),rows.at(-1).after,active+' retains its painted result on reopen');
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples,{recursive:true});
    copyFileSync(path,join(savedChecklistSamples,run+'.pptx'));
    writeFileSync(join(savedChecklistSamples,run+'.json'),JSON.stringify({source,input:sha(input),menuState,rows,changed,sha256:sha(saved)},null,2));
  }
  passed(...types.map(typeId));
}

export const checkPptxChartTypeMenuDesktop=context=>chartTypeChecks(context,'chartTypeMenu',file,['line','bar','horizontal','radar','area','combo']);
export const checkPptxChartTypeXYDesktop=context=>chartTypeChecks(context,'chartTypeXY',numericChartFile,['scatter','bubble']);
export const checkPptxChartTypeStockDesktop=context=>chartTypeChecks(context,'chartTypeStock',stockChartFile,['stock']);
export const checkPptxChartTypePieDesktop=context=>chartTypeChecks(context,'chartTypePie',file,['pie']);
