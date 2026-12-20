import assert from 'node:assert/strict';
import {createHash} from 'node:crypto';
import {readFileSync} from 'node:fs';
import {join} from 'node:path';
import {unzipSync,strFromU8} from 'fflate';
import {session,book} from './check-docx-shape-drawing-desktop.mjs';
import {chartFixtures} from './check-docx-chart-desktop.mjs';

export {book,chartFixtures};
const ribbon='.document-ribbon:not([hidden]) ';
const form='.form-popover form ';
const preview=form+'.word-chart-preview img';
const field=label=>form+'[aria-label="'+label+'"]';
const data='每行填写一组分类与数值，用制表符分隔';
const numbers='数据值（每行一个）';
const series=(source,name)=>ribbon+'[role=group][aria-label="'+(source?'数据来源':'编辑数据')+'"] button[aria-label="'+name+'"]';
const image=id=>'.document-body .office-page [data-word-chart="'+id+'"] img';
const revised="'Review Data'!$D$2:$D$4";

function checkWorkbook(c,name,item){
  const parts=unzipSync(readFileSync(join(c.project,name)));
  const sheet=strFromU8(unzipSync(parts[item.workbook])['xl/worksheets/sheet1.xml']);
  const xml=strFromU8(parts[item.chart]);
  assert.ok(xml.includes('<c:'+item.type+'Chart'));
  const cells={};
  for(const match of sheet.matchAll(/<(?:x:)?c [^>]*r="([A-Z]+\d+)"[^>]*>[\s\S]*?<\/(?:x:)?c>/gu)){
    const value=match[0].match(/<(?:x:)?v>([\d.-]+)<\//u);
    if(value)cells[match[1]]=Number(value[1]);
  }
  const cached=Array.from(xml.matchAll(/<c:val>([\s\S]*?)<\/c:val>/gu),m=>m[1]);
  assert.equal(cached.length,item.series.length);
  for(const [i,s] of item.series.entries()){
    const column=s.valueFormula.match(/!\$([A-Z]+)\$2:\$\1\$4$/u)[1];
    assert.ok(cached[i].includes(s.valueFormula));
    assert.deepEqual(Array.from(cached[i].matchAll(/<c:v>([\d.-]+)<\/c:v>/gu),m=>Number(m[1])),s.values);
    assert.deepEqual([2,3,4].map(row=>cells[column+row]),s.values);
  }
  if(name===chartFixtures[0])assert.deepEqual([cells.B2,cells.B3,cells.B4],[42,39,52]);
  return cells;
}

async function open(c,key,name){
  const {d,t,note,draw,list,wait,history}=await session(c,key,name);
  const state=async()=>(await Promise.all((await list()).map(draw))).filter(o=>o.chart).map(({id,objectPartPath,chart})=>({
    id,chart:objectPartPath,workbook:chart.workbook.partPath,title:chart.title,type:chart.plots[0].type,series:chart.plots[0].series,
  }));
  const pixels=async selector=>{
    await c.until(()=>d.node(selector,'n?.complete&&n.naturalWidth>=640&&n.getBoundingClientRect().height>30'),'paint chart '+selector);
    return createHash('sha256').update(await d.node(selector,'n.src')).digest('hex');
  };
  const select=async item=>{
    const chart=image(item.id),tab=ribbon+'[role=tab][aria-label="图表设计"]';
    await d.observe(chart);await d.node(chart,'n.scrollIntoView({block:"center",behavior:"instant"})');await d.idle();
    if(!await d.node(tab,'n?.ariaSelected==="true"'))await d.click(chart);
    await d.observe(tab);
    if(!await d.node(tab,'n.ariaSelected==="true"'))await d.click(tab);
  };
  const cancel=async(tag,run)=>{
    const before=await state(),depth=(await d.status()).cursor;
    await run();await c.shot(key+'-'+tag);
    await d.press('Escape','Escape',27);await d.idle();
    await c.until(()=>d.node('.form-popover,[role=menu]','!n'),'dismiss chart');
    await wait(depth);assert.deepEqual(await state(),before);note(tag,{before,depth});
  };
  const change=async(tag,trigger,control=form+'button[type=submit]')=>{
    const before=await state(),depth=(await d.status()).cursor;
    const shown=await trigger();
    await c.shot(key+'-draft-'+tag);await d.click(control);await wait(depth+1);await d.idle();
    const after=await state();assert.notDeepEqual(after,before);
    const [item]=after;
    const painted=await pixels(image(item.id));note(tag,{before,after,shown,painted});
    if(shown)assert.equal(painted,shown);
    await c.shot(key+'-'+tag);
    await history('撤销',depth);assert.deepEqual(await state(),before);
    await history('重做',depth+1);assert.deepEqual(await state(),after);
    assert.equal(await pixels(image(item.id)),painted);
    return item;
  };
  const values=async(item,rows)=>{
    await select(item);
    await d.click(series(false,item.series[0].name));
    assert.equal(await d.node(field(numbers),'n.value'),item.series[0].values.join('\n'));
    const old=await pixels(preview);assert.equal(old,await pixels(image(item.id)));
    await d.change(field(numbers),rows.join('\n'));
    const next=await pixels(preview);assert.notEqual(old,next);return next;
  };
  const reopen=async item=>{
    const painted=await pixels(image(item.id));
    await t.pages('before-save');await t.reopen();
    const cells=checkWorkbook(c,name,item);
    const restored=await state();assert.deepEqual(restored,[item]);
    await d.click('button.document-mode[aria-label="编辑"]');
    await select(item);assert.equal(await pixels(image(item.id)),painted);
    await t.pages('after-reopen');
    await d.click(series(true,item.series[0].name));
    const source=await d.node(field('工作表区域'),'n.value');assert.equal(source,item.series[0].valueFormula);
    note('reopened',{restored,painted,source,cells});await c.shot(key+'-source');
    await d.press('Escape','Escape',27);
    await d.click(series(false,item.series[0].name));
    assert.equal(await d.node(field(numbers),'n.value'),item.series[0].values.join('\n'));
    assert.equal(await pixels(preview),painted);await c.shot(key+'-reopened');
    await d.press('Escape','Escape',27);c.passed(key);
  };
  return {d,state,note,pixels,select,cancel,change,values,reopen};
}

export async function chartTypes(c){
  const {d,state,note,pixels,cancel,change,values,reopen}=await open(c,'chartTypes',book[0]);
  assert.deepEqual(await state(),[]);
  const add=async()=>{
    const tab=ribbon+'[data-office-tab=insert]';
    if(!await d.node(tab,'n.ariaSelected==="true"'))await d.click(tab);
    await d.tool('插入图表');
    assert.equal(await d.node(field('类型'),'n.value'),'bar');
    assert.equal(await d.node(field(data),'n.value'),'分类 A\t12\n分类 B\t18\n分类 C\t15');
  };
  await cancel('cancel-insert',async()=>{
    await add();
    const images={};
    for(const type of ['bar','line','pie']){
      await d.change(field('类型'),type);images[type]=await pixels(preview);
      await c.shot('chart-gallery-'+type);
    }
    assert.equal(new Set(Object.values(images)).size,3);note('choices',{images});
    await d.change(field(data),'异常\tNaN');assert.ok(await d.node(preview,'!n'));
  });
  const pie=await change('create-pie',async()=>{
    await add();await d.change(field('类型'),'pie');return pixels(preview);
  });
  assert.equal(pie.type,'pie');assert.deepEqual(pie.series[0].values,[12,18,15]);
  const edited=await change('pie-values',()=>values(pie,[21,10,18]));
  assert.deepEqual(edited.series[0].values,[21,10,18]);await reopen(edited);
}

export async function chartDesign(c){
  const {d,state,pixels,select,cancel,change,values,reopen}=await open(c,'chartDesign',chartFixtures[0]);
  const [initial]=await state();
  const title=async text=>{
    await select(initial);await d.tool('图表标题');
    assert.equal(await d.node(field('标题'),'n.value'),initial.title);
    await d.change(field('标题'),text);
    const shown=await pixels(preview);assert.notEqual(shown,await pixels(image(initial.id)));return shown;
  };
  await cancel('cancel-title',()=>title('取消标题'));
  const titled=await change('title',()=>title('Pressure check'));assert.equal(titled.title,'Pressure check');
  const line='[role=menuitem][aria-label="折线图"]';
  const choose=async()=>{
    await select(titled);await d.tool('更改图表类型');
    const next=await pixels(line+' img');assert.notEqual(next,await pixels(image(titled.id)));return next;
  };
  await cancel('cancel-type',choose);
  const converted=await change('line',choose,line);assert.equal(converted.type,'line');
  const source=async()=>{
    await select(converted);await d.click(series(true,'Measured'));
    assert.equal(await d.node(field('工作表区域'),'n.value'),"'Review Data'!$B$2:$B$4");
    await d.change(field('工作表区域'),revised);
  };
  await cancel('cancel-source',source);
  const linked=await change('source-range',source);
  assert.equal(linked.series[0].valueFormula,revised);assert.deepEqual(linked.series[0].values,[46,47,58]);
  await cancel('cancel-edit',()=>values(linked,[61,62,63]));
  const final=await change('numbers',()=>values(linked,[51,49,55]));
  assert.deepEqual(final.series[0].values,[51,49,55]);assert.deepEqual(final.series[1].values,[35,35,35]);
  await reopen(final);
}
