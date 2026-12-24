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
import {createHash} from 'node:crypto';
import {readFileSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {pathToFileURL} from 'node:url';

const review='readings-filter-panel.xlsx',dates='dates-filter-panel.xlsx';
export const xlsxFilterPanelFixtures=[
  {source:'xlsx-04-tables-validation-review.xlsx',name:review},
  {source:'xlsx-08-date-system-value-types.xlsx',name:dates}
];
const sha=b=>createHash('sha256').update(b).digest('hex');
const grid='.worksheet-grid:not([hidden])';
const cell=ref=>grid+' td[data-cell="'+ref+'"]';
const trigger=letter=>cell(letter+'3')+' button.worksheet-filter-button';
const panel='.worksheet-filter-values';
const custom='.worksheet-filter-dialog';
const named=label=>'[aria-label='+JSON.stringify(label)+']';
const tool=label=>panel+' button'+named(label);
const field=name=>custom+' '+named(name);
const choice=title=>panel+' .worksheet-filter-choice[title='+JSON.stringify(title)+'] input';
const search=panel+' input[type=search]';
const all=panel+' .worksheet-filter-all input';

export async function checkXlsxFilterPanel({project,tree,openOffice,reopenSavedOffice,saveDocument,host,activeDocument,ui,
  evaluate,pressEnter,gridValue,mouseClick,until,valueOf,shot:capture,resize,savedChecklistSamples,toggleMax}){
  const shot=async label=>{
    await evaluate('Promise.all([...document.querySelectorAll(".popup-enter")].flatMap(el=>el.getAnimations()).map(a=>a.finished.catch(()=>{})))');
    await capture(label);
  };
  const {createXlsxDocumentSession:open}=await import(pathToFileURL(join(tree,
    'node_modules/@mokrew/growth.document.xlsx/dist/engine/xlsxRuntime/session.js')));
  const report={sources:[],actions:[],views:[],saved:[]};
  const persist=()=>{if(savedChecklistSamples)writeFileSync(join(savedChecklistSamples,'filter-panel.json'),JSON.stringify(report,null,2)+'\n')};
  // Supply actual header controls on both disposable copies. Everything
  // from opening the menu through save/undo goes through the desktop.
  for(const {name,source} of xlsxFilterPanelFixtures){
    const file=join(project,name),bytes=readFileSync(file),doc=open(name,bytes);
    try{
      const sheet=[...doc.ast().worksheets.values()][0],sheetId=sheet.id;
      doc.apply(name===review?{kind:'sheet.updateTable',sheetId,tableId:sheet.tables[0].id,autoFilter:true}:
        {kind:'sheet.setAutoFilter',sheetId,filter:{reference:'A3:B9',columns:[]}});
      if(name===dates){
        doc.apply({kind:'sheet.setRange',sheet:sheetId,startCell:'B4',values:[[44440],[44457],[44472],[44512],[null],[44805]]});
        doc.apply({kind:'sheet.setRangeStyle',sheetId,range:'B4:B9',style:{numberFormat:'yyyy-mm-dd'}});
      }
      const copy=doc.serialize();
      writeFileSync(file,copy);
      report.sources.push({source,name,input:sha(bytes),prepared:sha(copy)});
    }finally{doc.close()}
  }
  let name=review;
  const status=async()=>host.runtime.dispatch('document.status',{id:await activeDocument()});
  const visible=target=>evaluate('Boolean('+ui(target)+'?.getClientRects().length)');
  const wait=selector=>until(()=>visible(selector),selector);
  const tap=async selector=>{await wait(selector);await mouseClick(selector)};
  const edit=async()=>{
    if(!await visible('.worksheet-formula-editing'))await tap('.document-mode[aria-label="编辑"]');
    await wait('.worksheet-formula-editing');
  };
  const change=async(label,run,step=1)=>{
    const before=await status();
    await run();
    const after=await until(async()=>{const next=await status();return next.revision!==before.revision&&next},label);
    assert.equal(after.cursor-before.cursor,step,label);
    await until(()=>evaluate(ui(grid)+'?.dataset.documentRevision==='+JSON.stringify(String(after.revision))),label+' repainted');
    report.actions.push({name,label,cursor:after.cursor,revision:after.revision});
    persist();
  };
  const undo=()=>change('Undo',()=>tap('.office-quick-actions button[aria-label="撤销"]:not(:disabled)'),-1);
  const list=()=>evaluate('[...'+ui(panel)+' .querySelectorAll(".worksheet-filter-choices label")].map(row=>'+
    '[row.title,Number(row.querySelector(".worksheet-filter-count").textContent),row.querySelector("input").checked])');
  const total=()=>evaluate(ui(panel+' .worksheet-filter-all')+'.textContent');
  const show=async letter=>{
    await tap(trigger(letter));
    await wait(search+':not(:disabled)');
    assert.equal(await evaluate(ui(trigger(letter))+'.getAttribute("aria-expanded")'),'true');
    for(const target of [panel,panel+' .worksheet-filter-values-body',panel+' .worksheet-filter-choices']){
      assert.ok(await evaluate('(()=>{const e='+ui(target)+';return e.scrollWidth<=e.clientWidth+1})()'),target+' overflow');
    }
  };
  const type=async value=>evaluate('(()=>{const e='+ui(search)+';e.value='+JSON.stringify(value)+
    ';e.dispatchEvent(new Event("input",{bubbles:true}))})()');
  const close=async()=>{await tap(tool('取消'));await until(async()=>!await visible(panel),'canceled')};
  const action=label=>change(label,()=>tap(tool(label)));
  const clear=async letter=>{await show(letter);await action('清除筛选')};
  const menu=async (letter,kind,caption)=>{
    await show(letter);
    await tap(tool(kind+'筛选'));
    await wait('[role=menuitem]'+named(caption));
  };
  const item=caption=>tap('[role=menuitem]'+named(caption));
  const submit=label=>change(label,()=>tap(custom+' button[type=submit]'));
  const visibleRows=async(count,tag,ids)=>{
    const expected=name===review?18:6;
    await wait('.worksheet-filter-summary:not([hidden])[data-total="'+expected+'"][data-visible="'+count+'"]');
    const rows=await evaluate('[...'+ui(grid)+'.querySelectorAll("td[data-column=\\"1\\"]")].map(e=>'+
      '[Number(e.dataset.row),e.textContent.trim()]).filter(([r])=>r>=4&&r<='+String(expected+3)+').sort(([a],[b])=>a-b)');
    assert.equal(rows.length,count,tag);
    if(ids)assert.deepEqual(rows.map(r=>r[1]),ids,tag);
    report.views.push({name,tag,rows});
    persist();
  };
  const save=async (label,count,check)=>{
    await saveDocument();
    const bytes=readFileSync(join(project,name)),doc=open(name,bytes);
    try{
      const sheet=[...doc.ast().worksheets.values()][0];
      const filter=name===review?sheet.tables[0].filter:sheet.autoFilter;
      const criteria=filter.columns.map(({columnId,criteria})=>({columnId,criteria}));
      const hidden=sheet.rows.filter(r=>r.hidden).map(r=>r.index);
      assert.equal((name===review?18:6)-hidden.length,count);
      check(criteria);
      report.saved.push({name,label,criteria,hidden,sha256:sha(bytes)});
      if(savedChecklistSamples)writeFileSync(join(savedChecklistSamples,label+'.xlsx'),bytes);
      persist();
    }finally{doc.close()}
  };
  await resize(1590,980);
  await openOffice(review,grid);
  await edit();
  await tap(cell('C5'));
  const before=await status();
  await show('C');
  const readings=await list();
  report.readings=readings;
  assert.deepEqual(readings,Array.from({length:18},(_,i)=>[String((170+6*i)/10),1,true]));
  assert.match(await total(),/18/u);
  await shot('panel-values');
  await type('17 27.2');
  assert.deepEqual((await list()).map(x=>x[0]),['17','17.6','27.2']);
  await tap(all);
  await type('');
  assert.equal((await list()).filter(c=>c[2]).length,15);
  await tap(tool('反选'));
  assert.equal((await list()).filter(c=>c[2]).length,3);
  await tap(tool('筛选整数'));
  assert.deepEqual((await list()).filter(row=>row[2]).map(row=>row[0]),['17','20','23','26']);
  await tap(tool('仅选 17'));
  assert.equal((await list()).filter(row=>row[2]).length,1);
  await close();
  assert.equal((await status()).revision,before.revision);
  await show('C');
  await type('17 27.2');
  await shot('panel-search');
  await action('确定');
  await visibleRows(3,'search only',['RV-1','RV-2','RV-18']);
  await show('C');
  await type('20.6');
  await tap(panel+' .worksheet-filter-add input');
  await action('确定');
  await visibleRows(4,'extend search',['RV-1','RV-2','RV-7','RV-18']);
  await shot('panel-search-union');
  await clear('C');
  await menu('C','数字','介于');
  await shot('panel-numbers');
  await item('介于');
  await wait(custom);
  assert.ok(await evaluate(ui(custom)+'?.textContent.includes("Reading")'));
  await valueOf(field('第一个值'),'19.4');
  await valueOf(field('第二个值'),'24.2');
  await shot('panel-between');
  await submit('19.4–24.2');
  await visibleRows(9,'between',Array.from({length:9},(_,i)=>'RV-'+(i+5)));
  await wait(trigger('C')+'[data-filtered=true]');
  await shot('panel-between-result');
  await save('between',9,columns=>assert.deepEqual(columns[0].criteria.conditions,[
    {operator:'greaterThanOrEqual',value:'19.4'},{operator:'lessThanOrEqual',value:'24.2'}]));
  await clear('C');
  await visibleRows(18,'clear inclusive bounds');
  await tap(cell('C9'));
  await wait(cell('C9')+'.worksheet-active-cell');
  await change('C9 = 26',()=>pressEnter('.worksheet-formula-editing > .worksheet-formula-input','26'));
  await show('C');
  await action('降序');
  await gridValue('Review','C4','27.2');
  await show('C');
  await action('升序');
  await gridValue('Review','C4','17');
  await show('C');
  assert.equal((await list()).find(c=>c[0]==='26')[1],2);
  await tap(tool('计数 ↓'));
  assert.deepEqual((await list())[0].slice(0,2),['26',2]);
  await close();
  await menu('C','数字','前十项…');
  await item('前十项…');
  await wait(field('排名数量'));
  await valueOf(field('排名数量'),'3');
  await shot('panel-top-three');
  await submit('top 3');
  await visibleRows(4,'tie at 26',['RV-6','RV-16','RV-17','RV-18']);
  await shot('panel-tie');
  await save('three-with-tie',4,c=>assert.deepEqual(c[0].criteria,{kind:'top10',top:true,percent:false,value:3,filterValue:26}));
  await clear('C');


  const fill=tool('填充色 #F9D4BC');
  const font=tool('字体色 #7B3500');
  await show('C');
  await tap(tool('按颜色'));
  await wait(fill);
  await wait(font);
  await wait(tool('填充色 #FFFFFF'));
  await wait(tool('字体色 #18354B'));
  const original=(await status()).revision;
  await tap(fill);
  await wait(fill+'[aria-pressed=true]');
  await shot('panel-color-draft');
  await close();
  assert.equal((await status()).revision,original);
  await show('C');
  await tap(tool('颜色排序'));
  await shot('panel-color-sort');
  await action('填充色 #F9D4BC');
  await gridValue('Review','C4','24.2');
  await shot('panel-color-first');
  await undo();
  await gridValue('Review','C4','17');
  await show('C');
  await tap(tool('按颜色'));
  await tap(fill);
  await action('确定');
  await visibleRows(7,'orange fill',['RV-13','RV-14','RV-15','RV-6','RV-16','RV-17','RV-18']);
  await shot('panel-fill');
  await save('conditional-fill',7,columns=>assert.equal(columns[0].criteria.cellColor,true));
  await clear('C');
  await show('C');
  await tap(tool('按颜色'));
  await tap(font);
  await action('确定');
  await visibleRows(7,'orange font');
  await clear('C');
  await menu('C','数字','高于平均值');
  await change('Above average',()=>item('高于平均值'));
  await visibleRows(9,'above average');
  await show('D');
  assert.deepEqual(await list(),[['Pending',7,true],['Reviewed',2,true]]);
  assert.match(await total(),/9/u);
  await shot('panel-status');
  await tap(choice('Reviewed'));
  await action('确定');
  await visibleRows(7,'Pending and above average',['RV-11','RV-12','RV-14','RV-15','RV-6','RV-17','RV-18']);
  await shot('panel-two-columns');
  await save('two-columns',7,([number,text])=>{
    assert.equal(number.criteria.type,'aboveAverage');
    assert.ok(Math.abs(number.criteria.value-22.433333333333334)<1e-10);
    assert.deepEqual(text.criteria.values,['Pending']);
  });
  await reopenSavedOffice(review,grid);
  await edit();
  await tap(cell('C13'));
  await visibleRows(7,'reopened');
  await clear('C');
  await visibleRows(12,'only Pending');
  await wait(trigger('D')+'[data-filtered=true]');
  await wait(trigger('C')+'[data-filtered=false]');
  await shot('panel-one-column');
  await clear('D');
  await menu('B','文本','包含');
  await shot('panel-text-menu');
  await item('包含');
  await wait(field('第一个值'));
  await valueOf(field('第一个值'),'Pier');
  await valueOf(field('第二个条件'),'ends');
  await valueOf(field('第二个值'),'Bay');
  await tap(custom+' .worksheet-filter-join label:nth-child(2) input');
  await shot('panel-text-or');
  await submit('contains Pier or ends with Bay');
  await visibleRows(12,'text OR');
  await save('two-text-rules',12,([column])=>{
    assert.equal(column.criteria.and,false);
    assert.deepEqual(column.criteria.conditions.map(c=>c.value),['*Pier*','*Bay']);
  });
  await toggleMax(false);

  name=dates;
  await openOffice(name,grid);
  await edit();
  await tap(cell('B4'));
  await show('B');
  await tap(all);
  await tap(choice('空白'));
  await action('确定');
  await visibleRows(1,'blank',['Empty']);
  await shot('panel-blanks');
  await clear('B');
  await menu('B','日期','介于');
  await shot('panel-date-menu');
  await item('介于');
  await wait(field('第一个值'));
  await valueOf(field('第一个值'),'2025-09-01');
  await valueOf(field('第二个值'),'2025-09-30');
  await shot('panel-date-interval');
  await submit('1904 date interval');
  await visibleRows(2,'1904 dates',['Date','Text']);
  await shot('panel-date-filtered');
  await save('dates-1904',2,([column])=>assert.deepEqual(column.criteria.conditions.map(c=>c.value),['44439','44468']));
  await reopenSavedOffice(name,grid);
  await gridValue('Values','B4','2025-09-02');
  assert.equal(await visible(cell('B6')),false);
  await edit();
  await tap(cell('B4'));
  await clear('B');
  await show('B');
  await tap(tool('展开 2025'));
  await tap(tool('展开 2025-09'));
  await wait(panel+' [data-group="2025-09-19"]');
  await shot('panel-date-tree');
  await change('September only',()=>tap(tool('仅筛选此项 2025-09')));
  await visibleRows(2,'month grouping',['Date','Text']);
  await shot('panel-months');
  await save('date-group-1904',2,([column])=>assert.deepEqual(column.criteria.dateGroups,[{year:2025,month:9,grouping:'month'}]));
  await resize(1280,900);
  console.log('XLSX filter panel',report.actions.length,'actions,',report.views.length,'row checks,',report.saved.length,'files');
}
