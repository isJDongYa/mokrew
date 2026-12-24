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
import {readFileSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {pathToFileURL} from 'node:url';
import {createHash} from 'node:crypto';
import {sortFilterFixture as ledger} from './check-xlsx-sort-and-filters.mjs';

const review='xlsx-04-tables-validation-review.xlsx';
export const xlsxSortControlsFixtures=[review,ledger];
const grid='.worksheet-grid:not([hidden])';
const cell=ref=>grid+' td[data-cell="'+ref+'"]';
const bar='.worksheet-formula-editing > .worksheet-formula-input';
const name='.worksheet-formula-editing > input:first-child';
const ribbon='.document-ribbon:not([hidden]) ';
const named=n=>'[aria-label="'+n+'"]';
const tool=n=>ribbon+'button'+named(n);
const item=n=>'[role=menuitem]'+named(n);
const dialog='dialog.sheet-sort-main[open] ', warning='dialog.sheet-sort-warning[open] ';
const level=n=>dialog+'li.sheet-sort-level:nth-child('+n+') ';
const key=(n,field='排序列')=>level(n)+'select'+named(field);
const digest=b=>createHash('sha256').update(b).digest('hex');

export async function checkXlsxSortControls({project,tree,activeDocument,host,ui,evaluate,until,openOffice,
  resize,toggleMax,gridValue,mouseClick,pressEnter,valueOf,shot,saveDocument,savedChecklistSamples}) {
  const {createXlsxDocumentSession:open}=await import(pathToFileURL(join(tree,
    'node_modules/@mokrew/growth.document.xlsx/dist/engine/xlsxRuntime/session.js')));
  const bytes=f=>readFileSync(join(project,f));
  const record={originals:xlsxSortControlsFixtures.map(f=>[f,digest(bytes(f))]),actions:[],saves:[],scopes:[]};
  const persist=()=>{if(savedChecklistSamples)writeFileSync(join(savedChecklistSamples,'sort-controls.json'),JSON.stringify(record,null,2)+'\n')};
  const status=async()=>host.runtime.dispatch('document.status',{id:await activeDocument()});
  const visible=s=>evaluate('Boolean('+ui(s)+'?.getClientRects().length)');
  const wait=s=>until(()=>visible(s),s);
  const frames=()=>evaluate('new Promise(resolve=>requestAnimationFrame(()=>requestAnimationFrame(()=>resolve(true))))');
  const tap=async s=>{await wait(s);await mouseClick(s)};
  const read=(s,k='value')=>evaluate(ui(s)+'?.'+k);
  const change=async(label,invoke,delta=1)=>{
    const before=await status();
    await invoke();
    const after=await until(async()=>{const state=await status();return state.revision!==before.revision&&state},label);
    assert.equal(after.cursor-before.cursor,delta,label);
    await until(()=>evaluate(ui(grid)+'?.dataset.documentRevision==='+JSON.stringify(String(after.revision))),'paint '+label);
    await frames();
    const point=await read(grid+' td.worksheet-active-cell','dataset.cell');
    const address=await read(name);
    record.actions.push({label,point,address,revision:after.revision});
    persist();
    console.log(label,point,address);
  };
  const opening=async filename=>{
    await openOffice(filename,grid);
    if(!await visible(bar))await tap('.document-mode[aria-label="编辑"]');
    await wait(bar);
    await tap(ribbon+'[data-office-tab="data"]');
    await wait(tool('排序选项'));
  };
  const menu=async label=>{
    await tap(tool('排序选项'));
    await wait(item(label));
    const items=await evaluate('[...document.querySelectorAll("[role=menuitem]")].filter(t=>t.getClientRects().length).map(t=>t.ariaLabel)');
    assert.deepEqual(items,['升序','降序','自定义排序']);
    await tap(item(label));
  };
  const custom=()=>menu('自定义排序');
  const confirm=()=>tap(dialog+'button[type=submit]');
  const close=()=>tap(dialog+'button'+named('取消'));
  const undo=()=>change('撤销',()=>tap('.office-quick-actions button[aria-label="撤销"]:not(:disabled)'),-1);
  const choose=async ref=>{await tap(cell(ref));await wait(cell(ref)+'.worksheet-active-cell');await frames()};
  const save=async (file,tag,part,range,keys)=>{
    await saveDocument();
    // Reopen Review with the grid projection for UI range queries.
    const data=bytes(file),doc=open(file,data,{preview:file===review});
    try{
      const sheet=doc.ast().worksheets.get('workbook:sheet:'+part);
      if(file===review){
        const scope=(range,cell)=>doc.readWorkbookView({view:'selection-sort',sheet:'workbook:sheet:1',
          ranges:[range],cell,sortDialog:true});
        for(const [range,cell] of [['C1:C1048576','C1'],['A1:F1048576','A1'],['C2:C9','C2'],['C5:G8','C5']]){
          assert.equal(scope(range,cell).blocked,'table-boundary');
        }
        const inside=scope('C5:C12','C5');
        assert.equal(inside.range,'A3:F21');
        assert.equal(inside.expanded,undefined);
        assert.equal(inside.hasHeader,true);
        assert.equal(inside.saved.reference,'A4:F21');
      }
      const state=file===review?sheet.tables[0].sortState:sheet.sortState;
      assert.equal(state.reference,range);
      assert.deepEqual(state.conditions.map(c=>[c.reference,c.descending]),keys);
      const hidden=sheet.rows.filter(row=>row.hidden).map(row=>row.index);
      assert.deepEqual(hidden,part===2?[5]:[]);
      record.saves.push({tag,sha256:digest(data),range,keys,hidden});
      if(savedChecklistSamples)writeFileSync(join(savedChecklistSamples,tag+'.xlsx'),data);
      persist();
    }finally{doc.close()}
  };

  await resize(1728,1000);
  await opening(review);
  await choose('C5');
  const before=(await status()).revision;
  const col='.worksheet-column-heads [data-axis="column"][data-index="3"]';
  await tap(col);
  await wait(tool('排序选项')+':disabled');
  await wait(tool('排序')+':disabled');
  await shot('sort-table-column');
  async function checkRange(ref) {
    const first = ref.split(':')[0];
    await wait(cell(first)+'.worksheet-active-cell');
    assert.equal(await read(name), first);
    assert.equal(await evaluate(ui(name)+'.getAttribute("aria-description")'), ref);
  }
  for(const ref of ['A1:F1048576','C2:C9','C5:G8']){
    await pressEnter(name,ref);
    await frames();
    await wait(tool('排序选项')+':disabled');
    await checkRange(ref);
    await shot('sort-table-'+ref.split(':')[0]);
  }
  await pressEnter(name,'C5:C12');
  await wait(tool('排序选项')+':enabled');
  await custom();
  await wait(key(1));
  await wait(cell('A3')+'[aria-selected=true]');
  await wait(cell('F21')+'[aria-selected=true]');
  await shot('sort-table-inside');
  await close();
  await wait(cell('A3')+':not([aria-selected])');
  await checkRange('C5:C12');
  assert.equal((await status()).revision,before);
  await choose('C5');
  await custom();
  await wait(key(1));
  const header=dialog+'input'+named('数据包含标题');
  assert.ok(await read(header,'checked')&&await read(header,'disabled'));
  assert.equal(await read(key(1)),'');
  assert.deepEqual(await evaluate('[...'+ui(key(1))+'.options].map(o=>o.text)'),['','Record','Station','Reading','Status','Severity','Remarks']);
  assert.ok(await evaluate('(()=>{const d='+ui(dialog.trim())+';return d.scrollWidth<=d.clientWidth+1})()'));
  await shot('sort-empty');
  await valueOf(key(1),'4');
  const action=s=>tap(dialog+'button'+named(s));
  await action('复制条件');
  assert.equal(await read(key(2)),'4');
  await confirm();
  assert.match(await read(dialog+'.sheet-sort-error','textContent'),/重复/u);
  await shot('sort-duplicate');
  assert.equal((await status()).revision,before);
  await valueOf(key(2),'3');
  await valueOf(key(2,'顺序'),'descending');
  await action('添加条件');
  assert.equal(await read(key(3)),'');
  await shot('sort-add');
  await action('删除条件');
  assert.ok(!await visible(key(3)));
  await action('上移一级');
  assert.equal(await read(key(1)),'3');
  assert.equal(await read(key(1,'顺序')),'descending');
  await shot('sort-up');
  await action('下移一级');
  assert.equal(await read(key(1)),'4');
  assert.equal(await read(key(2,'顺序')),'descending');
  await action('选项');
  await wait('.sheet-sort-preferences[open]');
  await shot('sort-options');
  await tap('.sheet-sort-preferences button'+named('取消'));
  await shot('sort-levels');
  await change('Status ascending, Reading descending',confirm);
  await gridValue('Review','C4','27.2');
  await gridValue('Review','D16','Reviewed');
  assert.equal(await read(name),'C5');
  assert.deepEqual(await evaluate('Array.from({length:18},(_,i)=>'+ui(grid)+'.querySelector("td[data-cell=A"+(4+i)+"]").textContent.trim())'),
    [18,17,15,14,12,11,9,8,6,5,3,2,16,13,10,7,4,1].map(id=>'RV-'+id));
  await shot('sort-levels-applied');
  await save(review,'srlevelsout',1,'A4:F21',[['D4:D21',false],['C4:C21',true]]);
  await custom();
  await wait(key(2));
  assert.equal(await read(key(1)),'4');
  assert.equal(await read(key(2)),'3');
  assert.equal(await read(key(2,'顺序')),'descending');
  await shot('sort-levels-again');
  await close();
  await undo();
  await gridValue('Review','C4','17');
  await choose('C5');
  await change('显示箭头',()=>tap(tool('自动筛选')));
  const arrow=cell('C3')+' .worksheet-filter-button';
  await wait(arrow);
  await change('数据页降序',()=>menu('降序'));
  assert.equal(await read(name),'C5');
  await wait(arrow+'[data-sorted=descending]');
  await gridValue('Review','C4','27.2');
  await shot('sort-direct');
  await undo();
  assert.equal(await read(name),'ReviewRecords');
  await wait(cell('C5')+'.worksheet-active-cell');
  await shot('sort-direct-undo');
  await change('整表降序',()=>menu('降序'));
  assert.equal(await read(name),'ReviewRecords');
  await gridValue('Review','C4','27.2');
  await shot('sort-whole');
  await undo();
  await choose('C5');
  const head=async label=>{await tap(arrow);await tap('.worksheet-filter-values button'+named(label))};
  await change('表头降序',()=>head('降序'));
  await gridValue('Review','C4','27.2');
  assert.equal(await read(name),'C5');
  await wait(arrow+'[data-sorted=descending]');
  await shot('sort-head');
  await change('表头升序',()=>head('升序'));
  await gridValue('Review','C4','17');
  await wait(arrow+'[data-sorted=ascending]');
  await undo();
  await undo();
  assert.equal(await read(name),'C5');
  await shot('sort-head-undo');
  await choose('C5');
  await custom();
  await wait(key(1));
  await valueOf(key(1),'3');
  await valueOf(key(1,'排序依据'),'cellColor');
  const palette=key(1,'颜色或图标');
  await wait(palette);
  await until(()=>evaluate('!!'+ui(palette+' option[value="#F9D4BC"]')),'Reading conditional fill');
  await valueOf(palette,'#F9D4BC');
  await shot('sort-color');
  await change('按单元格颜色',confirm);
  await gridValue('Review','C4','24.2');
  await gridValue('Review','C10','17');
  await undo();
  await choose('C5');
  await custom();
  await wait(key(1));
  await valueOf(key(1),'4');
  await valueOf(key(1,'顺序'),'list');
  const list=level(1)+'.sheet-sort-order input';
  await wait(list);
  const setList=items=>evaluate('(()=>{const e='+ui(list)+';e.value='+JSON.stringify(items)+';e.dispatchEvent(new Event("input",{bubbles:true}))})()');
  await setList('Reviewed,Reviewed');
  await confirm();
  assert.match(await read(dialog+'.sheet-sort-error','textContent'),/不重复/u);
  await setList('Reviewed,Pending');
  const preferences='.sheet-sort-preferences[open] ';
  await action('选项');
  await tap(preferences+'input'+named('区分大小写'));
  await tap(preferences+'input'+named('笔画排序'));
  await tap(preferences+'button[type=submit]');
  await change('自定义序列',confirm);
  await gridValue('Review','C5','18.8');
  await gridValue('Review','C10','17.6');
  await custom();
  await wait(list);
  assert.equal(await read(list),'Reviewed,Pending');
  await shot('sort-list');
  await action('选项');
  await wait(preferences+'input'+named('笔画排序'));
  for(const label of ['笔画排序','区分大小写'])assert.equal(await read(preferences+'input'+named(label),'checked'),true);
  await shot('sort-stroke');
  await tap(preferences+'button'+named('取消'));
  await close();
  await undo();
  await gridValue('Review','C5','17.6');
  await toggleMax(false);

  await opening(ledger);
  const submitWarning=warning+'button[type=submit]';
  const warn=async (short,expanded)=>{
    await tap(col);
    await custom();
    await wait(submitWarning);
    assert.equal(await read(warning+'input[name=scope]:checked'),expanded);
    assert.equal(await read(warning+'input[name=scope]:not(:checked)'),short);
    record.scopes.push([short,expanded]);
  };
  for(const [tab,part,total] of [['Priority ledger',1,8],['Saved rules',2,5]]){
    const original=(await status()).revision;
    await gridValue(tab,'A1');
    await warn('C1:C'+total,'A1:E'+total);
    await shot('sort-warning-'+part);
    await tap(warning+'button'+named('取消'));
    assert.equal((await status()).revision,original);
    for(const only of [false,true]){
      await warn('C1:C'+total,'A1:E'+total);
      if(only)await tap(warning+'input[name=scope]:not(:checked)');
      await tap(submitWarning);
      await wait(key(1));
      assert.equal(await read(header,'checked'),false);
      assert.equal(await read(key(1)),only?'3':'');
      await wait(cell('C1')+'[aria-selected=true]');
      assert.equal(await read(cell('A1'),'ariaSelected'),only?null:'true');
      assert.equal(await read(cell('C9'),'ariaSelected'),null);
      await shot('sort-'+part+(only?'-only':'-expand'));
      if(!only)await valueOf(key(1),'3');
      const tag=part===1?(only?'srlonlybook':'srlexpandedbook'):(only?'sr89t':'srfexpbook');
      await change(tag,confirm);
      const range=(only?'C1:C':'A1:E')+total;
      await gridValue(tab,'C1',part===1?'Load':'90');
      await gridValue(tab,'A1',only?(part===1?'Outbound priority ledger':'Saved native inspection rules'):(part===1?'Region':'45992'));
      if(part===1){
        await gridValue(tab,'C2','Log-A');
        await gridValue(tab,'C3','Log-C');
        await gridValue(tab,'E4',only?'External notes 4':'External notes 8');
      }
      await shot('sort-'+tag);
      await save(ledger,tag,part,range,[['C1:C'+total,false]]);
      await undo();
      await gridValue(tab,'C3',part===1?'Load':'Status icon');
    }
  }
  await resize(1280,900);
}
