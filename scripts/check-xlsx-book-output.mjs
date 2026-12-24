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
import {test} from 'node:test';
import { createEmptyXlsxDocumentSession as blank, createXlsxDocumentSession as open } from './xlsx-session.mjs';
import { installed } from './document-check.mjs';

const { worksheetPlan, outputPlan, outputPaths, writeOutput } = await installed('growth.document.xlsx/dist/ui/sheet-book-output.js');
const { availableWorksheetName, reserveWorksheetName } = await installed('xlsx-shared/dist/worksheet-name.js');

test('worksheet collisions preserve Unicode characters and the current batch reserves each name once', () => {
  const caption = 'A'.repeat(26) + '𠮷Report';
  const truncated = 'A'.repeat(26) + '𠮷Repo';
  const names = new Set([truncated.toLowerCase()]);
  const copy = 'A'.repeat(26) + '𠮷 (2)';
  assert.equal(availableWorksheetName(caption, names), copy);
  assert.equal(names.size, 1);
  assert.equal(reserveWorksheetName(caption, names, 'Sheet'), copy);
  assert.equal(reserveWorksheetName(caption, names, 'Sheet'), copy.replace('(2)', '(3)'));
  assert.equal(reserveWorksheetName('Sales/West', names, 'Query', 'query'), 'Sales_West');
  assert.equal(reserveWorksheetName('sales:west', names, 'Query', 'query'), 'sales_west_2');
  assert.equal(reserveWorksheetName(" '' ", names, 'Query'), 'Query');
});

const sheet='workbook:sheet:1',zh=s=>s,options={preview:false};
function source(id,names,width,height){
  const native=blank(id+'.xlsx',options);
  native.apply({kind:'workbook.renameSheet',sheetId:sheet,name:names[0]});
  for(const name of names.slice(1))native.apply({kind:'workbook.addSheet',name});
  for(const [idx,tab] of native.ast().workbook.sheets.entries()){
    const values=Array.from({length:height},(_,r)=>Array.from({length:width},(_,c)=>r===0?'H'+c:idx*100+r+c));
    native.apply({kind:'sheet.setRange',sheet:tab.id,startCell:'A1',values});
    native.apply({kind:'sheet.setRangeStyle',sheetId:tab.id,range:'B2',style:{numberFormat:'0.0000'}});
    if(height>=15)native.apply({kind:'sheet.setCell',sheet:tab.id,cell:'C15',value:14,formula:{kind:'normal',text:'SUM(B2:B5)'}});
  }
  return {id,revision:1,native,name:id+'.xlsx',sheets:native.ast().workbook.sheets.map(s=>({id:s.id,name:s.name,usedCell:{row:height,column:width}}))};
}
const selected=books=>books.flatMap(book=>book.sheets.map(sheet=>({book,sheet})));
const at=(book,name)=>[...book.ast().worksheets.values()].find(s=>s.name===name);
const cell=(tab,ref)=>tab.cells.find(c=>c.reference===ref);
async function run(job,verify){
  const out=blank(job.file,options),sources=new Map(job.parts.map(p=>[p.book.id,p.book.native]));
  const originals=[...sources.values()].map(s=>s.serialize());
  const read=async(id,r)=>(id==='target'?out:sources.get(id)).readWorkbookView(r);
  const target={id:'target',first:sheet,sheets:async()=>out.ast().workbook.sheets,send:async commands=>{
    const changes=commands.map(c=>{
      if(c.kind!=='workbook.copyWorksheetFrom')return c;
      const peers=commands.filter(p=>p.sourceId===c.sourceId&&p.sheetId!==c.sheetId).map(p=>({sheet:p.sheetId,name:p.name}));
      const transfer=sources.get(c.sourceId).readWorkbookView({view:'sheet-copy-package',sheet:c.sheetId,peers});
      return {kind:'workbook.importWorksheet',transfer,position:c.position,name:c.name,state:c.state};
    });
    out.apply(changes.length===1?changes[0]:{kind:'document.batch',commands:changes});
  },save:async()=>{
    for(const mode of ['full','incremental']){
      const after=open(job.file,out.compile({mode}).bytes,options);
      try{verify(after)}finally{after.close()}
    }
  }};
  try{
    await writeOutput(job,target,read,async b=>assert.equal(b.revision,1),zh);
    assert.deepEqual([...sources.values()].map(s=>s.serialize()),originals);
  }finally{out.close()}
}
test('V010 V014 V015 native copies, duplicate titles, formula preservation, report and file conflicts',async()=>{
  const books=['One','Two'].map(id=>source(id,['Cases','Zinc','Alpha'],3,15));
  try{
    const rows=selected(books);
    const split=outputPlan('split',rows.slice(0,2),1,'',zh);
    assert.deepEqual(split.map(j=>j.file),['Cases.xlsx','Zinc.xlsx']);
    assert.throws(()=>outputPaths(split,{path:'/demo',separator:'/',entries:[{name:'CASES.xlsx'}]},zh));
    assert.deepEqual(outputPaths(split,{path:'/demo',separator:'/',entries:[]},zh),['/demo/Cases.xlsx','/demo/Zinc.xlsx']);
    for(const job of split)await run(job,b=>{
      assert.equal(b.ast().workbook.sheets.length,1);
      assert.equal(cell(at(b,job.parts[0].name),'C15').formula.text,'SUM(B2:B5)');
    });
    const combine=outputPlan('combine',[rows[0],...rows.slice(3)],1,'Output',zh)[0];
    await run(combine,b=>{
      assert.deepEqual(b.ast().workbook.sheets.map(s=>s.name),['合并报告','Cases','Cases (2)','Zinc','Alpha']);
      assert.equal(at(b,'合并报告').hyperlinks.length,4);
      for(const name of ['Cases','Cases (2)'])assert.equal(cell(at(b,name),'C15').formula.text,'SUM(B2:B5)');
    });
    const regroup=outputPlan('regroup',rows,1,'',zh);
    assert.deepEqual(regroup.map(j=>j.file),['Cases.xlsx','Zinc.xlsx','Alpha.xlsx']);
    for(const job of regroup)await run(job,b=>{
      assert.deepEqual(b.ast().workbook.sheets.map(s=>s.name),['One','Two']);
      for(const name of ['One','Two'])assert.equal(cell(at(b,name),'C15').formula.text,'SUM(B2:B5)');
    });
  }finally{books.forEach(b=>b.native.close())}
});
test('V011 two linked result ranges, start row 1 and 2, values and number format',async()=>{
  const b=source('Stations',['North Pier','Outer Bay'],6,9);
  try{
    for(const start of [1,2]){
      const job=outputPlan('append',selected([b]),start,'Result',zh)[0];
      const expected=start===1?['B1:G9','B10:G18']:['B1:G8','B9:G16'];
      assert.deepEqual(job.parts.map(p=>p.range),expected);
      await run(job,out=>{
        assert.deepEqual(at(out,'合并报告').hyperlinks.map(h=>h.location),expected.map(r=>"'总表'!"+r));
        const result=at(out,'总表');
        assert.equal(cell(result,'C'+(start===1?11:9)).content.value,102);
        const style=out.readWorkbookView({view:'foreign-clipboard',sheet:result.id,range:'C'+(start===1?2:1)}).content.cells[0].style;
        assert.equal(style.numberFormat,'0.0000');
      });
    }
  }finally{b.native.close()}
});
test('V012 append same titles only, one resulting sheet per distinct title',async()=>{
  const first=source('First',['Cases'],10,17),second=source('Second',['Cases','Zinc','Alpha'],10,17);
  try{
    const job=outputPlan('same',selected([first,second]),1,'Result',zh)[0];
    assert.deepEqual(job.parts.map(p=>p.range),['B1:K17','B18:K34','B1:K17','B1:K17']);
    await run(job,b=>{
      assert.deepEqual(b.ast().workbook.sheets.map(s=>s.name),['合并报告','Cases','Zinc','Alpha']);
      assert.equal(cell(at(b,'Cases'),'D32').formula,undefined);
      assert.equal(cell(at(b,'Cases'),'D32').content.value,14);
      assert.equal(cell(at(b,'Alpha'),'B17').content.value,216);
    });
  }finally{first.native.close();second.native.close()}
});
if(process.env.XLSX_TEST_CHROME)test('V010–012 V014–015 actual controls, group preview, folder and cancellation',async()=>{
  const {checkDialogs}=await import('./xlsx-sheet-dialog.mjs');
  await checkDialogs('sheet-book-output',async()=>{
    const make=id=>({id,name:id+'.xlsx',revision:1,sheets:['Cases','Zinc','Alpha'].map(name=>({id:name,name,usedCell:{row:17,column:10}}))});
    const check=v=>{if(!v)throw Error('assertion')};
    const app={popups:{open:(_,panel)=>document.body.append(panel),closeAll:()=>document.querySelector('[role=dialog]')?.remove()}};
    let written=false;
    const actions=tools.bookOutputMenu({app,label:p=>p[0]},{
      read:async()=>({count:1}),current:()=>make('One'),active:()=>'Cases',check:async()=>{},create:async()=>{written=true},
      folder:cb=>cb({entries:[],path:'/tmp',separator:'/'}),add:cb=>cb([make('Two')]),
    })(document.body);
    const panel=()=>document.querySelector('[role=dialog]');
    const click=label=>panel().querySelector('[aria-label="'+label+'"]').click();
    check(actions.length===7);
    for(const [i,action] of actions.slice(0,5).entries()){
      action.run();
      if(i===0||i===4)click('One.xlsx');
      if(i!==0)click('添加文件');
      click('预览结果');
      check(panel().innerText.includes(['Zinc.xlsx','B1:K17','B18:K34','Cases (2)','Alpha.xlsx'][i]));
      check(panel().querySelector('.primary-button').disabled);
      click('选择目录');
      check(!panel().querySelector('.primary-button').disabled);
      if(i===1||i===2){
        const box=panel().querySelector('[type=number]');
        box.value='2';box.dispatchEvent(new Event('input'));
        check(panel().querySelector('.primary-button').disabled);
        click('预览结果');check(panel().innerText.includes('B1:K16'));
      }
      check(panel().scrollWidth<=panel().clientWidth);
      click('取消');check(!panel()&&!written);
    }
    const settle=()=>new Promise(resolve=>setTimeout(resolve,5));
    actions[5].run();await settle();
    check(!panel().innerText.includes('固定页数'));
    click('预览结果');
    check(panel().innerText.includes('Cases!A1:J17')&&panel().innerText.includes('Alpha.xlsx'));
    const per=panel().querySelector('[aria-label="每个文件的工作表数"]');
    per.value='3';per.dispatchEvent(new Event('input'));
    check(!panel().innerText.includes('Cases.xlsx'));
    click('预览结果');check(panel().innerText.includes('1 个输出文件'));
    check(panel().scrollWidth<=panel().clientWidth);
    click('取消');
    actions[6].run();await settle();
    const disabled=()=>panel().querySelector('.primary-button').disabled;
    check(disabled());click('选择目录');click('预览结果');await settle();check(disabled());
    click('添加文件');await settle();click('下移');click('预览结果');await settle();
    check(!disabled()&&panel().innerText.includes('Cases (2)')&&panel().innerText.includes('6 张工作表'));
    check(panel().innerText.indexOf('Two.xlsx')<panel().innerText.indexOf('One.xlsx'));
    click('移除');check(disabled());click('取消');check(!written);
    const hidden=make('Hidden');
    hidden.sheets[1].state='veryHidden';
    const alternate=tools.bookOutputMenu({app,label:p=>p[0]},{current:()=>hidden,active:()=>'Cases',
      folder:cb=>cb({entries:[{name:'zINC.xlsx'}],path:'/tmp',separator:'/'})})(document.body);
    alternate[5].run();click('预览结果');check(!panel().innerText.includes('Zinc.xlsx'));
    click('包含隐藏工作表');check(disabled());click('预览结果');
    check(panel().innerText.includes('Zinc.xlsx')&&panel().innerText.includes('隐藏表导出为可见表'));
    click('选择目录');check(disabled()&&panel().innerText.includes('文件已存在'));
    click('取消');check(!written);
    document.body.textContent='UI_OK';
  });
});
test('V099 V100 count whole worksheets, check ranges, handle hidden sheets and preserve duplicate names in source order',async()=>{
  const books=['One','Two'].map(id=>source(id,['Cases','Zinc','Alpha'],3,15));
  try{
    const [one,two]=books.map(book=>({book,from:1,to:3}));
    const plan=(inputs,split,prefix='',hidden=false)=>worksheetPlan(inputs,split,prefix,hidden,zh);
    const jobs=plan([one],1);
    assert.deepEqual(jobs.map(j=>j.file),['Cases.xlsx','Zinc.xlsx','Alpha.xlsx']);
    const group=plan([{...one,from:2}],2);
    await run(group[0],b=>assert.deepEqual(b.ast().workbook.sheets.map(s=>s.name),['Zinc','Alpha']));
    assert.throws(()=>plan([one],undefined,'demo'));
    assert.throws(()=>plan([one,one],undefined,'demo'));
    for(const changes of [{to:4},{from:0},{from:1.5},{from:2,to:1}])assert.throws(()=>plan([{...one,...changes}],1));
    for(const n of [0,-1,1.5])assert.throws(()=>plan([one],n));
    assert.throws(()=>plan([one],1,'../'));
    const [merged]=plan([two,one],undefined,'Result.xlsx');
    assert.equal(merged.file,'Result.xlsx');
    assert.equal(merged.parts[0].book.id,'Two');
    await run(merged,b=>{
      assert.deepEqual(b.ast().workbook.sheets.map(s=>s.name),['Cases','Zinc','Alpha','Cases (2)','Zinc (2)','Alpha (2)']);
      for(const name of ['Cases','Cases (2)'])assert.equal(cell(at(b,name),'C15').formula.text,'SUM(B2:B5)');
    });
    one.book.sheets[1].state='veryHidden';
    assert.deepEqual(plan([{...one,to:2}],1).map(j=>j.file),['Cases.xlsx','Alpha.xlsx']);
    assert.deepEqual(plan([one],1,'',true).map(j=>j.file),['Cases.xlsx','Zinc.xlsx','Alpha.xlsx']);
    assert.throws(()=>outputPaths(jobs,{path:'/demo',separator:'/',entries:[{name:'ALPHA.xlsx'}]},zh));
  }finally{books.forEach(b=>b.native.close())}
});

test('V099 a 93-row sheet spanning multiple print pages keeps its formulas, formats, local name, link and shape',async()=>{
  const tall=source('Tall',['North'],3,93);
  const original=tall.native;
  try{
    original.apply({kind:'workbook.upsertDefinedName',name:'QuarterValues',scopeSheetId:sheet,formula:"'North'!$B$2:$B$5"});
    original.apply({kind:'sheet.setCell',sheet,cell:'C93',value:null,formula:{kind:'normal',text:'SUM(QuarterValues)'}});
    original.apply({kind:'sheet.setHyperlink',sheetId:sheet,range:'A1',location:"'North'!B93",display:'Last reading'});
    original.apply({kind:'sheet.addShape',sheetId:sheet,name:'Last section',text:'End',geometry:'rect',
      anchor:{kind:'oneCell',from:{row:72,column:3},width:110,height:42}});
    assert.ok(original.readWorkbookView({view:'print',sheet,page:1}).count>1);
    const jobs=worksheetPlan([{book:tall,from:1,to:1}],1,'file-',false,zh);
    assert.deepEqual(jobs.map(job=>job.file),['file-North.xlsx']);
    await run(jobs[0],out=>{
      assert.equal(out.ast().workbook.sheets.length,1);
      const tab=at(out,'North');
      assert.equal(cell(tab,'C15').formula.text,'SUM(B2:B5)');
      assert.equal(cell(tab,'C93').formula.text,'SUM(QuarterValues)');
      assert.equal(cell(tab,'C93').content.value,14);
      assert.equal(cell(tab,'B93').content.value,93);
      assert.equal(out.readWorkbookView({view:'foreign-clipboard',sheet:tab.id,range:'B2'}).content.cells[0].style.numberFormat,'0.0000');
      assert.equal(tab.drawings[0].name,'Last section');
      assert.equal(tab.drawings[0].anchor.from.row,72);
      assert.match(tab.hyperlinks[0].location,/North'?!B93$/u);
      const local=out.ast().workbook.definedNames.find(item=>item.name==='QuarterValues');
      assert.equal(local.scope.sheetId,tab.id);
      assert.match(local.formula,/North'?!\$B\$2:\$B\$5$/u);
    });
  }finally{original.close()}
});
