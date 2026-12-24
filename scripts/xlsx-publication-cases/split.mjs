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
import { readFileSync, readdirSync } from 'node:fs';
import { join } from 'node:path';

export const controls = {
  'ui/sheet-workbook-split': 'openSheetWorkbookSplit'
};

export function mount({ app, openSheetWorkbookSplit }) {
  window.openPanel=(scope,sheet)=>{
    window.request=window.failure=window.notice=null;
    openSheetWorkbookSplit(app,document.querySelector('button'),{sheet,range:'B5',cell:'B5'},scope,
      async()=> (await app.api('document.status',scope)).revision,
      commands=>app.api('document.command',{...scope,command:{kind:'document.batch',commands}}));
  };
  window.panel=()=>document.querySelector('.sheet-workbook-split');
  window.control=label=>[...panel().querySelectorAll('[aria-label]')].find(el=>el.getAttribute('aria-label')===label);
  window.change=(label,text)=>{
    const el=control(label);el.value=text;
    for(const type of ['input','change'])el.dispatchEvent(new Event(type,{bubbles:true}));
  };
  window.statusLine=()=>panel().querySelector('output').textContent;
}

export async function check({ run, api, initial, id, scope, pump, open, directory, file, sheet, path, source }) {
  const start=async()=>{
    await pump('openPanel(...'+JSON.stringify([scope,sheet])+')');
    assert.equal(await run('control("源范围").value'),'A3:F21');
    assert.equal(await run('control("拆分的依据").options[1].text'),'Station (B)');
    assert.equal(await run('control("复制首行标题").checked'),true);
    assert.equal(await run('control("保存到").value'),'sheets');
    await run('change("拆分的依据","2")');
  };
  const names=['North Pier','Outer Bay','Tide Beacon'];
  const preview=async()=>{
    await pump('control("预览分拆").click()');
    assert.equal(await run('panel().querySelector("output").dataset.splitGroups'),'3',await run('statusLine()'));
    assert.deepEqual(await run('[...panel().querySelectorAll("li")].map(li=>li.dataset.splitSheet)'),names);
    assert.equal(await run('panel().querySelectorAll("tr").length'),9);
    assert.ok(await run('panel().clientWidth>=panel().scrollWidth'));
    assert.ok(await run('!/(VIP|会员|开通)/i.test(panel().textContent)'));
  };
  const verify=(book,index,only=false)=>{
    const {workbook}=book.readWorkbookView({view:'workbench'});
    if(only)assert.equal(workbook.sheets.length,1);
    const result=workbook.sheets.find(s=>s.name===names[index]);
    assert.ok(result);
    assert.equal(result.merges[0].reference,'A1:F1');
    assert.equal(result.layout.rows.find(r=>r.row===1).height,32);
    assert.equal(result.layout.rows.find(r=>r.row===3).height,23);
    assert.equal(result.layout.columns[0].width,17);
    const grid=book.readWorkbookView({view:'grid',sheet:result.id,columnStart:1,rowStart:1,rowCount:11,columnCount:6});
    const values=row=>grid.rows.find(entry=>entry.index===row)?.cells;
    assert.equal(values(1)[0].value,'Reading review and validation');
    assert.deepEqual(values(3).map(c=>c.value),['Record','Station','Reading','Status','Severity','Remarks']);
    assert.equal(values(3)[1].style.backgroundColor.toUpperCase(),'#17685F');
    for(let n=0;n<6;n++){
      assert.equal(values(4+n)[0].value,'RV-'+(index+n*3+1));
      assert.equal(values(4+n)[1].value,names[index]);
    }
    assert.equal(values(10),undefined);
    if(index===0){
      const c=values(8)[2];
      assert.equal((c.conditionalFormatting?.style?.backgroundColor??c.style.backgroundColor).toUpperCase(),'#F9D4BC');
    }
  };
  await start();
  await run('change("保存到","files")');
  await preview();
  await pump('control("选择目录").click()');
  await pump('document.querySelector(".path-picker-footer button").click()');
  assert.equal(await run('control("保存文件夹").value'),'');
  assert.deepEqual(readdirSync(directory),[]);
  await pump('control("选择目录").click()');
  await pump('pickFolder('+JSON.stringify(directory)+')');
  await pump('document.querySelector(".path-picker-accept").click()');
  assert.equal(await run('control("保存文件夹").value'),directory);
  await pump('control("开始拆分").click()');
  assert.match(await run('statusLine()'),/拆分完毕 3\/3/);
  assert.deepEqual(readdirSync(directory).sort(),names.map(n=>n+'.xlsx'));
  const files=names.map(name=>readFileSync(join(directory,name+'.xlsx')));
  for(let i=0;i<files.length;i++){
    const book=open(names[i]+'.xlsx',files[i]);
    try{verify(book,i,true)}finally{book.close()}
  }
  assert.equal((await api('document.status',{id})).revision,initial.revision);
  assert.deepEqual(readFileSync(path),source);
  await preview();
  await pump('control("开始拆分").click()');
  assert.match(await run('statusLine()'),/已存在/);
  for(let i=0;i<files.length;i++)assert.deepEqual(readFileSync(join(directory,names[i]+'.xlsx')),files[i]);
  await run('control("close").click()');
  await start();
  await preview();
  await pump('control("创建工作表").click()');
  assert.equal(await run('window.notice'),'拆分完毕 3/3',await run('panel()&&statusLine()'));
  const state=await api('document.status',{id});
  assert.equal(state.cursor,initial.cursor+1);
  await api('document.save',{id});
  const book=open(file,readFileSync(path));
  try{
    for(let i=0;i<3;i++)verify(book,i);
    const again=book.readWorkbookView({view:'selection-split',sheet,range:'A3:F21',keyColumn:2});
    assert.deepEqual(again.groups.map(g=>g.name),names.map(name=>name+' (2)'));
  }finally{book.close()}
  console.log('V-009 pass: auto A3:F21, Station groups, three native sheets, three independent files, preserved titles, row order, formats, cancellation and conflicts.');
}
