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
import { installed } from './document-check.mjs';
import assert from 'node:assert/strict';
import {test} from 'node:test';
import fs from 'node:fs';
import {tmpdir} from 'node:os';
import {join} from 'node:path';
const { createEmptyXlsxDocumentSession: blank,createXlsxDocumentSession: open } = await installed('growth.document.xlsx/dist/engine/xlsxRuntime/session.js');
const { browsePaths } = await installed('growth.workspaces/dist/paths.js');
const { fileLinksPlan } = await installed('growth.document.xlsx/dist/ui/sheet-file-links.js');

const sheet='workbook:sheet:1',name='links.xlsx',opts={preview:false};
test('V027 selected directory, recursion, escaped characters, symlink boundary, saved links and history',async()=>{
  const folder=fs.realpathSync(fs.mkdtempSync(join(tmpdir(),'sheet-links-')));
  const source=join(folder,'source'),inside=join(source,'sub'),outside=join(folder,'other');
  const data=join(folder,'data');
  const book=blank(name,opts);
  try{
    for(const dir of [source,inside,outside])fs.mkdirSync(dir);
    fs.writeFileSync(join(source,'QA.csv'),'');
    const second=join(inside,'QB #中文%.csv');
    fs.writeFileSync(second,'');fs.writeFileSync(join(outside,'private.csv'),'');
    fs.symlinkSync(outside,join(source,'outside-dir'));
    fs.symlinkSync(source,join(inside,'loop'));
    const list=async path=>browsePaths(fs,data,[],{path,skipSymbolicLinks:true});
    const plan=(all,full,cell='A25')=>fileLinksPlan(list,source,all,full,sheet,cell,r=>book.readWorkbookView(r),v=>v);
    assert.deepEqual((await plan(false,false)).rows.map(r=>r.display),['QA.csv']);
    const {rows,commands,conflicts}=await plan(true,true);
    assert.equal(conflicts,0);
    assert.deepEqual(rows.map(r=>[r.cell,r.display]),[['A25',join(source,'QA.csv')],['A26',second]]);
    assert.ok(rows[1].target.endsWith('QB%20%23%E4%B8%AD%E6%96%87%25.csv'));
    await assert.rejects(plan(true,true,'A1048576'));
    book.apply({kind:'document.batch',commands});
    assert.equal((await plan(true,true)).conflicts,2);
    for(const mode of ['incremental','full']){
      const after=open(name,book.compile({mode}).bytes,opts);
      try{
        const links=after.ast().worksheets.get(sheet).hyperlinks;
        assert.deepEqual(links.map(l=>[l.reference,l.display,l.target]),rows.map(r=>[r.cell,r.display,r.target]));
        assert.ok(links.every(l=>l.activation==='confirmation-required'));
      }finally{after.close()}
    }
    book.undo();
    assert.equal((await plan(true,true)).conflicts,0);
    book.redo();
    assert.equal((await plan(true,true)).conflicts,2);
  }finally{book.close();fs.rmSync(folder,{force:true,recursive:true})}
});
if(process.env.XLSX_TEST_CHROME)test('V027 preview controls, display path and cancel',async()=>{
  const {checkDialogs}=await import('./xlsx-sheet-dialog.mjs');
  await checkDialogs('sheet-file-links',async()=>{
    const check=v=>{if(!v)throw Error('assertion')};
    const pause=()=>new Promise(r=>setTimeout(r,30));
    const selection={sheet:'test',cell:'A25'};
    const list=async path=>({path,separator:'/',entries:path==='/qa'?
      [{kind:'file',name:'a.csv',path:'/qa/a.csv'},{kind:'directory',name:'sub',path:'/qa/sub'}]:
      [{kind:'file',name:'b.csv',path:'/qa/sub/b.csv'}]});
    const read=async req=>req.view==='xlsx-agent-ast'?{astStamp:['doc',1,'env',0],xlsx:{items:[]}}:
      {content:{cells:Array.from({length:req.range.endsWith('26')?2:1},()=>({content:{kind:'blank'}}))}};
    let output;
    const action=tools.sheetFileLinks({label:p=>p[0]},()=>selection,read,async commands=>{output=commands},next=>next('/qa'),list);
    const panel=()=>document.querySelector('dialog[open]');
    const click=async text=>{panel().querySelector('[aria-label="'+text+'"]').click();await pause()};
    action.run();await pause();check(panel().innerText.includes('a.csv'));
    await click('取消');check(!output);
    action.run();await pause();await click('包含子目录');await click('显示完整路径');
    check(panel().scrollWidth<=panel().clientWidth&&panel().innerText.includes('/qa/sub/b.csv'));
    await click('确定');check(!panel()&&output.length===4&&output[2].value==='/qa/sub/b.csv');
    document.body.textContent='UI_OK';
  });
});
