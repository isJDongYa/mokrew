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
import { installed, packageFile } from './document-check.mjs';
import { sheetDialogStyles } from './xlsx-dialog-styles.mjs';
import assert from 'node:assert/strict';
import {spawn} from 'node:child_process';
import {once} from 'node:events';
import {existsSync,mkdtempSync,readFileSync,rmSync} from 'node:fs';
import {tmpdir} from 'node:os';
import {join,resolve} from 'node:path';
import {test} from 'node:test';
import {setTimeout as delay} from 'node:timers/promises';
import {build} from 'esbuild';
const { createEmptyXlsxDocumentSession: blank,createXlsxDocumentSession: open } = await installed('growth.document.xlsx/dist/engine/xlsxRuntime/session.js');

const worksheet=packageFile('growth.document.xlsx'),sheet='workbook:sheet:1',name='controls.xlsx';

// Run both real dialogs in a private headless profile. Each read and edit
// is handled by the Node workbook session, never by a canned preview.
const fixtures=process.argv[2]??process.env.MOKREW_XLSX_FIXTURES??'../../test_echo_code/test1/__echoink_document_fixtures__/xlsx';
const source='xlsx-77-harbor-readings-gb18030.csv';
const content=readFileSync(join(fixtures,source)).toString('base64');
const script=async(module,globalName)=>(await build({entryPoints:[join(worksheet,'dist/ui/'+module+'.js')],
  globalName,bundle:true,write:false})).outputFiles[0].text;
const code=await script('sheet-csv-import','csv')+'\n'+await script('sheet-data-tools','split');
const css=await sheetDialogStyles();
const chrome=process.env.XLSX_TEST_CHROME;
assert.ok(chrome&&existsSync(chrome),'Set XLSX_TEST_CHROME');
const raw=(s,cell,sheetId=sheet)=>s.readWorkbookView({view:'xlsx-agent-ast',selector:{scope:'cell',sheetId,cell}}).xlsx.cell;
const checked=(s,fn)=>{
  fn(s);
  for(const mode of ['incremental','full']){
    const copy=open(name,s.compile({mode}).bytes);
    try{fn(copy)}finally{copy.close()}
  }
};
test('C-087 real CSV, TSV and split dialogs dispatch AST requests, cancellation, stale targets and both save paths',async()=>{
const profile=mkdtempSync(join(tmpdir(),'mokrew-delimited-ui-'));
const proc=spawn(chrome,['--headless=new','--no-first-run','--disable-background-networking','--remote-debugging-port=0','--user-data-dir='+profile,'about:blank'],{stdio:'ignore'});
let socket,session,sequence=0;
try {
  const marker=join(profile,'DevToolsActivePort');
  for(let i=0;i<100&&!existsSync(marker);i++)await delay(100);
  const port=readFileSync(marker,'utf8').split('\n')[0];
  assert.match(port,/^\d+$/u);
  const [tab]=await fetch('http://127.0.0.1:'+port+'/json/list').then(r=>r.json());
  socket=new WebSocket(tab.webSocketDebuggerUrl);
  await once(socket,'open');
  const call=(method,params={})=>new Promise((resolve,reject)=>{
    const id=++sequence,timeout=setTimeout(()=>reject(new Error(method+' timed out')),15000);
    const onMessage=e=>{
      const response=JSON.parse(e.data);
      if(response.id!==id)return;
      clearTimeout(timeout);socket.removeEventListener('message',onMessage);
      if(response.error)reject(new Error(response.error.message));else resolve(response.result);
    };
    socket.addEventListener('message',onMessage);
    socket.send(JSON.stringify({id,method,params}));
  });
  const evaluate=async expression=>{
    const reply=await call('Runtime.evaluate',{expression,awaitPromise:true,returnByValue:true});
    if(reply.exceptionDetails)throw new Error(reply.exceptionDetails.exception?.description??reply.exceptionDetails.text);
    return reply.result.value;
  };
  await call('Runtime.enable');
  await call('Runtime.addBinding',{name:'ast'});
  socket.addEventListener('message',async e=>{
    const message=JSON.parse(e.data);
    if(message.method!=='Runtime.bindingCalled')return;
    const {id,body}=JSON.parse(message.params.payload);
    try{
      if(body.command)session.apply(body.command);
      const value=body.command?null:session.readWorkbookView(body);
      await evaluate('pending.get('+id+').resolve('+JSON.stringify(value)+')');
    }catch(error){await evaluate('pending.get('+id+').reject(new Error('+JSON.stringify(error.message)+'))')}
  });
  await evaluate(code+';document.head.append(Object.assign(document.createElement("style"),{textContent:'+JSON.stringify(css)+'}));void 0');
  await evaluate(`
    var pending=new Map(),dialog;
    function request(body){return new Promise((resolve,reject)=>{
      const id=pending.size;pending.set(id,{resolve,reject});ast(JSON.stringify({id,body}));
    })}
    const by=label=>dialog.querySelector('[aria-label="'+label+'"]');
    const title=label=>[...dialog.querySelectorAll('button')].find(btn=>btn.textContent===label);
    const status=()=>dialog.querySelector('[role=status]').textContent;
    const change=(label,value)=>{
      const field=by(label);
      if(!field)throw Error('Missing '+label);
      field.value=value;field.dispatchEvent(new Event('input',{bubbles:true}));field.dispatchEvent(new Event('change',{bubbles:true}));
    };
    const confirm=()=>by('覆盖目标中的已有值');
    const until=async fn=>{
      for(let i=0;i<150;i++){if(fn())return;await new Promise(r=>setTimeout(r,10))}
      throw Error(String(fn)+' '+status()+' '+(dialog.querySelector('.worksheet-csv-review')?.textContent||''));
    };
    const locationId='workbook:sheet:1';
    const dispatch=command=>request({command});
    const show=(name,base64,cell='D2')=>{
      const view={file:(label,anchor,ext,fn)=>fn({base64,name}),tools:{label:items=>items[0],dispatch},
        sheetData:(view,fields)=>request({view,...fields})};
      csv.openSheetCsvImport(view,document.body,{sheet:locationId,cell},['Sheet1'],false,()=>'1900');
      dialog=document.querySelector('dialog[open]');
    };
    const prepare=()=>{
      change('引号规则',"'");change('分隔符',';');change('编码','gb18030');
      change('A 列数据类型','text');change('B 列数据类型','number');change('C 列数据类型','text');change('D 列数据类型','boolean');
    };
    const data=()=>[...dialog.querySelectorAll('tbody tr')].map(r=>[...r.cells].map(c=>c.textContent));
    const ready=()=>until(()=>!by('导入').disabled);
    const reviewed=()=>until(()=>!confirm().closest('label').hidden);
    const submit=async()=>{await ready();by('导入').click();await until(()=>!dialog.open)};
    const fits=()=>dialog.scrollWidth<=dialog.clientWidth+1;
    const showSplit=(mode='split',source='A1:A2')=>{
      const app={language:'zh',tr:k=>k,popups:{open:(_,el)=>{dialog=el;document.body.append(el)},close:()=>dialog.remove()}};
      split.openSheetDataTool(app,document.body,mode,locationId,source,request,dispatch,()=>{},()=>{});
    };
  `);
  const run=source=>evaluate('(async()=>{'+source+'})()');
  for(const width of [360,1200]){
    await call('Emulation.setDeviceMetricsOverride',{width,height:760,deviceScaleFactor:1,mobile:false});
    session=blank(name);
    const set=(cell,value)=>session.apply({kind:'sheet.setCell',sheet,cell,value});
    set('D3','existing');
    const show='show('+JSON.stringify(source)+','+JSON.stringify(content)+');';
    assert.match(await run(show+'return status()'),/无法读取/u);
    const revision=session.state().revision;
    const data=await run('prepare();await reviewed();return data()');
    assert.deepEqual(data,[['0014','27.5',"北岸;复核 '通过'",'true'],['0015','19','两行\n记录','false'],['0016','26','=1+1','true']]);
    assert.equal(await run("return by('导入').disabled"),true);
    await run("by('关闭').click();await until(()=>!dialog.open)");
    assert.equal(session.state().revision,revision);
    await run(show+"prepare();await reviewed();confirm().click();change('起始单元格','L1');await ready();change('起始单元格','D2');await reviewed()");
    assert.equal(await run("return by('导入').disabled&&!confirm().checked"),true);
    await run("confirm().click()");
    set('D3','concurrent');
    await run("by('导入').click();await until(()=>status().includes('已变更'));await reviewed()");
    assert.equal(raw(session,'D3').value,'concurrent');
    await run('confirm().click();await submit()');
    checked(session,s=>{
      assert.equal(raw(s,'D3').value,'0014');assert.equal(raw(s,'E3').value,27.5);
      assert.equal(raw(s,'F4').value,'两行\n记录');assert.equal(raw(s,'G4').value,false);
      assert.equal(raw(s,'F5').value,'=1+1');assert.equal(raw(s,'F5').formula,undefined);
    });
    assert.ok(session.undo());assert.equal(raw(session,'D3').value,'concurrent');assert.ok(session.redo());
    const lines='Code\tWhen\tBlank\tNote\r\n0012\t2024-02-29\t\t"line 1\r\nline 2"\r\n0004\t2025/1/9\t\tend';
    const unicode=Buffer.from('\ufeff'+lines,'utf16le');
    for(const [i,buffer] of [unicode,Buffer.from(unicode).swap16(),Buffer.from('\ufeff'+lines)].entries()){
      const insert='show("dates.tsv","'+buffer.toString('base64')+'","M3");';
      const rows=await run(insert+"change('B 列数据类型','date');return data()");
      assert.deepEqual(rows,[['0012','2024/02/29','','line 1\nline 2'],['0004','2025/01/09','','end']]);
      if(i===1)await run("change('导入位置','sheet');change('新工作表名','Dates');await submit()");
      else if(i===0)await run('await submit()');
      else await run("by('关闭').click();await until(()=>!dialog.open)");
    }
    checked(session,s=>{
      for(const [id,ref] of [[sheet,'N4'],['workbook:sheet:2','B2']]){
        assert.equal(raw(s,ref,id).value,45351);
        assert.equal(raw(s,ref,id).formattedValue,'2024/02/29');
      }
    });
    set('A1','001,"one,two",2024/2/29');set('A2','002,"a""b",2025-01-09');set('B2','protected by review');
    await run(`
      showSplit();await until(()=>dialog.querySelector('td'));
      if(!fits()||dialog.dataset.splitStep!=='1')throw Error('split step one');
      title('下一步').click();
      await until(()=>dialog.querySelector('[data-data-split-cell="A1"]'));
      if(!by('Tab键').checked)throw Error('default Tab separator');
      by('逗号').click();
      await until(()=>dialog.querySelector('[data-data-split-cell="C1"]'));
      if(!fits()||!by('逗号').checked)throw Error('split separator preview');
      title('下一步').click();
      await until(()=>dialog.querySelector('[data-data-split-type="2"]')&&!dialog.querySelector('[data-data-split-type="2"]').disabled);
      if(!fits())throw Error('split format overflow');
      change('目标列 3','date');
      await until(()=>dialog.querySelector('[data-data-split-cell="C1"]')?.textContent==='2024-02-29');
    `);
    await run(`
      title('完成').click();await until(()=>!dialog.querySelector('[role=alertdialog]').hidden);
      title('否').click();await until(()=>!dialog.isConnected);
    `);
    assert.equal(raw(session,'B2').value,'protected by review');
    await run(`
      showSplit();title('下一步').click();await until(()=>dialog.querySelector('[data-data-split-cell="A1"]'));
      by('逗号').click();title('下一步').click();change('目标首格','K10');
      await until(()=>dialog.querySelector('[data-data-split-cell="M10"]'));
      change('目标列 3','date');
      await until(()=>dialog.querySelector('[data-data-split-cell="M10"]')?.textContent==='2024-02-29');
      if(!dialog.querySelector('[role=alertdialog]').hidden)throw Error('reused confirmation');
      title('完成').click();await until(()=>!dialog.isConnected);
    `);
    checked(session,s=>{
      assert.equal(raw(s,'B2').value,'protected by review');
      assert.equal(raw(s,'K10').value,'001');assert.equal(raw(s,'L10').value,'one,two');
      assert.equal(raw(s,'L11').value,'a"b');assert.equal(raw(s,'M10').formattedValue,'2024-02-29');
    });
    set('A1','QZ123ABC');set('A2','AZ432XYZ');
    await run(`
      showSplit();by('固定宽度').click();title('下一步').click();
      await until(()=>dialog.querySelector('[data-tick="5"]'));
      if(!fits())throw Error('fixed width overflow');
      const clickAt=n=>{
        const left=dialog.querySelector('.sheet-split-grid').getBoundingClientRect().left;
        dialog.querySelector('[data-tick="'+n+'"]').dispatchEvent(new PointerEvent('pointerdown',{bubbles:true,clientX:left+n*15}));
      };
      clickAt(5);clickAt(2);
      if(by('断点位置').value!=='2,5')throw Error('unsorted ruler');
      title('下一步').click();change('目标首格','P9');
      await until(()=>dialog.querySelector('[data-data-split-cell="R9"]')?.textContent==='ABC');
      title('上一步').click();await until(()=>dialog.querySelector('[data-split-break="5"]'));
      if(by('断点位置').value!=='2,5')throw Error('lost breaks on back');
      dialog.querySelector('[data-split-break="2"]').dispatchEvent(new MouseEvent('dblclick',{bubbles:true}));
      if(by('断点位置').value!=='5')throw Error('remove break');
      title('取消').click();
    `);
    assert.equal(raw(session,'P9')?.value??null,null);
    set('A1','A|West|02/03/2024');set('A2','B|South|15/04/2024');
    await run(`
      showSplit('smartSplit');
      await until(()=>dialog.querySelector('[data-data-split-cell="B1"]')?.textContent==='West');
      if(by('自动分列').getAttribute('aria-pressed')!=='true')throw Error('smart detection');
      title('下一步').click();change('目标首格','P9');
      await until(()=>dialog.querySelector('[data-data-split-cell="R9"]'));
      dialog.querySelector('[data-data-split-cell="R9"]').click();
      by('日期').click();change('日期顺序','DMY');
      await until(()=>dialog.querySelector('[data-data-split-cell="R10"]')?.textContent==='2024-04-15');
      title('完成').click();await until(()=>!dialog.isConnected);
    `);
    checked(session,s=>{
      assert.equal(raw(s,'P9').value,'A');assert.equal(raw(s,'Q10').value,'South');
      assert.equal(raw(s,'R9').formattedValue,'2024-03-02');
      assert.equal(raw(s,'R10').formattedValue,'2024-04-15');
    });
    session.close();
    session=blank(name);
    set('A1','00024;"Wharf; gate";007');
    await run(`
      showSplit('smartSplit','A1');
      const cell=ref=>dialog.querySelector('[data-data-split-cell="'+ref+'"]');
      const waitReady=()=>until(()=>!by('完成').disabled);
      await waitReady();if(!fits()||cell('B1')?.textContent!==';"Wharf; gate')throw Error('automatic classes');
      by('分列线 1').click();await waitReady();
      if(by('分列线 1').getAttribute('aria-pressed')!=='false')throw Error('join');
      by('分列线 1').click();await waitReady();
      by('自定义分列').click();by('数字').click();await waitReady();
      if(!fits()||cell('B1')?.textContent!==';"Wharf; gate";007')throw Error('digits');
      by('分隔符号').click();change('输入分隔符号',';');await waitReady();
      if(!fits()||cell('B1')?.textContent!=='Wharf; gate')throw Error('custom qualifier');
      by('按关键字').click();change('关键字 1',';');await waitReady();
      if(!fits()||cell('A1')?.textContent!=='00024;')throw Error('keep');
      by('关键字前').click();await waitReady();
      if(cell('B1')?.textContent!==';"Wharf')throw Error('keyword before');
      by('保留分列关键字').click();await waitReady();
      if(cell('B1')?.textContent!=='"Wharf')throw Error('drop keyword');
      by('固定宽度').click();change('输入创建分列线位置','5');by('创建').click();await waitReady();
      if(!fits()||!dialog.querySelector('[data-split-break="5"]'))throw Error('custom break');
      by('自动分列').click();await waitReady();by('下一步').click();await waitReady();
      if(!fits()||!by('文本').checked||cell('C1')?.textContent!=='";007')throw Error('result formats');
      by('完成').click();await until(()=>!dialog.isConnected);
    `);
    checked(session,s=>{
      assert.equal(raw(s,'A1').value,'00024');
      assert.equal(raw(s,'B1').value,';"Wharf; gate');
      assert.equal(raw(s,'C1').value,'";007');
    });
    session.close();
  }
}finally{
  socket?.close();
  if(proc.exitCode===null){const exited=once(proc,'exit');proc.kill();await exited}
  rmSync(profile,{recursive:true,force:true,maxRetries:3});
}
});
