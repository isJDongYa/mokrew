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
import {setTimeout as delay} from 'node:timers/promises';
import {build} from 'esbuild';
const { createEmptyXlsxDocumentSession: blank,createXlsxDocumentSession: open } = await installed('growth.document.xlsx/dist/engine/xlsxRuntime/session.js');

const worksheet=packageFile('growth.document.xlsx'),sheet='workbook:sheet:1',name='controls.xlsx';
const code=(await build({entryPoints:[join(worksheet,'dist/ui/sheet-formula-tools.js')],globalName:'local',bundle:true,write:false})).outputFiles[0].text;
const css=await sheetDialogStyles();
const chrome=process.env.MOKREW_CHROME??(process.platform==='darwin'?'/Applications/Google Chrome.app/Contents/MacOS/Google Chrome':'/usr/bin/google-chrome');
assert.ok(existsSync(chrome),'Set MOKREW_CHROME to run the UI fixture');
const profile=mkdtempSync(join(tmpdir(),'mokrew-formula-tools-'));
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
  await call('Emulation.setDeviceMetricsOverride',{width:360,height:650,deviceScaleFactor:1,mobile:false});
  socket.addEventListener('message',e=>{
    const message=JSON.parse(e.data);
    if(message.method!=='Runtime.bindingCalled')return;
    const {id,body}=JSON.parse(message.params.payload);
    try{
      if(body.commands)session.apply({kind:'document.batch',commands:body.commands});
      const value=body.commands?null:session.readWorkbookView(body);
      void evaluate('pending.get('+id+').resolve('+JSON.stringify(value)+')');
    }catch(error){void evaluate('pending.get('+id+').reject('+JSON.stringify(error.message)+')')}
  });
  await evaluate(code+';document.head.append(Object.assign(document.createElement("style"),{textContent:'+JSON.stringify(css)+'}));void 0');
  await evaluate(`
    var pending=new Map(),callbacks=[],pickRange;
    function request(body){return new Promise((resolve,reject)=>{
      const id=pending.size;pending.set(id,{resolve,reject});ast(JSON.stringify({id,body}));
    })}
    function by(label){return [...document.querySelectorAll('[aria-label]')].find(c=>c.getAttribute('aria-label')===label&&c.getClientRects().length)}
    function fill(label,value){
      const c=by(label);if(!c)throw Error('Missing '+label);
      c.value=value;c.dispatchEvent(new Event('input',{bubbles:true}));
    }
    function choose(label,value){
      by('从网格选择 · '+label).click();pickRange(value);
      document.querySelector('.sheet-setup-picker button').click();
    }
    async function ready(){
      for(let i=0;i<100;i++){
        const dialog=document.querySelector('dialog[open]');
        if(dialog&&dialog.scrollWidth>dialog.clientWidth+1)throw Error('Horizontal overflow '+dialog.ariaLabel);
        if(by('确定')&&!by('确定').disabled)return;
        await new Promise(r=>setTimeout(r,35));
      }
      throw Error(document.querySelector('[role=status]')?.textContent||'Disabled');
    }
    async function runCase(index,range,edit){
      const items=local.sheetFormulaTools({label:([zh])=>zh,app:{act:f=>f()}},
        ()=>({sheet:'workbook:sheet:1',range,cell:range.split(':')[0]}),request,commands=>request({commands}),
        f=>{pickRange=f;return ()=>{pickRange=undefined}});
      items[index].run();
      await edit();
      await ready();
      const output=document.querySelector('[role=status]').textContent;
      by('确定').click();
      for(let i=0;i<100&&document.querySelector('dialog[open]');i++){
        if(by('完成'))by('完成').click();
        await new Promise(r=>setTimeout(r,30));
      }
      if(document.querySelector('dialog[open]'))throw Error(document.querySelector('[role=status]').textContent);
      return output;
    }
  `);
  const scenarios=[
    ['B2:B5','fill("比较值","80");fill("满足结果","YES");fill("不满足结果","NO");choose("输出位置","I2")','I2 I3 I4 I5',['NO','YES','YES','NO']],
    ['B2:C5','fill("条件列","C2:C5");fill("比较值","Red");fill("计算区域","B2:B5");fill("计算方式","count");fill("计算方式","sum");fill("输出位置","M8")','M8',[170]],
    ['D2:D5','fill("输出方式","custom");fill("输出位置","K8")','K8 K9 K10 K11',[5,12,20,6]],
    ['A2:B5','fill("输出位置","K2")','K2 K3 K4 K5',['K190','K280','K380','K460']],
    ['E2:F5','fill("输出位置","L2")','L2 L3 L4 L5',[3,7,31,60]],
    ['B2:B5','fill("同名次是否占用排序","dense");fill("输出位置","I8")','I8 I9 I10 I11',[1,2,2,3]],
    ['A1','choose("查找表区域","A8:B12");choose("录入表区域","D8:E12");by("下一步").click();await ready();fill("录入方式","replace")','E9 E10 E11 E12',['Two','One','Four',null]],
  ];
  for(const [i,[range,steps,refs,expected]] of scenarios.entries()){
    session=blank(name,{preview:false});
    const set=(startCell,values)=>session.apply({kind:'sheet.setRange',sheet,startCell,values});
    set('A2',[['K1',90,'Red','2+3',45292,45295],['K2',80,'Blue','3*4',45292,45299],
      ['K3',80,'Red','(2+3)*4',45292,45323],['K4',60,'Blue','18/3',45292,45352]]);
    set('A8',[['Key','Label'],['K1','One'],['K2','Two'],['K3','Three'],['K4','Four']]);
    set('D8',[['Key','Label'],['K2','Old'],['K1',null],['K4',null],['K9',null]]);
    const status=await evaluate('runCase('+i+',"'+range+'",async()=>{'+steps+'})');
    const saved=open(name,session.save(),{preview:false});
    const value=cell=>saved.readWorkbookView({view:'xlsx-agent-ast',selector:{scope:'cell',sheetId:sheet,cell}}).xlsx.cell?.value??null;
    assert.deepEqual(refs.split(' ').map(value),expected);
    if(i===6)assert.match(status,/未匹配.*K9/u);
    console.log('V00'+(i<5?i+1:i+2),status);
    session.close();saved.close();
  }
}finally{
  socket?.close();
  if(proc.exitCode===null){const exited=once(proc,'exit');proc.kill();await exited}
  rmSync(profile,{recursive:true,force:true,maxRetries:3});
}
