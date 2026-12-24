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
const { createEmptyXlsxDocumentSession: blank } = await installed('growth.document.xlsx/dist/engine/xlsxRuntime/session.js');

const worksheet=packageFile('growth.document.xlsx'),sheet='workbook:sheet:1',name='controls.xlsx';
const code=(await build({stdin:{contents:`
  export * from './sheet-picture-import.js';
  export {sheetCellMenu} from './sheet-edit-controls.js';
  export {mountSheetView} from './sheet-view.js';
  export {Popups} from '../../../growth.web/dist/ui/dom.js';
  export {OfficeTools} from '@mokrew/document/ui/office-ribbon';
`,resolveDir:join(worksheet,'dist/ui')},globalName:'local',bundle:true,write:false})).outputFiles[0].text;
const css=await sheetDialogStyles();
const chrome=process.env.MOKREW_CHROME??process.env.XLSX_TEST_CHROME??(process.platform==='darwin'?'/Applications/Google Chrome.app/Contents/MacOS/Google Chrome':'/usr/bin/google-chrome');
assert.ok(existsSync(chrome),'Set MOKREW_CHROME to run the UI fixture');
const profile=mkdtempSync(join(tmpdir(),'mokrew-picture-menu-'));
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
  await call('Emulation.setDeviceMetricsOverride',{width:1220,height:780,deviceScaleFactor:1,mobile:false});
  socket.addEventListener('message',e=>{
    const message=JSON.parse(e.data);
    if(message.method!=='Runtime.bindingCalled')return;
    const {id,body}=JSON.parse(message.params.payload);
    try{
      const value=session.readWorkbookView(body);
      void evaluate('pending.get('+id+').resolve('+JSON.stringify(value)+')');
    }catch(error){void evaluate('pending.get('+id+').reject('+JSON.stringify(error.message)+')')}
  });
  await evaluate(code+';document.head.append(Object.assign(document.createElement("style"),{textContent:'+JSON.stringify(css)+'}));void 0');
  await evaluate(`
    var pending=new Map(),downloads=[];
    function request(body){return new Promise((resolve,reject)=>{
      const id=pending.size;pending.set(id,{resolve,reject});ast(JSON.stringify({id,body}));
    })}
    function by(label){return [...document.querySelectorAll('[aria-label]')].find(c=>c.getAttribute('aria-label')===label&&c.getClientRects().length)}
    HTMLAnchorElement.prototype.click=async function(){
      const blob=await (await fetch(this.href)).blob();
      const image=await createImageBitmap(blob);
      downloads.push([this.download,image.width,image.height,blob.type]);
      image.close();
    };

    // The isolated about:blank tab lacks storage and secure-context APIs.
    let uuid=0;
    crypto.randomUUID??=()=>String(++uuid);
    Object.defineProperty(window,'localStorage',{value:{getItem:()=>null,setItem(){},removeItem(){}}});void 0;
    async function openBook(editable){
      window.lastBook?.abort();
      window.lastBook=new AbortController();
      document.body.replaceChildren();
      var wrapper=document.createElement('div'),bar=document.createElement('div'),status=document.createElement('div');
      wrapper.className='document-page document-sheet';
      wrapper.style.cssText='display:flex;height:610px;width:950px;flex-direction:column';
      document.body.append(bar,wrapper,status);
      const app={language:'zh',tr:x=>x,popups:new local.Popups(document.body),act:f=>f(),alert:s=>{throw Error(s)}};
      const view={tools:new local.OfficeTools(app,()=>{throw Error('Unexpected edit')})};
      const {workbook}=await request({view:'workbench'});
      var target;
      const pictureMenu=local.sheetPictureContext(view,()=>target,request,undefined,async()=>{throw Error('Unexpected resource')});
      if(!pictureMenu(workbook.sheets[0].id,['A1','B3']).disabled)throw Error('Disjoint ranges must not export as one area');
      window.gridView=local.mountSheetView(app,wrapper,bar,{
        sheets:workbook.sheets,pictureMenu,definedNames:[],customViews:[],initial:0,statusTools:status,
        select:()=>{},storage:'temp',editable,revision:1,signal:lastBook.signal,read:request,
        selected:selection=>{target=selection},drawing:()=>{},picture:()=>document.createElement('img'),
        axisCommand:editable?()=>{throw Error('Unexpected edit')}:undefined,
        cellMenu:(anchor,cell,selection)=>local.sheetCellMenu(view.tools,anchor,selection,{readOnly:!editable},
          {source:()=>undefined},()=>{},{theme:{},storage:'temp',preview:()=>{}},undefined,pictureMenu(selection.sheet,selection.ranges)),
      });
      for(let i=0;i<120&&!document.querySelector('td[data-cell="A5"]');i++)await new Promise(r=>setTimeout(r,35));
      return [target?.range,document.querySelectorAll('td[data-cell]').length,document.querySelectorAll('[data-axis]').length];
    }
    async function imageCase(sel,expected,save){
      if(expected==='A5:C5'){
        if(!gridView.locate('workbook:sheet:1','A5','C5'))throw Error('Failed to select rectangle');
        await new Promise(r=>setTimeout(r,80));
      }
      const node=document.querySelector(sel);if(!node)throw Error('Missing '+sel);
      const rect=node.getBoundingClientRect();
      node.dispatchEvent(new MouseEvent('contextmenu',{button:2,bubbles:true,cancelable:true,
        clientX:rect.x+rect.width/2,clientY:rect.y+rect.height/2}));
      const item=by('输出单元格为图片');
      if(!item||item.disabled)throw Error('Missing context action '+sel+document.querySelector('[role=menu]')?.innerText);
      item.click();
      const label='保存图片';
      for(let i=0;i<150;i++){
        if(by(label)&&!by(label).disabled)break;
        await new Promise(r=>setTimeout(r,40));
      }
      const dialog=document.querySelector('dialog[open]');
      if(dialog.scrollWidth>dialog.clientWidth+1)throw Error('Overflow '+dialog.ariaLabel);
      if(!by(label)||by(label).disabled)throw Error('Disabled '+document.querySelector('[role=status]')?.textContent);
      if(by('选区').value!==expected||by('输出范围').selectedOptions[0].textContent!=='选中的区域('+expected+')')
        throw Error('Wrong range '+by('选区').value);
      if(by('输出格式').value!=='png'||by('输出颜色').value!=='color'||by('输出品质').value!=='2')throw Error('Invalid defaults');
      const canvas=dialog.querySelector('canvas');
      const result=[canvas.width,canvas.height];
      const pixels=canvas.getContext('2d').getImageData(0,0,canvas.width,canvas.height).data;
      if(!pixels.some((v,i)=>i%4!==3&&v<100))throw Error('Blank image');
      by(save?label:'取消').click();
      for(let i=0;i<120&&document.querySelector('dialog[open]');i++)await new Promise(r=>setTimeout(r,30));
      if(document.querySelector('dialog[open]'))throw Error(document.querySelector('[role=status]').textContent);
      return result;
    }
  `);
  session=blank(name);
  session.apply({kind:'sheet.setRange',sheet,startCell:'A5',values:[['RV-2','Outer Bay',17.6,2,'sample']]});
  session.apply({kind:'sheet.setRowProperties',sheetId:sheet,row:5,height:48});

  const stamp=()=>session.readWorkbookView({view:'xlsx-agent-ast',selector:{scope:'sheet',sheetId:sheet},pinAst:true}).astStamp;
  const before=stamp();
  for(const edit of [true,false]){
    console.log('grid',edit,await evaluate('openBook('+edit+')'));
    for(const [sel,range] of [['[data-axis="row"][data-index="5"]','5:5'],['[data-axis="column"][data-index="3"]','C:C'],['td[data-cell="B5"]','B5'],
      ['td[data-cell="B5"]','A5:C5']]){
      const result=await evaluate('imageCase('+JSON.stringify(sel)+',"'+range+'",'+edit+')');
      console.log(range,result);assert.ok(result[0]>0&&result[1]>0);
    }
  }
  await delay(120);
  const outputs=await evaluate('downloads');
  console.log('V073 save',outputs);assert.equal(outputs.length,4);assert.ok(outputs.every(o=>o[3]==='image/png'));
  assert.match(outputs[0][0],/A5-E5.png$/);assert.equal(outputs[0][2],128);
  assert.match(outputs[1][0],/C1-C5.png$/);assert.match(outputs[2][0],/B5-B5.png$/);
  assert.match(outputs[3][0],/A5-C5.png$/);assert.equal(outputs[3][2],128);
  assert.deepEqual(before,stamp());
}finally{
  session?.close();
  socket?.close();
  if(proc.exitCode===null){const exited=once(proc,'exit');proc.kill();await exited}
  rmSync(profile,{recursive:true,force:true,maxRetries:3});
}
