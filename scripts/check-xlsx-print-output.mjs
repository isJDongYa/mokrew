import {getDocument,OPS} from 'pdfjs-dist/legacy/build/pdf.mjs';
import {unzipSync} from 'fflate';
import assert from 'node:assert/strict';
import {spawn} from 'node:child_process';
import {once} from 'node:events';
import {existsSync,mkdtempSync,readFileSync,rmSync} from 'node:fs';
import {tmpdir} from 'node:os';
import {join,resolve} from 'node:path';
import {setTimeout as delay} from 'node:timers/promises';
import {build} from 'esbuild';
import {createEmptyXlsxDocumentSession as blank} from '../dist/tree/node_modules/@mokrew/growth.document.xlsx/dist/engine/xlsxRuntime/session.js';

const web=resolve('dist/tree/node_modules/@mokrew/growth.web'),sheet='workbook:sheet:1',name='preview.xlsx';
const code=(await build({entryPoints:[join(web,'dist/ui/sheet-print-output.js')],globalName:'local',bundle:true,write:false})).outputFiles[0].text;
const css=['workbench','panels'].map(n=>readFileSync(join(web,'assets',n+'.css'),'utf8')).join('\n');
const chrome=process.env.MOKREW_CHROME??(process.platform==='darwin'?'/Applications/Google Chrome.app/Contents/MacOS/Google Chrome':'/usr/bin/google-chrome');
assert.ok(existsSync(chrome),'Set MOKREW_CHROME to run the UI fixture');
const profile=mkdtempSync(join(tmpdir(),'mokrew-print-output-'));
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
  await call('Emulation.setDeviceMetricsOverride',{width:940,height:780,deviceScaleFactor:1,mobile:false});
  socket.addEventListener('message',async e=>{
    const message=JSON.parse(e.data);
    if(message.method!=='Runtime.bindingCalled')return;
    const {id,body}=JSON.parse(message.params.payload);
    try{
      const value=body.print?(await call('Page.printToPDF',{printBackground:true,preferCSSPageSize:true})).data:session.readWorkbookView(body);
      void evaluate('pending.get('+id+').resolve('+JSON.stringify(value)+')');
    }catch(error){void evaluate('pending.get('+id+').reject('+JSON.stringify(error.message)+')')}
  });
  await evaluate(code+';document.head.append(Object.assign(document.createElement("style"),{textContent:'+JSON.stringify(css)+'}));void 0');
  await evaluate(`
    var pending=new Map();
    function request(body){return new Promise((resolve,reject)=>{
      const id=pending.size;pending.set(id,{resolve,reject});ast(JSON.stringify({id,body}));
    })}
    function by(label){return [...document.querySelectorAll('[aria-label]')].find(c=>c.getAttribute('aria-label')===label&&c.getClientRects().length)}
    function fill(label,value){
      const c=by(label);if(!c)throw Error('Missing '+label);
      c.value=value;c.dispatchEvent(new Event('input',{bubbles:true}));
    }

    window.mokrew={wordPrintPdf:async()=>Uint8Array.from(atob(await request({print:true})),c=>c.charCodeAt(0))};
    var saved=[];
    HTMLAnchorElement.prototype.click=async function(){
      const blob=await (await fetch(this.href)).blob();
      const url=await new Promise(resolve=>{
        const reader=new FileReader();reader.onload=()=>resolve(reader.result);reader.readAsDataURL(blob);
      });
      saved.push({name:this.download,base64:url.split(',')[1]});
    };
    const abort=new AbortController();
    const args={name:'preview.xlsx',pages:[],current:{name:'Sheet1',id:'workbook:sheet:1'},
      visible:[{name:'Sheet1',id:'workbook:sheet:1'},{name:'Notes',id:'workbook:sheet:2'}],
      scope:'pages',selection:'A2:B2',read:request,resource:async()=>'',signal:abort.signal,t:zh=>zh};
    async function ready(){
      for(let i=0;i<120;i++){
        if(by('开始输出')&&!by('开始输出').disabled)return;
        await new Promise(r=>setTimeout(r,40));
      }
      throw Error(document.querySelector('[role=status]')?.textContent||'Disabled');
    }
    async function openOutput(edit,save=true){
      local.openSheetPrintOutput(args);
      await edit();await ready();
      const modal=document.querySelector('dialog[open]');
      if(modal.scrollWidth>modal.clientWidth+2)throw Error('Horizontal overflow');
      const result=[modal.querySelector('[role=status]').textContent];
      if(!by('下一页').disabled){by('下一页').click();result.push(modal.querySelector('[role=status]').textContent)}
      const count=saved.length;
      by(save?'开始输出':'取消').click();
      for(let i=0;i<100&&save&&saved.length===count;i++)await new Promise(r=>setTimeout(r,45));
      if(document.querySelector('dialog[open]'))throw Error(document.querySelector('[role=status]').textContent);
      if(save&&count===saved.length)throw Error('Missing download');
      if(!save&&count!==saved.length)throw Error('Unexpected download');
      return result;
    }
    async function colors(encoded){
      const img=new Image();img.src='data:image/png;base64,'+encoded;await img.decode();
      const canvas=document.createElement('canvas');canvas.width=img.width;canvas.height=img.height;
      const ctx=canvas.getContext('2d');ctx.drawImage(img,0,0);
      const bytes=ctx.getImageData(0,0,img.width,img.height).data;
      let colored=0,black=0,middle=0;
      for(let i=0;i<bytes.length;i+=4){
        if(bytes[i]!==bytes[i+1]||bytes[i]!==bytes[i+2])colored++;
        if(bytes[i]===0)black++;else if(bytes[i]!==255)middle++;
      }
      return {colored,black,middle,width:img.width,height:img.height};
    }
  `);
  session=blank(name);
  const second='workbook:sheet:2';
  session.apply({kind:'workbook.addSheet',name:'Notes'});
  for(const [id,text,paperSize,orientation] of [[sheet,'Review',9,'portrait'],[second,'Remarks',1,'landscape']]){
    session.apply({kind:'sheet.setRange',sheet:id,startCell:'A1',values:[[text,'Units'],['Report',18],['Ship',22]]});
    session.apply({kind:'sheet.setRangeStyle',sheetId:id,range:'A2:B2',style:{fill:{pattern:'solid',foreground:{kind:'rgb',rgb:'FF22BBCC'}}}});
    session.apply({kind:'sheet.setPrintSettings',sheetId:id,pageSetup:{paperSize,orientation}});
  }
  const stamp=()=>session.readWorkbookView({view:'xlsx-agent-ast',pinAst:true,selector:{scope:'sheet',sheetId:sheet}}).astStamp;
  const before=stamp();
  const run=(edit='',save=true)=>evaluate('openOutput(async()=>{'+edit+'},'+save+')');
  const file=async()=>Buffer.from(await evaluate('saved.at(-1).base64'),'base64');
  async function inspect(){
    const raw=await file();
    const task=getDocument({data:new Uint8Array(raw),useSystemFonts:true});const pdf=await task.promise;
    const pages=[];
    for(let i=1;i<=pdf.numPages;i++){
      const page=await pdf.getPage(i);
      const text=(await page.getTextContent()).items.map(item=>item.str).join('');
      const bitmaps=(await page.getOperatorList()).fnArray.filter(n=>n===OPS.paintImageXObject||n===OPS.paintInlineImageXObject).length;
      pages.push({size:page.view.slice(2),text,bitmaps});
    }
    await task.destroy();
    return pages;
  }
  await run('',false);assert.equal(await evaluate('saved.length'),0);
  const normal=await run('fill("水印设置","custom")');
  const originals=await inspect();
  console.log('V101/V105',normal,originals);
  assert.equal(originals.length,2);assert.match(originals[0].text,/Review/u);assert.match(originals[1].text,/Remarks/u);
  for(const p of originals)assert.match(p.text,/严禁复制/u);
  const scan=await run('fill("输出类型","scan")');
  const raster=await inspect();
  console.log('V104',scan,raster);
  assert.deepEqual(raster.map(p=>p.size),originals.map(p=>p.size));
  assert.deepEqual(raster.map(p=>p.text),['','']);assert.ok(raster.every(p=>p.bitmaps>0));
  await run('fill("输出类型","png")');
  const batch=unzipSync(await file());
  assert.equal(Object.keys(batch).length,2);assert.match(Object.keys(batch)[1],/Notes/u);
  const plain='fill("输出类型","png");fill("输出范围","sheet");';
  await run(plain);
  const base=await file();
  const sizes=()=>evaluate('colors(saved.at(-1).base64)');
  const full=await sizes();
  assert.ok(full.colored>0);
  await run(plain+'fill("输出品质","1");fill("输出颜色","grey")');
  const grey=await sizes();assert.equal(grey.colored,0);assert.ok(grey.middle>0);
  assert.equal(full.width,2*grey.width);assert.equal(full.height,2*grey.height);
  await run(plain+'fill("输出颜色","mono")');
  assert.equal((await sizes()).middle,0);
  const marked=plain+'fill("水印设置","custom");by("平铺").click();fill("水印文字","保密文件");fill("不透明度（%）","41");fill("角度（°）","330");fill("字号（0 自动）","12");';
  await run(marked);assert.notDeepEqual(await file(),base);
  await run(marked+'fill("水印设置","none")');assert.deepEqual(await file(),base);
  await run(plain+'fill("输出范围","selection")');
  assert.equal((await sizes()).height*3,full.height);
  console.log('V102/V106–108',Object.keys(batch),full,grey);
  assert.deepEqual(stamp(),before);session.close();
}finally{
  socket?.close();
  if(proc.exitCode===null){const exited=once(proc,'exit');proc.kill();await exited}
  rmSync(profile,{recursive:true,force:true,maxRetries:3});
}
