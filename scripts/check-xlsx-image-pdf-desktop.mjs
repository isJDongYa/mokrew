// node_modules/.bin/electron scripts/check-xlsx-image-pdf-desktop.mjs
import {app,BrowserWindow} from 'electron';
import assert from 'node:assert/strict';
import {existsSync,readFileSync,rmSync,mkdtempSync} from 'node:fs';
import {spawn} from 'node:child_process';
import {tmpdir} from 'node:os';
import {join} from 'node:path';
import {buildSync} from 'esbuild';
import {getDocument} from 'pdfjs-dist/legacy/build/pdf.mjs';
import {imageRecognition} from '../dist/tree/node_modules/@mokrew/document/dist/canvas/imageRecognition.js';

const root=mkdtempSync(join(tmpdir(),'xlsx-image-pdf-'));
app.setPath('userData',root);app.dock?.hide();
app.commandLine.appendSwitch('disable-background-networking');
const ocr=imageRecognition(spawn,existsSync);
async function parse(bytes){
  const job=getDocument({data:new Uint8Array(bytes),verbosity:0,isEvalSupported:false});
  try{
    const pdf=await job.promise;
    const rows=[];
    for(let n=1;n<=pdf.numPages;n++){
      const page=await pdf.getPage(n);
      const text=(await page.getTextContent()).items.filter(i=>i.str);
      rows.push({width:page.view[2],height:page.view[3],text:text.map(t=>t.str).join(' '),x:text[0]?.transform[4],y:text[0]?.transform[5]});
    }
    return rows;
  }finally{await job.destroy()}
}
async function main(){
  await app.whenReady();
  const win=new BrowserWindow({show:false,width:760,height:830,webPreferences:{sandbox:true,contextIsolation:true,backgroundThrottling:false}});
  const run=text=>win.webContents.executeJavaScript(text);
  try{
    const script=buildSync({stdin:{resolveDir:process.cwd(),contents:`
      import {picturePdf} from './packages/growth.web/src/ui/sheet-image-pdf.ts';
      const files=['AZinc','AAlpha'].map((name,i)=>{
        const canvas=document.createElement('canvas');
        canvas.width=600;canvas.height=240;
        const ctx=canvas.getContext('2d');
        ctx.fillStyle='white';ctx.fillRect(0,0,600,240);
        ctx.fillStyle='black';ctx.font='bold 54px Arial';
        ctx.fillText(i?'Score 91':'Batch 42',75,125);
        return {name:name+'.png',mime:'image/png',base64:canvas.toDataURL().split(',')[1]};
      });
      const ask=(type,fields)=>new Promise(resolve=>{window.respond=reply=>{window.task=null;resolve(reply)};window.task={type,...fields}});
      window.mokrew={wordPrintPdf:()=>ask('pdf',{}),saveSheetPictures:items=>ask('save',{names:items.map(i=>i.name)})};
      const view={tools:{label:([z])=>z,app:{localRuntime:true,api:(name,args,signal,unused,local)=>{
        if(name!=='document.preview'||args.view!=='screenshot-ocr'||local!==true)throw Error('Unexpected OCR path');
        return ask('ocr',{base64:args.pngBase64});
      }}},files:(caption,extensions,next)=>window.pending=next(files),localData:{scope:{}}};
      const item=picturePdf(view,()=>undefined,async()=>({}));
      item.run();
      window.panel=()=>document.querySelector('dialog[open]');
      window.find=label=>panel().querySelector('[aria-label="'+label+'"]');
      window.click=label=>find(label).click();
      window.change=(label,value)=>{find(label).value=value;find(label).dispatchEvent(new Event('input'))};
      window.info=()=>panel().querySelector('[role=status]').textContent;
      click('添加图片');
    `},platform:'browser',bundle:true,write:false,format:'iife'}).outputFiles[0].text;
    await win.loadURL('data:text/html,<body></body>');
    for(const file of ['workbench','panels'])await win.webContents.insertCSS(readFileSync('packages/growth.web/assets/'+file+'.css','utf8'));
    await run(script);
    await run('window.pending');
    const processOutput=async(ocrOnly=false)=>{
      const result=[];
      for(let step=0;step<240;step++){
        const task=await run('window.task');
        if(!task){
          if(ocrOnly&&await run('!find("选择目录并导出").disabled'))return;
          await new Promise(r=>setTimeout(r,25));continue;
        }
        if(task.type==='pdf'){
          const bytes=await win.webContents.printToPDF({preferCSSPageSize:true,printBackground:true});
          result.push(await parse(bytes));
          await run('respond(new Uint8Array([37,80,68,70,45]))');
        }else if(task.type==='ocr'){
          const lines=await ocr.recognize(Buffer.from(task.base64,'base64'),[],[0,0,1,1]);
          assert.ok(lines.length);
          await run('respond('+JSON.stringify({content:{lines}})+')');
        }else{
          await run('respond({saved:task.names,directory:"fixture",conflicts:[]})');
          return {names:task.names,result};
        }
      }
      throw Error('Timeout: '+await run('info()'));
    };
    await run('change("页面边距","76");click("选择目录并导出")');
    const merged=await processOutput();
    assert.equal(merged.result.length,1);
    assert.deepEqual(merged.result[0].map(p=>p.text),['','']);
    assert.ok(merged.result[0][0].width<merged.result[0][0].height);
    await run('change("输出方式","split");click("选择目录并导出")');
    const split=await processOutput();
    assert.deepEqual(split.names,['AZinc.pdf','AAlpha.pdf']);
    assert.deepEqual(split.result.map(p=>p.length),[1,1]);
    if((await ocr.languages()).available){
      await run('change("输出方式","one");change("输出类型","text");click("本机识别文字")');
      await processOutput(true);
      await run('click("选择目录并导出")');
      const text=(await processOutput()).result[0];
      assert.match(text[0].text,/Batch\s*42/);
      assert.match(text[1].text,/Score\s*91/);
      for(const p of text)assert.ok(p.x>80&&p.x<180&&p.y>350&&p.y<480,JSON.stringify(p));
      console.log('V110 Vision OCR → searchable text at source location',text);
    }else console.log('V110 skipped: local OCR unavailable');
    await run('change("输出类型","image");change("每页排版","2");change("纸张方向","wide");change("滤镜","grayscale(1)");change("水印","custom");change("水印文字","TEST");click("选择目录并导出")');
    const marked=(await processOutput()).result[0];
    assert.equal(marked.length,1);assert.ok(marked[0].width>marked[0].height);
    assert.match(marked[0].text,/TEST/);
    await run('change("水印","none");click("选择目录并导出")');
    assert.equal((await processOutput()).result[0][0].text,'');
    console.log('V092/109/111/112 merged, split, wide, margins, watermark and two-up layout verified');
  }finally{win.destroy()}
}
const timer=setTimeout(()=>app.exit(1),90000);
main().then(()=>0,e=>{console.error(e);return 1}).then(status=>{
  clearTimeout(timer);
  try{rmSync(root,{recursive:true,force:true,maxRetries:5,retryDelay:100})}catch(e){console.error(e);status=1}
  app.exit(status);
});
