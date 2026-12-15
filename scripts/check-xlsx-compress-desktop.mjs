// node_modules/.bin/electron scripts/check-xlsx-compress-desktop.mjs <xlsx fixtures> <RIMG>
import assert from 'node:assert/strict';
import {app,BrowserWindow} from 'electron';
import {buildSync} from 'esbuild';
import {zipSync,unzipSync} from 'fflate';
import {mkdtempSync,readFileSync,rmSync} from 'node:fs';
import {join} from 'node:path';
import {tmpdir} from 'node:os';
import {createXlsxDocumentSession as open} from '../dist/tree/node_modules/@mokrew/growth.document.xlsx/dist/engine/xlsxRuntime/session.js';

const [fixtures,dir]=process.argv.slice(2),file='pre154.xlsx',view='sheet-compressed-copy',options={preview:false};
const fixture=name=>readFileSync(join(fixtures,name));
const root=mkdtempSync(join(tmpdir(),'mokrew-compact-'));
app.setPath('userData',root);app.dock?.hide();
app.commandLine.appendSwitch('disable-background-networking');
async function main(){
  const source=readFileSync(join(dir,file));
  const imgs=fixture('xlsx-97-native-worksheet-images.xlsx');
  for(const s of [open('signed.xlsx',fixture('xlsx-37-signed-intake-custody.xlsx'),options),
    open(file,imgs,{...options,encryptedSource:true})]){
    assert.throws(()=>s.readWorkbookView({view}),/加密或签名/);s.close();
  }
  const seed=zipSync(unzipSync(imgs),{level:0});
  const plain=open(file,seed,options);
  plain.serialize();
  const receipt=plain.outputReceipt();
  const result=plain.readWorkbookView({view,export:true});
  assert.ok(result.compressedSize<seed.length);
  const zipped=Buffer.from(result.base64,'base64');
  assert.deepEqual(unzipSync(zipped),unzipSync(seed));
  assert.deepEqual(plain.outputReceipt(),receipt);
  plain.acceptSaved(receipt);
  const again=open(file,zipped,options);
  assert.equal(again.readWorkbookView({view,export:true}).base64,undefined);
  again.close();plain.close();
  const s=open(file,source,options);
  const info=s.readWorkbookView({view,inspect:true});
  const [item]=info.pictures;
  assert.ok(item.size>200000);
  const original=s.ast().worksheets.get(item.sheetId).drawings[0];
  assert.throws(()=>s.readWorkbookView({view,expected:info.expected,replacements:[{...item,drawingId:'bad'}]}));
  await app.whenReady();
  const win=new BrowserWindow({show:false,width:560,height:690,webPreferences:{sandbox:true,contextIsolation:true,backgroundThrottling:false}});
  try{
    const bundle=buildSync({stdin:{resolveDir:process.cwd(),contents:`
      import {sheetCompressCopy} from './packages/growth.web/src/ui/sheet-compress-copy.ts';
      const read=req=>new Promise(resolve=>{window.req=req;window.reply=v=>{window.req=null;resolve(v)}});
      window.launch=()=>sheetCompressCopy({label:pair=>pair[0]},read).run();
      window.statusLine=()=>document.querySelector('[role=status]')?.textContent;
      window.control=name=>document.querySelector('[aria-label="'+name+'"]');
      window.setMethod=key=>{const c=control('压缩方式');c.value=key;c.dispatchEvent(new Event('input'))};
      URL.createObjectURL=blob=>{window.file=blob;return 'blob:fixture'};
      HTMLAnchorElement.prototype.click=function(){window.output=this.download};
    `},platform:'browser',bundle:true,write:false,format:'iife'}).outputFiles[0].text;
    await win.loadURL('data:text/html;charset=utf-8,<html><body></body></html>');
    const run=e=>win.webContents.executeJavaScript(e);
    await run(bundle);
    const pump=async(exp,until)=>{
      await run(exp);
      for(let i=0;i<300;i++){
        const req=await run('window.req');
        if(req){
          const reply=s.readWorkbookView(req);
          await run('reply('+JSON.stringify(reply)+')');
        }
        if(await run(until))return;
        await new Promise(r=>setTimeout(r,10));
      }
      throw Error('Timed out '+await run('statusLine()'));
    };
    const ready="!control('另存为副本').disabled";
    await pump('launch()',ready);
    const estimate=await run('statusLine()');
    await pump("setMethod('custom')",ready);
    await pump("control('目标体积 KB').value='1';setMethod('size')","statusLine().includes('无法达到目标体积')");
    assert.equal(await run(ready),false);
    await pump("setMethod('quality')",ready);
    await pump("control('另存为副本').click()","!!window.output");
    assert.equal(await run('output'),'pre154（已压缩）.xlsx');
    const bytes=Buffer.from(await run('file.arrayBuffer()'));
    assert.ok(bytes.length<source.length);
    assert.ok(estimate.includes((bytes.length/1024).toFixed(2)));
    const after=open(file,bytes,options);
    const demo=after.ast().worksheets.get('workbook:sheet:1');
    const formula=demo.cells.find(c=>c.reference==='C18');
    assert.equal(formula.formula.text,'A18*2');assert.equal(formula.content.value,6);
    const [drawing]=after.ast().worksheets.get(item.sheetId).drawings;
    assert.equal(drawing.resourceDiagnostic,undefined);
    assert.deepEqual(drawing.anchor,original.anchor);
    const media=Buffer.from(unzipSync(bytes)[drawing.resourcePartPath]);
    const pixels=[media.readUInt32BE(16),media.readUInt32BE(20)];
    assert.deepEqual(pixels,[1088,748]);
    after.close();
    assert.deepEqual(Buffer.from(s.serialize()),source);
    s.apply({kind:'sheet.setCell',sheet:'workbook:sheet:1',cell:'Z20',value:19});
    assert.throws(()=>s.readWorkbookView({view,expected:info.expected}),{code:'XLSX_STALE_REVISION'});
    assert.equal(s.undo(),true);
    console.log('V103',source.length,bytes.length,pixels,formula.formula.text,formula.content.value,estimate);
  }finally{win.destroy();s.close()}
}
main().then(()=>0,e=>{console.error(e);return 1}).then(code=>{
  rmSync(root,{recursive:true,force:true,maxRetries:4});app.exit(code);
});
