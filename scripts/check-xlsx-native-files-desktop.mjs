import assert from 'node:assert/strict';
import {execFile} from 'node:child_process';
import {createHash} from 'node:crypto';
import {readFileSync,realpathSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {promisify} from 'node:util';
import {filePanelFixtures} from './check-xlsx-file-panel-desktop.mjs';
import {homeTools} from './check-xlsx-home-tools-desktop.mjs';
export {filePanelFixtures};
const run=promisify(execFile);
function report(ctx,name,data){
 console.log('Verified',name,JSON.stringify(data));
 if(ctx.savedChecklistSamples)writeFileSync(join(ctx.savedChecklistSamples,name+'.json'),JSON.stringify(data,null,2));
}
async function setup(ctx){
 assert.ok(process.platform==='darwin'&&process.env.MOKREW_XLSX_NATIVE_WINDOW==='1','requires an isolated visible macOS test desktop');
 const [first,second]=filePanelFixtures;
 const t=await homeTools(ctx,'native-files',first);
 const digest=name=>createHash('sha256').update(readFileSync(join(ctx.project,name))).digest('hex');
 return {first,second,t,digest};
}
export async function checkNativeWorkbookLocation(ctx){
 const {first,second,t,digest}=await setup(ctx);
 const tab=name=>'.tab[data-file-tab=true]:has(button.title[aria-label='+JSON.stringify(name)+'])';
 const menus='.sheet-file-tab-menu ';
 const before=[digest(first),digest(second)];
 const id=await ctx.activeDocument();
 await t.click('.document-ribbon .office-file-menu');
 await t.click('.sheet-file-panel '+t.button('打开文件'));
 await t.click('.path-picker[open] .path-picker-row[data-path$="/'+second+'"]');
 await t.click('.path-picker[open] .path-picker-accept');await t.wait(tab(second)+'[data-active=true]');
 await t.click(tab(first)+' button.title');await t.wait(tab(first)+'[data-active=true]');
 const path=realpathSync(join(ctx.project,second));
 const point=await ctx.mousePoint(tab(second)+' button.title');
 for(const type of ['mousePressed','mouseReleased'])await ctx.call('Input.dispatchMouseEvent',{type,...point,button:'right',clickCount:1});
 const reveal=menus+t.button('打开文件位置');
 await t.wait(reveal);await t.shot('xlsx-native-file-context');
 const commands=await t.evaluate('Array.from(document.querySelectorAll(".sheet-file-tab-menu button"),n=>n.ariaLabel)');
 for(const name of ['保存','另存为','打开文件位置','属性','固定标签','在新的工作区中打开','关闭','全部'])assert.ok(commands.includes(name),name);
 await t.click(reveal);await t.gone(reveal);
 const probe=process.env.MOKREW_XLSX_NATIVE_PRINT_PROBE;
 const observed=(await run(probe,[String(ctx.desktopPid),path],{timeout:15500})).stdout.trim();
 assert.equal(observed,'selected','Finder selected the inactive workbook');
 await t.wait(tab(first)+'[data-active=true]');assert.equal(await ctx.activeDocument(),id);
 await t.select('C5');await t.shot('xlsx-native-file-return');
 assert.deepEqual([digest(first),digest(second)],before);
 report(ctx,'U-A06',{first,second,before,commands,path,observed,active:first,cell:'C5'});
}
export async function checkNativeWorkbookPrint(ctx){
 const {first,t,digest}=await setup(ctx);
 const probe=process.env.MOKREW_XLSX_NATIVE_PRINT_PROBE;
 assert.ok(probe,'compile scripts/check-xlsx-print-macos.swift and supply the executable path');
 const before=digest(first),initial=await t.status();
 await t.select('C5');
 const panel='.sheet-file-panel ';
 const launch=async()=>{await t.click('.document-ribbon .office-file-menu');await t.wait(panel+t.button('打印'))};
 const proofs=[];
 for(const source of ['file','quick']){
   await ctx.call('Page.bringToFront');
   if(source==='file')await launch();
   const trigger=(source==='file'?panel:'.office-quick-actions ')+t.button('打印');
   await t.wait(trigger);await t.shot('xlsx-native-'+source+'-source');
   await t.evaluate(`(()=>{
     window.workbookPrintFrames=[];
     const observer=new MutationObserver(()=>{
       const frame=document.querySelector('.office-print-frame');
       if(!frame)return;
       observer.disconnect();
       const inspect=()=>{const pages=frame.contentDocument.querySelectorAll('.sheet-paper-surface').length;
         if(pages)window.workbookPrintFrames.push(pages)};
       new MutationObserver(inspect).observe(frame.contentDocument,{childList:true,subtree:true});
       inspect();
     });
     observer.observe(document.body,{childList:true});
   })()`);
   const [click,observed]=await Promise.allSettled([
     ctx.mouseClick(trigger),
     run(probe,[String(ctx.desktopPid)],{timeout:25000,encoding:'utf8'}),
   ]);
   if(observed.status==='rejected')throw observed.reason;
   if(click.status==='rejected'&&!String(click.reason).includes('Window script timed out: Input.dispatchMouseEvent'))throw click.reason;
   const result=JSON.parse(observed.value.stdout);
   assert.equal(result.pid,ctx.desktopPid);
   assert.ok(result.pdf&&result.print&&result.cancelled,JSON.stringify(result));
   await t.gone('.office-print-frame');await t.wait(t.grid+' td[data-cell=C5].worksheet-active-cell');
   const pages=await t.evaluate('Math.max(0,...window.workbookPrintFrames)');
   assert.ok(pages>0);
   proofs.push({source,pages,...result});
   await t.shot('xlsx-native-'+source+'-return');
 }
 await launch();await t.click(panel+t.button('打印预览'));await t.wait('.worksheet-print:not([hidden]) .sheet-paper-surface');
 await t.esc();await t.wait(t.grid+' td[data-cell=C5].worksheet-active-cell');
 assert.equal((await t.status()).revision,initial.revision);assert.equal(digest(first),before);
 report(ctx,'U-A11',{first,before,proofs,revision:initial.revision,active:'C5'});
}
