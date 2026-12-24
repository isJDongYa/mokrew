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
import {once} from 'node:events';
import {createHash} from 'node:crypto';
import {existsSync,mkdirSync,readFileSync,renameSync,writeFileSync,readdirSync} from 'node:fs';
import {join} from 'node:path';
import {owner,tool,page,action} from './check-pdf-core-metrics-desktop.mjs';

const file='arch07-R417-6664a25f.pdf';
const hash=bytes=>createHash('sha256').update(bytes).digest('hex');
export const viewLifetimeFixtures=[file];

async function peer(ctx,worker){
  const {instance,marker}=ctx.openPeer();
  let socket;
  try{
    const port=await ctx.until(()=>existsSync(marker)&&readFileSync(marker,'utf8').split(/\r?\n/)[0],'peer browser');
    const address='http://127.0.0.1:'+port+'/json/list';
    const target=await ctx.until(async()=>(await (await fetch(address)).json())
      .find(v=>v.type==='page'&&v.url===ctx.host.address.url+'/'),'second local view');
    socket=new WebSocket(target.webSocketDebuggerUrl);
    await once(socket,'open');
    let sequence=0;
    const call=(method,params)=>new Promise((resolve,reject)=>{
      const id=++sequence;
      const done=(fn,value)=>{
        clearTimeout(timeout);socket.removeEventListener('message',answer);fn(value);
      };
      function answer(event){
        const message=JSON.parse(event.data);
        if(message.id!==id)return;
        if(message.error)done(reject,new Error(message.error.message));
        else done(resolve,message.result);
      }
      const timeout=setTimeout(()=>done(reject,new Error('Peer timeout '+method)),8000);
      socket.addEventListener('message',answer);
      socket.send(JSON.stringify({id,method,params}));
    });
    const evaluate=async expression=>{
      const result=await call('Runtime.evaluate',{expression,returnByValue:true,awaitPromise:true});
      if(result.exceptionDetails)throw new Error(result.exceptionDetails.exception?.description);
      return result.result.value;
    };
    await call('Emulation.setDeviceMetricsOverride',{width:1530,height:960,deviceScaleFactor:1,mobile:false});
    const shoot=async label=>{
      const result=await call('Page.captureScreenshot',{format:'png'});
      writeFileSync(join(ctx.savedChecklistSamples,'peer-'+label+'.png'),Buffer.from(result.data,'base64'));
    };
    await worker({evaluate,shoot,pid:instance.pid});
  }finally{
    socket?.close();
    if(instance.exitCode===null){
      const exited=once(instance,'exit');
      instance.kill();await exited;
    }
  }
}
export async function checkPdfViewPair(ctx){
  const {activeDocument,host,project,savedChecklistSamples:out,openOffice,hit,ui,until,shot,evaluate}=ctx;
  await ctx.resize(1530,960);await owner(ctx);
  await openOffice(file,page(1));
  const id=await activeDocument();
  const status=()=>host.runtime.dispatch('document.status',{id});
  const initial=await status();
  const controls='.document-reading-controls:not([hidden]) ';
  const read='(()=>{const q=s=>document.querySelector(s);return {'+
    'id:q(".tab[data-active=true]")?.dataset.documentId,'+
    'revision:q(".pdf-stage[data-page=\\"1\\"] .pdf-surface")?.dataset.pdfRevision,'+
    'hand:Boolean(q("[data-pdf-pan]")),zoom:q(".document-reading-controls input[data-zoom]")?.value,'+
    'text:q(".pdf-stage .pdf-text")?.textContent}})()';
  const report={file,source:hash(readFileSync(join(project,file))),id,steps:[]};
  await peer(ctx,async other=>{
    report.windows=[ctx.desktopPid,other.pid];
    assert.notEqual(...report.windows);
    const fileItem=ui('.file-row[aria-label="'+file+'"]');
    const ready=()=>other.evaluate('Boolean('+fileItem+')');
    const rail=ui('#activity [data-rail-view="files"]');
    await until(()=>other.evaluate('Boolean('+rail+')'),'peer file navigator');
    await owner({...ctx,evaluate:other.evaluate,
      rail:view=>other.evaluate(ui('#activity [data-rail-view="'+view+'"]')+'.click()'),
      selectChat:value=>other.evaluate(ui('[data-session="'+value+'"] .tree-label')+'.click()')});
    await until(ready,'same file in the second window').catch(async error=>{
      await other.shoot('failed-file-tree');throw error;
    });
    await other.evaluate(fileItem+'.click()');
    const second=()=>other.evaluate(read);
    const first=()=>evaluate(read);
    const record=async(label,needle)=>{
      const both=await until(async()=>{
        const [a,b]=await Promise.all([first(),second()]);
        return a.id===id&&b.id===id&&a.revision!==undefined&&a.revision===b.revision&&
          a.text?.includes(needle)&&b.text?.includes(needle)&&{a,b};
      },label).catch(async error=>{
        console.log('states',await first(),await second());
        await other.shoot('peer-stalled');throw error;
      });
      const {revision,dirty,cursor}=await status();
      report.steps.push({label,revision,dirty,cursor,...both});
      writeFileSync(join(out,'views.json'),JSON.stringify(report,null,2)+'\n');
      console.log(label,revision,both.a.zoom,both.b.zoom);
      return both;
    };
    const start=await record('matching revision','ALPHA 417');
    await hit('choose hand',controls+action('拖动画布'));
    await hit('zoom only this view',controls+action('放大'));
    await until(async()=>{const v=await first();return v.hand&&v.zoom!==start.a.zoom},'first view adjusted');
    const different=await record('view only','ALPHA 417');
    assert.deepEqual(different.b,start.b);
    assert.notEqual(different.a.zoom,different.b.zoom);
    assert.equal(different.a.hand,true);
    assert.equal(different.b.hand,false);
    assert.equal((await status()).revision,initial.revision);
    assert.equal((await status()).dirty,false);
    await shot('first-reader');await other.shoot('second-reader');
    await hit('enable editing','button.document-mode[aria-label="编辑"]');
    await until(async()=>(await status()).mode==='edit','native editing');
    const query=async()=>(await tool(ctx,'document_read',{id,pdf:{scope:'text',page:1}})).content;
    const target=(await query()).items[0].editTarget;
    await tool(ctx,'document_edit',{id,revision:(await status()).revision,requestId:'pair-change',
      command:{kind:'pdf.replaceText',pageNumber:1,target,text:'ALPHA 418'}});
    await record('shared edit','ALPHA 418');
    for(const [label,text]of [['撤销','ALPHA 417'],['重做','ALPHA 418']]){
      await hit(label,'.office-quick-actions '+action(label)+':enabled');
      await record(label,text);
    }
    const active=await query();
    assert.equal(active.items[0].text,'ALPHA 418');
    assert.equal(String(active.revision),report.steps.at(-1).a.revision);
    await host.runtime.dispatch('document.save',{id});
    await record('shared save','ALPHA 418');
    await shot('first-edited');await other.shoot('second-edited');
  });
  await ctx.reopenSavedOffice(file,page(1));
  const latest=await activeDocument();
  const current=await tool(ctx,'document_read',{id:latest,pdf:{scope:'text',page:1}});
  assert.equal(current.content.items[0].text,'ALPHA 418');
  const bytes=readFileSync(join(project,file));
  writeFileSync(join(out,'cold.pdf'),bytes);
  report.cold={id:latest,text:current.content.items[0].text,digest:hash(bytes)};
  writeFileSync(join(out,'views.json'),JSON.stringify(report,null,2)+'\n');
}

export async function checkPdfPrintLifetime(ctx){
  const {activeDocument,host,project,savedChecklistSamples:out,openOffice,hit,ui,until,shot,evaluate,call}=ctx;
  await ctx.resize(1530,960);await owner(ctx);
  const dir=join(project,'print-output');
  mkdirSync(dir,{recursive:true});
  const source=join(project,file),printed=join(dir,file.replace('.pdf','-print.pdf'));
  const report={file,source:hash(readFileSync(source)),steps:[]};
  const dialog='dialog.pdf-print-preview[open]';
  const toolbar=caption=>hit(caption,dialog+' .panel-toolbar '+action(caption)+':enabled');
  await call('Page.setDownloadBehavior',{behavior:'allow',downloadPath:dir});
  const docs=host.runtime.tree.startById('mokrew.documents');
  const format=host.runtime.tree.startById('mokrew.document.pdf');
  const title='.tab button.title[aria-label='+JSON.stringify(file)+']';
  for(const cancelled of [false,true]){
    if(cancelled) {
      await ctx.toggleMax(false);
      if(!await evaluate('Boolean('+ui('.file-list')+')'))await ctx.rail('files');
    }
    await openOffice(file,page(1));
    const id=await activeDocument();
    const live=format.get(id);
    const sourceRevision=live.native.ast().revision;
    const record={cancelled,id,sourceRevision,afterClose:[],disk:hash(readFileSync(source))};
    const restore=[];
    let closed=false;
    for(const [target,key] of [[docs,'preview'],[format,'project'],[format,'asset'],[live.native,'ast']]){
      const fn=target[key];
      if(typeof fn!=='function')continue;
      const had=Object.hasOwn(target,key);
      target[key]=function(...args){
        if(closed&&(target===live.native||args[0]===id))record.afterClose.push(key);
        return fn.apply(this,args);
      };
      restore.push(()=>{if(had)target[key]=fn;else delete target[key]});
    }
    try{
      await hit('preview as print pages','.document-reading-controls:not([hidden]) '+action('打印预览'));
      await until(()=>evaluate('Boolean('+ui(dialog+' '+action('导出打印版 PDF')+':enabled')+') && Boolean('+
        ui(dialog+' [data-pdf-print-page="1"] img')+'?.naturalWidth)'),'print-ready pages');
      await evaluate('performance.clearMeasures("mokrew.pdf.print.publish");performance.clearMeasures("mokrew.pdf.print.encode");performance.clearMeasures("mokrew.pdf.print.mount")');
      await evaluate('(()=>{const original=HTMLImageElement.prototype.decode;const gate=Promise.withResolvers();'+
        'window.printGuard={pending:0,release:()=>{HTMLImageElement.prototype.decode=original;gate.resolve()}};'+
        'HTMLImageElement.prototype.decode=async function(){await original.call(this);if(this.closest(".pdf-print-export")){'+
        'window.printGuard.pending++;await gate.promise}};})()');
      await toolbar('导出打印版 PDF');
      await until(()=>evaluate('window.printGuard.pending>0'),'mounted output');
      record.pending=await evaluate('window.printGuard.pending');
      assert.equal(existsSync(printed),false);
      await evaluate(ui(title+' ~ .tab-close')+'.click()');
      await until(()=>evaluate('!'+ui(title)),'last tab closed');
      await host.runtime.dispatch('document.discard',{id});
      assert.throws(()=>format.get(id));
      closed=true;
      record.views=await evaluate('document.querySelectorAll(".tab[data-document-id]").length');
      assert.equal(record.views,0);
      await shot('closed-during-print-'+cancelled);
      if(cancelled)await toolbar('关闭');
      await evaluate('window.printGuard.release()');
      await until(()=>evaluate('!document.querySelector(".pdf-print-export")'),'print surfaces released',30000);
      if(!cancelled){
        await until(()=>existsSync(printed)&&readFileSync(printed).subarray(-128).toString('latin1').trimEnd().endsWith('%%EOF'),
          'print completion after last view',30000);
        record.published=hash(readFileSync(printed));
        renameSync(printed,join(out,'after-close.pdf'));
      }
      await until(()=>evaluate('!'+ui(dialog)),'print dialog closed');
      record.events=await evaluate('performance.getEntriesByType("measure").filter(v=>v.name.startsWith("mokrew.pdf.print.")).map(v=>v.name)');
      assert.deepEqual(record.afterClose,[]);
      assert.equal(record.disk,report.source);
      assert.equal(hash(readFileSync(source)),report.source);
      assert.deepEqual(readdirSync(dir),[]);
      for(const step of ['mount','encode','publish']){
        assert.equal(record.events.filter(v=>v==='mokrew.pdf.print.'+step).length,cancelled?0:1);
      }
      report.steps.push(record);
      writeFileSync(join(out,'lifetime.json'),JSON.stringify(report,null,2)+'\n');
      console.log(cancelled?'cancelled':'published',record.views,record.pending);
    }finally{
      for(const undo of restore)undo();
      await evaluate('window.printGuard?.release()');
    }
  }
}

export const mixedPrintFixtures=['arch07-mixed-print-d5d3ec8b64de47.pdf'];
export const occludedPrintFixtures=['arch07-white-overlay-b60bf29435f1fd.pdf'];
export const checkPdfMixedPrint=ctx=>printRegions(ctx,mixedPrintFixtures[0],false);
export const checkPdfOccludedPrint=ctx=>printRegions(ctx,occludedPrintFixtures[0],true);
async function printRegions(ctx,name,occluded){
  const {host,project,savedChecklistSamples:out,openOffice,hit,ui,until,shot,evaluate,call}=ctx;
  await ctx.resize(1530,960);await owner(ctx);
  const folder=join(project,'mixed-print');
  mkdirSync(folder,{recursive:true});
  const source=join(project,name),printed=join(folder,name.replace('.pdf','-print.pdf'));
  const report={name,source:hash(readFileSync(source))};
  const dialog='dialog.pdf-print-preview[open]';
  const toolbar=caption=>hit(caption,dialog+' .panel-toolbar '+action(caption)+':enabled');
  await call('Page.setDownloadBehavior',{behavior:'allow',downloadPath:folder});
  await openOffice(name,page(1));
  const id=await ctx.activeDocument();
  const snapshot=async()=>host.runtime.dispatch('document.status',{id});
  const {revision}=await snapshot();
  await hit('print separated text and transparency','.document-reading-controls:not([hidden]) '+action('打印预览'));
  await until(()=>evaluate('Boolean('+ui(dialog+' '+action('导出打印版 PDF')+':enabled')+') && Boolean('+
      ui(dialog+' [data-pdf-print-page="2"] img')+'?.naturalWidth)'),'print both sheets');
  report.sheets=await evaluate('Array.from(document.querySelectorAll("dialog[open] [data-pdf-print-page]"),s=>({'+
    'page:s.dataset.pdfPrintPage,region:JSON.parse(s.dataset.pdfPrintRegion||"null"),width:s.querySelector("img").naturalWidth}))');
  await shot('mixed-preview');
  await toolbar('导出打印版 PDF');
  await until(()=>existsSync(printed)&&readFileSync(printed).subarray(-128).toString('latin1').trimEnd().endsWith('%%EOF'),
    'mixed-page publication',30000);
  report.printed=hash(readFileSync(printed));
  renameSync(printed,join(out,'mixed.pdf'));
  await toolbar('关闭');
  assert.equal((await snapshot()).revision,revision);
  assert.equal(hash(readFileSync(source)),report.source);
  writeFileSync(join(out,'mixed.json'),JSON.stringify(report,null,2)+'\n');
  assert.equal(report.sheets.length,2);
  if(occluded){
    assert.equal(report.sheets[0].region,null,'a white overpaint must stay above the covered glyphs');
  }else{
    assert.ok(report.sheets[0].region.paths>8);
    assert.deepEqual(report.sheets[0].region.ops,[3]);
  }
  assert.equal(report.sheets[1].region,null);
}
