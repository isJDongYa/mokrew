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
// Shared physical input, editor width, page state and save/reopen checks.
import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { copyFileSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { editReady, page, tool } from './check-pdf-core-metrics-desktop.mjs';
import { compactPdfEditor } from './check-pdf-local-desktop.mjs';

export {
  pdfLocalTextFixtures as draftFinalizeFixtures,
  pdfLocalSearchFixtures as pageFixtures,
  pdfOcrCommitFixtures as offlineScanFixtures,
} from './check-pdf-local-desktop.mjs';
export const taggedGrid = ['pdf-84-tagged-and-ruled-table-conversion.pdf'];

const target='.document-body.pdf-document';
export const hash=bytes=>createHash('sha256').update(bytes).digest('hex');
export const tab=name=>'.document-ribbon [role=tab][aria-label="'+name+'"]';

export function profile(ctx,compact) {
  const {evaluate,ui,shot,savedChecklistSamples}=ctx;
  const events=[];
  const checkSize=async()=>{
    if(compact)await compactPdfEditor(ctx);
    const [width,height,editor]=await evaluate(`[innerWidth,innerHeight,${ui('[data-window="editor"] .document-pane')}.getBoundingClientRect().width]`);
    console.log('window',width,height,editor);
    if(compact)assert.ok(Math.abs(editor-416)<2,'416 DIP');
    else assert.deepEqual([width,height],[1460,980]);
  };
  const record=async (name,where,details={})=>{
    const view=await evaluate(`(()=>{
      const pane=${ui('[data-window=editor] .document-pane')},focus=document.activeElement;
      const describe=e=>e && [e.tagName,e.getAttribute('aria-label'),e.className?.baseVal??e.className];
      const point=${JSON.stringify(where)??'null'};
      const caption=${ui('.pdf-page-status')}?.textContent;
      const slot=document.querySelector('.pdf-stage[data-page="'+(parseInt(caption,10)||1)+'"]');
      return {window:[innerWidth,innerHeight],scale:devicePixelRatio,pane:pane.getBoundingClientRect().width,
        theme:document.documentElement.dataset.theme,zoom:${ui('.pdf-zoom-status')}?.textContent,
        tool:${ui(target)}?.dataset.pdfTool,focus:describe(focus),hit:point&&describe(document.elementFromPoint(point.x,point.y)),
        page:slot?.dataset.page,caption,
        selection:getSelection().toString(),run:${ui('.pdf-context-range')}?.textContent};
    })()`);
    const id=await ctx.activeDocument();
    const status=await ctx.host.runtime.dispatch('document.status',{id});
    const damaged=(details.file??details.source)==='partially-damaged-scan.pdf' && view.page==='1' &&
      await evaluate('Boolean('+ui('.pdf-stage[data-page="1"] .pdf-page-error')+')');
    const projection=await ctx.host.runtime.dispatch('document.preview',{id,page:Number(view.page)||1}).catch(error=>{
      if(!damaged||!error.message.includes('15 0 R'))throw error;
      return {error:error.message};
    });
    // A conversion test opens the published DOCX, XLSX or PPTX in its
    // native editor. Those previews have no PDF pages or PDF AST revision.
    const page=projection.content?.pages?.[0];
    if(!page && !projection.error)assert.match(details.name??details.file??details.source,/\.(docx|xlsx|pptx)$/i);
    events.push({name,view,id,revision:status.revision,ast:projection.content?.astRevision,pageNumber:page?.pageNumber,
      rotation:page?(page.rotation??0):undefined,pageError:projection.error,cursor:status.cursor,dirty:status.dirty,where,details});
    writeFileSync(join(savedChecklistSamples,'trace.json'),JSON.stringify(events,null,2));
    await shot('pdf-tools-'+name);
  };
  return {record,checkSize};
}

export const prepare=async(ctx,compact,file,number=1)=>{
  await editReady(ctx,file,number);
  const {checkSize,record}=profile(ctx,compact);
  await checkSize();
  const {host,activeDocument,project,savedChecklistSamples}=ctx;
  const query=async(scope,params={})=>(await tool(ctx,'document_read',{id:await activeDocument(),pdf:{scope,...params}})).content;
  const status=async()=>host.runtime.dispatch('document.status',{id:await activeDocument()});
  const path=join(project,file),source=hash(readFileSync(path));
  let prior=source;
  const persist=async name=>{
    assert.equal(hash(readFileSync(path)),prior);
    await ctx.saveDocument();
    copyFileSync(path,join(savedChecklistSamples,name+'.pdf'));
    const saved=hash(readFileSync(path));
    assert.notEqual(saved,prior);
    prior=saved;
    if(compact)await ctx.toggleMax(true);
    await ctx.reopenSavedOffice(file,page(1));await checkSize();
    assert.equal((await status()).dirty,false);
    return saved;
  };
  return {query,status,persist,record,path,source};
};

export async function press(ctx,selector,modifiers=0,count=1) {
  const {evaluate,ui,call,until}=ctx;
  await evaluate(ui(selector)+'?.scrollIntoView({block:"center",inline:"nearest"})');
  const p=await until(()=>evaluate(`(()=>{
    const n=${ui(selector)},b=n?.getBoundingClientRect();
    if(!b?.width)return;
    const x=b.left+b.width/2,y=b.top+b.height/2;
    if(n.contains(document.elementFromPoint(x,y)))return {x,y};
  })()`),'physical target '+selector).catch(async error=>{
    const report=await evaluate(`(()=>{
      let node=${ui(selector)},list=[];
      for(let n=node;n&&list.length<9;n=n.parentElement){
        const {x,y,width,height}=n.getBoundingClientRect();
        list.push([n.className,x,y,width,height,getComputedStyle(n).display,getComputedStyle(n).overflow]);
      }
      return list;
    })()`);
    console.log('grid-diagnosis',JSON.stringify(report));
    await ctx.shot('grid-obstructed');throw error;
  });
  for(let clickCount=1;clickCount<=count;clickCount++)
    for(const type of ['mousePressed','mouseReleased'])await call('Input.dispatchMouseEvent',{type,...p,modifiers,button:'left',clickCount,buttons:type==='mousePressed'?1:0});
  return p;
}

// A tab request can open a draft confirmation before the destination is selected.
export async function requestTab(ctx,name){
  const {ui,evaluate,until}=ctx;
  await until(()=>evaluate('!!'+ui(tab(name))+'?.offsetWidth || !!'+ui('.document-ribbon .office-tab-overflow')+'?.offsetWidth'),'mount tabs including '+name);
  if(await evaluate(ui(tab(name))+'?.getAttribute("aria-selected")==="true"'))return;
  if(await evaluate('(()=>{const t='+ui(tab(name))+',b=t?.getBoundingClientRect();return !!b?.width&&t.contains(document.elementFromPoint(b.left+b.width/2,b.top+b.height/2))})()'))await press(ctx,tab(name));
  else{
    await press(ctx,'.document-ribbon .office-tab-overflow');
    await press(ctx,'[role=menuitem][aria-label="'+name+'"]');
  }
}

export async function benchTab(ctx,name){
  const {ui,evaluate,until}=ctx;
  await requestTab(ctx,name);
  await until(()=>evaluate(ui(tab(name))+'?.getAttribute("aria-selected")==="true"'),'show '+name);
}
