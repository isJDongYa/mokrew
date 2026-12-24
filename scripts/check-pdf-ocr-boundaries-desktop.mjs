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
import { benchTab, hash, press, profile } from './pdf-desktop-workbench.mjs';
import assert from 'node:assert/strict';
import {copyFileSync,readFileSync,writeFileSync} from 'node:fs';
import {join} from 'node:path';
import {action,owner,page,reader,stage,tool} from './check-pdf-core-metrics-desktop.mjs';
import {exposePdfRibbonCommand as expose,key,historyStep} from './check-pdf-local-desktop.mjs';

export const scans=['pdf-05-image-only-ocr.pdf'];
export const amounts=['pdf-core-mokrew-k170-vision-anchors-20261214-9bd3.pdf'];
const panel='.pdf-ocr-panel ',language=panel+'select[aria-label="识别语言"]';
const start=panel+action('识别当前页')+':enabled';
const stopped=panel+'[data-ocr-status="cancelled"]';
const low=panel+'[data-ocr-status="done"] [data-low-confidence] textarea';
async function open(ctx,compact,file,n,locale){
  const {ui,evaluate,until,hit,openOffice,resize,activeDocument,project,valueOf}=ctx;
  const {record,checkSize}=profile(ctx,compact);
  const path=join(project,file),source=hash(readFileSync(path));
  await resize(1460,980);await owner(ctx);await openOffice(file,page(1));
  if(n>1)await valueOf(reader+' input[type=number]',String(n));
  await hit('fit page',reader+' '+action('适应整页'));
  await hit('edit scan','button.document-mode[aria-label="编辑"]');
  await checkSize();
  const status=async()=>ctx.host.runtime.dispatch('document.status',{id:await activeDocument()});
  const query=async(scope,args={})=>(await tool(ctx,'document_read',{id:await activeDocument(),pdf:{scope,page:n,...args}})).content;
  const text=async()=>(await query('text',{order:'drawing'})).items;
  const inspect=async()=>{
    const {streams}=await query('page'),ops=[];
    for(const {objectNumber,generationNumber} of streams){
      const data=await query('content-stream',{objectNumber,generationNumber,limit:100});
      assert.ok(data.complete&&data.nodes.length);ops.push(data.nodes);
    }
    return {streams,ops,state:await status(),text:await text(),sha:hash(readFileSync(path))};
  };
  const show=async()=>{
    await benchTab(ctx,'工具');
    await press(ctx,await expose(ctx,'扫描识别'));
    if(await evaluate('!!'+ui('.office-group-popup')))await key(ctx,'Escape',27);
    await until(()=>evaluate('!!'+ui(language+' option[value="'+locale+'"]')),'local OCR languages');
    await valueOf(language,locale);
  };
  const leave=async()=>{
    await benchTab(ctx,'批注');
    await press(ctx,await expose(ctx,'批注列表'));
    if(await evaluate('!!'+ui('.office-group-popup')))await key(ctx,'Escape',27);
    await until(()=>evaluate('!'+ui(language)+'?.offsetWidth && !'+ui('.pdf-ocr-region,.pdf-ocr-overlapping-region')),'clear all temporary regions');
  };
  assert.deepEqual(await text(),[]);
  await show();
  return {record,checkSize,status,text,query,inspect,show,leave,path,source};
}

async function stop(ctx,compact){
  const {ui,evaluate,until}=ctx;
  const {record,inspect,show,leave}=await open(ctx,compact,scans[0],1,'en-US');
  const before=await inspect();
  await record('ocr-ready',undefined,before);
  const stop=panel+action('停止识别')+':enabled';
  await press(ctx,start);
  const progress=await until(()=>evaluate(`(()=>{
    const b=${ui(stop)},p=${ui(panel+'[data-ocr-status="reading"]')};
    if(!b?.offsetWidth||!p?.offsetHeight)return;
    const r=b.getBoundingClientRect(),x=r.left+r.width/2,y=r.top+r.height/2;
    return b.contains(document.elementFromPoint(x,y)) && {text:p.textContent,x,y};
  })()`),'show the active recognition state');
  assert.match(progress.text,/识别中/u);
  // Recognition and document.preview share one document queue. Keep the
  // pending screenshot independent so the stop command reaches the worker.
  const capture=ctx.call('Page.captureScreenshot',{format:'png'});
  for(const type of ['mousePressed','mouseReleased'])await ctx.call('Input.dispatchMouseEvent',{
    type,x:progress.x,y:progress.y,button:'left',clickCount:1,buttons:type==='mousePressed'?1:0});
  const png=Buffer.from((await capture).data,'base64');
  if(process.env.MOKREW_TEST_SCREENSHOTS)writeFileSync(join(process.env.MOKREW_TEST_SCREENSHOTS,'desktop-pdf-tools-ocr-pending.png'),png);
  await until(()=>evaluate('!!'+ui(stopped)),'stop page without committing a layer');
  await record('ocr-stopped',undefined,{progress});
  await leave();
  assert.deepEqual(await inspect(),before);
  await record('ocr-left');
  await show();
  assert.ok(await evaluate('!!'+ui(stopped)));
  assert.equal(await evaluate(ui(panel+action('写入可搜索文字层'))+'.disabled'),true);
  assert.deepEqual(await inspect(),before);
  await record('ocr-returned',undefined,await inspect());
}

async function amount(ctx,compact){
  const {ui,evaluate,until,hit,savedChecklistSamples}=ctx;
  const {record,checkSize,status,inspect,query,text,show,leave,path,source}=await open(ctx,compact,amounts[0],4,'zh-Hans');
  const recognized=async()=> (await text()).filter(x=>x.sourceType==='ocr-hidden').map(x=>x.text);
  const recognize=async()=>{
    await press(ctx,start);
    await until(()=>evaluate('!!'+ui(low)),'obtain real low confidence results',30000);
    const result=await query('ocr-candidates');
    assert.equal(result.compiled,false);
    assert.equal(result.stage,'unconfirmed');
    const index=result.items.findIndex(x=>x.lowConfidence && /\d+\.\d+/.test(x.text));
    assert.ok(index>=0,JSON.stringify(result.items.map(x=>[x.text,x.confidence])));
    return {index,lines:result.items.map(({text,rect,confidence})=>({text,rect,confidence}))};
  };
  const original=await inspect();
  const first=await recognize();
  assert.deepEqual(await inspect(),original);
  for(;;){
    const check=panel+'input[aria-label="已核对金额或编号"]:not(:checked)';
    if(!await evaluate('!!'+ui(check)))break;
    await press(ctx,check);
  }
  await press(ctx,panel+action('写入可搜索文字层')+':enabled');
  await until(async()=>(await status()).cursor===1,'write first searchable layer');
  const entries=await recognized();
  assert.equal(entries.length,first.lines.length);
  await historyStep(ctx,'撤销',0);assert.deepEqual(await text(),[]);
  await historyStep(ctx,'重做',1);assert.deepEqual(await recognized(),entries);
  assert.equal(hash(readFileSync(path)),source);
  await ctx.saveDocument();copyFileSync(path,join(savedChecklistSamples,'amount.pdf'));
  if(compact)await ctx.toggleMax(true);
  await ctx.reopenSavedOffice(amounts[0],page(1));
  await ctx.valueOf(reader+' input[type=number]','4');
  await hit('fit after reopen',reader+' '+action('适应整页'));
  await hit('return to edit mode','button.document-mode[aria-label="编辑"]');
  await checkSize();assert.deepEqual(await recognized(),entries);
  const before=await inspect();
  await show();await record('ocr-original-scan',undefined,{entries,source});
  const next=await recognize();
  await until(()=>evaluate('!!'+ui(panel+'.pdf-ocr-overlap')+'?.offsetWidth'),'report overlap with existing layer');
  const line=panel+'[data-low-confidence] textarea[data-ocr-line="'+(next.index+1)+'"]';
  const at=await press(ctx,line);
  const region=stage(4)+' .pdf-ocr-region[data-low-confidence]';
  const coordinates=await until(()=>evaluate(`(()=>{
    const target=${ui(region)},b=target?.getBoundingClientRect(),paper=${ui(stage(4)+' .pdf-surface')}?.getBoundingClientRect();
    if(!b?.width||!b.height||!paper?.width)return;
    const s=getComputedStyle(target);
    return {bounds:[(b.left-paper.left)/paper.width,(paper.bottom-b.bottom)/paper.height,(b.right-paper.left)/paper.width,
        (paper.bottom-b.top)/paper.height],stroke:[s.outlineStyle,s.outlineWidth,s.outlineColor],hit:s.pointerEvents,shadow:s.boxShadow,
        note:${ui(panel+'.pdf-ocr-overlap')}.textContent};
  })()`),'highlight the low-confidence amount on the correct page');
  assert.deepEqual(coordinates.stroke.slice(0,2),['dashed','2px']);
  assert.notEqual(coordinates.shadow,'none');
  assert.equal(coordinates.hit,'none');
  const {content}=await ctx.host.runtime.dispatch('document.preview',{id:await ctx.activeDocument(),page:4});
  const {width,height}=content.pages[0];
  const rect=next.lines[next.index].rect;
  coordinates.bounds.forEach((x,i)=>assert.ok(Math.abs(x*(i%2?height:width)-rect[i])<1,JSON.stringify({rect,coordinates,width,height})));
  await record('ocr-low-confidence',at,{coordinates,first,next});
  await leave();
  const after=await inspect();assert.deepEqual(after,before);
  await record('ocr-no-persistence',undefined,{before,after});
}
export const pendingWide=ctx=>stop(ctx,false);
export const pendingCompact=ctx=>stop(ctx,true);
export const overlapWide=ctx=>amount(ctx,false);
export const overlapCompact=ctx=>amount(ctx,true);
