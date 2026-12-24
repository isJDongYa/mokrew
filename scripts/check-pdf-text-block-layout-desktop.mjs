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
import { copyFileSync, mkdirSync, readFileSync } from 'node:fs';
import { join } from 'node:path';

const fixture='pdf-87-text-block-input.pdf';
export const pdfTextBlockFixtures=[['pdf-87-native-replacement-font.pdf',fixture]];
const chinese='pdf-core-mokrew-k092-cjk-cid-20261214-a7d6.pdf';
export const pdfCoreParagraphsFixtures=[chinese];
export const checkPdfCoreParagraphsDesktop=ctx=>checkPdfTextBlockDesktop(ctx,chinese);
export async function checkPdfTextBlockDesktop(context,name=fixture) {
  const two=name===chinese;
  const {activeDocument,evaluate,hit,host,openOffice,passed,project,reopenSavedOffice,resize,saveDocument,savedChecklistSamples,shot,ui,until,valueOf}=context;
  const source=join(project,name), initial=readFileSync(source);
  const dialog='.pdf-text-block-layout[open]';
  const canvas='.pdf-stage[data-page="1"] canvas.pdf-page';
  const ribbon='.document-ribbon:not([hidden])';
  const paperText='.pdf-stage[data-page="1"] [data-office-pdf-text]';
  const match=two?'合计（上海），发货。':'LEFT RED TIDE RIGHT';
  const native=async()=>{
    const {content,document}=await host.runtime.dispatch('document.preview',{id:await activeDocument(),page:1});
    return {page:content.pages[0],revision:document.revision};
  };
  await resize(1530,970);
  await openOffice(name,canvas);
  await hit('activate native editing','button.document-mode[aria-label="编辑"]');
  await hit('select PDF edit tab',ribbon+' [role=tab][aria-label="编辑"]');
  const before=await native();
  await until(()=>evaluate('[...document.querySelectorAll('+JSON.stringify(paperText)+')].some(run=>run.textContent==='+JSON.stringify(match)+')'),'show the original PDF text block');
  await evaluate(`(() => {
    const span=[...document.querySelectorAll(${JSON.stringify(paperText)})].find(run=>run.textContent===${JSON.stringify(match)});
    const range=document.createRange(); range.setStart(span.firstChild,0); range.setEnd(span.firstChild,span.firstChild.length);
    getSelection().removeAllRanges(); getSelection().addRange(range);
    const r=range.getBoundingClientRect();
    span.dispatchEvent(new PointerEvent('pointerup',{bubbles:true,button:0,clientX:r.left+4,clientY:r.top+r.height/2}));
  })()`);
  await hit('open editable native text layout',ribbon+' button[aria-label="原生文字块排版"]:not(:disabled)');
  const status=dialog+' [role=status]';
  const commit=dialog+' button[aria-label="应用排版"]';
  if(two) {
    const measure=(label,n)=>valueOf(dialog+' input[aria-label="'+label+'"]',String(n));
    const content=match.repeat(3)+'\n'+match.repeat(2);
    await valueOf(dialog+' textarea',content);
    for(const [k,v] of [['块宽度（pt）',147],['块高度（pt）',44],['基线行距（pt）',22],['首行缩进（pt）',25],['段后（pt）',7],
      ['设置第几段',2],['基线行距（pt）',24],['段前（pt）',2],['悬挂缩进（pt）',19]])await measure(k,v);
    await valueOf(dialog+' select','justify');
    await measure('设置第几段',1);
    assert.equal(await evaluate(ui(dialog+' input[aria-label="首行缩进（pt）"]')+'.value'),'25');
    await valueOf(dialog+' select','justify');
    const preview=()=>hit('预览段落排版',dialog+' button[aria-label="预览文字范围"]');
    await preview();
    await until(()=>evaluate(ui(status)+'?.textContent.includes("文字超出边界") && '+ui(commit)+'.disabled'),'超出时阻止提交');
    assert.equal((await native()).revision,before.revision);
    await measure('块高度（pt）',365);
    await preview();
    await until(()=>evaluate('!'+ui(commit)+'.disabled'),'预览两段中文并允许提交');
    await shot('pdf-k096-two-paragraphs');
    await hit('应用首行与悬挂缩进',commit);
    const visible=async()=> (await native()).page.textItems.map(({text,x,y})=>[text,Math.round(x*100)/100,Math.round(y*100)/100]);
    const initial=before.page.textItems.map(({text,x,y})=>[text,Math.round(x*100)/100,Math.round(y*100)/100]);
    const lines=await until(async()=>{
      const rows=await visible();
      return rows.length>initial.length && rows;
    },'核对实际生效的段落');
    assert.deepEqual(lines.at(-1),initial.at(-1));
    for(const [x,y] of [[55,458],[30,436],[30,361],[49,337],[49,313]])assert.ok(lines.some(r=>r[1]===x&&r[2]===y),JSON.stringify(lines));
    assert.equal(lines.slice(0,-1).map(v=>v[0]).join(''),content.replace('\n',''));
    for(const [label,expected] of [['撤销',initial],['重做',lines]]) {
      await hit(label+'段落事务','.office-quick-actions button[aria-label="'+label+'"]:enabled');
      await until(async()=>JSON.stringify(await visible())===JSON.stringify(expected),label+'后核对坐标与全文');
    }
    await saveDocument();
    await reopenSavedOffice(name,canvas);
    assert.deepEqual(await visible(),lines);
    if(savedChecklistSamples) copyFileSync(source,join(savedChecklistSamples,'reopened.pdf'));
    await shot('pdf-k096-reopened');
    console.log('Verified independent paragraph metrics, overflow, undo, redo and physical reopen');
    return;
  }
  await valueOf(dialog+' textarea','NORTH DOCK EAST WEST SOUTH BAY');
  for(const [label,value] of [['块宽度（pt）','218'],['块高度（pt）','26'],['基线行距（pt）','29'],['首行缩进（pt）','16']]) {
    await valueOf(dialog+' input[aria-label='+JSON.stringify(label)+']',value);
  }
  await valueOf(dialog+' select','justify');
  await hit('review overflow against the chosen dimensions',dialog+' button[aria-label="预览文字范围"]');
  await until(()=>evaluate(ui(status)+'?.textContent.includes("文字超出边界") && Boolean('+ui(dialog+' [data-overflow] .pdf-text-block-overflow')+')'),
    'show text visibly extending outside the measured native bounds');
  assert.equal(await evaluate(ui(commit)+'.disabled'),true);
  const prior=await native();
  assert.equal(prior.revision,before.revision);
  await shot('checklist-pdf-text-block-overflow');
  await valueOf(dialog+' input[aria-label="块高度（pt）"]','100');
  await hit('preview the revised block that fits',dialog+' button[aria-label="预览文字范围"]');
  await until(()=>evaluate(ui(status)+'?.textContent.includes("文字位于指定边界内") && !'+ui(commit)+'.disabled'),
    'show fitting text and enable native apply');
  await shot('checklist-pdf-text-block-fits');
  await hit('apply the chosen paragraph geometry',commit+':not(:disabled)');
  const edited=await until(async()=>!await evaluate('Boolean('+ui(dialog)+')') && (await native()).page,'apply reflow to native AST');
  const footer=page=>page.textItems.find(run=>run.text==='Unchanged footer');
  const footerGeometry=page=>{const {text,x,y,width,fontSize}=footer(page); return {text,x,y,width,fontSize};};
  assert.deepEqual(footerGeometry(edited),footerGeometry(before.page));
  const runs=edited.textItems.filter(run=>run.text!=='Unchanged footer');
  assert.ok(runs.some(run=>Math.abs(run.x-52)<.01));
  assert.ok(runs.some(run=>Math.abs(run.y-116)<.01));
  assert.equal(runs.map(run=>run.text).join(' ').replace(/\s+/gu,' ').trim(),'NORTH DOCK EAST WEST SOUTH BAY');
  await saveDocument();
  assert.deepEqual(readFileSync(source).subarray(0,initial.length),initial);
  await reopenSavedOffice(fixture,canvas);
  const reopened=(await native()).page;
  assert.deepEqual(reopened.textItems.map(({text,x,y})=>[text,x,y]),edited.textItems.map(({text,x,y})=>[text,x,y]));
  if(savedChecklistSamples){
    mkdirSync(savedChecklistSamples,{recursive:true});
    copyFileSync(source,join(savedChecklistSamples,'pdf-87-block-layout-desktop-reopened.pdf'));
  }
  await shot('checklist-pdf-text-block-native-after-reopen');
  passed('PDF-E056','PDF-E057','PDF-E068','PDF-E069','PDF-E070');
}
