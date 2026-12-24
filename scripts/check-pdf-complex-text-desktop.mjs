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
import { copyFileSync, readFileSync } from 'node:fs';
import { join } from 'node:path';

const atlas='pdf-40-native-text-clipping-and-type3-atlas.pdf';
const vertical='pdf-60-native-cid-vertical-and-cff-fonts.pdf';
const ligature='pdf-ui-ligature-native-hit-20261210.pdf';
const chart='pdf-survey-rotated-layout-v17.pdf';
const shared='pdf-association-2.0-page-output-intent.pdf';
export const pdfComplexTextFixtures=[atlas,vertical,ligature,['arlington-layout-navigation/'+chart,chart],['arlington-official/'+shared,shared]];

export async function checkPdfComplexTextDesktop({activeDocument,call,evaluate,hit,host,openOffice,project,reopenSavedOffice,
  resize,saveDocument,savedChecklistSamples,shot,toggleMax,ui,until}) {
  const stage=page=>'.pdf-stage[data-page="'+page+'"]:not([hidden])';
  const canvas=page=>stage(page)+' canvas.pdf-page';
  const checkedRun=(page,index)=>stage(page)+' [data-pdf-search-run="'+index+'"]';
  const input='.pdf-inline-text-input';
  const preview=async page=>(await host.runtime.dispatch('document.preview',{id:await activeDocument(),page,textHitGeometry:true})).content.pages[0];
  const cursor=async()=> (await host.runtime.dispatch('document.status',{id:await activeDocument()})).cursor;
  const undo=()=>hit('undo only the safe native change','.office-quick-actions button[aria-label="撤销"]:enabled');
  const redo=()=>hit('redo only the safe native change','.office-quick-actions button[aria-label="重做"]:enabled');
  const begin=async()=>{
    if (await evaluate('Boolean('+ui('button.document-mode[aria-label="编辑"]')+')')) {
      await hit('enter PDF editing','button.document-mode[aria-label="编辑"]');
    }
    await hit('open native text tools','[role=tab][aria-label="编辑"]');
  };
  async function pointer(page,index) {
    await evaluate('new Promise(resolve=>requestAnimationFrame(()=>requestAnimationFrame(()=>resolve(true))))');
    const run=checkedRun(page,index);
    return until(()=>evaluate('(() => {const span='+ui(run)+';if(!span)return;const b=span.getBoundingClientRect();'
      +'const x=b.left+b.width*.36,y=b.top+b.height*.59;return span.contains(document.elementFromPoint(x,y)) && {x,y};})()'),
      'locate the chosen native text on the real page');
  }
  async function doubleClick(at) {
    for (const clickCount of [1,2]) {
      await call('Input.dispatchMouseEvent',{type:'mousePressed',...at,button:'left',buttons:1,clickCount});
      await call('Input.dispatchMouseEvent',{type:'mouseReleased',...at,button:'left',buttons:0,clickCount});
    }
  }
  const pick=(items,reason)=>items.findIndex(item=>item.nativeEditRestriction===reason && item.glyphOutlineStatus==='rendered');
  async function notice(page,index,word) {
    assert.ok(index>=0);
    const run=checkedRun(page,index);
    await until(()=>evaluate(ui(run)+'?.getAttribute("aria-description")?.includes('+JSON.stringify(word)+')'
      +' && !'+ui(run)+'?.hasAttribute("data-pdf-inline-text-target")'),'describe the restriction and omit the in-place editor');
  }
  await resize(1660,1080);
  await openOffice(atlas,canvas(1));
  await hit('fit the complex atlas','button[aria-label="适应整页"]');
  await begin();
  const original=(await preview(1)).textItems;
  const clip=pick(original,'text-clip');
  await notice(1,clip,'剪裁范围');
  await doubleClick(await pointer(1,clip));
  assert.equal(await cursor(),0);
  assert.equal(await evaluate('Boolean('+ui(input)+')'),false);
  await shot('pdf-complex-text-preserved-clip-preview');
  await hit('show the Type 3 atlas sheet from its actual thumbnail','.office-nav [data-office-pdf-page="2"]');
  const type3=pick((await preview(2)).textItems,'type3');
  await notice(2,type3,'Type 3');
  await shot('pdf-complex-type-three-safe-mode');
  await toggleMax(false);

  await openOffice(vertical,canvas(1));
  await hit('fit the real CID sample','button[aria-label="适应整页"]');
  await begin();
  const source=join(project,vertical);
  const bytes=readFileSync(source);
  const page=(await preview(1)).textItems;
  const firstVertical=pick(page,'vertical');
  await notice(1,firstVertical,'竖排');
  const unmapped=pick(page,'unmapped');
  await notice(1,unmapped,'Unicode');
  await doubleClick(await pointer(1,unmapped));
  assert.equal(await cursor(),0);
  assert.equal(await evaluate('Boolean('+ui(input)+')'),false);
  const protectedRuns=items=>items.filter(item=>['vertical','unmapped'].includes(item.nativeEditRestriction))
    .map(item=>[item.nativeEditRestriction,item.text,item.transform,item.sourceCodes]);
  const baseline=protectedRuns(page);
  assert.ok(baseline.length>=3);
  const safe=page.findIndex(item=>item.text==='OpenType CFF');
  await doubleClick(await pointer(1,safe));
  await until(()=>evaluate(ui(input)+'?.value==="OpenType CFF"'),'open an adjacent safe native run');
  const set=(text)=>evaluate('(() => {const editor='+ui(input)+';editor.value='+JSON.stringify(text)
    +';editor.dispatchEvent(new InputEvent("input",{bubbles:true}));})()');
  await set('OpenType CFF check');
  await call('Input.dispatchKeyEvent',{type:'keyDown',key:'Enter',code:'Enter',windowsVirtualKeyCode:13,modifiers:2});
  await call('Input.dispatchKeyEvent',{type:'keyUp',key:'Enter',code:'Enter',windowsVirtualKeyCode:13,modifiers:2});
  const changed=async name=> (await preview(1)).textItems.some(item=>item.text===name);
  await until(()=>changed('OpenType CFF check'),'write only the supported run');
  assert.equal(await cursor(),1);
  await undo();
  await until(()=>changed('OpenType CFF'),'restore the source run');
  await redo();
  await until(()=>changed('OpenType CFF check'),'restore the edited run');
  await saveDocument();
  assert.deepEqual(readFileSync(source).subarray(0,bytes.length),bytes);
  if (savedChecklistSamples) copyFileSync(source,join(savedChecklistSamples,'pdf-vertical-glyphs-and-safe-caption-reopened.pdf'));
  await reopenSavedOffice(vertical,canvas(1));
  const saved=(await preview(1)).textItems;
  assert.deepEqual(protectedRuns(saved),baseline);
  assert.ok(saved.some(item=>item.text==='OpenType CFF check'));
  await shot('pdf-complex-vertical-and-safe-native-write');
  await toggleMax(false);

  await openOffice(ligature,canvas(1));
  await hit('fit the minimal native ligature sample','button[aria-label="适应整页"]');
  await until(()=>evaluate(`[...document.querySelectorAll('.pdf-stage[data-page="1"] .pdf-text span')].some(span=>span.textContent==='fi')`),'mount one ligature in reading mode');
  const copies=await evaluate(`(() => {
    const node=[...document.querySelectorAll('.pdf-stage[data-page="1"] .pdf-text span')].find(span=>span.textContent==='fi').firstChild;
    const selection=getSelection();
    const values=[[0,1],[1,2],[0,2]].map(([start,end])=>{
      selection.setBaseAndExtent(node,start,node,end);
      const data=new DataTransfer();
      document.dispatchEvent(new ClipboardEvent('copy',{bubbles:true,cancelable:true,clipboardData:data}));
      return data.getData('text/plain');
    });
    selection.removeAllRanges();
    return values;
  })()`);
  assert.deepEqual(copies,['fi','fi','fi']);
  await begin();
  const compound=(await preview(1)).textItems;
  const ligatureRun=pick(compound,'ligature');
  await notice(1,ligatureRun,'连字字形');
  assert.equal(compound[ligatureRun].text,'fi');
  await doubleClick(await pointer(1,ligatureRun));
  assert.equal(await cursor(),0);
  assert.equal(await evaluate('Boolean('+ui(input)+')'),false);
  await shot('pdf-complex-ligature-blocks-in-place-replacement');
  await doubleClick(await pointer(1,compound.findIndex(item=>item.text==='Ordinary caption')));
  await until(()=>evaluate(ui(input)+'?.value==="Ordinary caption"'),'the adjacent native caption still opens for editing');
  for(const type of ['keyDown','keyUp']) await call('Input.dispatchKeyEvent',{type,key:'Escape',code:'Escape',windowsVirtualKeyCode:27});
  await toggleMax(false);
  await openOffice(chart,canvas(1));
  await hit('fit both copies of the native chart inset','button[aria-label="适应整页"]');
  await begin();
  const chartText=(await preview(1)).textItems;
  const insets=chartText.map((item,index)=>item.text==='Harbor chart inset'?index:-1).filter(index=>index>=0);
  assert.equal(insets.length,2);
  assert.notDeepEqual(insets.map(index=>[chartText[index].x,chartText[index].y])[0],
    insets.map(index=>[chartText[index].x,chartText[index].y])[1]);
  const [first,second]=insets;
  const values=async()=> (await preview(1)).textItems.map(item=>item.text);
  const originalChart=chartText.map(item=>item.text);
  const changedChart=originalChart.with(first,'Dock chart inset');
  await doubleClick(await pointer(1,first));
  await until(()=>evaluate(ui(input)+'?.value==="Harbor chart inset"'),'open the first chart instance only');
  await set(changedChart[first]);
  for(const type of ['keyDown','keyUp'])await call('Input.dispatchKeyEvent',{type,key:'Enter',code:'Enter',windowsVirtualKeyCode:13,modifiers:2});
  await until(async()=>await cursor()===1,'commit the first chart instance');
  assert.deepEqual(await values(),changedChart);
  await undo();
  await until(async()=>await cursor()===0,'undo the first instance');
  assert.deepEqual(await values(),originalChart);
  await redo();
  await until(async()=>await cursor()===1,'redo the first instance');
  assert.deepEqual(await values(),changedChart);
  await saveDocument();
  if(savedChecklistSamples)copyFileSync(join(project,chart),join(savedChecklistSamples,'chart-instance.pdf'));
  await reopenSavedOffice(chart,canvas(1));
  assert.deepEqual(await values(),changedChart);
  await hit('fit both copies after saving','button[aria-label="适应整页"]');
  await begin();
  const secondPoint=await pointer(1,second);
  await doubleClick(secondPoint);
  await until(()=>evaluate(ui(input)+'?.value==="Harbor chart inset"'),'open the unchanged second chart instance').catch(async e=>{
    console.log('second chart editor',await evaluate(ui(input)+'?.value'));
    await shot('pdf-chart-focus-diagnostic');
    throw e;
  });
  for(const type of ['keyDown','keyUp'])await call('Input.dispatchKeyEvent',{type,key:'Escape',code:'Escape',windowsVirtualKeyCode:27});
  await shot('pdf-shared-native-chart-positions-keep-independent-hit-scope');
  await doubleClick(await pointer(1,chartText.findIndex(item=>item.text==='Rotated chart and print boxes')));
  await until(()=>evaluate(ui(input)+'?.value==="Rotated chart and print boxes"'),'allow editing the adjacent locally owned title');
  for(const type of ['keyDown','keyUp']) await call('Input.dispatchKeyEvent',{type,key:'Escape',code:'Escape',windowsVirtualKeyCode:27});
  await toggleMax(false);
  await openOffice(shared,canvas(1));
  await hit('fit the shared two-page text stream','button[aria-label="适应整页"]');
  await begin();
  for(const page of [1,2]) {
    if(page===2) await hit('show the second physical page of the shared source','.office-nav [data-office-pdf-page="2"]');
    const items=(await preview(page)).textItems;
    const stream=items.findIndex(item=>item.text.includes('effective resolution'));
    await notice(page,stream,'共用此文字流');
    await doubleClick(await pointer(page,stream));
    assert.equal(await evaluate('Boolean('+ui(input)+')'),false);
    assert.equal(await cursor(),0);
  }
  await shot('pdf-two-pages-share-the-same-read-only-native-text-stream');
  console.log('Verified clipping, Type 3, vertical, unmapped, ligatures and shared text streams, with safe adjacent editing.');
}
