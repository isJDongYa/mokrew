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
import { constants, copyFileSync, mkdirSync, readFileSync, unlinkSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';

const file='pdf-87-native-replacement-font.pdf';
const fonts=['HarborFixtureEditable.ttf','HarborFixturePreviewOnly.ttf','HarborFixtureRestricted.ttf'];
export const pdfEmbeddedFontFixtures=[file];
const canvas='.pdf-stage[data-page="1"] canvas.pdf-page';
const ribbon='.document-ribbon:not([hidden])';
const picker='.path-picker[open]';
const dialog='.pdf-embedded-font[open]';
const button=label=>'button[aria-label='+JSON.stringify(label)+']';

export async function checkPdfEmbeddedFontDesktop(context) {
  const {activeDocument,evaluate,hit,host,mediaFixture,openOffice,passed,project,reopenSavedOffice,resize,saveDocument,savedChecklistSamples,
    shot,ui,until,valueOf}=context;
  const location=join(project,file), before=readFileSync(location);
  const materials=join(mediaFixture,'__echoink_document_fixtures__','pdf','font-87');
  for(const name of fonts) copyFileSync(join(materials,name),join(project,name),constants.COPYFILE_EXCL);
  const inspect=async()=>(await host.runtime.dispatch('document.preview',{id:await activeDocument(),page:1})).content.pages[0];
  const select=async()=>{
    const selector='.pdf-stage[data-page="1"] [data-office-pdf-text]';
    const text='LEFT RED TIDE RIGHT';
    await until(()=>evaluate('[...document.querySelectorAll('+JSON.stringify(selector)+')].some(run=>run.textContent==='+JSON.stringify(text)+')'),'mount the original PDF text object');
    await evaluate(`(() => {
      const span=[...document.querySelectorAll(${JSON.stringify(selector)})].find(run=>run.textContent===${JSON.stringify(text)});
      const range=document.createRange(); range.setStart(span.firstChild,5); range.setEnd(span.firstChild,13);
      getSelection().removeAllRanges(); getSelection().addRange(range);
      const r=range.getBoundingClientRect();
      span.dispatchEvent(new PointerEvent('pointerup',{bubbles:true,button:0,clientX:r.left+4,clientY:r.top+r.height/2}));
    })()`);
  };
  async function choose(name) {
    await select();
    await hit('pick a TrueType replacement font',ribbon+' '+button('用替换字体编辑')+':not(:disabled)');
    await until(()=>evaluate('Boolean('+ui(picker+' .path-picker-list[aria-busy=false]')+')'),'open the local font picker');
    await evaluate(`(() => {
      const toolbar=${ui(picker+' .path-picker-toolbar')};
      toolbar.querySelector('input').value=${JSON.stringify(join(project,name))};
      toolbar.requestSubmit();
    })()`);
    await until(()=>evaluate('Boolean('+ui(picker+' .path-picker-row[aria-selected=true][data-path='+JSON.stringify(join(project,name))+']')+')'),
      'resolve and select the local font '+name);
    await hit('open the font with its embedding permission',picker+' '+button('确认')+':not(:disabled)');
    await until(()=>evaluate('Boolean('+ui(dialog)+')'),'show the font replacement preview');
  }
  await resize(1440,950);
  await openOffice(file,canvas);
  const original=await inspect();
  await hit('enter the PDF editor','button.document-mode[aria-label="编辑"]');
  await hit('open PDF text controls',ribbon+' [role=tab][aria-label="编辑"]');
  for (const [name,reason] of [[fonts[1],/仅允许预览和打印/],[fonts[2],/字体许可禁止嵌入/]]) {
    await choose(name);
    assert.match(await evaluate(ui(dialog+' [role=status]')+'.textContent'),reason);
    assert.equal(await evaluate(ui(dialog+' '+button('应用替换字体'))+'.disabled'),true);
    await shot('checklist-'+name.slice(0,-4));
    await hit('close the unavailable font preview',dialog+' '+button('关闭'));
  }
  await choose(fonts[0]);
  assert.match(await evaluate(ui(dialog+' [role=status]')+'.textContent'),/允许可编辑嵌入/);
  assert.match(await evaluate(ui(dialog)+'.textContent'),/原字体.*仅替换所选原生文字/u);
  const measurements=dialog+' .pdf-replacement-font-width';
  const setReplacement=async text=>{
    await valueOf(dialog+' textarea',text);
    await evaluate(ui(dialog+' textarea')+'.dispatchEvent(new InputEvent("input",{bubbles:true}))');
  };
  await setReplacement('☃');
  await until(()=>evaluate(ui(measurements)+'?.textContent.includes("U+2603")'),'identify the actual glyph missing from the replacement font');
  assert.equal(await evaluate(ui(dialog+' '+button('应用替换字体'))+'.disabled'),true);
  await setReplacement('中文'.repeat(16));
  await until(()=>evaluate(ui(measurements)+'?.textContent.includes("超出原选区宽度")'),'measure the actual embedded face against the original width');
  assert.equal(await evaluate(ui(dialog+' '+button('应用替换字体'))+'.disabled'),true);
  await shot('pdf-replacement-font-native-width-overflow');
  await valueOf(dialog+' textarea','中文');
  await evaluate(ui(dialog+' textarea')+'.dispatchEvent(new InputEvent("input",{bubbles:true}))');
  await until(()=>evaluate(`(() => {
    const output=${ui(dialog+' output')};
    return output?.value==='中文' && getComputedStyle(output).fontFamily.startsWith('MokrewPdfFontPreview')
      && document.fonts.check('24px '+getComputedStyle(output).fontFamily);
  })()`),'paint the new Chinese glyphs using the selected replacement face');
  await shot('checklist-pdf-cjk-replacement-font-preview');
  await hit('apply the editable complete font',dialog+' '+button('应用替换字体')+':not(:disabled)');
  const preview=await until(async()=>{
    const current=await inspect();
    return current.textItems.some(run=>run.text==='中文') && current;
  },'paint the new Unicode glyphs in the actual PDF');
  const originalRun=original.textItems.find(run=>run.text==='LEFT RED TIDE RIGHT');
  const [left,middle,right]=['LEFT ','中文',' RIGHT'].map(value=>preview.textItems.find(run=>run.text===value));
  assert.ok(left && middle && right && Math.abs(left.x-originalRun.x)<1e-6 && middle.x>left.x && right.x>middle.x);
  assert.equal(middle.fontSize,originalRun.fontSize);
  await saveDocument();
  assert.deepEqual(readFileSync(location).subarray(0,before.length),before);
  // Remove only the test copies created above. Reopening cannot rely on the picker path.
  for(const name of fonts)unlinkSync(join(project,name));
  await reopenSavedOffice(file,canvas);
  const reopened=await inspect();
  assert.deepEqual(reopened.textItems.map(({text,x,y})=>[text,x,y]),preview.textItems.map(({text,x,y})=>[text,x,y]));
  const bytes=readFileSync(location).toString('latin1');
  for(const key of ['/CIDFontType2','/Identity-H','/FontFile2','/CIDToGIDMap','/ToUnicode','<0001> <4E2D>','<0002> <6587>'])
    assert.ok(bytes.includes(key),key);
  const copied=await until(()=>evaluate(`(()=>{
    const span=[...document.querySelectorAll('.pdf-stage[data-page="1"] .pdf-text span')].find(run=>run.textContent==='中文');
    if(!span)return;
    const sel=getSelection();
    sel.setBaseAndExtent(span.firstChild,0,span.firstChild,2);
    const data=new DataTransfer(),event=new ClipboardEvent('copy',{bubbles:true,cancelable:true,clipboardData:data});
    document.dispatchEvent(event);
    return {handled:event.defaultPrevented,text:sel.toString(),copied:data.getData('text/plain')};
  })()`),'copy text from the reopened CID font without the source TTF');
  assert.deepEqual(copied,{handled:true,text:'中文',copied:'中文'});
  if(savedChecklistSamples){
    mkdirSync(savedChecklistSamples,{recursive:true});
    copyFileSync(location,join(savedChecklistSamples,'pdf-87-native-embedded-font-reopened.pdf'));
    writeFileSync(join(savedChecklistSamples,'embedded-copy.json'),JSON.stringify(copied));
  }
  await shot('checklist-pdf-native-embedded-font-reopened');
  passed('PDF-E053','PDF-E054','PDF-E055');
}
