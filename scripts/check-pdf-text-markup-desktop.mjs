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

const report='pdf-01-operations-report.pdf';
const rotated='pdf-ui-visual-native-backgrounds-20261210.pdf';
export const pdfTextMarkupFixtures=[report,rotated];

export async function checkPdfTextMarkupDesktop({activeDocument,call,evaluate,hit,host,openOffice,project,reopenSavedOffice,
  resize,saveDocument,savedChecklistSamples,shot,toggleMax,ui,until}) {
  const stage='.pdf-stage[data-page="1"]:not([hidden])';
  const canvas=stage+' canvas.pdf-page';
  const tool=label=>'.document-ribbon button[aria-label='+JSON.stringify(label)+']';
  const armed=kind=>until(()=>evaluate(ui('.pdf-document')+'?.dataset.pdfMarkup==='+JSON.stringify(kind)),'arm '+kind+' on the paper');
  const status=async()=>host.runtime.dispatch('document.status',{id:await activeDocument()});
  const annotations=async()=> (await host.runtime.dispatch('document.preview',{id:await activeDocument(),page:1})).content.pages[0].annotations;
  const find=async kind => (await annotations()).find(annotation=>annotation.subtype===kind);
  async function open(name) {
    await openOffice(name,canvas);
    await hit('fit the page','button[aria-label="适应整页"]');
    await evaluate(ui('button.document-mode[aria-label="编辑"]')+'?.click()');
    await hit('expose the PDF annotation ribbon','.document-ribbon [role=tab][aria-label="批注"]');
  }
  async function textPoint(prefix,offset) {
    return until(()=>evaluate(`(() => {
      const span=[...document.querySelectorAll(${JSON.stringify(stage+' .pdf-text span')})].find(node=>node.textContent.startsWith(${JSON.stringify(prefix)}));
      if(!span?.firstChild) return;
      span.scrollIntoView({block:'nearest',inline:'nearest'});
      const range=document.createRange(); range.setStart(span.firstChild,${offset}); range.setEnd(span.firstChild,${offset+1});
      const b=range.getBoundingClientRect(), x=b.left+b.width/2,y=b.top+b.height/2;
      if (span===document.elementFromPoint(x,y)) return {x,y};
    })()`),'reach the actual text glyphs for '+prefix);
  }
  async function drag(kind,label,before,after,cancel=false) {
    const current=(await host.runtime.dispatch('document.preview',{id:await activeDocument(),page:1})).content;
    await until(()=>evaluate(ui(stage+' .pdf-surface')+'?.dataset.pdfRevision==='+JSON.stringify(String(current.astRevision.revision))
      +' && '+ui('.pdf-document')+'?.dataset.pdfTool==="annotation"'),'settle the current native revision before starting a markup tool');
    await hit('activate '+kind,tool(label));
    await armed(kind);
    const start=await textPoint(...before), end=await textPoint(...after);
    await call('Input.dispatchMouseEvent',{type:'mousePressed',...start,button:'left',buttons:1,clickCount:1});
    await call('Input.dispatchMouseEvent',{type:'mouseMoved',...end,button:'left',buttons:1});
    await until(()=>evaluate('Boolean('+ui(stage+' svg.pdf-text-markup-preview > '+(kind==='Highlight'?'polygon':'path'))+')'),'paint native text quads during '+kind);
    const preview=await evaluate(`Array.from(document.querySelectorAll(${JSON.stringify(stage+' .pdf-text-markup-preview path')}),node=>({
      path:node.getAttribute('d'),width:parseFloat(getComputedStyle(node).strokeWidth),color:getComputedStyle(node).stroke,
    }))`);
    const previewWidth=await evaluate(ui(stage)+'.getBoundingClientRect().width');
    assert.ok(previewWidth>0);
    if (kind==='Highlight') await shot('pdf-markup-draft-'+kind.toLowerCase());
    if(cancel) {
      await call('Input.dispatchKeyEvent',{type:'keyDown',key:'Escape',code:'Escape',windowsVirtualKeyCode:27});
      await call('Input.dispatchKeyEvent',{type:'keyUp',key:'Escape',code:'Escape',windowsVirtualKeyCode:27});
    }
    await call('Input.dispatchMouseEvent',{type:'mouseReleased',...end,button:'left',clickCount:1});
    await until(()=>evaluate('!'+ui('.pdf-text-markup-preview')+' && !'+ui('[data-pdf-markup]')),'clear the transient annotation tool and sketch');
    if (cancel) return;
    const record=await until(()=>find(kind),'commit the native '+kind+' with its appearance').catch(async error=>{
      const view=await evaluate(`({alerts:[...document.querySelectorAll('[role=alert],[role=alertdialog],dialog[open]')].map(node=>node.textContent),
        tail:document.body.textContent.slice(-350),tool:document.querySelector('.pdf-document')?.dataset.pdfTool})`);
      throw new Error(error.message+' '+JSON.stringify({view,kinds:(await annotations()).map(item=>item.subtype),status:await status()}),{cause:error});
    });
    const {content}=await host.runtime.dispatch('document.preview',{id:await activeDocument(),page:1});
    if (kind!=='Highlight') {
      assert.equal(preview.length,record.quadPoints.length/8);
      assert.deepEqual(record.color,[.85,.23,.12]);
      const page=content.pages[0];
      const scale=previewWidth/page.width;
      for (const [index,path] of preview.entries()) {
        const [x1,y1,x2,y2,x3,y3,x4,y4]=record.quadPoints.slice(index*8,index*8+8);
        const h=Math.max(Math.hypot(x1-x3,y1-y3),Math.hypot(x2-x4,y2-y4));
        const width=Math.min(h*.25,Math.max(.5,h*.08));
        assert.ok(Math.abs(path.width-width*scale)<.05,JSON.stringify({path,width,scale}));
        assert.equal(path.color,'rgb(217, 59, 31)');
        const segment=path.path.match(/[ML][^ML]+/gu);
        assert.ok(kind==='Squiggly' ? segment.length>3 : segment.length===2);
        if (page.rotation===0 && page.cropBox[0]===0 && page.cropBox[1]===0) {
          const fraction=kind==='Underline' ? .09 : kind==='StrikeOut' ? .5 : .22;
          const [x,y]=segment[0].slice(1).split(',').map(Number);
          assert.ok(Math.abs(x/1000*page.width-(x3+fraction*(x1-x3)))<.05);
          assert.ok(Math.abs((1-y/1000)*page.height-(y3+fraction*(y1-y3)))<.05);
        }
      }
      await shot('pdf-markup-committed-'+kind.toLowerCase());
    }
    const revision=content.astRevision.revision;
    await until(()=>evaluate(ui(stage+' .pdf-surface')+`?.dataset.pdfRevision === ${JSON.stringify(String(revision))} && Boolean(${ui(canvas)})`),
      'mount the actual committed canvas before the next marker');
    return record;
  }

  await resize(1570,1020);
  const original=readFileSync(join(project,report));
  await open(report);
  const highlight=await drag('Highlight','高亮',['Record NB-001',4],['The monitoring log',13]);
  assert.ok(highlight.quadPoints.length>=16);
  assert.equal((await status()).cursor,1);
  await drag('Underline','下划线',['The monitoring log',1],['The monitoring log',10],true);
  assert.equal(await find('Underline'),undefined);
  assert.equal((await status()).cursor,1);
  const underline=await drag('Underline','下划线',['Record NB-001',4],['The monitoring log',13]);
  assert.ok(underline.quadPoints.length>=16);
  await hit('undo just the multi-line underline','.office-quick-actions button[aria-label="撤销"]:enabled');
  await until(async()=>!(await find('Underline')),'undo just the underline');
  await hit('restore the exact underline quads','.office-quick-actions button[aria-label="重做"]:enabled');
  await until(async()=>JSON.stringify((await find('Underline'))?.quadPoints)===JSON.stringify(underline.quadPoints),'redo the same underline quads');
  const strike=await drag('StrikeOut','删除线',['The monitoring log',10],['Verify that selecting',9]);
  assert.ok(strike.quadPoints.length>=16);
  await hit('undo just the strikeout','.office-quick-actions button[aria-label="撤销"]:enabled');
  await until(async()=>!(await find('StrikeOut')),'undo just the strikeout');
  await hit('restore the exact strikeout quads','.office-quick-actions button[aria-label="重做"]:enabled');
  await until(async()=>JSON.stringify((await find('StrikeOut'))?.quadPoints)===JSON.stringify(strike.quadPoints),'redo the same strikeout quads');
  const wave=await drag('Squiggly','波浪线',['Record NB-001',15],['Record NB-001',26]);
  await hit('undo the native wave','.office-quick-actions button[aria-label="撤销"]:enabled');
  await until(async()=>!(await find('Squiggly')),'remove the actual wave annotation');
  await hit('redo the native wave','.office-quick-actions button[aria-label="重做"]:enabled');
  await until(()=>find('Squiggly'),'restore the actual wave annotation');
  assert.deepEqual(readFileSync(join(project,report)),original);
  await saveDocument();
  if(savedChecklistSamples) copyFileSync(join(project,report),join(savedChecklistSamples,'pdf-native-text-markups.pdf'));
  await reopenSavedOffice(report,canvas);
  for(const kind of ['Highlight','Underline','StrikeOut','Squiggly']) assert.ok((await find(kind))?.quadPoints?.length);
  await shot('pdf-native-text-markups-reopened');

  await hit('edit the saved native text beneath the existing wave','button.document-mode[aria-label="编辑"]');
  await hit('select the native content tools','.document-ribbon [role=tab][aria-label="编辑"]');
  await until(()=>evaluate(`(() => {
    const row=[...document.querySelectorAll(${JSON.stringify(stage+' [data-pdf-inline-text-target]')})]
      .find(item=>item.textContent.startsWith('Record NB-001'));
    if(!row) return false;
    row.focus(); return document.activeElement===row;
  })()`),'focus the actual marked native line');
  for (const type of ['keyDown','keyUp']) await call('Input.dispatchKeyEvent',{type,key:'F2',code:'F2',windowsVirtualKeyCode:113});
  const inline='.pdf-inline-text-input';
  await until(()=>evaluate('document.activeElement==='+ui(inline)),'activate native in-page text editing from the selected native line');
  await evaluate(ui(inline)+'.select()');
  await call('Input.insertText',{text:'A'});
  await until(()=>evaluate(ui(inline)+'?.value==="A"'),'replace exactly one native line');
  await hit('switch back to the annotation tool and commit the text edit','.document-ribbon [role=tab][aria-label="批注"]');
  await hit('confirm the pending replacement before reviewing its anchor','.pdf-draft-switch[open] button[aria-label="应用改字并切换"]');
  const shortened=await until(async()=>{
    const {content}=await host.runtime.dispatch('document.preview',{id:await activeDocument(),page:1});
    return content.pages[0].textItems.some(item=>item.text==='A') && content;
  },'write the shorter native text to the same line').catch(async error=>{
    await shot('pdf-markup-shortening-error');
    const {content}=await host.runtime.dispatch('document.preview',{id:await activeDocument(),page:1});
    const view=await evaluate(`({input:${ui(inline)}?.value,focus:document.activeElement?.className,
      tool:document.querySelector('.pdf-document')?.dataset.pdfTool,
      errors:[...document.querySelectorAll('.toast,[role=alert],.pdf-inline-text-error,dialog[open]')].map(n=>n.innerText)})`);
    throw new Error(error.message+' '+JSON.stringify({lines:content.pages[0].textItems.map(x=>x.text).slice(0,8),view,status:await status()}));
  });
  assert.deepEqual((await find('Squiggly')).quadPoints,wave.quadPoints);
  await until(()=>evaluate(ui(stage+' .pdf-surface')+'?.dataset.pdfRevision==='+JSON.stringify(String(shortened.astRevision.revision))),
    'settle the actual shorter native line in the canvas');
  await hit('open the native comments list',tool('批注列表'));
  await hit('select precisely the original wave','.pdf-review-row[data-pdf-review-annotation='+JSON.stringify(wave.id)+']');
  await until(()=>evaluate(ui('.pdf-selected-annotation')+'?.dataset.annotationId==='+JSON.stringify(wave.id)),'locate the specific wave in the actual source geometry');
  await until(()=>evaluate(ui('.pdf-selected-annotation .pdf-markup-anchor-warning')+'?.textContent.includes("错开")'),
    'identify and explain the original wave position after its source text shrinks');
  assert.equal(await evaluate('getSelection().toString()'),'');
  await shot('pdf-wave-annotation-mismatch-after-native-text-edit');
  await hit('delete the selected wave specifically',tool('删除当前批注')+':enabled');
  await until(async()=>!(await find('Squiggly')),'delete only the selected native wave');
  for(const kind of ['Highlight','Underline','StrikeOut']) assert.ok(await find(kind));

  await toggleMax(false);
  await open(rotated);
  const markup=await drag('Highlight','高亮',['Turn type',0],['Turn type',7]);
  const [x1,y1,x2,y2]=markup.quadPoints;
  assert.ok(x2-x1>10 && y2-y1>5,JSON.stringify(markup.quadPoints));
  assert.ok(Math.abs(Math.atan2(y2-y1,x2-x1)*180/Math.PI-31)<.2);
  async function pickMarkup(x,y) {
    const at=await until(()=>evaluate(`(() => {
      const sheet=${ui(stage)}, b=sheet?.getBoundingClientRect();
      if(!b?.width) return;
      const x=b.left+b.width*${x/510},y=b.top+b.height*${1-y/380};
      if(sheet.contains(document.elementFromPoint(x,y))) return {x,y};
    })()`),'locate a point on the actual rotated markup');
    await call('Input.dispatchMouseEvent',{type:'mousePressed',...at,button:'left',buttons:1,clickCount:1});
    await call('Input.dispatchMouseEvent',{type:'mouseReleased',...at,button:'left',clickCount:1});
  }
  const picked=()=>evaluate(`${ui('.pdf-selected-annotation')}?.dataset.annotationId`);
  await pickMarkup(markup.rect[0]+2,markup.rect[3]-2);
  assert.notEqual(await picked(),markup.id,'the unused corner of a rotated highlight rectangle does not take the click');
  const center=markup.quadPoints.reduce(([x,y],value,index)=> index%2 ? [x,y+value/4] : [x+value/4,y],[0,0]);
  await pickMarkup(...center);
  await until(async()=>await picked()===markup.id,'hit the actual rotated highlight quadrilateral');
  await hit('arm text highlighting before testing an empty area',tool('高亮'));
  await armed('Highlight');
  await until(()=>evaluate(`${ui(tool('高亮'))}?.getAttribute('aria-pressed')==='true'`),'show that the selected text tool is active');
  const blank=await until(()=>evaluate(`(() => {
    const sheet=${ui(stage)}, box=sheet?.getBoundingClientRect();
    if(!box?.width) return;
    const positions=[[.84,.86],[.94,.91]].map(([x,y])=>({x:box.left+box.width*x,y:box.top+box.height*y}));
    return positions.every(({x,y})=>{const hit=document.elementFromPoint(x,y);return sheet.contains(hit) && !hit.closest('.pdf-text span');}) && positions;
  })()`),'find an actual blank margin on the image-backed page');
  async function dragBlank() {
    const [start,end]=blank;
    await call('Input.dispatchMouseEvent',{type:'mousePressed',...start,button:'left',buttons:1,clickCount:1});
    await call('Input.dispatchMouseEvent',{type:'mouseMoved',...end,button:'left',buttons:1});
    await call('Input.dispatchMouseEvent',{type:'mouseReleased',...end,button:'left',clickCount:1});
  }
  const beforeBlank=(await status()).cursor;
  await dragBlank();
  await until(()=>evaluate(`${ui('#notice')}?.textContent.includes('请选择可读取的文字')`),'tell the user why a text highlight cannot be placed here');
  assert.equal((await status()).cursor,beforeBlank);
  assert.equal((await annotations()).filter(item=>item.subtype==='Highlight').length,1);
  assert.equal(await evaluate('Boolean('+ui('[data-pdf-markup],.pdf-text-markup-preview')+')'),false);
  await dragBlank();
  await hit('place a true area highlight on the selected image margin',tool('区域高亮')+':enabled');
  const area=await until(async()=> (await annotations()).find(item=>item.subtype==='Highlight' && item.id!==markup.id),
    'commit the real area markup separately from the text highlight');
  assert.equal(area.quadPoints.length,8);
  assert.equal((await status()).cursor,beforeBlank+1);
  const change=async(label,cursor)=>{
    await hit('history for '+label,'.office-quick-actions button[aria-label="'+label+'"]:enabled');
    await until(async()=> (await status()).cursor===cursor,'markup history '+cursor);
  };
  await change('撤销',beforeBlank);
  assert.deepEqual((await find('Highlight')).quadPoints,markup.quadPoints);
  await change('撤销',beforeBlank-1);assert.ok(!await find('Highlight'));
  await change('重做',beforeBlank);
  await change('重做',beforeBlank+1);
  await hit('increase the actual reader zoom','button[aria-label="增大 PDF 显示比例"]');
  assert.deepEqual((await find('Highlight')).quadPoints,markup.quadPoints);
  assert.deepEqual((await annotations()).find(item=>item.id===area.id).quadPoints,area.quadPoints);
  await shot('pdf-L080-zoom');
  await saveDocument();
  if(savedChecklistSamples) copyFileSync(join(project,rotated),join(savedChecklistSamples,'pdf-native-rotated-highlight.pdf'));
  await reopenSavedOffice(rotated,canvas);
  assert.deepEqual((await find('Highlight')).quadPoints,markup.quadPoints);
  assert.deepEqual((await annotations()).find(item=>item.id===area.id).quadPoints,area.quadPoints);
  await shot('pdf-native-rotated-highlight-reopened');
  console.log('Verified in-page text markup preview, multiline and rotated quads, cancellation, undo/redo and native appearance reopening.');
}
