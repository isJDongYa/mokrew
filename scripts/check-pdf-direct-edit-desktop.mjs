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
import { copyFileSync, mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';

const textFile = 'native-pdf-direct-text.pdf';
const scanFile = 'native-pdf-direct-scan.pdf';
const page = '.pdf-stage[data-page="1"]:not([hidden])';
const canvas = page + ' canvas.pdf-page';
const editor = page + ' .pdf-inline-text-input';
const textFrame = page + ' .pdf-text-block-transform';
const imageFrame = page + ' .pdf-image-transform';
const mode = 'button.document-mode[aria-label="编辑"]';
const save = '.office-quick-actions button[aria-label="保存"]';
export const pdfDirectEditFixtures = [
  ['pdf-01-operations-report.pdf', textFile],
  ['pdf-05-image-only-ocr.pdf', scanFile],
];
export const pdfTextResizeFixtures=[['pdf-01-operations-report.pdf',textFile]];

export async function checkPdfTextResizeDesktop({activeDocument,call,evaluate,hit,host,openOffice,project,
  reopenSavedOffice,resize,saveDocument,savedChecklistSamples,shot,ui,until}) {
  const preview=async()=>(await host.runtime.dispatch('document.preview',{id:await activeDocument(),page:1,textHitGeometry:true})).content;
  const seed='Record NB-001';
  const text=async()=>{
    const {pages:[state]}=await preview();
    const run=state.textItems.find(item=>item.text.startsWith(seed));
    return {run,block:state.textBlocks.find(block=>block.id===run?.textBlockId)};
  };
  const sourceHeight=({block})=>block.bounds[3]-block.bounds[1];
  const position=selector=>until(()=>evaluate(`(() => {
    const target=${ui(selector)}, box=target?.getBoundingClientRect();
    if(!box?.width) return;
    const x=box.left+box.width/2,y=box.top+box.height/2;
    if(target.contains(document.elementFromPoint(x,y))) return {x,y};
  })()`),'reach the actual projected text control '+selector);
  const grip=textFrame+' button[data-pdf-text-block-handle="bottom"]';
  const glyph=page+' [data-pdf-inline-text-target]';
  const cursor=async()=>(await host.runtime.dispatch('document.status',{id:await activeDocument()})).cursor;
  const sound=(a,b)=>Math.abs(a-b)<.15;
  async function selectText() {
    const {astRevision}=await preview();
    await until(()=>evaluate(`${ui(page+' .pdf-surface')}?.dataset.pdfRevision===${JSON.stringify(String(astRevision.revision))}
      && Boolean(${ui(canvas)})`),'wait for the actual current PDF revision');
    if(await evaluate('Boolean('+ui(grip)+')')) { await position(grip); return; }
    const point=await until(()=>evaluate(`(() => {
      const target=[...document.querySelectorAll(${JSON.stringify(glyph)})].find(span=>span.textContent.startsWith(${JSON.stringify(seed)}));
      if(!target?.firstChild) return;
      target.scrollIntoView({block:'nearest',inline:'nearest'});
      const range=document.createRange();range.setStart(target.firstChild,7);range.setEnd(target.firstChild,8);
      const rect=range.getBoundingClientRect(),x=rect.left+rect.width/2,y=rect.top+rect.height/2;
      if(target===document.elementFromPoint(x,y)) return {x,y};
    })()`),'hit the selected native line');
    await mouse('mousePressed',point);
    await mouse('mouseReleased',point);
    await position(grip);
  }
  const mouse=(type,at,modifiers=0)=>call('Input.dispatchMouseEvent',{type,...at,button:'left',buttons:type==='mouseReleased'?0:1,
    clickCount:type==='mouseMoved'?0:1,modifiers});
  const history=label=>hit(label,'.office-quick-actions button[aria-label='+JSON.stringify(label)+']:enabled');
  const ready=kind=>until(()=>evaluate('Boolean('+ui(textFrame+'[data-pdf-text-block-dragging="'+kind+'"]')+')'),'draw the live text-box outline');
  await resize(1530,990);
  await openOffice(textFile,canvas);
  await hit('fit the unmodified real PDF','button[aria-label="适应整页"]');
  await hit('enable original native content editing',mode);
  await hit('open the editing context','.document-ribbon [role=tab][aria-label="编辑"]');
  await selectText();
  const initial=await text();
  const originalHeight=sourceHeight(initial);
  const box=()=>evaluate(ui(textFrame+'-outline')+'.getBoundingClientRect().toJSON()');
  const sourceBox=await box();
  assert.equal(await evaluate(`getComputedStyle(${ui(textFrame+'-outline')}).borderTopWidth`),'2px');
  const from=await position(grip);
  const to={...from,y:from.y+42};
  // The outline can be only 5 CSS pixels tall. Measure the scale against
  // the whole 792 pt Letter page, without amplifying outline rounding.
  const paperHeight=await evaluate(ui(canvas)+'.getBoundingClientRect().height');
  assert.ok(Math.abs(sourceBox.height-originalHeight*paperHeight/792)<.06);
  const expectedHeight=originalHeight+(to.y-from.y)*792/paperHeight;
  await mouse('mousePressed',from);
  await mouse('mouseMoved',to);
  await ready('bottom');
  assert.ok(await evaluate(ui(textFrame+' .pdf-image-angle:not([hidden])')+'?.textContent.includes("×")'));
  await shot('pdf-native-text-box-height-preview');
  await mouse('mouseReleased',to);
  const taller=await until(async()=>{const state=await text();return state.block?.hasExplicitHeight && state;},'persist the expanded text box');
  assert.equal(await cursor(),1);
  assert.ok(sound(sourceHeight(taller),expectedHeight),JSON.stringify({actual:sourceHeight(taller),expectedHeight,sourceBox,from,to,originalHeight}));
  assert.deepEqual(taller.run.transform,initial.run.transform);
  assert.equal(taller.run.text,initial.run.text);
  await selectText();
  const collapsed=await box();
  const beforeInvalid=await position(grip), invalid={...beforeInvalid,y:collapsed.top+2};
  await mouse('mousePressed',beforeInvalid);
  await mouse('mouseMoved',invalid);
  await until(()=>evaluate(`Boolean(${ui(textFrame+'[data-pdf-text-overflow]')}) && ${ui(textFrame+' .pdf-text-overlap-message')}?.textContent.includes('超出')`),
    'show overflow before writing an invalid height');
  await shot('pdf-native-text-box-height-overflow');
  await mouse('mouseReleased',invalid);
  await until(()=>evaluate(`${ui('#notice')}?.textContent.includes('扩大文字框')`),'show the corrective actions from the native layout validation');
  assert.equal(await cursor(),1);
  assert.ok(sound(sourceHeight(await text()),sourceHeight(taller)));

  const glyphFrom=await position(grip),glyphTo={...glyphFrom,y:glyphFrom.y+33};
  const inspect=await box();
  assert.ok(Math.abs(inspect.height-sourceHeight(taller)*paperHeight/792)<.06);
  const multiplier=1+33*792/paperHeight/sourceHeight(taller);
  await mouse('mousePressed',glyphFrom);
  await mouse('mouseMoved',glyphTo,2);
  await ready('bottom');
  await until(()=>evaluate(`${ui(textFrame+' .pdf-image-angle:not([hidden])')}?.textContent.includes('缩放字形')`),
    'show the glyph scaling modifier instead of box reflow');
  await shot('pdf-native-glyphs-scale-separately-from-box');
  await mouse('mouseReleased',glyphTo,2);
  const scaled=await until(async()=>{const state=await text();return state.run.transform[3]>initial.run.transform[3]*1.12 && state;},
    'write the scaled vertical glyph matrix while keeping the original text');
  assert.equal(await cursor(),2);
  assert.ok(sound(scaled.run.transform[3],initial.run.transform[3]*multiplier));
  assert.ok(sound(sourceHeight(scaled),sourceHeight(taller)*multiplier));
  assert.equal(scaled.run.transform[0],initial.run.transform[0]);
  assert.equal(scaled.run.text,initial.run.text);
  await history('撤销');
  await until(async()=> (await text()).run.transform[3]===initial.run.transform[3],'undo scaling without undoing the new box dimensions');
  await history('重做');
  await until(async()=> (await text()).run.transform[3]===scaled.run.transform[3],'redo the native glyph transform');
  await saveDocument();
  if(savedChecklistSamples) copyFileSync(join(project,textFile),join(savedChecklistSamples,'pdf-native-text-box-and-glyph-scale.pdf'));
  await reopenSavedOffice(textFile,canvas);
  const restored=await text();
  assert.deepEqual(restored.run.transform,scaled.run.transform);
  assert.deepEqual(restored.block.bounds,scaled.block.bounds);
  await shot('pdf-native-text-box-and-glyph-scale-reopened');
}

export async function checkPdfDirectEditDesktop(context) {
  const {
    activeDocument, call, evaluate, hit, host, openOffice, project, reopenSavedOffice, resize,
    savedChecklistSamples, shot, ui, until, valueOf, saveDocument, toggleMax,
  } = context;
  const preview = async () => (await host.runtime.dispatch('document.preview', {
    id: await activeDocument(), page: 1, textHitGeometry: true,
  })).content.pages[0];
  const status = async () => host.runtime.dispatch('document.status',{id:await activeDocument()});
  const button = label => 'button[aria-label=' + JSON.stringify(label) + ']';
  const point = async selector => evaluate(`(() => {
    const rect=${ui(selector)}.getBoundingClientRect();
    return {x:rect.x+rect.width/2,y:rect.y+rect.height/2};
  })()`);
  async function clickAt(at, count = 1) {
    await call('Input.dispatchMouseEvent',{type:'mouseMoved',...at});
    for (let clickCount = 1; clickCount <= count; clickCount += 1) {
      await call('Input.dispatchMouseEvent',{type:'mousePressed',...at,button:'left',buttons:1,clickCount});
      await call('Input.dispatchMouseEvent',{type:'mouseReleased',...at,button:'left',clickCount});
    }
  }
  async function drag(from, to, during) {
    await call('Input.dispatchMouseEvent',{type:'mousePressed',...from,button:'left',buttons:1,clickCount:1});
    await call('Input.dispatchMouseEvent',{type:'mouseMoved',...to,button:'left',buttons:1});
    await during?.();
    await call('Input.dispatchMouseEvent',{type:'mouseReleased',...to,button:'left',clickCount:1});
  }
  async function key(key, code, modifiers = 0, windowsVirtualKeyCode) {
    const event = {key,code,modifiers,windowsVirtualKeyCode};
    await call('Input.dispatchKeyEvent',{type:'keyDown',...event,...(key==='Enter' ? {text:'\r',unmodifiedText:'\r'} : {})});
    await call('Input.dispatchKeyEvent',{type:'keyUp',...event});
  }
  async function textPoint(prefix) {
    return until(() => evaluate(`(() => {
      const item=[...document.querySelectorAll(${JSON.stringify(page+' [data-pdf-inline-text-target]')})]
        .find(node=>node.textContent.startsWith(${JSON.stringify(prefix)}));
      if (!item) return;
      item.scrollIntoView({block:'center',inline:'nearest'});
      const rect=item.getBoundingClientRect();
      return {x:rect.left+Math.min(12,rect.width*.4),y:rect.top+rect.height/2};
    })()`), 'find the editable native text on the PDF page');
  }
  const close = Math.abs;
  const record = async () => (await preview()).textBlocks.find(block => block.text.startsWith('Record NB-001'));
  const firstImage = async () => (await preview()).images[0];
  const resetTrace = () => evaluate(`(() => {
    const forward=window.fetch;
    const events=[];
    window.pdfDirectEditTrace={events,restore:()=>{window.fetch=forward}};
    window.fetch=(url,options)=>{
      if (String(url).endsWith('/api/action') && typeof options?.body==='string') {
        const {action,args}=JSON.parse(options.body);
        if (['document.command','document.pdfEdit'].includes(action) || args?.view==='ocr') {
          events.push({action,edit:args?.edit?.operation,direction:args?.direction,view:args?.view});
        }
      }
      return forward(url,options);
    };
  })()`);
  await resize(1510,950);
  await openOffice(textFile,canvas);
  await hit('edit the source text PDF',mode);
  await hit('activate native content tools','.document-ribbon [role=tab][aria-label="编辑"]');
  await resetTrace();
  const start = await status();
  const heading = 'Operations report';
  const replacement = 'Operations log';
  const focusHeading=()=>evaluate(`(() => {
    const run=[...document.querySelectorAll(${JSON.stringify(page+' [data-pdf-inline-text-target]')})]
      .find(span=>span.textContent===${JSON.stringify(heading)});
    run.focus();
  })()`);
  await until(()=>evaluate(`Boolean([...document.querySelectorAll(${JSON.stringify(page+' [data-pdf-inline-text-target]')})]
    .find(span=>span.textContent===${JSON.stringify(heading)}))`),'mount the current PDF source before keyboard editing');
  await focusHeading();
  await evaluate(`(() => {
    const range=document.createRange(),selection=getSelection();
    const node=document.activeElement.firstChild;
    range.setStart(node,1); range.setEnd(node,5);
    selection.removeAllRanges(); selection.addRange(range);
  })()`);
  await key('F2','F2',0,113);
  await until(()=>evaluate(`document.activeElement===${ui(editor)}`),'F2 opens the actual focused native text in place');
  assert.deepEqual(await evaluate(`[${ui(editor)}.selectionStart,${ui(editor)}.selectionEnd]`),[1,5]);
  await evaluate(`${ui(editor)}.setSelectionRange(0,1)`);
  await key('Delete','Delete',0,46);
  assert.equal(await evaluate(ui(editor)+'.value'),heading.slice(1));
  assert.equal((await status()).cursor,start.cursor,'Delete belongs to the inline input during editing');
  await key('Escape','Escape',0,27);
  await until(()=>evaluate('!'+ui(editor)),'Escape returns to the source without deleting the object');
  await clickAt(await textPoint(heading));
  await focusHeading();
  await key('Delete','Delete',0,46);
  await hit('confirm deleting the selected native block','[role=menuitem][aria-label="删除文字块"]');
  const hasHeading=async()=> (await preview()).textItems.some(item=>item.text===heading);
  await until(async()=>!await hasHeading(),'object Delete removes the complete selected native block');
  const history=label=>hit(label,'.office-quick-actions '+button(label)+':enabled');
  await history('撤销');
  await until(hasHeading,'undo the single block deletion');
  await history('重做');
  await until(async()=>!await hasHeading(),'redo the single block deletion');
  await history('撤销');
  await until(hasHeading,'restore the source native block before entering it again');
  await clickAt(await textPoint(heading),2);
  await until(() => evaluate(`document.activeElement===${ui(editor)}`),'focus a caret over the original printed line');
  const caret=()=>evaluate(`(() => {const control=${ui(editor)};return [control.selectionStart,control.selectionEnd];})()`);
  await evaluate(`${ui(editor)}.setSelectionRange(${heading.length},${heading.length})`);
  await key('ArrowLeft','ArrowLeft',8,37);
  assert.deepEqual(await caret(),[heading.length-1,heading.length]);
  await shot('pdf-inline-caret-single-character-selection');
  await key('ArrowRight','ArrowRight',0,39);
  assert.deepEqual(await caret(),[heading.length,heading.length]);
  assert.equal((await status()).cursor,start.cursor);
  await evaluate(ui(editor) + '.select()');
  await call('Input.insertText',{text:replacement});
  assert.equal((await status()).cursor,start.cursor, 'typing stays in the page until commit');
  await shot('pdf-editor-text-in-place');
  await key('Escape','Escape',0,27);
  await until(() => evaluate('!' + ui(editor)), 'Escape cancels the page edit');
  assert.equal((await status()).cursor,start.cursor);
  await clickAt(await textPoint(heading),2);
  await until(() => evaluate(`document.activeElement===${ui(editor)}`),'reopen the same native text inline');
  const unsupported='Native draft 🧪';
  await evaluate(ui(editor)+'.select()');
  await call('Input.insertText',{text:unsupported});
  await key('Enter','Enter',0,13);
  await until(()=>evaluate(`${ui(editor)}?.value===${JSON.stringify(unsupported)}
    && ${ui(editor)}?.getAttribute("aria-invalid")==="true" && document.activeElement===${ui(editor)}`),
    'retain an unsupported native edit as a correctable draft at the original caret');
  assert.equal((await status()).cursor,start.cursor);
  assert.ok((await preview()).textItems.some(item=>item.text===heading));
  await shot('pdf-inline-unsupported-input-stays-editable');
  await evaluate(ui(editor)+'.select()');
  await call('Input.insertText',{text:replacement});
  await key('Enter','Enter',0,13);
  const changed = await until(async()=>{
    const current=await status();
    return current.cursor===start.cursor+1 && (await preview()).textItems.some(item=>item.text===replacement) && current;
  },'commit native text through PDF Editor exactly once');
  await hit('undo the edit from the PDF editor history','.office-quick-actions '+button('撤销')+':enabled');
  await until(async()=> (await preview()).textItems.some(item=>item.text===heading),'restore the original AST text');
  await hit('redo the edit from the PDF editor history','.office-quick-actions '+button('重做')+':enabled');
  await until(async()=> (await preview()).textItems.some(item=>item.text===replacement),'redo the saved native edit');

  const originalBlock = await record();
  assert.ok(originalBlock?.canMove && originalBlock.canResize);
  const current=(await host.runtime.dispatch('document.preview',{id:await activeDocument(),page:1})).content.astRevision.revision;
  await until(()=>evaluate(`${ui(page+' .pdf-surface')}?.dataset.pdfRevision===${JSON.stringify(String(current))}`),
    'wait for the committed page canvas before selecting another text block');
  await clickAt(await textPoint('Record NB-001'));
  const move = textFrame+' [data-pdf-text-block-handle="move"]';
  await until(()=>evaluate('Boolean('+ui(move)+')'),'show a text frame without intercepting its text');
  assert.equal(await evaluate(`getComputedStyle(${ui(textFrame+'-outline')}).borderTopWidth`),'2px');
  let at = await until(()=>evaluate(`(() => {
    const outline=${ui(textFrame+'-outline')}, edge=${ui(textFrame+' .pdf-text-block-edge')};
    if (!outline || !edge) return;
    const rect=outline.getBoundingClientRect();
    for (const fraction of [.25,.75,.36,.64]) for (const offset of [2,1,0,-1]){
      const x=rect.left+rect.width*fraction,y=rect.bottom+offset;
      if(document.elementFromPoint(x,y)===edge && getComputedStyle(edge).cursor==='move')return {x,y};
    }
  })()`),'hit the move cursor on the actual text-box edge away from the handles');
  const beforeMove = await status();
  const moveScale=context.visualWidth===416 ? await evaluate(ui(page+' canvas.pdf-page')+'.getBoundingClientRect().height/792') : 1;
  await drag(at,{x:at.x+31*moveScale,y:at.y-47*moveScale},async()=>{
    await until(()=>evaluate('Boolean('+ui(textFrame+'[data-pdf-text-block-dragging="move"]')+')'),'preview while dragging the original text frame');
    assert.equal(await evaluate('!'+ui(textFrame+'-ghost')+'.hidden'),true);
    assert.match(await evaluate(`${ui(textFrame+' .pdf-image-angle:not([hidden])')}?.textContent`),/^X .* pt · Y .* pt$/u);
    assert.equal(await evaluate('getSelection().toString()'),'');
    assert.equal((await status()).cursor,beforeMove.cursor);
  });
  const moved = await until(async()=>{
    const block=await record();
    return block && block.bounds[0]>originalBlock.bounds[0]+5 && block.bounds[3]>originalBlock.bounds[3]+5 && block;
  },'commit the text frame move in source page space');
  assert.equal((await status()).cursor,beforeMove.cursor+1);
  assert.equal(moved.id,originalBlock.id);
  const snap=await until(()=>evaluate(`(() => {
    const grip=${ui(move)}, frame=${ui(textFrame+'-outline')}, paper=${ui(page)};
    if (!grip || !frame || grip.closest('[aria-busy="true"]')) return;
    const rect=grip.getBoundingClientRect();
    const start={x:rect.left+rect.width/2,y:rect.top+rect.height/2};
    return {start,end:{x:start.x+paper.getBoundingClientRect().left+2-frame.getBoundingClientRect().left,y:start.y}};
  })()`),'locate the new native text frame and the page edge');
  await drag(snap.start,snap.end,async()=>{
    await until(()=>evaluate('Boolean('+ui(page+' .pdf-alignment-guides line[x1="0"][x2="0"][y2="1000"]')+')'),
      'show the page edge guide for the native text frame');
    await shot('pdf-editor-text-page-edge-guide');
    await key('Escape','Escape',0,27);
  });
  assert.equal((await status()).cursor,beforeMove.cursor+1);
  assert.deepEqual((await record()).bounds,moved.bounds);
  await until(()=>evaluate('!'+ui(page+' .pdf-alignment-guides')),'hide the guide after cancelling the drag');
  const end = textFrame+':not([aria-busy="true"]) [data-pdf-text-block-handle="end"]';
  await until(()=>evaluate('Boolean('+ui(end)+')'),'retain the same text object after moving');
  const outline = await evaluate(ui(textFrame+'-outline')+'.getBoundingClientRect().width');
  at = await point(end);
  await drag(at,{x:at.x-outline*.36,y:at.y},async()=>{
    await until(()=>evaluate('Boolean('+ui(textFrame+'[data-pdf-text-block-dragging="end"]')+')'),'preview the text while narrowing the frame');
  });
  const resized = await until(async()=>{
    const block=await record();
    const width=block && block.bounds[2]-block.bounds[0];
    return width && width<(moved.bounds[2]-moved.bounds[0])*.9 && block;
  },'reflow actual PDF text inside the narrower frame').catch(async error=>{
    await shot('pdf-inline-narrow-diagnostic');
    console.error(JSON.stringify({moved,inline:await record(),outline,at,moveScale,errors:await evaluate(
      `Array.from(document.querySelectorAll('[role=alert],.pdf-image-angle,.notice'),n=>n.textContent).slice(-4)`)}));
    throw error;
  });
  assert.equal(resized.text,originalBlock.text);
  assert.ok((await preview()).textItems.filter(item=>item.textBlockId===resized.id).length>1);
  await shot('pdf-editor-text-resized');

  await clickAt(await textPoint(replacement));
  await hit('show the PDF Home tools','.document-ribbon [role=tab][aria-label="开始"]');
  await hit('open the direct object properties panel','.document-ribbon '+button('属性窗格'));
  const size = '.pdf-object-properties input[aria-label="字号（pt）"]';
  await until(()=>evaluate('Boolean('+ui(size)+')'),'show inline editable font size');
  await valueOf(size,27);
  await until(async()=> (await preview()).textItems.some(item=>item.text===replacement && item.fontSize===27),'apply font size from the direct property control');
  await shot('pdf-editor-properties');
  if(context.visualWidth===416){
    await hit('close properties to edit the resized text in the narrow Dock','.document-ribbon '+button('属性窗格'));
    await until(()=>evaluate('!'+ui(size)+'?.offsetWidth'),'return the editing area to its original width');
    await hit('switch to 100 percent before reopening the moved paragraph','button[aria-label="原始大小"]');
    await until(()=>evaluate(ui(canvas)+'.getBoundingClientRect().width>800'),'zoom the paragraph beyond neighbouring text controls');
    await evaluate('new Promise(done=>requestAnimationFrame(()=>requestAnimationFrame(()=>done(true))))');
  }
  await clickAt(await textPoint('Record NB-001'),2);
  await until(()=>evaluate(`document.activeElement===${ui(editor)} && ${ui(editor)} instanceof HTMLTextAreaElement && ${ui(editor)}.value.startsWith('Record NB-001')`),
    'edit the resized text block as native multiline text');
  await evaluate(`${ui(editor)}.setSelectionRange(${ui(editor)}.value.length,${ui(editor)}.value.length)`);
  await key('Enter','Enter',8,13);
  await call('Input.insertText',{text:'Verified here.'});
  const revisedBlock = originalBlock.text+'\nVerified here.';
  assert.equal(await evaluate(ui(editor)+'.value'),revisedBlock);
  await hit('save the editable source PDF',save);
  await until(async()=> !(await status()).dirty && (await record())?.text===revisedBlock,
    'commit the active multiline text before writing the PDF');
  await reopenSavedOffice(textFile,canvas);
  await until(async()=> (await preview()).textItems.some(item=>item.text===replacement && item.fontSize===27),'reopen the changed text and its font size');
  assert.equal((await record()).text,revisedBlock);
  await toggleMax(false);

  await openOffice(scanFile,canvas);
  await hit('fit the whole scan page','.document-reading-controls '+button('适应整页'));
  await hit('edit the image-only PDF',mode);
  await until(() => evaluate('Boolean('+ui('button.document-mode[aria-label="只读"]:not([aria-busy])')+' && '+ui(canvas)+')'),
    'mount the scan on the editing canvas');
  const originalImage = await firstImage();
  assert.ok(originalImage && (await preview()).textItems.length===0, 'fixture has an ordinary PDF image and no native text');
  await clickAt(await point(canvas));
  await until(()=>evaluate('Boolean('+ui(imageFrame)+')'),'select the entire scan image on the page');
  await evaluate('window.pdfDirectEditTrace.originalImageFrame='+ui(imageFrame));
  const beforeImage = await status();
  at = await point(canvas);
  await drag(at,{x:at.x+27,y:at.y-23},async()=>{
    await until(()=>evaluate('Boolean('+ui(imageFrame+'[data-pdf-image-dragging]')+')'),'show the raster image while dragging');
    assert.equal((await status()).cursor,beforeImage.cursor);
  });
  const movedImage=await until(async()=>{
    const image=await firstImage();
    return image && close(image.editablePlacement.x-originalImage.editablePlacement.x)>4 && image;
  },'move the scan as an ordinary image object');
  const corner=imageFrame+' [data-pdf-image-corner="0,0"]';
  await until(()=>evaluate(`(() => {
    const knob=${ui(corner)};
    if (!knob || knob.closest('.pdf-image-transform')===window.pdfDirectEditTrace.originalImageFrame) return false;
    const box=knob.getBoundingClientRect();
    return knob.contains(document.elementFromPoint(box.x+box.width/2,box.y+box.height/2));
  })()`),'keep a clickable resize handle on the refreshed image selection');
  await evaluate('window.pdfDirectEditTrace.beforeCorner=' + ui(imageFrame));
  at = await point(corner);
  await drag(at,{x:at.x+38,y:at.y-38},async()=>{
    await until(()=>evaluate('Boolean('+ui(imageFrame+'[data-pdf-image-dragging]')+')'),'preview the scan while dragging its corner');
  });
  const smaller = await until(async()=>{
    const image=await firstImage();
    return image && image.editablePlacement.width < movedImage.editablePlacement.width-5 && image;
  },'resize the same native scan image using a corner');
  const edge = imageFrame+' [data-pdf-image-corner="0,0.5"]';
  await until(()=>evaluate(`(() => {
    const handle = ${ui(edge)};
    if (!handle || handle.closest('.pdf-image-transform') === window.pdfDirectEditTrace.beforeCorner
      || document.querySelectorAll('${imageFrame} .pdf-image-transform-handle').length !== 8) return false;
    handle.scrollIntoView({block:'center',inline:'nearest'});
    const point = handle.getBoundingClientRect();
    return handle.contains(document.elementFromPoint(point.x+point.width/2,point.y+point.height/2));
  })()`), 'mount all eight grips with a clickable side handle');
  at = await point(edge);
  const beforeEdge = await status();
  await drag(at, {x:at.x+16,y:at.y+14}, async () => {
    await until(()=>evaluate('Boolean('+ui(imageFrame+'[data-pdf-image-dragging]')+')'),'preview a horizontal side resize');
    assert.equal((await status()).cursor,beforeEdge.cursor);
  });
  const sideResize = await until(async () => {
    const image = await firstImage();
    return image?.editablePlacement.width < smaller.editablePlacement.width - 2 && image;
  }, 'apply the native side resize only on release');
  assert.ok(close(sideResize.editablePlacement.height - smaller.editablePlacement.height) < .001);
  assert.ok(close(sideResize.editablePlacement.x + sideResize.editablePlacement.width
    - smaller.editablePlacement.x - smaller.editablePlacement.width) < .001);
  await shot('pdf-editor-scan-as-image');
  await saveDocument();
  await reopenSavedOffice(scanFile,canvas);
  const reopened = await firstImage();
  assert.equal((await preview()).textItems.length,0, 'saving the scan does not add recognized text');
  assert.equal(await evaluate('Boolean('+ui(imageFrame)+')'),false,'opening the file in reading mode clears object frames');
  assert.ok(close(reopened.editablePlacement.width-sideResize.editablePlacement.width)<.001);
  const trace = await evaluate('window.pdfDirectEditTrace.events');
  assert.ok(trace.some(event=>event.edit==='replaceText'));
  assert.ok(trace.some(event=>event.edit==='setTextBlockGeometry'));
  assert.ok(trace.some(event=>event.edit==='setTextStyle'));
  assert.ok(trace.filter(event=>event.edit==='setImagePlacement').length===3);
  assert.ok(trace.every(event=>event.action==='document.pdfEdit' && !event.view));
  assert.ok((await status()).cursor>=0 && changed.cursor===start.cursor+1);
  await evaluate('window.pdfDirectEditTrace.restore()');
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples,{recursive:true});
    for (const file of [textFile,scanFile]) {
      assert.ok(readFileSync(join(project,file)).length>0);
      copyFileSync(join(project,file),join(savedChecklistSamples,file));
    }
    writeFileSync(join(savedChecklistSamples,'pdf-direct-editor-routing.json'),JSON.stringify(trace,null,2)+'\n');
  }
  console.log('PDF direct editor OK: in-place input, native text frame, direct style, image-only move/resize, save and reopen');
}
