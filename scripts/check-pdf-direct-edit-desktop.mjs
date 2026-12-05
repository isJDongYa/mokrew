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
  await resetTrace();
  const start = await status();
  const heading = 'Operations report';
  const replacement = 'Operations log';
  await clickAt(await textPoint(heading),2);
  await until(() => evaluate(`document.activeElement===${ui(editor)}`),'focus a caret over the original printed line');
  await evaluate(ui(editor) + '.select()');
  await call('Input.insertText',{text:replacement});
  assert.equal((await status()).cursor,start.cursor, 'typing stays in the page until commit');
  await shot('pdf-editor-text-in-place');
  await key('Escape','Escape',0,27);
  await until(() => evaluate('!' + ui(editor)), 'Escape cancels the page edit');
  assert.equal((await status()).cursor,start.cursor);
  await clickAt(await textPoint(heading),2);
  await until(() => evaluate(`document.activeElement===${ui(editor)}`),'reopen the same native text inline');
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
  await clickAt(await textPoint('Record NB-001'));
  const move = textFrame+' [data-pdf-text-block-handle="move"]';
  await until(()=>evaluate('Boolean('+ui(move)+')'),'show a text frame without intercepting its text');
  let at = await point(move);
  const beforeMove = await status();
  await drag(at,{x:at.x+31,y:at.y-47},async()=>{
    await until(()=>evaluate('Boolean('+ui(textFrame+'[data-pdf-text-block-dragging="move"]')+')'),'preview while dragging the original text frame');
    assert.equal(await evaluate('!'+ui(textFrame+'-ghost')+'.hidden'),true);
    assert.equal((await status()).cursor,beforeMove.cursor);
  });
  const moved = await until(async()=>{
    const block=await record();
    return block && block.bounds[0]>originalBlock.bounds[0]+5 && block.bounds[3]>originalBlock.bounds[3]+5 && block;
  },'commit the text frame move in source page space');
  assert.equal((await status()).cursor,beforeMove.cursor+1);
  assert.equal(moved.id,originalBlock.id);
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
  },'reflow actual PDF text inside the narrower frame');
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
  await clickAt(await textPoint('Record NB-001'),2);
  await until(()=>evaluate(`document.activeElement===${ui(editor)} && ${ui(editor)} instanceof HTMLTextAreaElement`),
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
  at = await point(corner);
  await drag(at,{x:at.x+38,y:at.y-38},async()=>{
    await until(()=>evaluate('Boolean('+ui(imageFrame+'[data-pdf-image-dragging]')+')'),'preview the scan while dragging its corner');
  });
  const smaller = await until(async()=>{
    const image=await firstImage();
    return image && image.editablePlacement.width < movedImage.editablePlacement.width-5 && image;
  },'resize the same native scan image using a corner');
  await shot('pdf-editor-scan-as-image');
  await saveDocument();
  await reopenSavedOffice(scanFile,canvas);
  const reopened = await firstImage();
  assert.equal((await preview()).textItems.length,0, 'saving the scan does not add recognized text');
  assert.ok(close(reopened.editablePlacement.width-smaller.editablePlacement.width)<.001);
  const trace = await evaluate('window.pdfDirectEditTrace.events');
  assert.ok(trace.some(event=>event.edit==='replaceText'));
  assert.ok(trace.some(event=>event.edit==='setTextBlockGeometry'));
  assert.ok(trace.some(event=>event.edit==='setTextStyle'));
  assert.ok(trace.filter(event=>event.edit==='setImagePlacement').length===2);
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
