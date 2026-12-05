import assert from 'node:assert/strict';
import { copyFileSync, mkdirSync, readFileSync } from 'node:fs';
import { join } from 'node:path';

const source = 'pdf-47-viewport-physical-scale.pdf';
const navigationFixture = 'pdf-47-native-navigation-input.pdf';
const selectionFixture = 'pdf-47-native-drag-selection-input.pdf';
export const pdfNativeNavigationFixtures = [[source, navigationFixture], [source, selectionFixture]];
const mode = 'button.document-mode[aria-label="编辑"]';
const ribbon = '.document-ribbon:not([hidden])';
const btn = label=>`button[aria-label=${JSON.stringify(label)}]`;
const tab = label=>`${ribbon} [role=tab][aria-label=${JSON.stringify(label)}]`;
const page = number=>`.pdf-stage[data-page="${number}"]:not([hidden])`;
const canvas = number=>page(number)+' canvas.pdf-page';

export async function checkPdfNativeNavigationDesktop(context) {
  const { activeDocument, call, evaluate, hit, host, openOffice, passed, project, reopenSavedOffice, resize, savedChecklistSamples,
    saveDocument, shot, toggleMax, ui, until, valueOf, waitForForm } = context;
  const path = join(project, navigationFixture);
  const before = readFileSync(path);
  const inspect = async number=>(await host.runtime.dispatch('document.preview',{id:await activeDocument(),page:number})).content;
  const key = (value,code,windowsVirtualKeyCode,modifiers=0)=>call('Input.dispatchKeyEvent',{
    type:'keyDown',key:value,code,windowsVirtualKeyCode,modifiers,
  });
  const confirm = async()=>{
    await evaluate(`${ui('.form-popover form')}.requestSubmit()`);
    await waitForForm();
  };
  const editedTitle = 'Native title from the narrow ribbon';
  const wideText = 'Wide dock authored native text';
  await resize(1540,980);
  await openOffice(navigationFixture,canvas(1));
  await hit('enter the PDF editor',mode);
  await hit('show editing commands in the wide PDF ribbon',tab('编辑'));
  const insert = `${ribbon} ${btn('添加文字')}:not(:disabled)`;
  await until(()=>evaluate(`Boolean(${ui(insert)}) && !${ui(insert)}.closest('[inert]') && ${ui(canvas(1))}?.getBoundingClientRect().width>200`),
    'the canvas finishes repainting beside the usable wide editing ribbon');
  await shot('checklist-pdf-wide-ribbon-and-page');
  await hit('open native text from the expanded toolbar',insert);
  await valueOf('.form-popover input[aria-label="文字"]',wideText);
  await confirm();
  await until(async()=>(await inspect(1)).pages[0].textItems.some(item=>item.text===wideText),'native text is applied while the wide page stays visible');

  await evaluate(`${ui('.document-pane')}.tabIndex=-1; ${ui('.document-pane')}.focus()`);
  await key('f','KeyF',70,process.platform==='darwin' ? 4 : 2);
  await hit('focus the full-document find query','.form-popover input[aria-label="查找"]');
  await valueOf('.form-popover input[aria-label="查找"]','e');
  await evaluate(`${ui('.form-popover form')}.requestSubmit()`);
  const matches = n=>`[role=menuitem][aria-label="页码 ${n}"]`;
  await until(()=>evaluate([1,2,3].map(n=>`Boolean(${ui(matches(n))})`).join(' && ')),
    'editor Find lists all three pages even when some canvases are out of view');
  await shot('checklist-pdf-full-document-find-results');
  await hit('jump straight to the candidate on page three',matches(3));
  await until(()=>evaluate(`document.querySelector('.document-search-source[data-text-source="native"]') &&
    document.querySelector('.pdf-page-status')?.textContent.startsWith('3 /') && window.getSelection()?.toString().toLowerCase()==='e'`),
    'navigate to and highlight the native match in edit mode');
  await hit('keep the edit tab for collapse testing',tab('编辑'));
  await toggleMax(false);
  await resize(1110,940);
  const overflow = `${ribbon} .office-group-overflow:not([hidden])`;
  for (let count=0; count<10 && !await evaluate('Boolean('+ui(overflow)+')'); count++) {
    const found=await evaluate(`(() => {
      const right=${ui('[data-window="editor"]')}.getBoundingClientRect();
      const edge=[...document.querySelectorAll('.dock > .handle.right')].find(node=>{
        const bounds=node.getBoundingClientRect();
        return Math.abs(bounds.right-right.left)<12 && bounds.top<right.bottom && bounds.bottom>right.top;
      });
      edge?.dispatchEvent(new KeyboardEvent('keydown',{key:'ArrowRight',bubbles:true}));
      return Boolean(edge);
    })()`);
    if (!found) break;
    await evaluate('new Promise(resolve=>requestAnimationFrame(()=>resolve(true)))');
  }
  await hit('open the compact dock’s overflow menu',overflow);
  await hit('open the hidden document information group','[role=menuitem][aria-label="文档信息"]');
  await hit('edit native metadata from the overflow panel','.office-group-popup '+btn('文档属性'));
  await valueOf('.form-popover input[aria-label="标题"]',editedTitle);
  await confirm();
  await until(async()=>(await inspect(1)).documentInfo.Title===editedTitle,'the overflow action updates the same native PDF AST');
  await shot('checklist-pdf-narrow-ribbon-native-action');
  await toggleMax(true);
  await saveDocument();
  const data=readFileSync(path);
  assert.deepEqual(data.subarray(0,before.length),before);
  await reopenSavedOffice(navigationFixture,canvas(1));
  const reopened = await inspect(1);
  assert.equal(reopened.documentInfo.Title,editedTitle);
  assert.ok(reopened.pages[0].textItems.some(item=>item.text===wideText));
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples,{recursive:true});
    copyFileSync(path,join(savedChecklistSamples,'pdf-47-wide-narrow-native-navigation.pdf'));
  }
  await shot('checklist-pdf-navigation-native-reopened');
  passed('PDF-E046','PDF-E077','PDF-V117','PDF-V118');
}

export async function checkPdfDragSelectionDesktop(context) {
  const { openOffice,call,evaluate,hit,passed,resize,shot,ui,until,valueOf } = context;
  await resize(1540,980);
  await openOffice(selectionFixture,canvas(1));
  const readerPage='.document-reading-controls:not([hidden]) input[aria-label="页码"]';
  await until(()=>evaluate('Boolean('+ui(readerPage)+')'),'resume the PDF reader before jumping');
  await valueOf(readerPage,'3');
  await hit('show all of the selected page','.document-reading-controls:not([hidden]) '+btn('适应整页'));
  const sourceText = ['C. Engineering sheet at UserUnit 2','Calibrated mid-page grid'];
  const points = await until(()=>evaluate(`(() => {
    const area=${ui(page(3)+' .pdf-text')};
    const spans=area && [...area.querySelectorAll('span')];
    const first=spans?.find(span=>span.textContent===${JSON.stringify(sourceText[0])});
    const last=spans?.find(span=>span.textContent===${JSON.stringify(sourceText[1])});
    if (!first || !last) return;
    const point=(node,offset,right)=>{
      const range=document.createRange();
      range.setStart(node,offset); range.setEnd(node,offset+1);
      const box=range.getBoundingClientRect();
      return {x:right ? box.right-.25 : box.left+.25,y:box.top+box.height/2};
    };
    const start=point(first.firstChild,0,false), end=point(last.firstChild,last.textContent.length-1,true);
    if(![start,end].every(p=>area.contains(document.elementFromPoint(p.x,p.y)))) return;
    return {start,end};
  })()`),'both native lines occupy real selectable positions in the paper');
  await call('Input.dispatchMouseEvent',{type:'mousePressed',...points.start,button:'left',buttons:1,clickCount:1});
  for (const ratio of [.25,.5,.75,1]) await call('Input.dispatchMouseEvent',{type:'mouseMoved',buttons:1,
    x:points.start.x+(points.end.x-points.start.x)*ratio,y:points.start.y+(points.end.y-points.start.y)*ratio});
  await call('Input.dispatchMouseEvent',{type:'mouseReleased',...points.end,button:'left',buttons:0,clickCount:1});
  await until(()=>evaluate(`Boolean(window.getSelection()?.toString().includes(${JSON.stringify(sourceText[0].slice(3,18))})) &&
    Boolean(window.getSelection()?.toString().includes(${JSON.stringify(sourceText[1].slice(3,18))}))`),'physically drag-select text on two independent PDF lines');
  const copied=await evaluate(`(() => {
    const data=new DataTransfer();
    ${ui(page(3)+' .pdf-text')}.dispatchEvent(new ClipboardEvent('copy',{clipboardData:data,bubbles:true,cancelable:true}));
    return data.getData('text/plain');
  })()`);
  assert.equal(copied,sourceText.join('\n'));
  await shot('checklist-pdf-drag-select-native-lines');

  passed('PDF-E037','PDF-E074');
}
