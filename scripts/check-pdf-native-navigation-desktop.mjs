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
import {exposePdfRibbonCommand} from './check-pdf-local-desktop.mjs';

const source = 'pdf-47-viewport-physical-scale.pdf';
const navigationFixture = 'pdf-47-native-navigation-input.pdf';
const selectionFixture = 'pdf-47-native-drag-selection-input.pdf';
export const pdfNativeNavigationFixtures = [[source, navigationFixture], [source, selectionFixture]];
const bookmarkFixture='pdf-91-linked-contents-pages.pdf';
const layers='ast-verification/pdf-ast-screen-and-print-layers.pdf',layerPhases='pdf-12-presentation-layers.pdf';
export const pdfLayerPanelFixtures=[layers,layerPhases];
export const pdfBookmarkPaneFixtures=[bookmarkFixture];
const thumbnailReport='pdf-01-operations-report.pdf';
export const pdfThumbnailNavigationFixtures=[thumbnailReport,source];
const mode = 'button.document-mode[aria-label="编辑"]';
const ribbon = '.document-ribbon:not([hidden])';
const btn = label=>`button[aria-label=${JSON.stringify(label)}]`;
const tab = label=>`${ribbon} [role=tab][aria-label=${JSON.stringify(label)}]`;
const page = number=>`.pdf-stage[data-page="${number}"]:not([hidden])`;
const canvas = number=>page(number)+' canvas.pdf-page';

export async function checkPdfBookmarkPaneDesktop({activeDocument,call,evaluate,hit,host,mouseClick,openOffice,
  project,resize,shot,ui,until,valueOf}) {
  const pane='.office-nav:not([hidden])';
  const tree=pane+' [role="tree"][aria-label="PDF 书签"]';
  const row=title=>tree+' button[role="treeitem"][aria-label='+JSON.stringify(title)+']';
  const visibleRow=title=>row(title)+':not(.pdf-bookmark-children[hidden] *)';
  const reader='.document-reading-controls:not([hidden])';
  const zoom=reader+' input[data-zoom]';
  const current=number=>until(()=>evaluate(ui('.pdf-page-status')+'?.textContent.startsWith('+JSON.stringify(number+' /')+')'),
    'paint the requested PDF location '+number);
  const key=async (key,windowsVirtualKeyCode)=>{
    for(const type of ['keyDown','keyUp']) await call('Input.dispatchKeyEvent',{type,key,code:key,windowsVirtualKeyCode});
  };
  const box=selector=>evaluate(`(() => {
    const rectangle=${ui(selector)}.getBoundingClientRect();
    return {x:rectangle.left+rectangle.width/2,y:rectangle.top+rectangle.height/2};
  })()`);
  const status=()=>evaluate(`[ ${ui('.pdf-page-status')}.textContent, ${ui('.pdf-zoom-status')}.textContent ]`);
  const path=join(project,bookmarkFixture);
  const original=readFileSync(path);
  await resize(1510,930);
  await openOffice(bookmarkFixture,canvas(1));
  await hit('open the PDF reading navigation sidebar',reader+' '+btn('书签导航'));
  const root=row('港口巡检');
  await until(()=>evaluate('Boolean('+ui(root)+')'),'mount the genuine nested native bookmark tree');
  await evaluate(ui(root)+'.focus()');
  if (await evaluate(ui(root)+'.getAttribute("aria-expanded")==="true"')) await key('ArrowLeft',37);
  await until(()=>evaluate('!'+ui(visibleRow('Gate checkpoint 01'))),'collapse the original bookmark branch by keyboard');
  await key('ArrowRight',39);
  await until(()=>evaluate(`${ui(root)}?.getAttribute('aria-expanded')==='true' && Boolean(${ui(visibleRow('Gate checkpoint 01'))})`),
    'expand the same branch from the sidebar');
  await key('ArrowRight',39);
  await until(()=>evaluate('document.activeElement==='+ui(visibleRow('Gate checkpoint 01'))),'move keyboard focus to the first child');
  const child=visibleRow('Gate checkpoint 01');
  const offsets=await evaluate(`[getComputedStyle(${ui(root)}).paddingInlineStart,
    getComputedStyle(${ui(child)}).paddingInlineStart].map(parseFloat)`);
  assert.ok(offsets[1]>offsets[0]);
  assert.equal(await evaluate(ui(child)+'.getAttribute("aria-level")'),'2');

  await valueOf(zoom,'175');
  const prior=await status();
  const contextAt=await box(child);
  await call('Input.dispatchMouseEvent',{type:'mousePressed',...contextAt,button:'right',buttons:2,clickCount:1});
  await call('Input.dispatchMouseEvent',{type:'mouseReleased',...contextAt,button:'right',clickCount:1});
  await hit('follow the child’s native destination through its context menu','[role=menuitem][aria-label="跳到此书签"]');
  await current(2);
  assert.equal(await evaluate(ui(child)+'.getAttribute("aria-current")'),'location');
  assert.notEqual((await status())[1],prior[1]);
  await hit('pop the actual bookmark navigation history',reader+' '+btn('返回上一位置')+':enabled');
  await current(1);
  assert.deepEqual(await status(),prior);
  await hit('return to exactly the bookmark target',reader+' '+btn('前往下一位置')+':enabled');
  await current(2);

  const unavailable=row('External navigation omitted');
  await evaluate(ui(unavailable)+'.scrollIntoView({block:"nearest"})');
  await mouseClick(unavailable);
  await until(()=>evaluate(ui(pane+' .pdf-bookmark-status:not([hidden])')+'?.textContent.length>0'),
    'explain the unresolved destination without moving to a different page');
  await current(2);
  await shot('pdf-bookmark-native-tree-with-unavailable-destination');
  await hit('switch the sidebar from bookmarks to thumbnails',pane+' '+btn('导航缩略图'));
  await until(()=>evaluate('Boolean('+ui(pane+' [data-office-pdf-page="2"][aria-current="page"]')+')'),
    'the current page remains active in the thumbnail pane');
  await hit('switch to fitting the document width before resizing the navigation pane',reader+' '+btn('适应宽度'));

  const grip='.pdf-navigation-grip:not([hidden])';
  const rect=()=>evaluate(`(() => {
    const nav=${ui(pane)}, body=${ui('.document-body.pdf-document')}, paper=${ui(page(2))};
    const view=body.getBoundingClientRect(),sheet=paper.getBoundingClientRect();
    return {width:nav.offsetWidth,view:body.clientWidth,paper:sheet.width,anchor:(view.top-sheet.top)/sheet.height};
  })()`);
  const before=await rect(), start=await box(grip);
  await evaluate(`window.pdfSidebarPointers=[]; for(const type of ['pointerdown','pointermove','pointerup','lostpointercapture'])
    document.addEventListener(type,e=>window.pdfSidebarPointers.push([type,e.target.className,e.pointerId,e.button,e.buttons,e.clientX]),true);`);
  assert.equal(await evaluate(`document.elementFromPoint(${start.x},${start.y})===${ui(grip)}`),true,
    JSON.stringify({before,start}));
  await call('Input.dispatchMouseEvent',{type:'mousePressed',...start,button:'left',buttons:1,clickCount:1});
  await call('Input.dispatchMouseEvent',{type:'mouseMoved',x:start.x+24,y:start.y,button:'left',buttons:1});
  await call('Input.dispatchMouseEvent',{type:'mouseMoved',x:start.x+62,y:start.y,button:'left',buttons:1});
  await call('Input.dispatchMouseEvent',{type:'mouseReleased',x:start.x+62,y:start.y,button:'left',clickCount:1});
  const after=await until(async()=>{const state=await rect();return state.width>before.width+40 && state;},
    'resize the actual PDF sidebar with the live splitter').catch(async error=>{
    await shot('pdf-sidebar-resize-failure');
    throw new Error(JSON.stringify({before,after:await rect(),grip:await box(grip),events:await evaluate('window.pdfSidebarPointers')}),{cause:error});
  });
  assert.ok(after.view<before.view-40 && Math.abs(after.anchor-before.anchor)<.06,JSON.stringify({before,after}));
  await until(async()=>{const changed=await rect();return Math.abs(changed.paper-(changed.view-24))<3 && changed.paper<before.paper-40},
    'refit the native PDF width to the resized navigation pane');
  await current(2);
  assert.equal(await evaluate('document.activeElement==='+ui(grip)),true);
  await hit('show the same bookmark tree after switching the panel',pane+' '+btn('导航书签'));
  assert.equal(await evaluate(ui(root)+'.getAttribute("aria-expanded")'),'true');
  const close=pane+' .office-side-title '+btn('关闭窗格');
  await mouseClick(close);
  await until(()=>evaluate('!'+ui(pane)+' && document.activeElement==='+ui('.document-body.pdf-document')),
    'return focus to the preserved reading position when the navigation panel closes');
  await current(2);
  const sourceStatus=await host.runtime.dispatch('document.status',{id:await activeDocument()});
  assert.equal(sourceStatus.dirty,false);
  assert.deepEqual(readFileSync(path),original);
  await shot('pdf-bookmark-pane-closed-with-reading-position');
}

export async function checkPdfLayerPanelDesktop({activeDocument,workspace,firstChat,selectChat,rail,call,evaluate,hit,host,openOffice,project,resize,shot,toggleMax,ui,until,valueOf}) {
  const initial=layers.split('/').at(-1);
  const sidebar='.pdf-layers:not([hidden])';
  const layer=name=>sidebar+' input[aria-label='+JSON.stringify(name)+']';
  const show=()=>hit('show current PDF layer navigation','.document-reading-controls '+btn('图层'));
  const checked=name=>evaluate(ui(layer(name))+'?.checked');
  const key=async(name,windowsVirtualKeyCode,code=name)=>{
    for(const type of ['keyDown','keyUp']) await call('Input.dispatchKeyEvent',{type,key:name,code,windowsVirtualKeyCode});
  };
  const source=join(project,initial),before=readFileSync(source);
  await resize(1480,960);
  const chat='[data-session='+JSON.stringify(firstChat.id)+'] .tree-label';
  if(!await evaluate('Boolean('+ui(chat)+')'))await rail('sessions');
  await selectChat(firstChat.id);
  if(!await evaluate('Boolean('+ui('.file-list')+')'))await rail('files');
  await openOffice(initial,canvas(1));
  await show();
  const section=sidebar+' details',summary=section+' summary';
  await until(()=>evaluate(ui(summary)+'?.textContent==="Production layers" && '+ui(section)+'.open'),'show the actual authored layer section');
  await hit('collapse the production layer group',summary);
  assert.equal(await evaluate(ui(section)+'.open'),false);
  await evaluate(ui(summary)+'.focus()');
  await key('Enter',13);
  await until(()=>evaluate(ui(section)+'.open'),'expand the authored layer group by keyboard');
  assert.equal(await evaluate(ui(layer('Required content'))+'.disabled'),true);
  assert.match(await evaluate(ui(layer('Required content'))+'.getAttribute("aria-description")'),/锁定/u);
  assert.match(await evaluate(ui(sidebar+' .pdf-layer-purpose')+'.textContent'),/当前视图.*打印/u);
  const matches=term=>evaluate(ui(page(1)+' .pdf-text')+'?.textContent.includes('+JSON.stringify(term)+')');
  const current=await activeDocument();
  const query=async pdf=>{
    let r=await host.runtime.dispatch('tool.invoke',{name:'document_read',workspace:workspace.id,session:firstChat.id,
      input:{id:current,pdf}});
    if(r.detailResource)r=JSON.parse(host.runtime.resources.bytes(r.detailResource).toString());
    assert.ok(r.ok,r.text);
    return JSON.parse(r.text).content;
  };
  const groups=await query({scope:'layers'});
  const overlay=groups.items.find(g=>g.name==='Print overlay');
  assert.equal(overlay.visible,false);
  assert.equal(overlay.printable,true);
  const compareLayers=async()=>{
    const layerVisibility={[overlay.id]:await checked('Print overlay')};
    const projected=await query({scope:'text',page:1,layerMode:'visible',layerVisibility});
    const all=await query({scope:'text',page:1,layerMode:'all',layerVisibility});
    await until(()=>evaluate('!!'+ui(page(1)+' .pdf-text')+'?.textContent'),
      'wait for the visible text layer before comparing it with the AST');
    for(const term of ['PRINT LAYER','SCREEN LAYER','NEGATED GROUP','SINGLE GROUP']) {
      const shown=await matches(term);
      assert.equal(projected.items.some(i=>i.text===term),shown,term);
      assert.equal(all.items.find(i=>i.text===term).layerProjection.visible,shown,term);
    }
    assert.deepEqual(await query({scope:'layers'}),groups);
  };
  assert.equal(await matches('PRINT LAYER'),false);
  await compareLayers();
  await evaluate(ui(layer('Print overlay'))+'.focus()');
  await key(' ',32,'Space');
  await until(async()=>await matches('PRINT LAYER') && await checked('Print overlay'),'paint and enable hits in the toggled layer');
  await compareLayers();
  await until(()=>evaluate('document.activeElement==='+ui(layer('Print overlay'))),'return keyboard focus to the changed layer');
  await key(' ',32,'Space');
  await until(async()=>!await matches('PRINT LAYER') && !await checked('Print overlay'),'remove both the paint and the hit target');
  assert.deepEqual(readFileSync(source),before);
  await compareLayers();
  await shot('pdf-layer-eye-lock-and-expanded-group');

  await toggleMax(false);
  await openOffice(layerPhases,canvas(1));
  if (!await evaluate('Boolean('+ui(layer('Red phase'))+')')) await show();
  const toolbar='.document-reading-controls:not([hidden])';
  await valueOf(toolbar+' input[type=number]','2');
  await until(()=>evaluate('Boolean('+ui(canvas(2))+')'),'render the physical page with the two exclusive groups');
  const color=async(x,y)=>evaluate(`(() => {const paper=${ui(canvas(2))};if(!paper?.width)return;
    const rgba=[...paper.getContext('2d').getImageData(Math.round(paper.width*${x/420}),Math.round(paper.height*${1-y/300}),1,1).data];
    return [...rgba.slice(0,3).map(channel=>Math.round(channel*rgba[3]/255+255-rgba[3])),255];})()`);
  const marked=(pixel,channel)=>pixel?.[3]===255 && (channel===undefined ? pixel.slice(0,3).every(value=>value>245)
    : pixel.slice(0,3).every((value,index)=>index===channel ? value>170 : value<40));
  async function enable(name) {
    if (!await checked(name)) {
      await evaluate(ui(layer(name))+'.focus()');
      await key(' ',32,'Space');
    }
    await until(()=>checked(name),'enable '+name+' with the native checkbox');
  }
  const matchesPixels=(left,right)=>until(async()=>marked(await color(100,200),left) && marked(await color(320,200),right),
    'paint only the enabled exclusive layer').catch(async error=>{
      throw new Error(error.message+' '+JSON.stringify({left:await color(100,200),right:await color(320,200),
        selected:[await checked('Red phase'),await checked('Green phase')]}),{cause:error});
    });
  await enable('Red phase');
  await matchesPixels(0,undefined);
  await enable('Green phase');
  await matchesPixels(undefined,1);
  assert.equal(await checked('Red phase'),false);
  assert.equal((await host.runtime.dispatch('document.status',{id:await activeDocument()})).cursor,0);
  await shot('pdf-optional-content-exclusive-keyboard-state');
}

export async function checkPdfBookmarkEditingDesktop({activeDocument,call,evaluate,hit,host,openOffice,project,reopenSavedOffice,
  resize,saveDocument,savedChecklistSamples,shot,ui,until,valueOf,waitForForm}) {
  const navigation='.office-nav:not([hidden])';
  const tree=navigation+' .pdf-bookmark-tree';
  const row=title=>navigation+' .pdf-bookmark-row[aria-label='+JSON.stringify(title)+']';
  const first='Gate checkpoint 01',second='Gate checkpoint 02',renamed='Dock gate cargo check',child='New position at the berth';
  const path=join(project,bookmarkFixture),before=readFileSync(path);
  const state=async()=> (await host.runtime.dispatch('document.preview',{id:await activeDocument(),page:1})).content;
  const root=async()=> (await state()).outline[0];
  const key=async(name,code)=>{
    for (const type of ['keyDown','keyUp']) await call('Input.dispatchKeyEvent',{type,key:name,code:name,windowsVirtualKeyCode:code});
  };
  const at=(selector,vertical=.5)=>until(()=>evaluate(`(() => {const item=${ui(selector)};
    if(!item?.getClientRects().length)return;const b=item.getBoundingClientRect(),x=b.left+b.width/2,y=b.top+b.height*${vertical};
    return item.contains(document.elementFromPoint(x,y)) && {x,y};})()`),'reach the real tree row '+selector);
  const mouse=(type,point,button='left')=>call('Input.dispatchMouseEvent',{type,...point,button,
    buttons:type==='mouseReleased'?0:button==='right'?2:1,clickCount:type==='mouseMoved'?0:1});
  async function menu(title,label) {
    await evaluate(ui(row(title))+'?.scrollIntoView({block:"nearest"})');
    const point=await at(row(title));
    await mouse('mousePressed',point,'right');await mouse('mouseReleased',point,'right');
    await hit(label,'[role=menuitem][aria-label='+JSON.stringify(label)+']:enabled');
  }
  async function drag(source,target,position,cancel=false) {
    const from=await at(row(source)+' .pdf-bookmark-grip'),to=await at(row(target),position==='before'?.12:.5);
    await mouse('mousePressed',from);await mouse('mouseMoved',to);
    await until(()=>evaluate(ui(row(target))+'?.dataset.pdfBookmarkDrop==='+JSON.stringify(position)),'show the actual tree insertion position');
    if(cancel) await key('Escape',27);
    else await shot('pdf-bookmark-drag-'+position);
    await evaluate('window.pdfTreeBefore='+ui(tree));
    await mouse('mouseReleased',to);
    if(!cancel) await until(()=>evaluate(`${ui(tree)} && ${ui(tree)}!==window.pdfTreeBefore`),'finish the outline update and remount its native tree');
  }
  async function submit(title) {
    await valueOf('.form-popover input[aria-label="标题"]',title);
    await hit('confirm the native bookmark title','.form-popover button[type=submit]:enabled');
    await waitForForm();
  }
  await resize(1510,950);
  await openOffice(bookmarkFixture,canvas(1));
  await hit('display the native bookmark tree','.document-reading-controls '+btn('书签导航'));
  await hit('enter PDF editing from the bookmark tree',mode);
  const rootRow=row('港口巡检');
  await until(()=>evaluate('Boolean('+ui(rootRow+' .pdf-bookmark-grip')+')'),'mount the native editable tree before opening its commands');
  if (!await evaluate(ui(rootRow)+'?.getAttribute("aria-expanded")==="true"')) {
    await evaluate(ui(rootRow)+'.focus()');await key('ArrowRight',39);
  }
  await menu(first,'重命名书签');
  await submit(renamed);
  await until(async()=> (await root()).items[0].title===renamed,'persist the renamed original outline item');
  await drag(second,renamed,'before',true);
  assert.equal((await root()).items[0].title,renamed);
  await drag(second,renamed,'before');
  await until(async()=> (await root()).items[0].title===second,'move the second bookmark before the renamed entry');
  await until(()=>evaluate(ui(row(second))+'?.nextElementSibling==='+ui(row(renamed))),'mount the reordered bookmark rows before dragging again');
  await drag(renamed,second,'inside');
  await until(async()=> (await root()).items[0].items?.[0]?.title===renamed,'apply the dropped indentation to the native outline tree');
  await hit('show the editable document viewport controls',tab('开始'));
  await hit('pin the current physical page for bookmark capture','.office-page-tools '+btn('单页查看'));
  await valueOf('.office-page-tools input[aria-label="页码"]','3');
  await until(()=>evaluate('Boolean('+ui(canvas(3))+')'),'paint the selected page before setting its exact zoom');
  await valueOf('.office-page-tools input[data-zoom]','175%');
  await until(()=>evaluate(`${ui('.pdf-page-status')}?.textContent.startsWith('3 /') && ${ui('.pdf-zoom-status')}?.textContent==='175%'`),
    'set the real paper position to capture as a bookmark');
  const leftEdge=await until(()=>evaluate(`(()=>{
    const c=${ui(canvas(3))}?.getBoundingClientRect(),v=${ui('.document-body.pdf-document')}.getBoundingClientRect();
    if(!c || Math.abs(c.width-420*4/3*1.75)>1)return;
    return {x:Math.max(0,v.left-c.left)*420/c.width};
  })()`),'measure the left visible paper position at the final zoom');
  await shot('pdf-bookmark-xyz-capture-before');
  await evaluate('window.pdfTreeBefore='+ui(tree));
  await menu(renamed,'使用当前页和缩放');
  const moved=await until(async()=>{
    const found=(await root()).items[0].items[0];
    return found.fit==='XYZ' && Math.abs(found.parameters[2]-1.75)<1e-9 && found;
  },'write the current zoom and location into the native XYZ bookmark').catch(async error=>{
    throw new Error(error.message+' '+JSON.stringify({entry:(await root()).items[0].items[0],
      page:await evaluate(ui('.pdf-page-status')+'?.textContent'),zoom:await evaluate(ui('.pdf-zoom-status')+'?.textContent')}),{cause:error});
  });
  assert.equal(moved.pageNumber,3);
  assert.ok(Math.abs(moved.parameters[0]-leftEdge.x)<.01);
  assert.equal(moved.parameters[1],540);
  await until(()=>evaluate(`${ui(tree)} && ${ui(tree)}!==window.pdfTreeBefore`),'mount the revised native bookmark branch before creating the child');
  // The status bar survives an outline revision. Require the newly mounted page
  // itself to have the expected scale before capturing another destination.
  await until(()=>evaluate(`${ui('.pdf-page-status')}?.textContent.startsWith('3 /') && ${ui('.pdf-zoom-status')}?.textContent==='175%'
    && Math.abs(${ui(canvas(3))}?.getBoundingClientRect().width-420*4/3*1.75)<1`),
    'keep the same paper view after the preceding outline update');
  await menu(second,'在当前位置添加子书签');
  await submit(child);
  await until(async()=> (await root()).items[0].items.some(item=>item.title===child && item.pageNumber===3),'append a second native child at the current destination');
  await hit('undo addition of the bookmark','.office-quick-actions button[aria-label="撤销"]:enabled');
  await until(async()=>!(await root()).items[0].items.some(item=>item.title===child),'undo only the native child creation');
  await until(()=>evaluate(`${ui(tree)} && !${ui(tree)}.textContent.includes(${JSON.stringify(child)})`),
    'wait for the rendered tree to lose the child before redo');
  await hit('redo addition of the bookmark','.office-quick-actions button[aria-label="重做"]:enabled');
  await until(async()=> (await root()).items[0].items.some(item=>item.title===child),'restore the same child');
  await until(()=>evaluate(`${ui(tree)}?.textContent.includes(${JSON.stringify(child)})`),
    'wait for the redone branch before opening its destination menu');
  async function destination(caption,target,name) {
    await evaluate('new Promise(resolve=>requestAnimationFrame(()=>requestAnimationFrame(()=>resolve(true))))');
    await hit('show navigation commands','.document-ribbon [role=tab][aria-label="开始"]');
    await hit('show the named destination manager','.document-ribbon '+btn('命名目标'));
    await shot('pdf-bookmark-destination-'+caption);
    await hit(caption,'[role=menuitem][aria-label='+JSON.stringify(caption)+']:enabled');
    await until(()=>evaluate('Boolean('+ui('.form-popover form')+')'),'open destination settings for '+caption);
    if (target) await valueOf('.form-popover select[aria-label="命名目标"]',target);
    if (name) await valueOf('.form-popover input[aria-label="目标名称"]',name);
    await hit('apply native named destination','.form-popover button[type=submit]:enabled');
    await waitForForm();
  }
  const entry=async name=>(await state()).namedDestinations.find(item=>item.name===name);
  const oldName='Custom inspection',newName='Inspection number 114';
  await destination('新建命名目标',undefined,oldName);
  await until(async()=> (await entry(oldName))?.pageNumber===3,'create an XYZ target on page 3');
  await valueOf('.office-page-tools input[aria-label="页码"]','2');
  await until(()=>evaluate('Boolean('+ui(canvas(2))+')'),'show page 2');
  await destination('更新到当前位置',oldName);
  await until(async()=> (await entry(oldName))?.pageNumber===2,'move the native named destination');
  await destination('重命名目标',oldName,newName);
  await until(async()=> (await entry(newName))?.pageNumber===2 && !await entry(oldName),'rename the destination');
  await destination('删除命名目标',newName);
  await until(async()=>!await entry(newName),'delete the native destination');
  for (const [label,exists] of [['撤销',true],['重做',false],['撤销',true]]) {
    await hit(label,'.office-quick-actions '+btn(label)+':enabled');
    await until(async()=>Boolean(await entry(newName))===exists,'restore the same named target');
  }
  const captured=await entry(newName);
  assert.equal(captured.fit,'XYZ');
  assert.deepEqual(readFileSync(path),before);
  await saveDocument();
  if (savedChecklistSamples) copyFileSync(path,join(savedChecklistSamples,'pdf-native-bookmarks-drag-and-view-reopened.pdf'));
  await reopenSavedOffice(bookmarkFixture,'canvas.pdf-page');
  assert.deepEqual((await root()).items[0].items.slice(0,2).map(item=>[item.title,item.pageNumber,item.fit]),[[renamed,3,'XYZ'],[child,3,'XYZ']]);
  const savedBookmarks=(await root()).items[0].items.slice(0,2);
  assert.ok(savedBookmarks.every(item=>Math.abs(item.parameters[2]-1.75)<1e-9),JSON.stringify(savedBookmarks));
  const native=await state();
  assert.ok(native.outline.some(item=>item.title==='External navigation omitted' && !item.pageNumber));
  assert.ok(native.namedDestinations.length>0);
  assert.deepEqual((await entry(newName)).parameters,captured.parameters);
  assert.equal((await entry(newName)).pageNumber,2);
  await shot('pdf-native-bookmark-hierarchy-reopened');
}

export async function checkPdfThumbnailNavigationDesktop({activeDocument,call,evaluate,hit,host,openOffice,project,
  resize,shot,toggleMax,ui,until}) {
  const pane='.office-nav:not([hidden])';
  const reader='.document-reading-controls:not([hidden])';
  const thumb=number=>pane+' button[data-office-pdf-page="'+number+'"]';
  const current=number=>until(()=>evaluate(ui(thumb(number))+'?.getAttribute("aria-current")==="page"'),
    'mark the exact physical page '+number+' in the navigation pane');
  const count=()=>evaluate(`document.querySelectorAll(${JSON.stringify(pane+' [data-office-pdf-page] canvas')}).length`);
  const key=async(key,windowsVirtualKeyCode)=>{
    for(const type of ['keyDown','keyUp']) await call('Input.dispatchKeyEvent',{type,key,code:key,windowsVirtualKeyCode});
  };
  const point=number=>until(()=>evaluate(`(() => {
    const element=${ui(thumb(number))}, box=element?.getBoundingClientRect();
    if(!box?.width) return;
    const x=box.left+box.width/2,y=box.top+box.height/2;
    if(element.contains(document.elementFromPoint(x,y))) return {x,y};
  })()`),'reach the actual thumbnail '+number);
  const ensurePane=async()=>{
    if (!await evaluate('Boolean('+ui(thumb(1))+')')) await hit('open the real reading thumbnails',reader+' '+btn('缩略图'));
  };
  const sourcePath=join(project,thumbnailReport), original=readFileSync(sourcePath);
  await resize(1450,800);
  await openOffice(thumbnailReport,canvas(1));
  await ensurePane();
  await until(()=>evaluate('Boolean('+ui(thumb(1)+' canvas')+')'),'paint the actual first thumbnail');
  await current(1);
  assert.equal(await evaluate('Boolean('+ui(thumb(10)+' canvas')+')'),false);
  assert.ok(await count()<10);
  const active=await evaluate('getComputedStyle('+ui(thumb(1))+').boxShadow');
  assert.match(active,/2px/u);
  const hover=await point(2);
  await call('Input.dispatchMouseEvent',{type:'mouseMoved',...hover});
  await until(()=>evaluate(`getComputedStyle(${ui(thumb(2))}).boxShadow.includes('1px')`),'draw the true thin hover frame on a thumbnail');
  await evaluate(ui(thumb(1))+'.focus()');
  await key('End',35);
  await until(()=>evaluate('document.activeElement==='+ui(thumb(10))+' && Boolean('+ui(thumb(10)+' canvas')+')'),
    'fetch the final thumbnail only after keyboard focus reveals it');
  assert.ok(await evaluate(ui(canvas(1))+'?.width>0'),'keep the current canvas painted while the sidebar renders');
  await key('Enter',13);
  await current(10);
  await until(()=>evaluate(ui(canvas(10))+'?.width>0'),'paint the page reached by keyboard');

  await hit('enter the desk’s editor without entering organization mode',mode);
  await current(10);
  const start=await point(10), end=await point(9);
  await call('Input.dispatchMouseEvent',{type:'mousePressed',...start,button:'left',buttons:1,clickCount:1});
  await call('Input.dispatchMouseEvent',{type:'mouseMoved',...end,button:'left',buttons:1});
  assert.equal(await evaluate('Boolean('+ui('[data-pdf-drop-edge],[data-pdf-reordering]')+')'),false);
  await call('Input.dispatchMouseEvent',{type:'mouseReleased',...end,button:'left',clickCount:1});
  assert.equal((await host.runtime.dispatch('document.status',{id:await activeDocument()})).dirty,false);
  assert.deepEqual(readFileSync(sourcePath),original);
  await shot('pdf-thumbnail-navigation-does-not-reorder-in-general-editor');

  await toggleMax(false);
  await openOffice(source,canvas(1));
  await ensurePane();
  await hit('enable actual facing-page navigation',btn('对页'));
  const cover=btn('独立封面')+'[aria-pressed="false"]';
  if (await evaluate('Boolean('+ui(cover)+')')) await hit('leave the first page as a separate cover',cover);
  await hit('show physical page 3 and its logical label',thumb(3));
  await current(3);
  const label=await evaluate(ui(thumb(3)+' .office-nav-index')+'?.textContent');
  assert.match(label,/^3.*SHEET-9/u);
  assert.match(await evaluate(ui(thumb(3))+'?.getAttribute("aria-label")'),/3.*SHEET-9/u);
  await until(()=>evaluate('Boolean('+ui(canvas(2))+' && '+ui(canvas(3))+')'),'paint both facing pages together');
  await shot('pdf-thumbnail-physical-and-logical-label-in-facing-pages');
}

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
  const insert = (await exposePdfRibbonCommand(context,'添加文字'))+':enabled';
  await until(()=>evaluate(`Boolean(${ui(insert)}) && !${ui(insert)}.closest('[inert]') && ${ui(canvas(1))}?.getBoundingClientRect().width>200`),
    'the canvas finishes repainting beside the usable wide editing ribbon');
  await shot('checklist-pdf-wide-ribbon-and-page');
  await hit('open native text from the expanded toolbar',insert);
  await valueOf('.form-popover input[aria-label="文字"]',wideText);
  await confirm();
  await until(async()=>(await inspect(1)).pages[0].textItems.some(item=>item.text===wideText),'native text is applied while the wide page stays visible');

  await evaluate(`${ui('.document-pane')}.tabIndex=-1; ${ui('.document-pane')}.focus()`);
  await key('f','KeyF',70,process.platform==='darwin' ? 4 : 2);
  await call('Input.dispatchKeyEvent',{type:'keyUp',key:'f',code:'KeyF',windowsVirtualKeyCode:70,modifiers:process.platform==='darwin'?4:2});
  const results='.pdf-results:not([hidden]) ';
  await until(()=>evaluate('document.activeElement==='+ui(results+'input[type=search]')),'focus the full-document find query');
  await call('Input.insertText',{text:'e'});
  await key('Enter','Enter',13);
  await call('Input.dispatchKeyEvent',{type:'keyUp',key:'Enter',code:'Enter',windowsVirtualKeyCode:13});
  const matches=n=>results+'.pdf-result-row[data-page="'+n+'"]';
  await until(()=>evaluate([1,2,3].map(n=>`Boolean(${ui(matches(n))})`).join(' && ')),
    'editor Find lists all three pages even when some canvases are out of view');
  await shot('checklist-pdf-full-document-find-results');
  await hit('jump straight to the candidate on page three',matches(3));
  await until(()=>evaluate(`document.querySelector('.document-search-source[data-text-source="native"]') &&
    document.querySelector('.pdf-page-status')?.textContent.startsWith('3 /') && window.getSelection()?.toString().toLowerCase()==='e'`),
    'navigate to and highlight the native match in edit mode');
  await hit('return to the page after jumping to the native match',results+btn('关闭查找结果'));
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
  // Wait for the new dock geometry and its ResizeObserver before using the overflow button.
  await until(()=>evaluate(`(async()=>{
    const button=${ui(overflow)};
    if(!button || button.disabled)return false;
    const layout=()=>[button.getBoundingClientRect().x,...Array.from(document.querySelectorAll('.office-group-track [data-office-group]'),e=>e.dataset.officeGroup)];
    const before=JSON.stringify(layout());
    await new Promise(resolve=>requestAnimationFrame(()=>requestAnimationFrame(()=>resolve())));
    return button===${ui(overflow)} && button.offsetWidth>0 && JSON.stringify(layout())===before;
  })()`),'the collapsed document groups have stable bounds');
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
  await until(()=>evaluate(ui(readerPage)+'?.value==="3" && Boolean('+ui(canvas(3))+'?.width)'),'mount the destination sheet before measuring its glyphs');
  await evaluate('document.fonts.ready.then(()=>new Promise(resolve=>requestAnimationFrame(()=>requestAnimationFrame(()=>resolve(true)))))');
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
      return {x:box.left+box.width*(right ? .85 : .15),y:box.top+box.height/2};
    };
    const start=point(first.firstChild,0,false), end=point(last.firstChild,last.textContent.length-1,true);
    if(![start,end].every(p=>area.contains(document.elementFromPoint(p.x,p.y)))) return;
    return {start,end};
  })()`),'both native lines occupy real selectable positions in the paper');
  // Chromium drops capture on the next move if the pressed button is omitted.
  await call('Input.dispatchMouseEvent',{type:'mouseMoved',...points.start,buttons:0});
  await call('Input.dispatchMouseEvent',{type:'mousePressed',...points.start,button:'left',buttons:1,clickCount:1});
  for (const ratio of [.25,.5,.75,1]) await call('Input.dispatchMouseEvent',{type:'mouseMoved',button:'left',buttons:1,
    x:points.start.x+(points.end.x-points.start.x)*ratio,y:points.start.y+(points.end.y-points.start.y)*ratio});
  await evaluate('new Promise(resolve=>requestAnimationFrame(()=>resolve(true)))');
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
