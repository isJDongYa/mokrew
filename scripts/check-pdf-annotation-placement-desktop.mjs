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
import {exposePdfRibbonCommand} from './check-pdf-local-desktop.mjs';

const fixture='pdf-ui-overlap-routing-20261210.pdf';
export const pdfAnnotationPlacementFixtures=[fixture];
const lockFixture='pdf-ui-locked-annotations-20261211.pdf';
export const pdfAnnotationLockFixtures=[lockFixture];

export async function checkPdfAnnotationSplitPermissionsDesktop({activeDocument,evaluate,hit,host,openOffice,project,
  resize,savedChecklistSamples,shot,toggleMax,ui,until,valueOf,workspace}) {
  const name='pdf-locked-annotation-command-witness.pdf';
  const canvas='.pdf-stage[data-page="1"] canvas.pdf-page';
  const source=join(project,lockFixture),original=readFileSync(source);
  const file=join(project,name);
  await resize(1500,970);
  await openOffice(lockFixture,canvas);
  const id=await activeDocument();
  const {revision}=await host.runtime.dispatch('document.status',{id});
  await host.runtime.dispatch('document.pdfProtect',{id,workspaceId:workspace.id,revision,path:file,
    userPassword:'mokrew-test-reader-no-comments',ownerPassword:'mokrew-test-owner-no-comments',
    permissions:['content','form','copy'],encryptMetadata:true});
  await toggleMax(false);
  await hit('open the generated annotation-restricted PDF from the actual file tree','.file-row[aria-label='+JSON.stringify(name)+']');
  const unlock='.pdf-unlock-dialog[open]';
  const password=unlock+' input[aria-label="打开密码"]';
  await until(()=>evaluate('Boolean('+ui(password)+')'),'request the generated test user credential');
  await valueOf(password,'mokrew-test-reader-no-comments');
  await hit('unlock with the test user credential',unlock+' button[aria-label="解锁"]:enabled');
  await until(()=>evaluate(`!${ui(unlock)} && Boolean(${ui(canvas)}) && Boolean(${ui('.tab[data-active=true] button[aria-label='+JSON.stringify(name)+']')})`),
    'load the real restricted PDF copy in the workbench');
  const access=(await host.runtime.dispatch('document.preview',{id:await activeDocument(),view:'security'})).content.access;
  assert.ok(access.modify && access.copy && !access.annotate);
  const main='.document-ribbon [data-pdf-repeat-annotation]';
  const arrow='.document-ribbon button[aria-label="在页上添加批注"]';
  await toggleMax(true);
  if (await evaluate(ui('button.document-mode')+'?.disabled')) {
    assert.match(await evaluate(ui('button.document-mode')+'.title'),/未授权编辑/u);
    assert.equal(await evaluate(`Boolean(${ui(main)} || ${ui(arrow)})`),false);
  } else {
    await hit('enter the available content editor','button.document-mode[aria-label="编辑"]:enabled');
    await hit('show the structurally separate annotation ribbon','.document-ribbon [role=tab][aria-label="批注"]');
    await until(()=>evaluate(`${ui(main)}?.disabled && ${ui(arrow)}?.disabled && ${ui(arrow)}.getAttribute('aria-expanded')==='false'`),
      'both split halves decline the restricted annotation operation');
    assert.match(await evaluate(ui(main)+'.title'),/不允许放置/u);
    assert.match(await evaluate(ui(arrow)+'.title'),/不允许放置/u);
  }
  assert.deepEqual(readFileSync(source),original);
  if(savedChecklistSamples) copyFileSync(file,join(savedChecklistSamples,name));
  await shot('pdf-annotation-split-real-permissions-disabled');
}

export async function checkPdfAnnotationLocksDesktop({activeDocument,call,evaluate,hit,host,openOffice,project,
  reopenSavedOffice,resize,saveDocument,savedChecklistSamples,shot,ui,until}) {
  const stage='.pdf-stage[data-page="1"]:not([hidden])';
  const canvas=stage+' canvas.pdf-page';
  const statusPanel='.pdf-selection-status:not([hidden])';
  const transform=stage+' .pdf-annotation-transform';
  const command=label=>'.document-ribbon button[aria-label='+JSON.stringify(label)+']';
  const status=async()=>host.runtime.dispatch('document.status',{id:await activeDocument()});
  const firstPage=async()=>(await host.runtime.dispatch('document.preview',{id:await activeDocument(),page:1})).content;
  const native=async()=>(await firstPage()).pages[0].annotations;
  const item=async text=>(await native()).find(note=>note.contents===text);
  const edit=async (annotation,operation,change={})=>host.runtime.dispatch('document.pdfEdit',{
    id:await activeDocument(),revision:(await status()).revision,edit:{operation,pageNumber:1,annotationId:annotation.id,...change},
  });
  const points=(...coords)=>until(()=>evaluate(`(() => {
    const b=${ui(canvas)}?.getBoundingClientRect();
    if (!b?.width) return;
    return ${JSON.stringify(coords)}.map(([x,y])=>({x:b.left+b.width*x/480,y:b.top+b.height*(1-y/310)}));
  })()`),'paint the current native page before projecting the annotation coordinates');
  const pointer=(type,point)=>call('Input.dispatchMouseEvent',type==='mouseMoved' ? {type,...point,buttons:1}
    : {type,...point,button:'left',buttons:type==='mousePressed'?1:0,clickCount:1});
  async function choose(x,y,caption) {
    const revision=String((await firstPage()).astRevision.revision);
    await until(()=>evaluate(ui(stage+' .pdf-surface')+'?.dataset.pdfRevision==='+JSON.stringify(revision)),
      'show the annotation revision before reading its lock');
    const [point]=await points([x,y]);
    await pointer('mousePressed',point);
    await pointer('mouseReleased',point);
    await until(()=>evaluate(ui(statusPanel)+'?.textContent==='+JSON.stringify(caption)),'identify the native annotation’s lock state in the current view');
  }
  await resize(1490,965);
  await openOffice(lockFixture,canvas);
  await hit('fit the real native annotation sample in the PDF workbench','button[aria-label="适应整页"]');
  await hit('enter the authorized annotation tools','button.document-mode[aria-label="编辑"]');
  await hit('activate the PDF annotation ribbon','.document-ribbon [role=tab][aria-label="批注"]');
  await choose(48,228,'批注已锁定');
  assert.equal(await evaluate('Boolean('+ui(transform)+')'),false);
  assert.equal(await evaluate(ui(command('编辑批注'))+'.disabled'),true);
  assert.equal(await evaluate(ui(command('删除当前批注'))+'.disabled'),true);
  const locked=await item('Locked square');
  await assert.rejects(edit(locked,'moveAnnotation',{x:90,y:190}),/批注已锁定/u);
  await assert.rejects(edit(locked,'deleteAnnotation'),/批注已锁定/u);
  assert.deepEqual((await item('Locked square')).rect,locked.rect);
  assert.equal((await status()).cursor,0);
  await shot('pdf-native-locked-annotation-feedback');

  await hit('open a dedicated native annotation enclosure',command('框选批注'));
  await until(()=>evaluate(`Boolean(${ui('.pdf-review-list .pdf-review-items')} && ${ui('[data-pdf-drawing="annotation-batch"]')})`),
    'mount the native review list and activate the batch rectangle');
  await evaluate('new Promise(resolve=>requestAnimationFrame(()=>requestAnimationFrame(resolve)))');
  const availableBefore=await item('Available for movement');
  const [batchStart,batchEnd]=await points([19,187],[423,258]);
  assert.ok(await evaluate(`(${JSON.stringify([batchStart,batchEnd])}).every(pt=>document.elementFromPoint(pt.x,pt.y)?.closest('.pdf-stage')?.dataset.page==='1')`));
  await pointer('mousePressed',batchStart);
  await pointer('mouseMoved',batchEnd);
  await until(()=>evaluate('Boolean('+ui('.pdf-annotation-sketch[data-mode="annotation-batch"]')+')'),'show the actual annotation enclosure before releasing the pointer');
  await pointer('mouseReleased',batchEnd);
  const active='.pdf-review-row[data-pdf-review-annotation='+JSON.stringify(availableBefore.id)+']';
  const protectedRow='.pdf-review-row[data-pdf-review-annotation='+JSON.stringify(locked.id)+']';
  await until(()=>evaluate(`${ui(active)}?.getAttribute('aria-pressed')==='true'
    && ${ui(protectedRow)} && !${ui(protectedRow)}.hasAttribute('aria-pressed')
    && ${ui('.pdf-selected-annotation')}?.dataset.annotationId===${JSON.stringify(availableBefore.id)}`),
    'box selection outlines the writable annotation and leaves the protected member out of the batch').catch(async error=>{
      await shot('pdf-annotation-box-selection-diagnostic');
      throw new Error(error.message+' '+JSON.stringify(await evaluate(`({rows:[...document.querySelectorAll('.pdf-review-row')].map(row=>
        [row.getAttribute('aria-label'),row.getAttribute('aria-pressed')]),outline:Boolean(${ui('.pdf-group-annotation')}),
        region:${ui('.pdf-area-selection')}?.getBoundingClientRect().toJSON(),tool:${ui('.pdf-document')}?.dataset.pdfTool})`)),{cause:error});
    });
  await shot('pdf-annotation-box-contains-locked-and-editable');
  await hit('check which annotations will be deleted','.pdf-review-batch button[aria-label="删除选中批注"]');
  await hit('remove the one editable annotation only','[role=menuitem][aria-label="删除 1 条批注"]');
  await until(async()=>!(await item('Available for movement')),'delete only the box-selected writable annotation');
  assert.deepEqual(await item('Locked square'),locked);
  await hit('undo the batch without changing the protected annotation','.office-quick-actions button[aria-label="撤销"]:enabled');
  await until(()=>item('Available for movement'),'restore the same writable native annotation after the box deletion');
  const beforeToggle=await status();
  const original=readFileSync(join(project,lockFixture));
  const pageHash=()=>evaluate(`(() => {
    const canvas=${ui(canvas)};
    if (!canvas || !canvas.width || !canvas.height || !canvas.closest('.pdf-surface')?.dataset.pdfRevision) return;
    const {width:w,height:h}=canvas;
    const zone=(l,b,r,t)=>{
      const data=canvas.getContext('2d').getImageData(w*l/480,h*(1-t/310),w*(r-l)/480,h*(t-b)/310).data;
      let ink=0,hash=0;
      for(let i=0;i<data.length;i+=4) {
        if(data[i+3] && data[i]+data[i+1]+data[i+2]<670) ink++;
        hash=(Math.imul(hash,31)+data[i]+data[i+1]+data[i+2])|0;
      }
      return {ink,hash};
    };
    return {w,h,title:zone(25,260,195,300),square:zone(22,190,181,251),contents:zone(20,90,196,155)};
  })()`);
  const measure=hidden=>until(async()=>{
    const current=await pageHash();
    if (!current?.title.ink) return;
    return (hidden ? current.square.ink===0 && current.contents.ink===0
      : current.square.ink>10 && current.contents.ink>10) && current;
  },'measure actual page text and the two review regions').catch(async error=>{
    throw new Error(error.message+' '+JSON.stringify({hidden,actual:await pageHash()}));
  });
  const withComments=await measure(false);
  const toggle=state=>'.pdf-review-list [data-pdf-review-hidden="'+state+'"]';
  await hit('hide review marks without changing file flags',toggle(false));
  await until(()=>evaluate('Boolean('+ui(toggle(true))+')'),'keep review controls available while hidden');
  const withoutComments=await measure(true);
  await shot('pdf-temporary-review-hidden');
  await hit('show review marks again',toggle(true));
  await until(()=>evaluate('Boolean('+ui(toggle(false))+')'),'restore review controls');
  const restored=await measure(false);
  console.log('Measured temporary review view',JSON.stringify({withComments,withoutComments,restored}));
  if (restored.w===withComments.w && restored.h===withComments.h) assert.deepEqual(restored,withComments);
  if (restored.w===withoutComments.w && restored.h===withoutComments.h) assert.deepEqual(restored.title,withoutComments.title);
  for (const key of ['revision','cursor','dirty']) assert.equal((await status())[key],beforeToggle[key]);
  assert.deepEqual(readFileSync(join(project,lockFixture)),original);
  assert.deepEqual(await item('Locked square'),locked);
  await hit('close the review pane before continuing geometry checks','.office-properties .office-side-title button[aria-label="关闭窗格"]');
  await choose(48,125,'批注内容已锁定');
  const contents=await item('Only contents locked');
  assert.equal(await evaluate(ui(command('编辑批注'))+'.disabled'),false);
  assert.equal(await evaluate('Boolean('+ui('.pdf-free-text-input-target')+')'),false);
  await assert.rejects(edit(contents,'updateFreeTextAnnotation',{text:'Denied contents change'}),/内容已锁定/u);
  const [from,to]=await points([70,125],[95,125]);
  await pointer('mousePressed',from);
  await pointer('mouseMoved',to);
  await until(()=>evaluate('Boolean('+ui(transform+'[data-pdf-image-dragging]')+')'),'preview moving geometry on a contents-only lock');
  await pointer('mouseReleased',to);
  const moved=await until(async()=>{
    const current=await item('Only contents locked');
    return current && Math.abs(current.rect[0]-55)<.2 && current;
  },'write allowed geometry with the original locked text intact').catch(async error=>{
    await shot('pdf-locks-movement-diagnostic');
    const saved=await item('Only contents locked');
    throw new Error(error.message+' '+JSON.stringify({from,to,rect:saved?.rect,expected:55,cursor:(await status()).cursor}));
  });
  assert.equal(moved.flags,516);
  assert.equal((await status()).cursor,1);
  await hit('undo the move of the contents-locked annotation','.office-quick-actions button[aria-label="撤销"]:enabled');
  await until(async()=> (await item('Only contents locked')).rect[0]===30,'restore the original annotation rectangle');
  await hit('redo the permitted movement','.office-quick-actions button[aria-label="重做"]:enabled');
  await until(async()=> Math.abs((await item('Only contents locked')).rect[0]-55)<.2,'restore the new protected annotation rectangle');

  await choose(287,226,'批注');
  const available=await item('Available for movement');
  const [start,end]=await points([288,226],[328,226]);
  await pointer('mousePressed',start);
  await pointer('mouseMoved',end);
  await until(()=>evaluate('Boolean('+ui(transform+'[data-pdf-image-dragging]')+')'),'hold an in-progress native movement');
  await edit(available,'setAnnotationFlags',{flags:132});
  await pointer('mouseReleased',end);
  await until(async()=> (await item('Available for movement')).flags===132,'apply the newer native lock while handling the in-progress drag');
  assert.deepEqual((await item('Available for movement')).rect,available.rect);
  assert.equal((await status()).cursor,2);
  await choose(287,226,'批注已锁定');
  assert.equal(await evaluate('Boolean('+ui(transform)+')'),false);
  await saveDocument();
  if (savedChecklistSamples) copyFileSync(join(project,lockFixture),join(savedChecklistSamples,'pdf-locked-annotations-reopened.pdf'));
  await reopenSavedOffice(lockFixture,canvas);
  assert.equal((await item('Available for movement')).flags,132);
  assert.deepEqual((await item('Available for movement')).rect,available.rect);
  assert.deepEqual((await item('Only contents locked')).rect,moved.rect);
  await shot('pdf-native-annotation-locks-reopened');
}

export async function checkPdfAnnotationPlacementDesktop({activeDocument,call,evaluate,hit,host,openOffice,project,
  reopenSavedOffice,resize,saveDocument,savedChecklistSamples,shot,ui,until,valueOf,waitForForm}) {
  const stage='.pdf-stage[data-page="1"]:not([hidden])';
  const canvas=stage+' canvas.pdf-page';
  const menu='.document-ribbon button[aria-label="在页上添加批注"]';
  const command=label=>'.document-ribbon button[aria-label='+JSON.stringify(label)+']';
  const note='.pdf-note-placement';
  const annotation='.pdf-selected-annotation';
  const comment='.form-popover textarea[aria-label="内容"]';
  const textDraft=stage+' .pdf-free-text-draft';
  const finishText=stage+' button[aria-label="完成批注编辑"]:enabled';
  const submit='.form-popover button[type=submit]';
  const original=readFileSync(join(project,fixture));
  const status=async()=>host.runtime.dispatch('document.status',{id:await activeDocument()});
  const firstPage=async()=>(await host.runtime.dispatch('document.preview',{id:await activeDocument(),page:1})).content;
  const annotations=async()=> (await firstPage()).pages[0].annotations;
  const withText=async text=>(await annotations()).find(annotation=>annotation.contents===text);
  async function point(x,y) {
    return until(()=>evaluate(`(() => {
      const stage=${ui(stage)}; if(!stage?.querySelector('canvas')) return;
      const b=stage.getBoundingClientRect();const x=b.left+b.width*${x}/510,y=b.top+b.height*(1-${y}/380);
      if (stage.contains(document.elementFromPoint(x,y))) return {x,y};
    })()`),'locate the annotation target on the live paper');
  }
  const pointer=(type,point,modifiers=0)=>call('Input.dispatchMouseEvent',{type,...point,button:'left',buttons:type==='mouseReleased'?0:1,
    clickCount:type==='mouseMoved'?0:1,modifiers});
  const escape=async()=>{
    await call('Input.dispatchKeyEvent',{type:'keyDown',key:'Escape',code:'Escape',windowsVirtualKeyCode:27});
    await call('Input.dispatchKeyEvent',{type:'keyUp',key:'Escape',code:'Escape',windowsVirtualKeyCode:27});
  };
  const placement=async(label,type)=>{
    const current=await firstPage();
    await until(()=>evaluate(ui(stage+' .pdf-surface')+'?.dataset.pdfRevision==='+JSON.stringify(String(current.astRevision.revision))
      +' && '+ui('.pdf-document')+'?.dataset.pdfTool==="annotation"'),'settle the correct native page before opening the annotation menu');
    await hit('open the in-page annotation selector',menu);
    await hit('choose '+label,'[role=menuitemradio][aria-label='+JSON.stringify(label)+']');
    await until(()=>evaluate(ui('.pdf-document')+`?.dataset.pdfDrawing===${JSON.stringify(type)}`),'activate the annotation tool');
    await until(()=>evaluate(`${ui(command('重复放置'+label))}?.getAttribute('aria-pressed')==='true'
      && ${ui(command('重复放置'+label))}?.title.includes('放置一次后退出')`),'mark only the requested one-use annotation placement');
  };
  async function markNote(x,y) {
    await placement('便笺','annotation-point');
    const at=await point(x,y);
    await pointer('mousePressed',at);
    await pointer('mouseReleased',at);
    await until(()=>evaluate(`Boolean(${ui(note)} && ${ui(comment)}) && document.activeElement===${ui(comment)}`),'focus the note content beside its temporary marker');
  }
  async function draw(label,box,inspect,modifiers=0) {
    await placement(label,'annotation-area');
    const from=await point(box[0],box[3]),to=await point(box[2],box[1]);
    await pointer('mousePressed',from);
    await pointer('mouseMoved',to);
    await until(()=>evaluate('Boolean('+ui(stage+' .pdf-annotation-sketch[data-area="true"]')+')'),'draw the annotation outline before release');
    if (inspect) await inspect();
    await pointer('mouseReleased',to,modifiers);
  }
  async function theme(label,value) {
    await hit('open app settings','#activity [data-rail-view="account"]');
    await hit('open the preferences dialog','.management-home button[aria-label="设置"]');
    await hit('open appearance preferences','.settings-tabs button[aria-label="常规"]');
    await hit('set '+label,'.theme-options button[aria-label='+JSON.stringify(label)+']');
    await hit('apply the selected theme','.management-footer .primary-button');
    await until(()=>evaluate('document.documentElement.dataset.theme==='+JSON.stringify(value)),'apply the workbench theme');
    await hit('return to the same PDF','.management-header button[aria-label="关闭管理中心"]');
  }

  await resize(1600,1000);
  await openOffice(fixture,canvas);
  await hit('fit the annotated page','button[aria-label="适应整页"]');
  await hit('edit the annotation test PDF','button.document-mode[aria-label="编辑"]');
  await hit('open the native annotations','.document-ribbon [role=tab][aria-label="批注"]');
  await hit('arm the native text highlighter',command('高亮'));
  await until(()=>evaluate(`${ui(command('高亮'))}?.getAttribute('aria-pressed')==='true'`),'check text highlighting while the drawing tools are inactive');
  const at=await point(315,246);
  for(const [label,mode] of [['墨迹批注','ink'],['箭头批注','arrow']]) {
    await hit('arm only '+label,command(label));
    await until(()=>evaluate(`${ui(command(label))}?.getAttribute('aria-pressed')==='true'
      && ${ui('.pdf-document')}?.dataset.pdfDrawing===${JSON.stringify(mode)} && !${ui('[data-pdf-markup],.pdf-inline-text')}`),
      'keep drawing, highlighting and native text editing mutually exclusive');
    assert.equal(await evaluate(`getComputedStyle(document.elementFromPoint(${at.x},${at.y})).cursor`),mode==='ink'?'none':'crosshair');
  }
  assert.equal(await evaluate(`${ui(command('高亮'))}.getAttribute('aria-pressed')`),'false');
  assert.equal(await evaluate(`${ui(command('墨迹批注'))}.getAttribute('aria-pressed')`),'false');
  await escape();
  await until(()=>evaluate(`${ui(command('箭头批注'))}?.getAttribute('aria-pressed')==='false' && !${ui('[data-pdf-drawing]')}`),
    'restore the default review tool state with Escape');
  assert.equal((await status()).cursor,0);
  await markNote(315,246);
  await valueOf(comment,'Cancelled note');
  await escape();
  await waitForForm();
  await until(()=>evaluate('!'+ui(note)),'cancel the preview without adding an annotation');
  assert.equal((await status()).cursor,0);

  await markNote(315,246);
  await valueOf(comment,'现场便签');
  await valueOf('.form-popover input[aria-label="作者"]','PDF Acceptance');
  await shot('pdf-in-page-note-draft');
  await hit('create the note in the PDF',submit);
  const created=await until(()=>withText('现场便签'),'persist the native note and its UTF-16 text');
  await until(()=>evaluate(ui(annotation)+`?.dataset.annotationId===${JSON.stringify(created.id)}`),'the new note is selected on paper')
    .catch(async error=>{
      await shot('pdf-note-selection-diagnostic');
      const rendered=await evaluate(`({
        selection:document.querySelector('.pdf-selection-status')?.textContent,
        outlines:[...document.querySelectorAll(${JSON.stringify(annotation)})].map(item=>item.outerHTML),
        mode:document.querySelector('.pdf-document')?.dataset.pdfTool,
        page:document.querySelector('.pdf-page-status')?.textContent,
        alerts:[...document.querySelectorAll('dialog[open],[role=alert]')].map(item=>item.textContent),
      })`);
      throw new Error(error.message+' '+JSON.stringify({created,rendered}),{cause:error});
    });
  const record=created.rect;
  const from=await point(record[0]+12,record[1]+12),to=await point(record[0]+43,record[1]+26);
  const bubble=stage+' [data-pdf-popup='+JSON.stringify(created.id)+'][data-pinned]:not([hidden])';
  const connector=stage+' [data-pdf-popup-connector='+JSON.stringify(created.id)+'] line';
  await pointer('mousePressed',from);
  await pointer('mouseReleased',from);
  await until(()=>evaluate(ui(bubble)+'?.textContent.includes("现场便签")'),'pin the actual native note with a click below the move threshold');
  const segment=async()=>evaluate(`[${ui(connector)}?.getAttribute('x1'),${ui(connector)}?.getAttribute('y1')].map(Number)`);
  const originalAnchor=await segment();
  await pointer('mousePressed',from);
  await pointer('mouseMoved',to,1);
  await until(()=>evaluate('Boolean('+ui('.pdf-annotation-transform[data-pdf-image-dragging]')+')'),'show the in-page annotation moving outline');
  await shot('pdf-in-page-note-move');
  await pointer('mouseReleased',to,1);
  await until(async()=>Math.abs((await withText('现场便签')).rect[0]-record[0]-31)<.15,'move the selected note in true page coordinates');
  const moved=(await withText('现场便签')).rect;
  assert.ok(moved.every((value,index)=>Math.abs(value-record[index]-(index%2?14:31))<.15));
  await until(async()=>{
    const anchor=await segment(), active=await evaluate('Boolean('+ui(bubble)+')');
    return active && Math.abs(anchor[0]-originalAnchor[0]-31/510*1000)<.35
      && Math.abs(anchor[1]-originalAnchor[1]+14/380*1000)<.4;
  },'keep the note pinned and re-anchor the connector to the committed native rectangle');
  await shot('pdf-note-moved-connector-and-pinned-comment');
  await hit('undo the note move','.office-quick-actions button[aria-label="撤销"]:enabled');
  await until(async()=>JSON.stringify((await withText('现场便签')).rect)===JSON.stringify(record),'restore the original note position');
  await hit('redo the note move','.office-quick-actions button[aria-label="重做"]:enabled');
  await until(async()=>JSON.stringify((await withText('现场便签')).rect)===JSON.stringify(moved),'restore the exact moved note position');

  await draw('文本框批注',[280,141,455,179]);
  await until(()=>evaluate('document.activeElement==='+ui(textDraft)),'focus the in-page FreeText caret in its drawn rectangle');
  await call('Input.insertText',{text:'In-page text annotation'});
  await shot('pdf-freetext-annotation-in-page-caret');
  await hit('confirm the FreeText annotation',finishText);
  const free=await until(()=>withText('In-page text annotation'),'add a native FreeText annotation and appearance');
  assert.equal(free.subtype,'FreeText');
  const freeFrame=stage+' .pdf-annotation-transform[data-pdf-free-text]';
  const freeHandle=freeFrame+' button[data-pdf-image-corner="1,0.5"]';
  await until(()=>evaluate('document.querySelectorAll('+JSON.stringify(freeFrame+' button[data-pdf-image-corner]')+').length===8'),'mount the FreeText object’s native resize handles');
  const freeRight=await until(()=>evaluate('(() => { const target='+ui(freeHandle)+';if(!target)return;const box=target.getBoundingClientRect();'
    +'const x=box.left+box.width/2,y=box.top+box.height/2;return target.contains(document.elementFromPoint(x,y))&&{x,y};})()'),
    'locate the right FreeText handle');
  const narrower=await point(369,(free.rect[1]+free.rect[3])/2);
  await pointer('mousePressed',freeRight);
  await pointer('mouseMoved',narrower);
  await until(()=>evaluate('Boolean('+ui(freeFrame+'[data-pdf-image-dragging]')+')'),'show the narrowed annotation box before resizing');
  await pointer('mouseReleased',narrower);
  const resized=await until(async()=>{
    const annotation=await withText('In-page text annotation');
    return annotation.rect[2]<375 && annotation;
  },'write narrower FreeText bounds while preserving the original content');
  assert.equal(resized.defaultAppearance,free.defaultAppearance);
  assert.ok(Math.abs(resized.rect[2]-369)<.4);
  await hit('undo the FreeText resize','.office-quick-actions button[aria-label="撤销"]:enabled');
  await until(async()=> (await withText('In-page text annotation')).rect[2]>450,'restore the wide native text box');
  await hit('redo the FreeText resize','.office-quick-actions button[aria-label="重做"]:enabled');
  await until(async()=> (await withText('In-page text annotation')).rect[2]<375,'restore the narrower appearance');
  await shot('pdf-freetext-annotation-resized');
  const freeEntry=freeFrame+' .pdf-free-text-input-target';
  await until(()=>evaluate('getComputedStyle('+ui(freeEntry)+').cursor==="text"'),'display the interior text cursor separately from the movable outer edge');
  const center=await point((resized.rect[0]+resized.rect[2])/2,(resized.rect[1]+resized.rect[3])/2);
  await pointer('mousePressed',center);
  await pointer('mouseReleased',center);
  await until(()=>evaluate('document.activeElement==='+ui(textDraft)),'click inside the box to edit the annotation contents');
  await evaluate(ui(textDraft)+'.setSelectionRange(0,1)');
  const key=async(key,code,windowsVirtualKeyCode)=>{
    for (const type of ['keyDown','keyUp']) await call('Input.dispatchKeyEvent',{type,key,code,windowsVirtualKeyCode});
  };
  await key('Delete','Delete',46);
  assert.equal(await evaluate(ui(textDraft)+'.value'),'n-page text annotation');
  assert.ok(await withText('In-page text annotation'));
  await hit('commit only the changed text inside the annotation',finishText);
  await until(()=>withText('n-page text annotation'),'write the annotation contents without removing the object');
  await hit('undo the actual character deletion','.office-quick-actions button[aria-label="撤销"]:enabled');
  await until(()=>withText('In-page text annotation'),'recover the original annotation text');
  // Undo advances the session counter while restoring an older page AST.
  const restoredRevision=String((await firstPage()).astRevision.revision);
  await until(()=>evaluate(ui(stage+' .pdf-surface')+'?.dataset.pdfRevision==='+JSON.stringify(restoredRevision)
    +' && '+ui('.pdf-document')+'?.dataset.pdfTool==="annotation" && Boolean('+ui(freeFrame)+')'),
    'restore the selected FreeText frame for the undo revision');
  await evaluate(ui('.pdf-document')+'.focus()');
  assert.equal(await evaluate('document.activeElement === '+ui('.pdf-document')),true);
  await key('Delete','Delete',46);
  await until(async()=> !(await withText('In-page text annotation')),'Delete on the selected object removes the annotation');
  await hit('undo object deletion','.office-quick-actions button[aria-label="撤销"]:enabled');
  await until(()=>withText('In-page text annotation'),'restore the native object and its rectangle');
  await until(()=>evaluate('Boolean('+ui(freeFrame)+')'),'restore the FreeText properties target');
  await hit('set separate text, border and fill appearances','.document-ribbon button[aria-label="编辑批注"]:enabled');
  await valueOf('.form-popover input[aria-label="文字颜色"]','#2f4258');
  await valueOf('.form-popover input[aria-label="边框颜色"]','#6a4521');
  await valueOf('.form-popover input[aria-label="填充颜色"]','#f5dca0');
  await valueOf('.form-popover input[aria-label="不透明度"]','.65');
  await valueOf('.form-popover input[aria-label="线宽"]','2');
  await valueOf('.form-popover select[aria-label="边框样式"]','D');
  await hit('apply the independent annotation appearance settings',submit);
  await waitForForm();
  const styled=await until(async()=>{
    const item=await withText('In-page text annotation');
    return item?.borderStyle?.style==='D' && item;
  },'store independent appearance properties in the native annotation');
  assert.equal(styled.borderStyle.width,2);
  assert.equal(styled.opacity,.65);
  await hit('open the default style for visual shape placement',command('设置新形状样式'));
  await valueOf('.form-popover input[aria-label="线条颜色"]','#1260a4');
  await valueOf('.form-popover input[aria-label="线宽（pt）"]','3');
  await valueOf('.form-popover input[aria-label="不透明度（%）"]','62');
  await valueOf('.form-popover select[aria-label="填充方式"]','color');
  await valueOf('.form-popover input[aria-label="填充颜色"]','#f6ce53');
  await hit('apply the default to new shapes only',submit);
  await waitForForm();
  const oval=stage+' ellipse[data-pdf-ellipse-preview]';
  const proportions=()=>evaluate(`(() => {const e=${ui(oval)};return [Number(e.getAttribute('rx'))*510,Number(e.getAttribute('ry'))*380];})()`);
  const shift=(type,modifiers)=>call('Input.dispatchKeyEvent',{type,key:'Shift',code:'ShiftLeft',windowsVirtualKeyCode:16,modifiers});
  await draw('椭圆标注',[100,103,188,140],async()=>{
    const before=await proportions();
    assert.ok(Math.abs(before[0]-before[1])>1000);
    await shift('keyDown',8);
    await until(async()=>{const [w,h]=await proportions();return Math.abs(w-h)<1},'Shift constrains the actual live oval to equal native extents');
    await shift('keyUp',0);
    await until(async()=>{const [w,h]=await proportions();return Math.abs(w-h)>1000},'release Shift without moving the pointer to restore the oval');
    const style=await evaluate(`(() => {const s=getComputedStyle(${ui(oval)});return [s.stroke,s.fill,s.opacity,parseFloat(s.strokeWidth)]})()`);
    assert.deepEqual(style.slice(0,3),['rgb(18, 96, 164)','rgb(246, 206, 83)','0.62']);
    const expectedStroke=3*await evaluate(ui(canvas)+'.getBoundingClientRect().width')/510;
    assert.ok(Math.abs(style[3]-expectedStroke)<.01,JSON.stringify({style,expectedStroke}));
    await shift('keyDown',8);
    await shot('pdf-shape-ellipse-native-preview-color-and-live-constraint');
  },8);
  await shift('keyUp',0);
  const ellipse=await until(async()=> (await annotations()).find(item=>item.subtype==='Circle'),'persist the in-page ellipse as an annotation');
  assert.equal(ellipse.borderStyle.width,3);
  assert.equal(ellipse.opacity,.62);
  assert.deepEqual(ellipse.interiorColor.map(value=>Math.round(value*255)),[246,206,83]);
  assert.ok(Math.abs(ellipse.rect[2]-ellipse.rect[0]-(ellipse.rect[3]-ellipse.rect[1]))<.01);
  const revision=(await firstPage()).astRevision.revision;
  await until(()=>evaluate(ui(stage+' .pdf-surface')+'?.dataset.pdfRevision==='+JSON.stringify(String(revision))),
    'finish painting the new ellipse before opening its defaults');
  await hit('set an unfilled shape without touching the saved ellipse',command('设置新形状样式'));
  await valueOf('.form-popover select[aria-label="填充方式"]','none');
  await hit('apply the clear interior for future shapes',submit);
  await waitForForm();
  await draw('矩形标注',[200,79,270,123]);
  await until(async()=> (await annotations()).filter(item=>item.subtype==='Square').length===2,'persist the independent rectangle over the original page');
  const repeatRevision=(await host.runtime.dispatch('document.preview',{id:await activeDocument(),page:1})).content.astRevision.revision;
  await until(()=>evaluate(ui(stage+' .pdf-surface')+'?.dataset.pdfRevision==='+JSON.stringify(String(repeatRevision))),
    'wait for the rectangle and its contextual tools to finish updating');
  await evaluate('new Promise(done=>requestAnimationFrame(()=>requestAnimationFrame(()=>done(true))))');
  const repeated=':is(.document-ribbon,.office-group-popup) button[data-pdf-repeat-annotation][aria-label="重复放置矩形标注"]';
  const visibleArrow=':is(.document-ribbon,.office-group-popup) button[aria-label="在页上添加批注"]';
  await exposePdfRibbonCommand({evaluate,ui,call,until},'在页上添加批注');
  const half=selector=>until(()=>evaluate(`(() => {const item=${ui(selector)},b=item?.getBoundingClientRect();if(!b?.width)return;
    const x=b.left+b.width/2,y=b.top+b.height/2;if (item.contains(document.elementFromPoint(x,y)))return {x,y};})()`),
    'reach an independent half of the actual split button');
  const mainHalf=await half(repeated),arrowHalf=await half(visibleArrow);
  await call('Input.dispatchMouseEvent',{type:'mouseMoved',...mainHalf});
  await until(()=>evaluate(`${ui(repeated)}?.matches(':hover') && !${ui(visibleArrow)}.matches(':hover')`),'highlight the main half independently').catch(async error=>{
    await shot('pdf-split-hover-diagnostic');
    console.error('Split',JSON.stringify({mainHalf,arrowHalf,info:await evaluate(`(()=>{
      const node=${ui(repeated)},p=document.elementFromPoint(${mainHalf.x},${mainHalf.y});
      return {hit:p?.outerHTML.slice(0,108),popup:!!${ui('.office-group-popup')},current:node?.getBoundingClientRect().toJSON(),hover:node?.matches(':hover')};
    })()`)}));
    throw error;
  });
  await call('Input.dispatchMouseEvent',{type:'mouseMoved',...arrowHalf});
  await until(()=>evaluate(`${ui(visibleArrow)}?.matches(':hover') && !${ui(repeated)}.matches(':hover')`),'highlight the menu half independently');
  await pointer('mousePressed',mainHalf);
  await until(()=>evaluate(`${ui(repeated)}?.matches(':active') && !${ui(visibleArrow)}.matches(':active')`),'press only the main half without opening its menu');
  await pointer('mouseReleased',mainHalf);
  await until(()=>evaluate(`${ui('.pdf-document')}?.dataset.pdfDrawing==='annotation-area' && ${ui(repeated)}?.getAttribute('aria-pressed')==='true'`),
    'the primary half starts drawing and gets its own active state');
  const unchanged=await status();
  const short=await point(190,115);
  await pointer('mousePressed',short);
  await pointer('mouseMoved',{x:short.x+1,y:short.y+1});
  await pointer('mouseReleased',{x:short.x+1,y:short.y+1});
  await until(()=>evaluate(`${ui(repeated)}?.getAttribute('aria-pressed')==='false'`),'the one-use annotation command is idle again');
  assert.equal((await status()).cursor,unchanged.cursor);
  await hit('open only the annotation choices with the arrow',menu);
  await until(()=>evaluate(`${ui(visibleArrow)}?.getAttribute('aria-expanded')==='true' && Boolean(${ui('[role=menuitemradio][aria-label="矩形标注"][aria-checked=true]')})`),
    'the expanded arrow shows the last choice without starting the drawing tool');
  assert.equal(await evaluate('Boolean('+ui('[data-pdf-drawing]')+')'),false);
  await escape();
  await until(()=>evaluate(`(()=>{
    const arrow=${ui(visibleArrow)},slot=arrow?.closest('.office-group-slot');
    const anchor=slot?.inert?${ui('.document-ribbon .office-group-overflow')}:
      slot?.dataset.officeGroup==='compact'?slot.querySelector('.office-group-trigger'):arrow;
    return arrow?.getAttribute('aria-expanded')==='false' && anchor?.offsetWidth && document.activeElement===anchor;
  })()`),'Escape restores focus to the visible launcher of the annotation choices').catch(async e=>{
    console.error('Escape focus',await evaluate('document.activeElement?.outerHTML.slice(0,180)'));
    throw e;
  });
  await hit('open the actual annotation list','.document-ribbon button[aria-label="批注列表"]');
  await until(()=>evaluate(`${ui('.office-properties')}?.textContent.includes('现场便签')`),'the review panel lists the note at its updated position');
  const pixels=()=>evaluate(ui(canvas)+'?.toDataURL()');
  const stableRevision=(await host.runtime.dispatch('document.preview',{id:await activeDocument(),page:1})).content.astRevision.revision;
  const settled=()=>evaluate(`(async()=>{
    const surface=${ui(stage+' .pdf-surface')},paper=${ui(canvas)};
    if(!paper?.width||surface?.dataset.pdfRevision!==${JSON.stringify(String(stableRevision))})return false;
    const width=paper.width;
    await new Promise(done=>requestAnimationFrame(()=>requestAnimationFrame(done)));
    return paper.isConnected && paper.width===width && !surface.closest('[aria-busy="true"]');
  })()`);
  await until(settled,'finish painting the final native revision before comparing themes');
  const rendered=await until(pixels,'mount the final annotation raster');
  await theme('浅色','light');
  await until(settled,'finish painting the native revision in light mode');
  await until(async()=>await pixels()===rendered,'switch workspace colors while preserving the actual native appearance pixels');
  await shot('pdf-native-annotations-light-theme');
  await theme('深色','dark');
  await until(settled,'finish painting the native revision in dark mode');
  await until(async()=>await pixels()===rendered,'repaint the same appearance after restoring the dark theme').catch(async error=>{
    await shot('pdf-native-annotations-dark-diagnostic');
    const size=src=>[Buffer.from(src.split(',')[1],'base64').readUInt32BE(16),Buffer.from(src.split(',')[1],'base64').readUInt32BE(20)];
    console.error('Native raster dimensions before and after',size(rendered),size(await pixels()));
    throw error;
  });
  await shot('pdf-native-annotations-dark-theme');
  const index=async()=> (await firstPage()).annotationIndex;
  const selectedBatch=async()=>{
    for (const name of ['现场便签','In-page text annotation']) {
      const row='.pdf-review-row[aria-label='+JSON.stringify(name)+']';
      await until(()=>evaluate('Boolean('+ui(row)+')'),'mount the editable review row '+name);
      await evaluate(`${ui(row)}.dispatchEvent(new MouseEvent('click',{bubbles:true,metaKey:true}))`);
    }
    await until(()=>evaluate(`document.querySelectorAll('.pdf-review-row[aria-pressed="true"]').length===2 &&
      ${ui('.pdf-review-batch [role=status]')}?.textContent.startsWith('2 ')`),'show the two selected annotations with a separate active row');
  };
  const undoBatch=()=>hit('undo the native batch in one operation','.office-quick-actions button[aria-label="撤销"]:enabled');
  await selectedBatch();
  await until(()=>evaluate('Boolean('+ui('.pdf-group-annotation')+')'),'paint the other selected annotation with its own dashed bounds');
  assert.match(await evaluate(ui('.pdf-review-batch [role=status]')+'.textContent'),/颜色混合/u);
  await shot('pdf-native-batch-annotation-selection');
  await hit('change only the selected annotation colors','.pdf-review-batch button[aria-label="设置选中批注颜色"]:enabled');
  await valueOf('.form-popover input[type=color]','#2048aa');
  await hit('confirm the common color',submit);
  await until(async()=> (await index()).filter(item=>['现场便签','In-page text annotation'].includes(item.contents) &&
    Math.abs(item.color?.[0]-32/255)<.002).length===2,'write one color transaction across the two native annotations');
  await undoBatch();
  await until(async()=> (await withText('现场便签')).color[0]===1,'restore the original note color');
  await hit('apply native visibility only to the selected annotations','.pdf-review-batch button[aria-label="隐藏选中批注"]');
  await until(async()=> !(await index()).some(item=>['现场便签','In-page text annotation'].includes(item.contents)),
    'remove both hidden annotations from the visible review index');
  const exported=await host.runtime.dispatch('document.preview',{id:await activeDocument(),view:'annotation-data',
    pageNumbers:[1],annotationIds:[created.id,free.id]});
  assert.equal(Array.from(exported.content.xfdf.matchAll(/flags="[^"]*noview[^"]*"/gu)).length,2);
  assert.ok(exported.content.xfdf.includes('现场便签') && exported.content.xfdf.includes('In-page text annotation'));
  await undoBatch();
  await until(async()=> (await index()).filter(item=>['现场便签','In-page text annotation'].includes(item.contents) && !(item.flags&32)).length===2,
    'restore both visible annotations');
  await selectedBatch();
  await hit('request deletion for the selected annotations','.pdf-review-batch button[aria-label="删除选中批注"]');
  await hit('confirm the exact two native deletions','[role=menuitem][aria-label="删除 2 条批注"]');
  await until(async()=> !(await index()).some(item=>['现场便签','In-page text annotation'].includes(item.contents)),'delete only the chosen annotations');
  assert.ok((await index()).some(item=>item.subtype==='Circle'));
  await undoBatch();
  await until(()=>withText('现场便签'),'restore the two annotations before saving the illustrated PDF');
  assert.deepEqual(readFileSync(join(project,fixture)),original);
  await saveDocument();
  if(savedChecklistSamples) copyFileSync(join(project,fixture),join(savedChecklistSamples,'pdf-in-page-annotations-reopened.pdf'));
  await reopenSavedOffice(fixture,canvas);
  assert.deepEqual((await withText('现场便签')).rect,moved);
  const actualFree=await withText('In-page text annotation');
  assert.equal(actualFree.subtype,'FreeText');
  assert.deepEqual(actualFree.rect,resized.rect);
  for (const key of ['borderStyle','opacity','defaultAppearance','color','interiorColor']) {
    assert.deepEqual(actualFree[key],styled[key],key);
  }
  await shot('pdf-in-page-annotations-reopened');
  console.log('Verified native note, note movement, FreeText, direct shapes, two themes and saved annotation appearances.');
}
