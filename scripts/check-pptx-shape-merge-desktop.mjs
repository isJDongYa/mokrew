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
import { unzipSync, strFromU8 } from 'fflate';

const name = 'pptx-64-native-boolean-shapes.pptx';
export const pptxShapeMergeFixtures = [name];

export async function checkPptxShapeMergeDesktop(context) {
  const { openOffice, reopenSavedOffice, saveDocument, evaluate, until, shot, passed, hit, mouseClick, valueOf, call,
    resize, project, savedChecklistSamples, ui, toggleMax, activeDocument, host } = context;
  const surface = '.document-body .slide-surface';
  const page = index => surface + '[data-document-page="' + index + '"]:not([hidden])';
  const shape = (index,id) => page(index) + ' [data-slide-text-object="slide:' + id + '"]';
  const native = (index,id) => shape(index,id) + ' > .office-slide-geometry[data-geometry=custom]';
  const ribbon = '.document-ribbon:not([hidden]) ';
  const caption = label => 'button[aria-label=' + JSON.stringify(label) + ']';
  const original = unzipSync(readFileSync(join(project,name)));
  const cases = [
    { page:1, ids:[5,4], label:'联合', mode:'union', fill:'rgb(199, 143, 73)', at:[[.78,.5],[.16,.5]] },
    { page:2, ids:[4,5], label:'相交', mode:'intersect', fill:'rgb(36, 95, 131)', at:[[.12,.5],[.5,.5]] },
    { page:3, ids:[4,5], label:'相减', mode:'subtract', fill:'rgb(35, 126, 114)', at:[[.1,.5],[.5,.5]] },
  ];
  const exists = (selector,label) => until(() => evaluate('Boolean(' + ui(selector) + ')'),label);
  const read = async () => (await host.runtime.dispatch('document.preview', {
    id: await activeDocument(), view: 'workbench',
  })).content.presentation;
  const status = async () => host.runtime.dispatch('document.status', { id: await activeDocument() });
  const outline = page => page + ' .office-slide-merge-preview path';
  const dialog = '.office-slide-merge-dialog';
  const apply = dialog + ' ' + caption('应用合并');
  const cancel = dialog + ' ' + caption('取消');
  const menu = label => '[role=menuitem][aria-label=' + JSON.stringify(label) + ']';
  async function chooseMerge(label) {
    await hit('shape format for native merge',ribbon + '[role=tab][data-office-tab=shape]');
    await mouseClick(ribbon + caption('合并形状'));
    await exists(menu(label), 'offer the operation in the open menu');
    await mouseClick(menu(label));
    await exists(dialog, 'display the native merge preview and confirmation');
  }
  const readOutline = async (slideId, shapeId) => (await host.runtime.dispatch('document.preview', {
    id: await activeDocument(), view: 'pptx-agent-ast',
    selector: { scope: 'shape', slideId, shapeId, pathIndex: 0, limit: 2 },
  })).content.pptx.shape;
  async function jump(index, editable) {
    if (editable) {
      const row = '[data-slide-number="' + index + '"]';
      await hit('jump with native slide thumbnails', row);
      await exists(row + '[aria-current="page"]', 'the current playback and editing page match');
    } else {
      await exists('.slide-picker','slide selector in read mode');
      await valueOf('.slide-picker',String(index));
    }
    await exists(page(index),'boolean shape fixture page ' + index);
    await evaluate('document.fonts.ready.then(() => new Promise(resolve => requestAnimationFrame(() => resolve(true))))');
  }
  async function clickShape(index,id,rx,ry,additive) {
    const at = await evaluate(`(() => {
      const box = ${ui(shape(index,id))}.getBoundingClientRect();
      return { x:box.x+box.width*${rx}, y:box.y+box.height*${ry} };
    })()`);
    assert.equal(await evaluate('document.elementFromPoint(' + at.x + ',' + at.y + ')?.closest("[data-slide-shape]")?.dataset.slideShape'),String(id));
    const modifiers = additive ? 8 : 0;
    await call('Input.dispatchMouseEvent',{type:'mousePressed',...at,button:'left',buttons:1,modifiers,clickCount:1});
    await call('Input.dispatchMouseEvent',{type:'mouseReleased',...at,button:'left',modifiers,clickCount:1});
    await exists(shape(index,id) + '.office-active-object','selected shape has native canvas selection');
  }
  async function pathState(entry, expectedOrder) {
    const selector = native(entry.page,entry.ids[0]);
    await exists(selector + ' > path','combined native freeform draws in document');
    const data = await evaluate(`(() => {
      const svg = ${ui(selector)};
      const path = svg.querySelector(':scope > path');
      const { width,height } = svg.viewBox.baseVal;
      const rect = svg.getBoundingClientRect();
      return { d:path.getAttribute('d'), fill:getComputedStyle(path).fill,
        interior:path.isPointInFill(new DOMPoint(width*.5,height*.5)),
        left:path.isPointInFill(new DOMPoint(width*.15,height*.5)), width:rect.width, height:rect.height };
    })()`);
    assert.equal(data.fill,entry.fill);
    assert.equal(data.interior,entry.mode !== 'subtract');
    if (entry.mode === 'subtract') assert.equal(data.left,true);
    assert.ok(data.width > 130 && data.height > 95,JSON.stringify(data));
    assert.match(data.d,/[CQ]/u);
    assert.equal(await evaluate(ui(shape(entry.page,entry.ids[1])) + ' === null'),true);
    const actualOrder = await evaluate(`Array.from(${ui(page(entry.page))}.querySelectorAll('[data-slide-text-object^="slide:"]'),
      node => node.dataset.slideTextObject.slice(6))`);
    assert.deepEqual(actualOrder, expectedOrder, 'the actual drawing tree retains the native sibling order');
    return [data.d,data.fill,data.interior,data.left];
  }

  await resize(1536,950);
  await openOffice(name,surface);
  await hit('enter editable native geometry',caption('编辑') + '.document-mode');
  const measured = [];
  const previews = [];
  const unedited = await read();
  const orders = cases.map(entry => unedited.slides[entry.page - 1].elements.filter(item => item.id !== String(entry.ids[1])).map(item => item.id));
  for (const entry of cases) {
    await jump(entry.page,true);
    if (entry.page === 1) {
      await clickShape(entry.page,entry.ids[0],...entry.at[0],false);
      await hit('shape format for single-selection availability',ribbon + '[role=tab][data-office-tab=shape]');
      assert.equal(await evaluate(ui(ribbon + caption('合并形状')) + '.disabled'), true);
      await clickShape(entry.page,entry.ids[1],...entry.at[1],true);
    } else {
      if (!await evaluate('Boolean(' + ui('.office-slide-object-list') + ')')) {
        await hit('open View ribbon',ribbon + '[role=tab][data-office-tab=view]');
        await hit('open the selection pane for overlapping objects',ribbon + caption('选择窗格'));
      }
      for (const [index,id] of entry.ids.entries()) {
        const selector = '.office-slide-object-row[data-slide-object="' + id + '"] .office-nav-item';
        await exists(selector,'native object row ' + id);
        await evaluate(ui(selector) + ".dispatchEvent(new MouseEvent('click',{bubbles:true,shiftKey:" + (index > 0) + '}))');
        await exists(shape(entry.page,id) + '.office-active-object','selected object from selection pane');
      }
    }
    const before = await status();
    const originalObjects = (await read()).slides[entry.page - 1].elements.map(item => item.id);
    await chooseMerge(entry.label);
    const preview = outline(page(entry.page));
    await exists(preview, 'draw the candidate contour above the two original shapes');
    const candidate = await evaluate(`(() => {
      const path = ${ui(preview)};
      const paint = getComputedStyle(path);
      return { d: path.getAttribute('d'), dash: paint.strokeDasharray, color: paint.stroke, fill: paint.fill };
    })()`);
    assert.match(candidate.d, /[CQ]/u);
    assert.equal(candidate.dash, '6px, 4px');
    assert.equal((await status()).revision, before.revision);
    assert.deepEqual((await read()).slides[entry.page - 1].elements.map(item => item.id), originalObjects);
    await shot('pptx-076-' + entry.mode + '-before-apply');
    if (entry.page === 1) {
      const optional = dialog + ' input[type=checkbox]';
      await mouseClick(optional);
      assert.equal(await evaluate(`Boolean(${ui(preview)})`), false);
      await mouseClick(optional);
      await exists(preview, 'restore the optional theme outline');
      await mouseClick(cancel);
      assert.equal(await evaluate(`Boolean(${ui(preview)})`), false);
      assert.equal((await status()).cursor, before.cursor);
      await chooseMerge(entry.label);
      await exists(preview, 'recover the same merge after cancellation');
    }
    await exists(apply + ':not(:disabled)', 'the computed result is ready to commit');
    await mouseClick(apply);
    const live = await pathState(entry, orders[entry.page - 1]);
    assert.equal(live[0], candidate.d);
    assert.equal((await status()).cursor, before.cursor + 1);
    const resultShape = shape(entry.page, entry.ids[0]);
    assert.equal(await evaluate(`${ui(resultShape)}.classList.contains('office-active-object')`), true);
    for (const [label, expected] of [['撤销', originalObjects], ['重做', orders[entry.page - 1]]]) {
      await hit(label + ' the whole merge', '.office-quick-actions ' + caption(label) + ':not(:disabled)');
      await until(async () => JSON.stringify((await read()).slides[entry.page - 1].elements.map(item => item.id)) === JSON.stringify(expected),
        'restore the native drawing ids for ' + label);
    }
    assert.deepEqual(await pathState(entry, orders[entry.page - 1]), live);
    const ast = await readOutline(unedited.slides[entry.page - 1].id, String(entry.ids[0]));
    assert.equal(ast.geometry.kind, 'custom');
    assert.equal(ast.geometry.path.steps.items[0].kind, 'moveTo');
    assert.equal(ast.geometry.path.steps.nextOffset, 2);
    measured.push(live);
    previews.push(candidate);
    await shot('checklist-pptx-64-' + entry.mode);
  }
  await jump(4,true);
  await clickShape(4,4,.5,.5,false);
  await clickShape(4,5,.5,.5,true);
  const beforeInvalid = await status();
  await chooseMerge('相交');
  const failure = dialog + ' [role=alert]';
  await exists(failure, 'show the recoverable empty-intersection message');
  assert.match(await evaluate(`${ui(failure)}.textContent`), /无法生成有效轮廓/u);
  assert.equal(await evaluate(`${ui(apply)}.disabled`), true);
  await shot('pptx-076-empty-intersection-and-recovery');
  await mouseClick(cancel);
  await chooseMerge('联合');
  await exists(outline(page(4)), 'recover with the valid union of both disjoint objects');
  await mouseClick(cancel);
  assert.equal((await status()).revision, beforeInvalid.revision);
  await saveDocument();
  const saved = unzipSync(readFileSync(join(project,name)));
  for (const [part,data] of Object.entries(original)) if (!/^ppt\/slides\/slide[123]\.xml$/u.test(part)) {
    assert.deepEqual(saved[part],data,part);
  }
  for (const entry of cases) {
    const markup = strFromU8(saved['ppt/slides/slide' + entry.page + '.xml']);
    assert.match(markup,/<a:custGeom(?: xmlns:a="[^"]+")?>/u);
    assert.match(markup,/<a:(?:quadBezTo|cubicBezTo)>/u);
    assert.doesNotMatch(markup,new RegExp('<p:cNvPr id="' + entry.ids[1] + '"','u'));
  }
  await reopenSavedOffice(name,surface);
  await hit('single slide mode for readback','.document-reading-controls:not([hidden]) .page-mode-controls button:nth-of-type(2)');
  for (const [index,entry] of cases.entries()) {
    await jump(entry.page,false);
    assert.deepEqual(await pathState(entry, orders[index]),measured[index]);
    await shot('checklist-pptx-64-' + entry.mode + '-saved-reopened');
    await mouseClick('.document-reading-controls:not([hidden]) ' + caption('从当前页放映'));
    const show = '.office-slideshow[open]';
    const audience = show + ' [data-presentation-shape="' + entry.ids[0] + '"] > .office-slide-geometry > path';
    await exists(audience, 'render the actual saved compound geometry in the slideshow');
    assert.equal(await evaluate(`${ui(audience)}.getAttribute('d')`), measured[index][0]);
    await shot('pptx-076-' + entry.mode + '-saved-slideshow');
    await hit('close the real presentation', show + ' ' + caption('关闭'));
  }
  if (savedChecklistSamples) {
    mkdirSync(savedChecklistSamples,{recursive:true});
    copyFileSync(join(project,name),join(savedChecklistSamples,'pptx-64-shape-merges-desktop-reopened.pptx'));
    writeFileSync(join(savedChecklistSamples,'pptx-076-native-merge-preview-proof.json'), JSON.stringify({
      previews, measured, invalidUnchangedRevision: beforeInvalid.revision,
    },null,2)+'\n');
  }
  passed('PPTX-076 native thematic merge previews, invalid intersection recovery, exact history, cold reopen and slideshow');
  passed('PPTX-E171','PPTX-E172','PPTX-E173','PPTX-C023');
  await toggleMax(false);
}

async function checkShapeSplitResult(context,mode,caption,count) {
  const {openOffice,reopenSavedOffice,saveDocument,evaluate,until,shot,passed,hit,mouseClick,call,
    resize,project,savedChecklistSamples,ui,activeDocument,host}=context;
  const slide='.document-body .slide-surface:not([hidden])[data-document-page="1"]';
  const shape=id=>slide+' [data-slide-shape="'+id+'"]';
  const outline=slide+' .office-slide-merge-preview path';
  const dialog='.office-slide-merge-dialog';
  const ribbon='.document-ribbon:not([hidden])';
  const path=join(project,name),input=unzipSync(readFileSync(path));
  const deck=async()=>(await host.runtime.dispatch('document.preview',{id:await activeDocument(),view:'workbench'})).content.presentation;
  const status=async()=>host.runtime.dispatch('document.status',{id:await activeDocument()});
  const ready=async()=>{
    const rev=(await status()).revision;
    await until(()=>evaluate(ui(slide)+'?.dataset.documentRevision==='+JSON.stringify(String(rev))),'show revision '+rev);
    await evaluate('new Promise(resolve=>requestAnimationFrame(()=>requestAnimationFrame(resolve)))');
  };
  const select=async(id,x,shift,selected=true)=>{
    const point=await evaluate('(()=>{const r='+ui(shape(id))+'.getBoundingClientRect();return {x:r.left+r.width*'+x+',y:r.top+r.height*.5}})()');
    for(const type of ['mousePressed','mouseReleased']) await call('Input.dispatchMouseEvent',{
      type,...point,buttons:type==='mousePressed'?1:0,clickCount:1,button:'left',modifiers:shift?8:0,
    });
    await until(async()=>await evaluate('Boolean('+ui(shape(id)+'.office-active-object')+')')===selected,'toggle '+id);
  };
  const button=label=>' button[aria-label="'+label+'"]';
  const enter=async()=>{
    await hit('edit native shapes','.document-mode[aria-label="编辑"]');
    await until(()=>evaluate('Boolean('+ui('.document-mode[aria-label="只读"]:not([aria-busy])')+')'),'shape editor ready');
    await ready();
  };
  await resize(1600,980);
  await openOffice(name,slide);
  await enter();
  const original=(await deck()).slides[0], nonTargets=original.elements.filter(s=>!['4','5'].includes(s.id)).map(s=>s.id);
  const read=async()=>(await deck()).slides[0].elements.filter(s=>!nonTargets.includes(s.id));
  const selectPair=async()=>{
    await select('4',.17,false);
    await select('5',.78,true);
    await hit('open object format',ribbon+' [role=tab][data-office-tab=shape]');
    if (mode==='shapeCombine') {
      const assertMulti=async()=>{
        await until(()=>evaluate('Boolean('+ui(shape('5')+'[data-slide-primary]')+')'),'last selected is primary');
        assert.equal(await evaluate('Boolean('+ui(shape('4')+'.office-active-object')+')'),true);
        assert.equal(await evaluate('Boolean('+ui(slide+'[data-slide-multiple-selection]')+')'),true);
        assert.equal(await evaluate('Boolean('+ui(ribbon+' [data-slide-mixed-color] input[aria-description="混合"]')+')'),true);
        assert.equal(await evaluate(ui(ribbon+button('合并形状'))+'.disabled'),false);
      };
      await assertMulti();
      await shot('pptx-shapeCombine-mixed');
      await select('5',.78,true,false);
      await hit('single drawing tools',ribbon+' [role=tab][data-office-tab=shape]');
      assert.equal(await evaluate('Boolean('+ui(slide+'[data-slide-multiple-selection]')+')'),false);
      assert.equal(await evaluate('Boolean('+ui(shape('4')+'.office-active-object')+')'),true);
      assert.equal(await evaluate('Boolean('+ui(ribbon+' [data-slide-mixed-color]')+')'),false);
      assert.equal(await evaluate(ui(ribbon+button('合并形状'))+'.disabled'),true);
      await shot('pptx-shapeCombine-removed');
      await select('5',.78,true);
      await hit('restore multiple selection',ribbon+' [role=tab][data-office-tab=shape]');
      await assertMulti();
    }
    await mouseClick(ribbon+button('合并形状'));
    await mouseClick('[role=menuitem][aria-label="'+caption+'"]');
    await until(()=>evaluate('document.querySelectorAll('+JSON.stringify(outline)+').length==='+count),'correct number of preview contours');
  };
  const before=await status();
  await selectPair();
  assert.equal((await status()).revision,before.revision);
  const previews=await evaluate('Array.from(document.querySelectorAll('+JSON.stringify(outline)+'),node=>node.getAttribute("d"))');
  await shot('pptx-'+mode+'-preview');
  await mouseClick(dialog+button('应用合并'));
  await until(async()=>(await read()).length===count,'apply '+caption);
  await ready();
  const capture=async()=>{
    const results=await read();
    assert.equal(results.length,count);
    assert.equal(results[0].id,'4');
    assert.ok(results.every(s=>s.id!=='5' && s.geometry.kind==='custom' && s.fill.color==='#19766D'));
    const output=[];
    for (const item of results) {
      const selector=shape(item.id)+' > .office-slide-geometry[data-geometry=custom] > path';
      await until(()=>evaluate('Boolean('+ui(selector)+')'),'draw custom shape '+item.id);
      const state=await evaluate('(()=>{const path='+ui(selector)+';const page='+ui(slide)+'.getBoundingClientRect();'+
        'return {d:path.getAttribute("d"),color:getComputedStyle(path).fill,inside:[3400000,4820000,6760000].map(x=>path.isPointInFill('+
        'new DOMPoint(page.left+page.width*x/12192000,page.top+page.height*3670000/6858000).matrixTransform(path.getScreenCTM().inverse())))}})()');
      assert.equal(state.color,'rgb(25, 118, 109)');
      output.push({id:item.id,...state});
    }
    assert.deepEqual(output.map(s=>s.d),previews);
    const counts=[0,1,2].map(i=>output.filter(s=>s.inside[i]).length);
    assert.deepEqual(counts,[1,count===1?0:1,1]);
    return output;
  };
  const first=await capture();
  await shot('pptx-'+mode+'-committed');
  assert.equal((await status()).cursor,before.cursor+1);
  for (const [label,n] of [['撤销',2],['重做',count]]) {
    await hit(label,'.office-quick-actions'+button(label)+':not(:disabled)');
    await until(async()=>(await read()).length===n,'restore '+n+' drawings');
    await ready();
    if (label==='撤销') assert.deepEqual((await read()).map(s=>s.id),['4','5']);
    else assert.deepEqual(await capture(),first);
  }
  await saveDocument();
  const saved=unzipSync(readFileSync(path));
  const changed=Object.keys(saved).filter(key=>!input[key]||!Buffer.from(input[key]).equals(saved[key]));
  assert.deepEqual(changed,['ppt/slides/slide1.xml']);
  await reopenSavedOffice(name,slide);
  await enter();
  assert.deepEqual(await capture(),first);
  await shot('pptx-'+mode+'-reopened');
  if(savedChecklistSamples){
    mkdirSync(savedChecklistSamples,{recursive:true});
    copyFileSync(path,join(savedChecklistSamples,mode+'.pptx'));
    writeFileSync(join(savedChecklistSamples,mode+'.json'),JSON.stringify({source:name,caption,first,changed},null,2));
  }
  passed(...(count===1?['U-L45','U-L48']:['U-L49']));
}
export const checkPptxShapeCombineDesktop=context=>checkShapeSplitResult(context,'shapeCombine','组合图形',1);
export const checkPptxShapeFragmentDesktop=context=>checkShapeSplitResult(context,'shapeFragment','拆分',3);
