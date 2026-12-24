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
import {localDocxDriver} from './check-docx-visual-desktop.mjs';
import {clickWordRibbon} from './docx-ribbon-controls.mjs';
import assert from 'node:assert/strict';
import { copyFileSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { unzipSync } from 'fflate';

export const inkPresentationFixtures = ['docx-93-survey-presentation-and-ink.docx'];

export async function checkDocxInkPresentation(context) {
  const { openOffice, reopenSavedOffice, saveDocument, evaluate, until, shot, passed, hit, resize, project,
    savedChecklistSamples, toggleMax, ui, click, call } = context;
  const [name] = inkPresentationFixtures;
  const page = '.document-body .office-page';
  const preview = '.word-presentation-preview';
  const pen = '.word-ink-pad';
  const ink = page + ' .word-ink';
  const path = join(project, name);
  await resize(1680, 1050);
  await openOffice(name, page);
  const openRibbon = async tab => {
    await hit('enter editable Word paper', 'button.document-mode[aria-label="编辑"]');
    await until(() => evaluate('Boolean(' + ui('.document-body[data-word-paper-editor]') + ')'), 'the reopened native paper is ready to select text');
    await hit('activate requested Word ribbon', `[role=tab][aria-label="${tab}"]`);
  };
  const d=localDocxDriver(context),orders=[];
  const capture=()=>evaluate('('+function(){
    const s=getSelection();
    if(!s?.rangeCount)return;
    const p=node=>node?.parentElement?.closest('[data-paragraph]')?.dataset.paragraph;
    return {text:s.toString(),anchor:p(s.anchorNode),start:s.anchorOffset,focus:p(s.focusNode),end:s.focusOffset};
  }+')()');
  async function verifyOrder(stage) {
    const original=readFileSync(path),before=await d.word(),cursor=await d.status();
    const points = await evaluate(`(() => {
      const paragraphs = [...document.querySelectorAll('${page} p[data-paragraph]')];
      const textNode = prefix => {
        const paragraph = paragraphs.find(node => node.textContent.startsWith(prefix));
        return document.createTreeWalker(paragraph, NodeFilter.SHOW_TEXT).nextNode();
      };
      const start = textNode('Survey intake');
      start.parentElement.scrollIntoView({block:'center', inline:'nearest'});
      return [[start, 0], [textNode('Release approved'), 16]].map(([node, offset]) => {
        const range = document.createRange();
        range.setStart(node, offset); range.collapse(true);
        const box = range.getBoundingClientRect();
        return { x:box.left + .3, y:box.top + box.height / 2 };
      });
    })()`);
    await call('Input.dispatchMouseEvent', {type:'mousePressed', ...points[0], button:'left', buttons:1, clickCount:1});
    await call('Input.dispatchMouseEvent', {type:'mouseReleased', ...points[0], button:'left', clickCount:1});
    await call('Input.dispatchMouseEvent', {type:'mousePressed', ...points[0], button:'left', buttons:1, clickCount:1});
    await call('Input.dispatchMouseEvent', {type:'mouseMoved', ...points[1], button:'left', buttons:1});
    await call('Input.dispatchMouseEvent', {type:'mouseReleased', ...points[1], button:'left', clickCount:1});
    await until(() => evaluate(`getSelection().toString().startsWith('Survey intake')
      && getSelection().toString().trimEnd().endsWith('Release approved')`), 'native paper selection contains both original headings').catch(async error => {
      console.error({ points, text: await evaluate('getSelection().toString()'), active: await evaluate('document.activeElement?.className') });
      await shot('docx-presentation-selection-diagnostic');
      throw error;
    });
    const selection=await capture();
    assert.ok(selection.anchor&&selection.focus);
    await hit('open the selection presentation preview', '.document-ribbon button[aria-label="演示页序预览"]');
    await until(() => evaluate(`Boolean(${ui(preview + ' [data-word-presentation-page="1"]')})`), 'the first presentation page paints');
    assert.deepEqual(await evaluate(`Array.from(document.querySelectorAll('${preview} [data-word-presentation-target]'), node => node.textContent)`),
      ['1. Survey intake', '2. Signal handover']);
    assert.equal(await evaluate(`${ui(preview + ' article p')}.textContent`), 'North embankment recorded');
    await shot('order-'+stage+'-first');
    await click(preview + ' [data-word-presentation-target="2"]');
    assert.deepEqual(await evaluate(`Array.from(${ui(preview + ' article')}.children, node => node.textContent)`),
      ['Signal handover', 'Release approved']);
    assert.ok(!(await evaluate(`${ui(preview)}.textContent`)).includes('outside selection'));
    await shot('order-'+stage+'-second');
    if(stage==='initial')await click(preview+' button[aria-label="关闭"]');
    else await d.press('Escape','Escape',27);
    await until(()=>evaluate('!'+ui(preview)),'close local order preview');
    await evaluate('new Promise(resolve=>requestAnimationFrame(()=>requestAnimationFrame(()=>resolve(true))))');
    const after=await capture(),state=await d.status();
    orders.push({stage,selection,after,cursor:state.cursor,dirty:state.dirty});
    writeFileSync(join(savedChecklistSamples,'presentation-order.json'),JSON.stringify(orders,null,2)+'\n');
    assert.deepEqual(after,selection);
    assert.deepEqual([state.cursor,state.dirty,state.revision],[cursor.cursor,cursor.dirty,cursor.revision]);
    assert.deepEqual((await d.word()).blocks,before.blocks);
    assert.deepEqual(readFileSync(path),original);
    await shot('order-'+stage+'-restored');
  }
  await openRibbon('视图');
  await verifyOrder('initial');
    await hit('Open command tab','[data-office-tab="review"]');
    await clickWordRibbon(context,'button[aria-label="画笔"]');
  await hit('show real pen surface', '.document-ribbon button[aria-label="插入墨迹"]');
  await until(() => evaluate(`Boolean(${ui(pen + ' svg')} && !${ui(pen)}.getAnimations().some(animation => animation.playState === 'running'))`), 'the drawable surface has finished opening');
  const origin = await evaluate(`(() => {
    const canvas = ${ui(pen + ' svg')};
    const r = canvas.getBoundingClientRect();
    window.__inkPointerEvents = [];
    for (const type of ['pointerdown', 'pointermove', 'pointerup', 'gotpointercapture', 'lostpointercapture', 'pointercancel']) {
      document.addEventListener(type, event => window.__inkPointerEvents.push(
        [type, event.target.nodeName, event.clientX, event.clientY, event.pointerType, event.pressure]), { capture: true });
    }
    return { x: r.left, y: r.top, width: r.width, height: r.height };
  })()`);
  await shot('docx-43-ink-pad-open');
  async function stroke(points) {
    const [first, ...moves] = points.map(([x, y]) => ({ x: origin.x + x, y: origin.y + y }));
    await call('Input.dispatchMouseEvent', { type: 'mousePressed', ...first, pointerType: 'pen', force: .25, button: 'left', buttons: 1, clickCount: 1 });
    for (const point of moves) await call('Input.dispatchMouseEvent', { type: 'mouseMoved', ...point, pointerType: 'pen', force: .75, buttons: 1 });
    await call('Input.dispatchMouseEvent', { type: 'mouseReleased', ...(moves.at(-1) ?? first), pointerType: 'pen', button: 'left', clickCount: 1 });
  }
  await stroke([[24, 32], [50, 65], [80, 37], [127, 110]]);
  await stroke([[126, 109], [151, 71], [188, 104]]);
  const traces = await evaluate(`document.querySelectorAll('${pen} svg path').length`);
  if (traces !== 2) throw new Error('Two pen strokes did not reach the drawing pad: ' + JSON.stringify({origin,
    pointerEvents: await evaluate('window.__inkPointerEvents'),
    hit: await evaluate('document.elementFromPoint(' + (origin.x + 24) + ',' + (origin.y + 32) + ')?.outerHTML.slice(0,180)')}));
  await click(pen + ' button[aria-label="撤销上一笔"]');
  assert.equal(await evaluate(`document.querySelectorAll('${pen} svg path').length`), 1);
  await context.valueOf(pen+' input[type=color]','#913b42');
  await context.valueOf(pen+' select','5');
  await stroke([[133, 111], [165, 36], [211, 49]]);
  const result={};
  const paperInk=async tag=>{
    const paths=await evaluate(`[...document.querySelectorAll('${ink} polyline')].map(p=>{
      const bounds=p.ownerSVGElement.viewBox.baseVal;
      return {color:p.getAttribute('stroke').toLowerCase(),width:Number(p.getAttribute('stroke-width')),
        widthPx:bounds.width,heightPx:bounds.height,xy:Array.from(p.points,pt=>[pt.x,pt.y])};
    })`);
    assert.deepEqual(paths.map(p=>p.color),['#285686','#913b42']);
    assert.ok(paths[1].width>paths[0].width);
    for(const [index,line] of paths.entries()){
      const [x,y]=line.xy[0],[u,v]=line.xy.at(-1);
      assert.ok(u>x&&(index?v<y:v>y),'independent trace directions');
      for(const [px,py] of line.xy)assert.ok(px>=0&&px<=line.widthPx&&py>=0&&py<=line.heightPx);
    }
    result[tag]=paths;
    if(tag!=='inserted')assert.deepEqual(paths,result.inserted);
  };
  result.pad=await evaluate(`[...document.querySelectorAll('${pen} svg path')].map(p=>[p.getAttribute("stroke"),p.getAttribute("stroke-width")])`);
  assert.deepEqual(result.pad,[['#285686','2'],['#913b42','5']]);
  await shot('ink-pad-2-pens');
  await hit('persist the two selected pen strokes', pen + ' button[aria-label="插入墨迹"]:not(:disabled)');
  await until(() => evaluate(`document.querySelectorAll('${ink} polyline').length === 2`), 'two actual native strokes render in Word');
  await paperInk('inserted');
  await hit('undo the single native ink insertion', '.office-quick-actions button[aria-label="撤销"]:not(:disabled)');
  await until(() => evaluate(`document.querySelectorAll('${ink} polyline').length === 0`), 'undo removes both strokes in one transaction');
  await hit('redo the single native ink insertion', '.office-quick-actions button[aria-label="重做"]:not(:disabled)');
  await until(() => evaluate(`document.querySelectorAll('${ink} polyline').length === 2`), 'redo restores two native strokes on paper');
  await paperInk('redo');
  await hit('return to body editing','[data-office-tab=home]');
  const body=await evaluate(`(()=>{
    const p=[...document.querySelectorAll('${page} p[data-paragraph]')].find(p=>p.textContent==='Paper archive outside selection');
    p.scrollIntoView({block:'center'});const text=document.createTreeWalker(p,NodeFilter.SHOW_TEXT).nextNode();
    const r=document.createRange();r.setStart(text,text.length);r.collapse(true);const b=r.getBoundingClientRect();
    return {x:b.left-.1,y:b.top+b.height/2};
  })()`);
  await call('Input.dispatchMouseEvent',{type:'mousePressed',...body,button:'left',buttons:1,clickCount:1});
  await call('Input.dispatchMouseEvent',{type:'mouseReleased',...body,button:'left',clickCount:1});
  const textPresent=()=>evaluate(`[...document.querySelectorAll('${page} p[data-paragraph]')].some(p=>p.textContent==='Paper archive outside selection 18')`);
  await call('Input.insertText',{text:' 18'});await until(textPresent,'type after a two-stroke ink insertion').catch(async e=>{
    console.error(await evaluate(`[...document.querySelectorAll('${page} p[data-paragraph]')].map(p=>p.textContent)`));throw e;
  });
  const history=async key=>hit('ink and body have independent history','.office-quick-actions button[aria-label="'+key+'"]:not(:disabled)');
  await history('撤销');await until(async()=>!await textPresent(),'undo body only');await paperInk('untype');
  await history('重做');await until(textPresent,'redo body only');await paperInk('retype');
  await saveDocument();
  const packageParts = unzipSync(readFileSync(path));
  const inkPart = Object.entries(packageParts).find(([part]) => /^customXml\/itemInk\d+\.xml$/u.test(part));
  assert.ok(inkPart);
  const source = Buffer.from(inkPart[1]).toString();
  assert.equal([...source.matchAll(/<trace\s/gu)].length, 2);
  assert.match(source, /value="#285686"/u);
  assert.match(source, /<channel name="F" type="decimal" min="0" max="1"\/>/u);
  assert.match(source, / 0\.25,/u);
  assert.match(source, / 0\.75(?:,|<)/u);
  assert.match(Buffer.from(packageParts['word/document.xml']).toString(), /wordprocessingInk/u);
  if (savedChecklistSamples) copyFileSync(path, join(savedChecklistSamples, 'docx-93-native-pen-reopened.docx'));
  await reopenSavedOffice(name, page);
  await until(() => evaluate(`document.querySelectorAll('${ink} polyline').length === 2`), 'the same two persisted ink strokes paint after native reopen');
  await paperInk('cold');assert.ok(await textPresent());
  assert.match(source,/value="#913[bB]42"/u);
  if(savedChecklistSamples)writeFileSync(join(savedChecklistSamples,'ink-pad.json'),JSON.stringify(result,null,2));
  await shot('docx-43-native-pen-reopened');
  passed('DOCX-E184','UI-J080');
  await openRibbon('视图');
  await verifyOrder('reopened');
  passed('DOCX-E288','UI-T293');
  await toggleMax(false);
}
