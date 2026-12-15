import {clickWordRibbon} from './docx-ribbon-controls.mjs';
import assert from 'node:assert/strict';
import { copyFileSync, readFileSync } from 'node:fs';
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
  async function verifyOrder() {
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
    await hit('open the selection presentation preview', '.document-ribbon button[aria-label="演示页序预览"]');
    await until(() => evaluate(`Boolean(${ui(preview + ' [data-word-presentation-page="1"]')})`), 'the first presentation page paints');
    assert.deepEqual(await evaluate(`Array.from(document.querySelectorAll('${preview} [data-word-presentation-target]'), node => node.textContent)`),
      ['1. Survey intake', '2. Signal handover']);
    assert.equal(await evaluate(`${ui(preview + ' article p')}.textContent`), 'North embankment recorded');
    await click(preview + ' [data-word-presentation-target="2"]');
    assert.deepEqual(await evaluate(`Array.from(${ui(preview + ' article')}.children, node => node.textContent)`),
      ['Signal handover', 'Release approved']);
    assert.ok(!(await evaluate(`${ui(preview)}.textContent`)).includes('outside selection'));
    await click(preview + ' button[aria-label="关闭"]');
  }
  await openRibbon('视图');
  await verifyOrder();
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
  await stroke([[133, 111], [165, 36], [211, 49]]);
  await hit('persist the two selected pen strokes', pen + ' button[aria-label="插入墨迹"]:not(:disabled)');
  await until(() => evaluate(`document.querySelectorAll('${ink} polyline').length === 2`), 'two actual native strokes render in Word');
  await hit('undo the single native ink insertion', '.office-quick-actions button[aria-label="撤销"]:not(:disabled)');
  await until(() => evaluate(`document.querySelectorAll('${ink} polyline').length === 0`), 'undo removes both strokes in one transaction');
  await hit('redo the single native ink insertion', '.office-quick-actions button[aria-label="重做"]:not(:disabled)');
  await until(() => evaluate(`document.querySelectorAll('${ink} polyline').length === 2`), 'redo restores two native strokes on paper');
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
  await shot('docx-43-native-pen-reopened');
  passed('DOCX-E184');
  await openRibbon('视图');
  await verifyOrder();
  passed('DOCX-E288');
  await toggleMax(false);
}
