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
    await hit('activate requested Word ribbon', `[role=tab][aria-label="${tab}"]`);
  };
  async function verifyOrder() {
    await evaluate(`(() => {
      const paragraphs = [...document.querySelectorAll('${page} p[data-paragraph]')];
      const range = document.createRange();
      const textNode = prefix => {
        const paragraph = paragraphs.find(node => node.textContent.startsWith(prefix));
        return document.createTreeWalker(paragraph, NodeFilter.SHOW_TEXT).nextNode();
      };
      range.setStart(textNode('Survey intake'), 0);
      range.setEnd(textNode('Release approved'), 16);
      getSelection().removeAllRanges(); getSelection().addRange(range);
    })()`);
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
  await hit('open Draw tab', '[role=tab][aria-label="绘图"]');
  await hit('show real pen surface', '.document-ribbon button[aria-label="画笔"]');
  await until(() => evaluate(`Boolean(${ui(pen + ' svg')} && !${ui(pen)}.getAnimations().some(animation => animation.playState === 'running'))`), 'the drawable surface has finished opening');
  const origin = await evaluate(`(() => {
    const canvas = ${ui(pen + ' svg')};
    const r = canvas.getBoundingClientRect();
    window.__inkPointerEvents = [];
    for (const type of ['pointerdown', 'pointermove', 'pointerup', 'gotpointercapture', 'lostpointercapture', 'pointercancel']) {
      document.addEventListener(type, (event) => window.__inkPointerEvents.push([type, event.target.nodeName, event.clientX, event.clientY]), { capture: true });
    }
    return { x: r.left, y: r.top, width: r.width, height: r.height };
  })()`);
  await shot('docx-43-ink-pad-open');
  async function stroke(points) {
    const [first, ...moves] = points.map(([x, y]) => ({ x: origin.x + x, y: origin.y + y }));
    await call('Input.dispatchMouseEvent', { type: 'mousePressed', ...first, button: 'left', buttons: 1, clickCount: 1 });
    for (const point of moves) await call('Input.dispatchMouseEvent', { type: 'mouseMoved', ...point, buttons: 1 });
    await call('Input.dispatchMouseEvent', { type: 'mouseReleased', ...(moves.at(-1) ?? first), button: 'left', clickCount: 1 });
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
  await saveDocument();
  const packageParts = unzipSync(readFileSync(path));
  const inkPart = Object.entries(packageParts).find(([part]) => /^customXml\/itemInk\d+\.xml$/u.test(part));
  assert.ok(inkPart);
  const source = Buffer.from(inkPart[1]).toString();
  assert.equal([...source.matchAll(/<trace\s/gu)].length, 2);
  assert.match(source, /value="#285686"/u);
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
